# -*- coding: utf-8 -*-
"""
PPT 模板字体完整性与生僻字（缺字/豆腐块）预检模块
- 自动解析 .pptx 模板第 1 页实际使用的中英文字体、主题字体映射 (+mn-ea/+mj-lt) 与内嵌字体状态
- 直接解析 Windows 系统与用户级字体目录中的 .ttf / .otf / .ttc 二进制 name 表与 cmap 表
- 提前预警：1) 未安装字体（防止静默变成宋体/等线）；2) 名单数据中的生僻字在模板字体中缺字
"""
import os
import struct
import zipfile
import bisect
import xml.etree.ElementTree as ET
from typing import Dict, List, Set, Tuple, Optional

# 常见中英文字体别名兜底映射
FONT_ALIASES: Dict[str, List[str]] = {
    "微软雅黑": ["microsoft yahei", "microsoft yahei ui", "msyh"],
    "微软雅黑 light": ["microsoft yahei light", "microsoft yahei ui light", "msyhl"],
    "宋体": ["simsun", "nsimsun"],
    "新宋体": ["nsimsun", "simsun"],
    "黑体": ["simhei"],
    "楷体": ["kaiti", "simkai"],
    "仿宋": ["fangsong", "simfang"],
    "等线": ["dengxian"],
    "等线 light": ["dengxian light"],
    "华文细黑": ["stxihei"],
    "华文黑体": ["stheiti"],
    "华文楷体": ["stkaiti"],
    "华文宋体": ["stsong"],
    "华文中宋": ["stzhongsong"],
    "华文仿宋": ["stfangsong"],
    "幼圆": ["youyuan"],
    "隶书": ["lishu", "simli"],
    "方正舒体": ["fzshuti"],
    "方正姚体": ["fzyaoti"],
    "思源黑体": ["source han sans sc", "source han sans cn", "noto sans cjk sc"],
    "思源宋体": ["source han serif sc", "source han serif cn", "noto serif cjk sc"],
}

# 构建双向别名表
_BIDIR_ALIASES: Dict[str, Set[str]] = {}
for k, vals in FONT_ALIASES.items():
    kl = k.lower()
    group = {kl} | {v.lower() for v in vals}
    for item in group:
        _BIDIR_ALIASES.setdefault(item, set()).update(group)


def _read_sfnt_tables(data: bytes, offset: int) -> Dict[bytes, Tuple[int, int]]:
    """读取单个 SFNT 字体头的表目录：{tag: (table_offset, length)}"""
    if offset + 12 > len(data):
        return {}
    _, num_tables, _, _, _ = struct.unpack_from(">IHHHH", data, offset)
    tables: Dict[bytes, Tuple[int, int]] = {}
    pos = offset + 12
    for _ in range(num_tables):
        if pos + 16 > len(data):
            break
        tag, _, tbl_offset, tbl_len = struct.unpack_from(">4sIII", data, pos)
        tables[tag] = (tbl_offset, tbl_len)
        pos += 16
    return tables


def _extract_names_from_file_handle(f, sfnt_offset: int, file_size: int) -> Set[str]:
    """通过文件句柄按需 seek 读取单个字体的 name 表，避免读取整个几十 MB 的中文字体文件"""
    names: Set[str] = set()
    if sfnt_offset + 12 > file_size:
        return names
    f.seek(sfnt_offset)
    hdr = f.read(12)
    if len(hdr) < 12:
        return names
    _, num_tables, _, _, _ = struct.unpack_from(">IHHHH", hdr, 0)
    if num_tables > 200:
        return names
    dir_bytes = f.read(num_tables * 16)
    if len(dir_bytes) < num_tables * 16:
        return names

    name_off, name_len = None, None
    for i in range(num_tables):
        tag, _, tbl_offset, tbl_len = struct.unpack_from(">4sIII", dir_bytes, i * 16)
        if tag == b"name":
            name_off, name_len = tbl_offset, tbl_len
            break

    if name_off is None or name_len < 6 or name_off + 6 > file_size:
        return names

    read_len = min(name_len, file_size - name_off, 512 * 1024)
    f.seek(name_off)
    name_buf = f.read(read_len)
    if len(name_buf) < 6:
        return names

    _, count, str_offset = struct.unpack_from(">HHH", name_buf, 0)
    rec_pos = 6
    for _ in range(min(count, 256)):
        if rec_pos + 12 > len(name_buf):
            break
        platform_id, _, _, name_id, length, str_rel_off = struct.unpack_from(">HHHHHH", name_buf, rec_pos)
        rec_pos += 12
        if name_id not in (1, 4, 6, 16):
            continue
        s_start = str_offset + str_rel_off
        s_end = s_start + length
        if s_end > len(name_buf):
            continue
        raw = name_buf[s_start:s_end]
        decoded = None
        if platform_id in (0, 3):
            try:
                decoded = raw.decode("utf-16-be", errors="ignore")
            except Exception:
                pass
        elif platform_id == 1:
            for enc in ("gb18030", "utf-8", "mac_roman"):
                try:
                    decoded = raw.decode(enc)
                    break
                except Exception:
                    continue
        if decoded:
            cleaned = decoded.replace("\x00", "").strip()
            if cleaned:
                names.add(cleaned)
    return names


class CMapChecker:
    """轻量级 TrueType/OpenType cmap 字符覆盖检测器（支持 Format 4 与 Format 12 超大字库）"""

    def __init__(self, font_path: str, face_index: int = 0):
        self.font_path = font_path
        self.face_index = face_index
        self._fmt12_ranges: List[Tuple[int, int]] = []  # [(start, end)]
        self._fmt12_starts: List[int] = []
        self._fmt4_data: Optional[Tuple] = None
        self.valid = False
        self._load()

    def _load(self):
        try:
            with open(self.font_path, "rb") as f:
                data = f.read()
            sfnt_offset = 0
            if data[:4] == b"ttcf":
                _, _, num_fonts = struct.unpack_from(">4sII", data, 0)
                idx = min(self.face_index, max(num_fonts - 1, 0))
                sfnt_offset = struct.unpack_from(">I", data, 12 + idx * 4)[0]

            tables = _read_sfnt_tables(data, sfnt_offset)
            if b"cmap" not in tables:
                return
            cmap_off, _ = tables[b"cmap"]
            _, num_sub = struct.unpack_from(">HH", data, cmap_off)

            fmt12_off = None
            fmt4_off = None
            pos = cmap_off + 4
            for _ in range(num_sub):
                pid, eid, rel_off = struct.unpack_from(">HHI", data, pos)
                pos += 8
                sub_off = cmap_off + rel_off
                if sub_off + 2 > len(data):
                    continue
                fmt = struct.unpack_from(">H", data, sub_off)[0]
                if fmt == 12 and pid in (0, 3):
                    fmt12_off = sub_off
                elif fmt == 4 and pid in (0, 3) and fmt4_off is None:
                    fmt4_off = sub_off

            if fmt12_off is not None:
                _, _, _, _, num_groups = struct.unpack_from(">HHIII", data, fmt12_off)
                gpos = fmt12_off + 16
                ranges = []
                for _ in range(num_groups):
                    if gpos + 12 > len(data):
                        break
                    start_cp, end_cp, start_gid = struct.unpack_from(">III", data, gpos)
                    gpos += 12
                    if start_gid != 0 or start_cp == 0:
                        ranges.append((start_cp, end_cp))
                ranges.sort()
                self._fmt12_ranges = ranges
                self._fmt12_starts = [r[0] for r in ranges]
                self.valid = True
                return

            if fmt4_off is not None:
                _, length, _, seg_count_x2 = struct.unpack_from(">HHHH", data, fmt4_off)
                seg_count = seg_count_x2 // 2
                end_pos = fmt4_off + 14
                end_codes = list(struct.unpack_from(f">{seg_count}H", data, end_pos))
                start_pos = end_pos + seg_count_x2 + 2
                start_codes = list(struct.unpack_from(f">{seg_count}H", data, start_pos))
                delta_pos = start_pos + seg_count_x2
                id_deltas = list(struct.unpack_from(f">{seg_count}h", data, delta_pos))
                roff_pos = delta_pos + seg_count_x2
                id_range_offsets = list(struct.unpack_from(f">{seg_count}H", data, roff_pos))
                self._fmt4_data = (data, roff_pos, end_codes, start_codes, id_deltas, id_range_offsets, fmt4_off + length)
                self.valid = True
        except Exception:
            self.valid = False

    def has_char(self, ch: str) -> bool:
        if not self.valid:
            return True  # 解析失败时不误报
        cp = ord(ch)
        if cp < 0x20 or ch.isspace():
            return True

        if self._fmt12_ranges:
            idx = bisect.bisect_right(self._fmt12_starts, cp) - 1
            if idx >= 0:
                s, e = self._fmt12_ranges[idx]
                return s <= cp <= e
            return False

        if self._fmt4_data is not None:
            if cp > 0xFFFF:
                return False
            data, roff_pos, end_codes, start_codes, id_deltas, id_range_offsets, sub_end = self._fmt4_data
            idx = bisect.bisect_left(end_codes, cp)
            if idx >= len(end_codes) or start_codes[idx] > cp:
                return False
            roff = id_range_offsets[idx]
            if roff == 0:
                gid = (cp + id_deltas[idx]) & 0xFFFF
                return gid != 0
            glyph_addr = roff_pos + idx * 2 + roff + (cp - start_codes[idx]) * 2
            if glyph_addr + 2 > sub_end or glyph_addr + 2 > len(data):
                return False
            gid = struct.unpack_from(">H", data, glyph_addr)[0]
            if gid == 0:
                return False
            return ((gid + id_deltas[idx]) & 0xFFFF) != 0

        return True


class SystemFontIndex:
    """系统字体缓存索引（只扫描一次字体头，毫秒级查询）"""

    _instance = None

    def __init__(self):
        # lower_font_name -> (file_path, face_index, display_name)
        self.font_map: Dict[str, Tuple[str, int, str]] = {}
        self._cmap_cache: Dict[Tuple[str, int], CMapChecker] = {}
        self._scan_system_fonts()

    @classmethod
    def instance(cls) -> "SystemFontIndex":
        if cls._instance is None:
            cls._instance = cls()
        return cls._instance

    def _scan_system_fonts(self):
        dirs = [
            os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts"),
            os.path.join(os.environ.get("LOCALAPPDATA", ""), "Microsoft", "Windows", "Fonts"),
        ]
        for font_dir in dirs:
            if not font_dir or not os.path.isdir(font_dir):
                continue
            try:
                entries = os.listdir(font_dir)
            except Exception:
                continue
            for fn in entries:
                ext = os.path.splitext(fn)[1].lower()
                if ext not in (".ttf", ".otf", ".ttc"):
                    continue
                full_path = os.path.join(font_dir, fn)
                self._index_font_file(full_path, ext)

    def _index_font_file(self, full_path: str, ext: str):
        try:
            file_size = os.path.getsize(full_path)
            if file_size < 16:
                return
            with open(full_path, "rb") as f:
                head = f.read(12)
                if ext == ".ttc" and head[:4] == b"ttcf":
                    _, _, num_fonts = struct.unpack_from(">4sII", head, 0)
                    num_fonts = min(num_fonts, 32)
                    offs_buf = f.read(num_fonts * 4)
                    offsets = struct.unpack_from(f">{num_fonts}I", offs_buf, 0)
                    for idx, sfnt_off in enumerate(offsets):
                        names = _extract_names_from_file_handle(f, sfnt_off, file_size)
                        for nm in names:
                            self.font_map.setdefault(nm.lower(), (full_path, idx, nm))
                else:
                    names = _extract_names_from_file_handle(f, 0, file_size)
                    for nm in names:
                        self.font_map.setdefault(nm.lower(), (full_path, 0, nm))
        except Exception:
            pass

    def resolve_font(self, font_name: str) -> Optional[Tuple[str, int, str]]:
        key = font_name.strip().lower()
        if not key:
            return None
        if key in self.font_map:
            return self.font_map[key]
        # 检查中英文别名
        for alias in _BIDIR_ALIASES.get(key, set()):
            if alias in self.font_map:
                return self.font_map[alias]
        return None

    def get_cmap(self, font_path: str, face_index: int) -> CMapChecker:
        k = (font_path, face_index)
        if k not in self._cmap_cache:
            self._cmap_cache[k] = CMapChecker(font_path, face_index)
        return self._cmap_cache[k]


def _extract_theme_fonts(zf: zipfile.ZipFile) -> Dict[str, str]:
    """解析 ppt/theme/theme1.xml 获取 +mj-lt, +mn-lt, +mj-ea, +mn-ea 对应的真实字体名"""
    mapping = {
        "+mj-lt": "Calibri",
        "+mn-lt": "Calibri",
        "+mj-ea": "等线",
        "+mn-ea": "等线",
    }
    theme_files = [n for n in zf.namelist() if n.startswith("ppt/theme/theme") and n.endswith(".xml")]
    if not theme_files:
        return mapping
    try:
        root = ET.fromstring(zf.read(sorted(theme_files)[0]))
        ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
        for tag, prefix in [("majorFont", "+mj"), ("minorFont", "+mn")]:
            node = root.find(f".//a:fontScheme/a:{tag}", ns)
            if node is None:
                continue
            latin = node.find("a:latin", ns)
            if latin is not None and latin.get("typeface"):
                mapping[f"{prefix}-lt"] = latin.get("typeface")
            ea = node.find("a:ea", ns)
            if ea is not None and ea.get("typeface"):
                mapping[f"{prefix}-ea"] = ea.get("typeface")
            for fnode in node.findall("a:font", ns):
                if fnode.get("script") == "Hans" and fnode.get("typeface"):
                    mapping[f"{prefix}-ea"] = fnode.get("typeface")
    except Exception:
        pass
    return mapping


def inspect_ppt_and_data_fonts(ppt_path: str, rows_data: Optional[List[Dict[str, str]]] = None) -> Dict:
    """
    检查 PPT 模板第 1 页使用的字体是否已安装/内嵌，并检测名单数据中是否有生僻字缺字。
    """
    idx = SystemFontIndex.instance()
    embedded_fonts: Set[str] = set()
    raw_fonts_ordered: List[str] = []
    ea_fonts_ordered: List[str] = []

    with zipfile.ZipFile(ppt_path, "r") as zf:
        theme_map = _extract_theme_fonts(zf)

        # 1. 检查内嵌字体列表
        if "ppt/presentation.xml" in zf.namelist():
            try:
                pres_root = ET.fromstring(zf.read("ppt/presentation.xml"))
                for ef in pres_root.iter():
                    if ef.tag.endswith("embeddedFont"):
                        for child in ef:
                            if child.tag.endswith("font") and child.get("typeface"):
                                embedded_fonts.add(child.get("typeface").strip().lower())
            except Exception:
                pass

        # 2. 解析模板第 1 页实际引用的字体
        target_xmls = [n for n in ("ppt/slides/slide1.xml",) if n in zf.namelist()]
        for xml_name in target_xmls:
            root = ET.fromstring(zf.read(xml_name))
            has_any_text = False
            for elem in root.iter():
                tag_local = elem.tag.split("}")[-1]
                if tag_local == "t" and elem.text and elem.text.strip():
                    has_any_text = True
                if tag_local in ("latin", "ea", "cs"):
                    tf = (elem.get("typeface") or "").strip()
                    if not tf:
                        continue
                    resolved_tf = theme_map.get(tf, tf)
                    if resolved_tf.startswith("+"):
                        continue
                    if resolved_tf not in raw_fonts_ordered:
                        raw_fonts_ordered.append(resolved_tf)
                    if tag_local == "ea" and resolved_tf not in ea_fonts_ordered:
                        ea_fonts_ordered.append(resolved_tf)

            # 如果文本框没有显式指定字体（继承主题默认字体），补充主题默认东亚字体做检查
            if has_any_text and not raw_fonts_ordered:
                for k in ("+mn-ea", "+mn-lt"):
                    tf = theme_map.get(k, "")
                    if tf and tf not in raw_fonts_ordered:
                        raw_fonts_ordered.append(tf)

    used_fonts_info = []
    missing_fonts = []
    installed_cjk_checkers: List[Tuple[str, CMapChecker]] = []

    check_candidates = ea_fonts_ordered if ea_fonts_ordered else raw_fonts_ordered

    for fname in raw_fonts_ordered:
        resolved = idx.resolve_font(fname)
        is_embedded = fname.strip().lower() in embedded_fonts
        if resolved is not None:
            fpath, face_idx, disp = resolved
            used_fonts_info.append({
                "name": fname,
                "status": "installed",
                "detail": f"本机已安装 ({os.path.basename(fpath)})",
            })
            if fname in check_candidates:
                checker = idx.get_cmap(fpath, face_idx)
                if checker.valid:
                    installed_cjk_checkers.append((fname, checker))
        elif is_embedded:
            used_fonts_info.append({
                "name": fname,
                "status": "embedded",
                "detail": "本机未安装，但已内嵌于 PPT（修改文字时部分版本仍可能回退，建议安装）",
            })
        else:
            missing_fonts.append(fname)
            used_fonts_info.append({
                "name": fname,
                "status": "missing",
                "detail": "未安装且未内嵌（出图会被替换为默认字体！）",
            })

    # 3. 检查 Excel 数据中的中文/特殊字符在模板东亚字体中是否缺字
    rare_char_warnings = []
    if rows_data and installed_cjk_checkers:
        seen_pairs = set()
        for row_idx, row_dict in enumerate(rows_data, start=2):
            for col_name, val in row_dict.items():
                if not val:
                    continue
                for ch in str(val):
                    cp = ord(ch)
                    # 主要针对 CJK 汉字与生僻扩展区字符检测
                    is_cjk = (
                        0x3400 <= cp <= 0x9FFF
                        or 0xF900 <= cp <= 0xFAFF
                        or 0x20000 <= cp <= 0x323AF
                    )
                    if not is_cjk:
                        continue
                    for font_label, checker in installed_cjk_checkers:
                        if not checker.has_char(ch):
                            pair_key = (row_idx, ch, font_label)
                            if pair_key not in seen_pairs:
                                seen_pairs.add(pair_key)
                                rare_char_warnings.append({
                                    "row": row_idx,
                                    "column": col_name,
                                    "char": ch,
                                    "codepoint": f"U+{cp:04X}",
                                    "font": font_label,
                                })
                            if len(rare_char_warnings) >= 30:
                                break
                if len(rare_char_warnings) >= 30:
                    break
            if len(rare_char_warnings) >= 30:
                break

    return {
        "used_fonts": used_fonts_info,
        "missing_fonts": missing_fonts,
        "rare_char_warnings": rare_char_warnings,
    }
