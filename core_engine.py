# -*- coding: utf-8 -*-
"""
通用 PPT 模板批量图文合成与多引擎高清渲染核心模块
支持：
1. 免 Excel 进程极速读取 .xlsx / .csv / .tsv（含自动编码探测与假 .xlsx 文本容错）
2. {{字段名}} 占位符智能扫描（支持多段落混排、组合图形 GroupShape 递归、表格单元格）与旧版顺序模式兼容
3. 跨 Run 无损样式替换 + 多行长段落（保留段间距/首行缩进/行距/中英文字体）
4. 图片占位符替换（支持本地绝对/相对路径、网络图片 URL、居中裁切 Cover / 适应 Contain / 拉伸，保留原图层 Z-Order 及圆角/圆形/边框/阴影！）
5. 动态二维码与 vCard 商务电子名片码自动生成
6. Microsoft PowerPoint 与 WPS 演示双引擎自动探测、零强杀进程安全渲染、任意 DPI 分辨率控制、矢量 PDF 导出与 A4 裁切线拼版
"""
import os
import re
import io
import csv
import copy
import math
import time
import shutil
import zipfile
import tempfile
import urllib.request
from datetime import datetime, date
from typing import Dict, List, Tuple, Optional, Callable, Any

import openpyxl
import qrcode
from PIL import Image, ImageOps, ImageDraw

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement

import win32com.client
import pythoncom
import winreg

# 匹配 {{字段名}} 或全角 ｛｛字段名｝｝，允许内部存在前后空格及类型前缀如 {{图片:照片}} / {{qr:链接}}
PLACEHOLDER_RE = re.compile(r"(?:\{\{|｛｛)\s*([^{}｛｝]+?)\s*(?:\}\}|｝｝)")

IMAGE_KEYWORDS = {
    "图片", "照片", "头像", "证件照", "人像", "配图", "产品图", "商品图", "封面", "封面图", "插图",
    "photo", "avatar", "image", "img", "pic", "picture", "cover", "portrait",
}
QR_KEYWORDS = {"二维码", "qrcode", "qr", "扫码", "核销码", "签到码"}
VCARD_KEYWORDS = {"电子名片", "vcard", "名片码", "通讯录码"}
NAME_KEYWORDS = {"姓名", "名字", "人名", "嘉宾姓名", "员工姓名", "name"}

INVALID_FILENAME_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


def parse_tag_spec(raw_tag: str) -> Tuple[str, Optional[str]]:
    """
    解析标签内容，例如：
    '姓名' -> ('姓名', None)
    '图片:照片' / 'img:头像' -> ('照片', 'image')
    '二维码:主页链接' / 'qr:链接' -> ('主页链接', 'qrcode')
    'vcard:电子名片' -> ('电子名片', 'vcard')
    """
    tag = raw_tag.strip()
    for sep in (":", "："):
        if sep in tag:
            prefix, rest = tag.split(sep, 1)
            pl = prefix.strip().lower()
            rest = rest.strip()
            if rest:
                if pl in ("img", "image", "pic", "photo", "图片", "照片", "头像"):
                    return rest, "image"
                if pl in ("qr", "qrcode", "二维码"):
                    return rest, "qrcode"
                if pl in ("vcard", "电子名片"):
                    return rest, "vcard"
    return tag, None


def guess_field_type(field_name: str, is_picture_shape: bool = False, sample_values: Optional[List[str]] = None) -> str:
    """智能推断占位符类型：text / image / qrcode / vcard"""
    fl = field_name.strip().lower()
    if is_picture_shape:
        if fl in VCARD_KEYWORDS:
            return "vcard"
        if fl in QR_KEYWORDS:
            return "qrcode"
        return "image"
    if fl in VCARD_KEYWORDS:
        return "vcard"
    if fl in QR_KEYWORDS:
        return "qrcode"
    if fl in IMAGE_KEYWORDS or any(fl.endswith(k) for k in ("照片", "头像", "图片", "配图", "产品图", "封面")):
        return "image"

    # 根据样本值辅助判断：若样本值普遍以图片扩展名结尾
    if sample_values:
        non_empty = [v.strip().lower() for v in sample_values if v and v.strip()][:10]
        if non_empty:
            img_exts = (".png", ".jpg", ".jpeg", ".webp", ".bmp", ".gif", ".tif", ".tiff")
            if all(v.endswith(img_exts) for v in non_empty):
                return "image"
    return "text"


# ==============================================================================
# 1. 表格数据加载器（零 Excel COM 依赖）
# ==============================================================================

def _format_cell_value(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, bool):
        return "是" if val else "否"
    if isinstance(val, int):
        return str(val)
    if isinstance(val, float):
        if math.isnan(val):
            return ""
        if val.is_integer():
            return str(int(val))
        return str(val)
    if isinstance(val, (datetime, date)):
        return val.strftime("%Y-%m-%d")
    return str(val).replace("\r\n", "\n").replace("\r", "\n").strip()


def _load_delimited_text(file_path: str) -> Dict[str, Any]:
    raw_bytes = open(file_path, "rb").read()
    text = None
    for enc in ("utf-8-sig", "utf-8", "gb18030", "utf-16"):
        try:
            text = raw_bytes.decode(enc)
            break
        except Exception:
            continue
    if text is None:
        text = raw_bytes.decode("utf-8", errors="replace")

    sample = text[:4096]
    delimiter = "\t" if "\t" in sample and sample.count("\t") >= sample.count(",") else ","
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",\t;|")
        delimiter = dialect.delimiter
    except Exception:
        pass

    reader = list(csv.reader(io.StringIO(text), delimiter=delimiter))
    if not reader:
        raise ValueError("表格文件为空")

    headers = [h.strip() or f"列{idx+1}" for idx, h in enumerate(reader[0])]
    rows = []
    for raw_row in reader[1:]:
        if not any(cell.strip() for cell in raw_row):
            continue
        row_dict = {}
        for idx, h in enumerate(headers):
            row_dict[h] = raw_row[idx].replace("\r\n", "\n").strip() if idx < len(raw_row) else ""
        rows.append(row_dict)

    return {
        "sheets": ["Sheet1"],
        "active_sheet": "Sheet1",
        "headers": headers,
        "rows": rows,
        "warning": None,
    }


def load_tabular_data(file_path: str, sheet_name: Optional[str] = None) -> Dict[str, Any]:
    """加载 .xlsx / .xlsm / .csv / .tsv 数据，无需本机安装 Excel"""
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"找不到数据文件：{file_path}")

    ext = os.path.splitext(file_path)[1].lower()
    if ext in (".csv", ".tsv", ".txt"):
        return _load_delimited_text(file_path)

    try:
        wb = openpyxl.load_workbook(file_path, data_only=True)
    except (zipfile.BadZipFile, Exception) as e:
        # 兼容历史遗留的“改了 .xlsx 后缀的纯文本 TSV/CSV 文件”
        try:
            res = _load_delimited_text(file_path)
            res["warning"] = "检测到该 .xlsx 文件实际为纯文本分隔格式，已自动兼容解析（建议重新保存为标准 Excel 格式）。"
            return res
        except Exception:
            raise ValueError(f"无法解析 Excel 文件：{e}")

    try:
        sheets = wb.sheetnames
        target_sheet = sheet_name if (sheet_name and sheet_name in sheets) else sheets[0]
        ws = wb[target_sheet]

        all_rows = list(ws.iter_rows(values_only=True))
        if not all_rows:
            return {"sheets": sheets, "active_sheet": target_sheet, "headers": [], "rows": [], "warning": None}

        # 找到首个非空表头行
        header_row_idx = 0
        for idx, r in enumerate(all_rows):
            if any(c is not None and str(c).strip() != "" for c in r):
                header_row_idx = idx
                break

        raw_headers = all_rows[header_row_idx]
        # 裁剪末尾全空列
        max_col = len(raw_headers)
        while max_col > 0:
            col_has_val = any(
                (r[max_col - 1] is not None and str(r[max_col - 1]).strip() != "")
                for r in all_rows[header_row_idx:]
                if len(r) >= max_col
            )
            if col_has_val:
                break
            max_col -= 1

        headers = []
        seen_h = {}
        for idx in range(max_col):
            h = _format_cell_value(raw_headers[idx]) if idx < len(raw_headers) else ""
            if not h:
                h = f"未命名列_{openpyxl.utils.get_column_letter(idx + 1)}"
            if h in seen_h:
                seen_h[h] += 1
                h = f"{h}_{seen_h[h]}"
            else:
                seen_h[h] = 1
            headers.append(h)

        rows = []
        for r in all_rows[header_row_idx + 1:]:
            formatted = [_format_cell_value(r[idx]) if idx < len(r) else "" for idx in range(max_col)]
            if not any(formatted):
                continue
            rows.append(dict(zip(headers, formatted)))

        return {
            "sheets": sheets,
            "active_sheet": target_sheet,
            "headers": headers,
            "rows": rows,
            "warning": None,
        }
    finally:
        wb.close()


# ==============================================================================
# 2. PPT 模板扫描与占位符识别
# ==============================================================================

def _get_shape_alt_text(shape) -> str:
    """获取形状或图片的可选文字 (Alt Text descr / title)"""
    try:
        el = shape._element
        cNvPr = el.find(".//" + qn("p:cNvPr"))
        if cNvPr is not None:
            descr = cNvPr.get("descr", "") or ""
            title = cNvPr.get("title", "") or ""
            return f"{descr} {title}".strip()
    except Exception:
        pass
    return ""


def _iter_shapes_recursive(shapes):
    """递归遍历所有形状（穿透任意层级组合图形 GroupShape）"""
    for shp in shapes:
        yield shp
        if shp.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _iter_shapes_recursive(shp.shapes)


def inspect_ppt_template(ppt_path: str) -> Dict[str, Any]:
    """扫描 PPT 模板第 1 页尺寸、所有占位符及其建议类型、旧版兼容文本框数"""
    if not os.path.exists(ppt_path):
        raise FileNotFoundError(f"找不到 PPT 模板：{ppt_path}")

    prs = Presentation(ppt_path)
    if len(prs.slides) < 1:
        raise ValueError("PPT 模板必须至少包含 1 张幻灯片")

    slide = prs.slides[0]
    width_mm = round(prs.slide_width / 36000.0, 1)
    height_mm = round(prs.slide_height / 36000.0, 1)
    width_pt = prs.slide_width / 12700.0
    height_pt = prs.slide_height / 12700.0

    placeholders: Dict[str, Dict[str, Any]] = {}
    legacy_text_shapes = 0

    def register_tag(raw_tag: str, is_pic_box: bool = False, standalone_box: bool = False):
        field_key, explicit_type = parse_tag_spec(raw_tag)
        if not field_key:
            return
        inferred = explicit_type or guess_field_type(field_key, is_picture_shape=is_pic_box)
        # 若该框是单独仅含 {{xxx}} 的形状且名字像图片/二维码，优先视为图片/二维码框
        if field_key not in placeholders:
            placeholders[field_key] = {
                "name": field_key,
                "suggested_type": inferred,
                "standalone_box": standalone_box or is_pic_box,
            }
        else:
            if explicit_type:
                placeholders[field_key]["suggested_type"] = explicit_type
            if standalone_box or is_pic_box:
                placeholders[field_key]["standalone_box"] = True

    for shp in _iter_shapes_recursive(slide.shapes):
        if shp.shape_type == MSO_SHAPE_TYPE.GROUP:
            continue

        is_pic = (shp.shape_type == MSO_SHAPE_TYPE.PICTURE)
        meta_str = f"{shp.name or ''} {_get_shape_alt_text(shp)}"
        for m in PLACEHOLDER_RE.finditer(meta_str):
            register_tag(m.group(1), is_pic_box=is_pic, standalone_box=True)

        if shp.has_text_frame:
            full_txt = shp.text_frame.text.strip()
            if full_txt:
                legacy_text_shapes += 1
            matches = list(PLACEHOLDER_RE.finditer(full_txt))
            is_single_whole_box = (len(matches) == 1 and matches[0].group(0) == full_txt)
            for m in matches:
                register_tag(m.group(1), is_pic_box=False, standalone_box=is_single_whole_box)

        if shp.has_table:
            for row in shp.table.rows:
                for cell in row.cells:
                    for m in PLACEHOLDER_RE.finditer(cell.text_frame.text):
                        register_tag(m.group(1), is_pic_box=False, standalone_box=False)

    return {
        "slide_count": len(prs.slides),
        "width_mm": width_mm,
        "height_mm": height_mm,
        "width_pt": width_pt,
        "height_pt": height_pt,
        "placeholders": list(placeholders.values()),
        "legacy_text_shape_count": legacy_text_shapes,
    }


# ==============================================================================
# 3. 幻灯片无损克隆、富文本/多段落替换与图片/二维码图层保持替换
# ==============================================================================

def _duplicate_template_slide(prs: Presentation, template_slide):
    """
    在 python-pptx 中 100% 保真克隆模板幻灯片（自动复用底层图片流，不膨胀体积，保持正序追加到末尾）
    """
    new_slide = prs.slides.add_slide(template_slide.slide_layout)

    # 清理新幻灯片从版式自动生成的默认空占位框，只保留 spTree 必需头节点
    sp_tree = new_slide.shapes._spTree
    for child in list(sp_tree):
        local = child.tag.split("}")[-1]
        if local not in ("nvGrpSpPr", "grpSpPr"):
            sp_tree.remove(child)

    # 复制关系映射表（跳过版式和备注页关系）
    rId_map: Dict[str, str] = {}
    for old_rId, rel in template_slide.part.rels.items():
        if "slideLayout" in rel.reltype or "notesSlide" in rel.reltype:
            continue
        if rel.is_external:
            new_rId = new_slide.part.rels.get_or_add_ext_rel(rel.reltype, rel.target_ref)
        else:
            new_rId = new_slide.part.rels.get_or_add(rel.reltype, rel.target_part)
        rId_map[old_rId] = new_rId

    def remap_rids(xml_el):
        for el in xml_el.iter():
            for attr_k, attr_v in list(el.attrib.items()):
                if attr_v in rId_map:
                    el.set(attr_k, rId_map[attr_v])

    # 复制自定义幻灯片背景 <p:bg>（若有）
    tpl_cSld = template_slide._element.find(qn("p:cSld"))
    new_cSld = new_slide._element.find(qn("p:cSld"))
    if tpl_cSld is not None and new_cSld is not None:
        tpl_bg = tpl_cSld.find(qn("p:bg"))
        if tpl_bg is not None:
            old_new_bg = new_cSld.find(qn("p:bg"))
            if old_new_bg is not None:
                new_cSld.remove(old_new_bg)
            bg_copy = copy.deepcopy(tpl_bg)
            remap_rids(bg_copy)
            new_cSld.insert(0, bg_copy)

    # 深拷贝所有图形元素并重映射 rId
    for child in template_slide.shapes._spTree:
        local = child.tag.split("}")[-1]
        if local in ("nvGrpSpPr", "grpSpPr"):
            continue
        el_copy = copy.deepcopy(child)
        remap_rids(el_copy)
        sp_tree.append(el_copy)

    return new_slide


def _delete_first_slide(prs: Presentation):
    """生成完所有数据页后安全删除第 1 张模板页"""
    sldIdLst = prs.slides._sldIdLst
    if len(sldIdLst) == 0:
        return
    first_sldId = sldIdLst[0]
    rId = first_sldId.get(qn("r:id"))
    sldIdLst.remove(first_sldId)
    if rId:
        try:
            prs.part.drop_rel(rId)
        except Exception:
            pass


def _format_text_value(field_name: str, val: str, pad_two_char_name: bool) -> str:
    if pad_two_char_name and field_name.strip().lower() in NAME_KEYWORDS:
        stripped = val.strip()
        if len(stripped) == 2 and all("\u4e00" <= ch <= "\u9fff" for ch in stripped):
            return f"{stripped[0]}\u3000{stripped[1]}"
    return val


def _replace_placeholders_in_text_frame(
    text_frame,
    text_values: Dict[str, str],
    pad_two_char_name: bool = False,
    auto_shrink: bool = True,
):
    """
    跨 Run 重组并替换文本框内的 {{字段}}：
    - 100% 保留同一段落内未替换前缀与占位符各自的字体、字号、粗细、颜色、东亚字体
    - 当替换内容含多行换行符 (\n) 时，自动克隆段落属性 <a:pPr> 拆分为真实段落，保留段间距与首行缩进！
    """
    orig_total_len = len(text_frame.text.strip())
    p_elements = list(text_frame._txBody.findall(qn("a:p")))
    any_replaced = False

    for p_el in p_elements:
        # 收集段落中所有文本节点（支持 a:r 与 a:br）
        runs_data = []  # [(text, rPr_element_or_None)]
        default_rPr = None
        pPr = p_el.find(qn("a:pPr"))
        if pPr is not None:
            defRPr = pPr.find(qn("a:defRPr"))
            if defRPr is not None:
                default_rPr = copy.deepcopy(defRPr)

        for child in p_el:
            local = child.tag.split("}")[-1]
            if local == "r":
                rPr = child.find(qn("a:rPr"))
                t_el = child.find(qn("a:t"))
                txt = (t_el.text or "") if t_el is not None else ""
                rPr_copy = copy.deepcopy(rPr) if rPr is not None else copy.deepcopy(default_rPr)
                if default_rPr is None and rPr_copy is not None:
                    default_rPr = copy.deepcopy(rPr_copy)
                runs_data.append((txt, rPr_copy))
            elif local == "br":
                rPr = child.find(qn("a:rPr"))
                rPr_copy = copy.deepcopy(rPr) if rPr is not None else copy.deepcopy(default_rPr)
                runs_data.append(("\n", rPr_copy))
            elif local == "endParaRPr" and default_rPr is None:
                default_rPr = copy.deepcopy(child)

        full_text = "".join(t for t, _ in runs_data)
        if not full_text:
            continue

        matches = list(PLACEHOLDER_RE.finditer(full_text))
        if not matches:
            continue

        # 建立每个字符对应的 rPr 映射
        char_rPr = []
        for txt, rPr_copy in runs_data:
            for _ in txt:
                char_rPr.append(rPr_copy)

        # 构建替换后的流：[(chunk_str, rPr_copy), ...]
        out_chunks: List[Tuple[str, Any]] = []
        cursor = 0
        matched_any_known = False

        for m in matches:
            s_idx, e_idx = m.span()
            field_key, _ = parse_tag_spec(m.group(1))
            if field_key not in text_values:
                continue
            matched_any_known = True

            # 添加前置未替换字符（按相同 rPr 合并）
            for pos in range(cursor, s_idx):
                ch = full_text[pos]
                rp = char_rPr[pos]
                if out_chunks and out_chunks[-1][1] is rp:
                    out_chunks[-1] = (out_chunks[-1][0] + ch, rp)
                else:
                    out_chunks.append((ch, rp))

            # 取占位符内部首个字符（比如“姓名”的“姓”）或左括号的样式作为替换文本样式
            style_pos = min(s_idx + 2, e_idx - 1)
            tag_rPr = char_rPr[style_pos] if style_pos < len(char_rPr) else default_rPr
            rep_val = _format_text_value(field_key, text_values[field_key], pad_two_char_name)
            out_chunks.append((rep_val, tag_rPr))
            cursor = e_idx

        if not matched_any_known:
            continue

        any_replaced = True
        for pos in range(cursor, len(full_text)):
            ch = full_text[pos]
            rp = char_rPr[pos]
            if out_chunks and out_chunks[-1][1] is rp:
                out_chunks[-1] = (out_chunks[-1][0] + ch, rp)
            else:
                out_chunks.append((ch, rp))

        # 按换行符 \n 将 out_chunks 拆分为多段 lines_chunks: List[List[(str, rPr)]]
        lines_chunks: List[List[Tuple[str, Any]]] = [[]]
        for chunk_txt, rp in out_chunks:
            parts = chunk_txt.split("\n")
            for idx_part, part in enumerate(parts):
                if idx_part > 0:
                    lines_chunks.append([])
                if part:
                    lines_chunks[-1].append((part, rp))

        def populate_p_element(target_p, line_items, template_pPr, end_rPr):
            for ch_el in list(target_p):
                target_p.remove(ch_el)
            if template_pPr is not None:
                target_p.append(copy.deepcopy(template_pPr))
            if not line_items:
                end_el = OxmlElement("a:endParaRPr")
                if end_rPr is not None:
                    for attr_k, attr_v in end_rPr.attrib.items():
                        end_el.set(attr_k, attr_v)
                target_p.append(end_el)
                return
            for seg_txt, seg_rPr in line_items:
                r_el = OxmlElement("a:r")
                if seg_rPr is not None:
                    rPr_new = copy.deepcopy(seg_rPr)
                    rPr_new.tag = qn("a:rPr")
                    r_el.append(rPr_new)
                t_el = OxmlElement("a:t")
                t_el.text = seg_txt
                r_el.append(t_el)
                target_p.append(r_el)

        saved_pPr = copy.deepcopy(pPr) if pPr is not None else None
        endPara = p_el.find(qn("a:endParaRPr"))
        saved_end = copy.deepcopy(endPara) if endPara is not None else default_rPr

        populate_p_element(p_el, lines_chunks[0], saved_pPr, saved_end)
        prev_p = p_el
        for extra_line in lines_chunks[1:]:
            new_p = OxmlElement("a:p")
            populate_p_element(new_p, extra_line, saved_pPr, saved_end)
            prev_p.addnext(new_p)
            prev_p = new_p

    # 可选：超长文本防爆框保护
    if any_replaced and auto_shrink:
        new_total_len = len(text_frame.text.strip())
        bodyPr = text_frame._txBody.find(qn("a:bodyPr"))
        if bodyPr is not None and new_total_len > max(orig_total_len + 6, 14):
            has_autofit = any(
                c.tag.split("}")[-1] in ("noAutofit", "normAutofit", "spAutoFit")
                for c in bodyPr
            )
            if has_autofit:
                for c in list(bodyPr):
                    if c.tag.split("}")[-1] in ("noAutofit", "spAutoFit"):
                        idx_c = list(bodyPr).index(c)
                        bodyPr.remove(c)
                        bodyPr.insert(idx_c, OxmlElement("a:normAutofit"))
            else:
                bodyPr.append(OxmlElement("a:normAutofit"))


def _resolve_image_source(
    raw_path: str,
    search_dirs: List[str],
    url_cache: Dict[str, str],
) -> Optional[str]:
    """智能解析本地绝对路径、相对路径、常见子目录或 HTTP 网络图片 URL"""
    val = (raw_path or "").strip().strip('"').strip("'")
    if not val:
        return None

    if val.lower().startswith(("http://", "https://")):
        if val in url_cache:
            return url_cache[val]
        req = urllib.request.Request(val, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=12) as resp:
            img_bytes = resp.read()
        fd, tmp_file = tempfile.mkstemp(suffix=".png")
        os.close(fd)
        with Image.open(io.BytesIO(img_bytes)) as im:
            im.save(tmp_file, "PNG")
        url_cache[val] = tmp_file
        return tmp_file

    # 统一斜杠
    norm_val = os.path.normpath(val)
    if os.path.isabs(norm_val) and os.path.isfile(norm_val):
        return norm_val

    subfolders = ["", "images", "photos", "avatars", "图片", "照片", "头像", "示例头像"]
    common_exts = ["", ".png", ".jpg", ".jpeg", ".webp", ".bmp"]
    base_has_ext = bool(os.path.splitext(norm_val)[1])

    for base_dir in search_dirs:
        if not base_dir:
            continue
        # 1. 直接拼接相对路径
        direct = os.path.join(base_dir, norm_val)
        if os.path.isfile(direct):
            return direct
        if not base_has_ext:
            for ext in common_exts[1:]:
                if os.path.isfile(direct + ext):
                    return direct + ext

        # 2. 在常见图片子文件夹中查找同名文件
        fname = os.path.basename(norm_val)
        for sub in subfolders[1:]:
            cand = os.path.join(base_dir, sub, fname)
            if os.path.isfile(cand):
                return cand
            if not base_has_ext:
                for ext in common_exts[1:]:
                    if os.path.isfile(cand + ext):
                        return cand + ext
    return None


def _prepare_fitted_image_bytes(
    src_img: Image.Image,
    width_emu: int,
    height_emu: int,
    target_dpi: int,
    fit_mode: str = "cover",
) -> io.BytesIO:
    """用 Pillow 对图片执行 EXIF 方向摆正与高清裁剪缩放（Cover / Contain / Stretch）"""
    img = ImageOps.exif_transpose(src_img)
    render_dpi = max(target_dpi, 300)
    px_w = max(80, round((width_emu / 914400.0) * render_dpi))
    px_h = max(80, round((height_emu / 914400.0) * render_dpi))

    if fit_mode == "stretch":
        out = img.convert("RGBA").resize((px_w, px_h), Image.Resampling.LANCZOS)
    elif fit_mode == "contain":
        rgba = img.convert("RGBA")
        rgba.thumbnail((px_w, px_h), Image.Resampling.LANCZOS)
        out = Image.new("RGBA", (px_w, px_h), (255, 255, 255, 0))
        ox = (px_w - rgba.width) // 2
        oy = (px_h - rgba.height) // 2
        out.paste(rgba, (ox, oy), rgba)
    else:
        # 默认 cover：居中裁切铺满，人像纵向重心略偏中上 (0.38) 避免切掉头顶
        rgba = img.convert("RGBA")
        out = ImageOps.fit(rgba, (px_w, px_h), method=Image.Resampling.LANCZOS, centering=(0.5, 0.38))

    buf = io.BytesIO()
    out.save(buf, format="PNG")
    buf.seek(0)
    return buf


def _build_vcard_text(row_data: Dict[str, str]) -> str:
    """根据行数据智能拼装标准 vCard 3.0 电子名片字符串（微信/手机相机扫码直接存通讯录）"""
    def pick(*keys):
        for k in keys:
            for rk, rv in row_data.items():
                if rk.strip().lower() == k.lower() and rv.strip():
                    return rv.strip()
        for k in keys:
            for rk, rv in row_data.items():
                if k.lower() in rk.strip().lower() and rv.strip():
                    return rv.strip()
        return ""

    name = pick("姓名", "名字", "name")
    org = pick("公司", "单位", "企业", "company", "org")
    dept = pick("部门", "department")
    title = pick("职位", "职务", "头衔", "title")
    tel = pick("电话", "手机", "手机号", "联系电话", "phone", "tel", "mobile")
    email = pick("邮箱", "电子邮箱", "email", "mail")
    addr = pick("地址", "办公地址", "address")
    url = pick("主页链接", "网址", "官网", "链接", "url", "website")

    lines = ["BEGIN:VCARD", "VERSION:3.0"]
    if name:
        lines.append(f"FN:{name}")
        lines.append(f"N:{name};;;;")
    if org:
        lines.append(f"ORG:{org}" + (f";{dept}" if dept else ""))
    if title:
        lines.append(f"TITLE:{title}")
    if tel:
        lines.append(f"TEL;TYPE=CELL:{tel}")
    if email:
        lines.append(f"EMAIL;TYPE=WORK:{email}")
    if addr:
        lines.append(f"ADR;TYPE=WORK:;;{addr};;;;")
    if url:
        lines.append(f"URL:{url}")
    lines.append("END:VCARD")
    return "\n".join(lines)


def _generate_qr_pil_image(content: str) -> Image.Image:
    qr = qrcode.QRCode(
        version=None,
        error_correction=qrcode.constants.ERROR_CORRECT_M,
        box_size=12,
        border=2,
    )
    qr.add_data(content)
    qr.make(fit=True)
    return qr.make_image(fill_color="#111827", back_color="white").convert("RGBA")


def _replace_shape_with_picture(
    parent_shapes,
    old_shape,
    image_stream: io.BytesIO,
):
    """
    将占位符形状/图片原位替换为新图片：
    1. 严格保持原来的图层 Z-Order（不会遮挡原本位于上方的边框或文字！）
    2. 自动继承原形状的几何裁剪（如圆形 ellipse、圆角矩形 roundRect 及其圆角弧度 avLst）、描边线框 (a:ln) 与阴影效果 (a:effectLst)！
    """
    left, top, width, height = old_shape.left, old_shape.top, old_shape.width, old_shape.height
    old_el = old_shape._element
    old_spPr = old_el.find(qn("p:spPr"))

    new_pic = parent_shapes.add_picture(image_stream, left, top, width, height)
    new_el = new_pic._element
    new_spPr = new_el.find(qn("p:spPr"))

    # 继承原占位形状的几何蒙版（如圆角矩形、椭圆/正圆）、边框与阴影
    if old_spPr is not None and new_spPr is not None:
        old_geom = old_spPr.find(qn("a:prstGeom"))
        new_geom = new_spPr.find(qn("a:prstGeom"))
        if old_geom is not None and new_geom is not None:
            prst_type = old_geom.get("prst", "rect")
            if prst_type != "rect":
                new_spPr.replace(new_geom, copy.deepcopy(old_geom))

        ext_lst = new_spPr.find(qn("a:extLst"))
        for extra_tag in ("a:ln", "a:effectLst"):
            extra_node = old_spPr.find(qn(extra_tag))
            if extra_node is not None:
                existing = new_spPr.find(qn(extra_tag))
                if existing is not None:
                    new_spPr.remove(existing)
                cloned = copy.deepcopy(extra_node)
                if ext_lst is not None:
                    ext_lst.addprevious(cloned)
                else:
                    new_spPr.append(cloned)

    # 移动到原占位形状的精确图层位置并移除旧形状
    old_el.addprevious(new_el)
    old_el.getparent().remove(old_el)


def _process_shapes_container(
    container_shapes,
    row_data: Dict[str, str],
    field_configs: Dict[str, Dict[str, str]],
    search_dirs: List[str],
    url_cache: Dict[str, str],
    target_dpi: int,
    image_fit_mode: str,
    pad_two_char_name: bool,
    auto_shrink: bool,
    warnings_out: List[str],
    row_num: int,
):
    """递归处理容器（Slide.shapes 或 GroupShape.shapes）内的图片/二维码占位符与文本/段落占位符"""
    shapes_snapshot = list(container_shapes)

    # 构建当前行的纯文本映射表
    text_map: Dict[str, str] = {}
    for placeholder_name, cfg in field_configs.items():
        ftype = cfg.get("type", "text")
        col_name = cfg.get("column", "")
        if ftype == "text":
            text_map[placeholder_name] = row_data.get(col_name, "") if col_name else ""

    for shp in shapes_snapshot:
        if shp.shape_type == MSO_SHAPE_TYPE.GROUP:
            _process_shapes_container(
                shp.shapes,
                row_data,
                field_configs,
                search_dirs,
                url_cache,
                target_dpi,
                image_fit_mode,
                pad_two_char_name,
                auto_shrink,
                warnings_out,
                row_num,
            )
            continue

        # 1. 检查该形状是否为图片或二维码占位框
        matched_media_field = None
        meta_text = f"{shp.name or ''} {_get_shape_alt_text(shp)}"
        candidates = [m.group(1) for m in PLACEHOLDER_RE.finditer(meta_text)]
        if shp.has_text_frame:
            raw_tf = shp.text_frame.text.strip()
            tf_matches = list(PLACEHOLDER_RE.finditer(raw_tf))
            if len(tf_matches) == 1 and tf_matches[0].group(0) == raw_tf:
                candidates.append(tf_matches[0].group(1))

        for raw_cand in candidates:
            cand_key, explicit_t = parse_tag_spec(raw_cand)
            cfg = field_configs.get(cand_key)
            if cfg and cfg.get("type") in ("image", "qrcode", "vcard"):
                matched_media_field = (cand_key, cfg)
                break
            elif explicit_t in ("image", "qrcode", "vcard"):
                matched_media_field = (cand_key, {"type": explicit_t, "column": cand_key})
                break

        if matched_media_field is not None:
            field_key, cfg = matched_media_field
            mtype = cfg.get("type")
            col_name = cfg.get("column", "")
            cell_val = row_data.get(col_name, "").strip() if col_name else ""

            try:
                if mtype == "image":
                    if not cell_val:
                        # 单元格未填图片时移除占位形状，避免把 {{照片}} 印在成品上
                        shp._element.getparent().remove(shp._element)
                        continue
                    resolved = _resolve_image_source(cell_val, search_dirs, url_cache)
                    if not resolved:
                        warnings_out.append(f"第 {row_num} 行：找不到图片文件 '{cell_val}'")
                        shp._element.getparent().remove(shp._element)
                        continue
                    with Image.open(resolved) as pil_im:
                        stream = _prepare_fitted_image_bytes(
                            pil_im, shp.width, shp.height, target_dpi, fit_mode=image_fit_mode
                        )
                    _replace_shape_with_picture(container_shapes, shp, stream)
                    continue

                elif mtype in ("qrcode", "vcard"):
                    qr_text = _build_vcard_text(row_data) if (mtype == "vcard" or not cell_val) else cell_val
                    if not qr_text.strip() or qr_text.strip() == "BEGIN:VCARD\nVERSION:3.0\nEND:VCARD":
                        shp._element.getparent().remove(shp._element)
                        continue
                    qr_im = _generate_qr_pil_image(qr_text)
                    stream = _prepare_fitted_image_bytes(
                        qr_im, shp.width, shp.height, target_dpi, fit_mode="contain"
                    )
                    _replace_shape_with_picture(container_shapes, shp, stream)
                    continue
            except Exception as e:
                warnings_out.append(f"第 {row_num} 行 [{field_key}] 图片/二维码生成失败：{e}")
                continue

        # 2. 常规文本与多段落替换
        if shp.has_text_frame:
            _replace_placeholders_in_text_frame(
                shp.text_frame, text_map, pad_two_char_name=pad_two_char_name, auto_shrink=auto_shrink
            )

        if shp.has_table:
            for r in shp.table.rows:
                for cell in r.cells:
                    _replace_placeholders_in_text_frame(
                        cell.text_frame, text_map, pad_two_char_name=pad_two_char_name, auto_shrink=auto_shrink
                    )


def _apply_legacy_sequential_slide(slide, ordered_values: List[str]):
    """
    兼容旧版无 {{占位符}} 模板的按顺序填充（彻底修复原版 4 大 Bug）：
    - 使用独立的文本框计数器 text_idx，而非总图层下标 j
    - 仅替换原本就含有文字的文本框（跳过背景图与空白装饰色块）
    - 支持穿透组合图形 GroupShape
    - 保留首 Run 字体格式
    """
    text_idx = 0
    for shp in _iter_shapes_recursive(slide.shapes):
        if shp.shape_type == MSO_SHAPE_TYPE.GROUP or not shp.has_text_frame:
            continue
        if not shp.text_frame.text.strip():
            continue
        if text_idx >= len(ordered_values):
            break
        val = ordered_values[text_idx]
        text_idx += 1

        tf = shp.text_frame
        p0 = tf.paragraphs[0]
        saved_rPr = None
        if p0.runs:
            rPr = p0.runs[0]._r.find(qn("a:rPr"))
            if rPr is not None:
                saved_rPr = copy.deepcopy(rPr)

        # 清空其余段落，写入新文本并恢复字体属性
        for extra_p in list(tf._txBody.findall(qn("a:p")))[1:]:
            tf._txBody.remove(extra_p)
        p0.text = val
        if saved_rPr is not None and p0.runs:
            cur_r = p0.runs[0]._r
            old_rpr = cur_r.find(qn("a:rPr"))
            if old_rpr is not None:
                cur_r.remove(old_rpr)
            cur_r.insert(0, saved_rPr)


# ==============================================================================
# 4. PowerPoint / WPS 演示引擎探测与安全高清渲染
# ==============================================================================

def detect_available_ppt_engines() -> List[Dict[str, str]]:
    """通过注册表快速无感探测本机安装的 PPT 渲染引擎（不拉起进程，0 卡顿）"""
    candidates = [
        ("microsoft", "Microsoft PowerPoint", "PowerPoint.Application"),
        ("wps_kwpp", "WPS 演示 (新版)", "kwpp.Application"),
        ("wps_wpp", "WPS 演示 (兼容版)", "wpp.Application"),
    ]
    found = []
    seen_types = set()
    for key, label, prog_id in candidates:
        for root_hive in (winreg.HKEY_CLASSES_ROOT, winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
            subkey = prog_id + r"\CLSID" if root_hive == winreg.HKEY_CLASSES_ROOT else rf"Software\Classes\{prog_id}\CLSID"
            try:
                with winreg.OpenKey(root_hive, subkey):
                    group = "wps" if key.startswith("wps") else "microsoft"
                    if group not in seen_types:
                        seen_types.add(group)
                        found.append({"id": group, "label": label, "prog_id": prog_id})
                    break
            except OSError:
                continue
    return found


def _open_ppt_com_engine(preferred: str = "auto"):
    """
    安全连接或启动 PowerPoint / WPS 演示（绝不强杀用户已有进程！）：
    返回 (app, used_label, should_quit_app)
    """
    if preferred == "microsoft":
        prog_ids = [("PowerPoint.Application", "Microsoft PowerPoint")]
    elif preferred == "wps":
        prog_ids = [("kwpp.Application", "WPS 演示"), ("wpp.Application", "WPS 演示")]
    else:
        prog_ids = [
            ("PowerPoint.Application", "Microsoft PowerPoint"),
            ("kwpp.Application", "WPS 演示"),
            ("wpp.Application", "WPS 演示"),
        ]

    errors = []
    for prog_id, label in prog_ids:
        try:
            # 使用动态晚期绑定 Dispatch，彻底规避 PyInstaller 下 gen_py 缓存损坏报错
            app = win32com.client.dynamic.Dispatch(prog_id)
            already_had_docs = False
            try:
                already_had_docs = (app.Presentations.Count > 0)
            except Exception:
                pass
            if not already_had_docs:
                try:
                    app.DisplayAlerts = 0
                except Exception:
                    pass
            return app, label, (not already_had_docs)
        except Exception as e:
            errors.append(f"{label} ({prog_id}): {e}")

    raise RuntimeError(
        "未能启动 PowerPoint 或 WPS 演示渲染引擎。\n"
        "请确认已安装 Microsoft Office 或 WPS Office（若仅需生成 .pptx 文件，可在渲染引擎中选择“仅生成 PPTX”）。\n"
        "详细诊断：" + " | ".join(errors)
    )


def sanitize_filename(raw_name: str, fallback: str) -> str:
    cleaned = INVALID_FILENAME_CHARS.sub("_", (raw_name or "").strip())
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" .")
    return cleaned if cleaned else fallback


def render_filename_pattern(pattern: str, row_data: Dict[str, str], index_1based: int) -> str:
    """支持 {{姓名}}-{{职位}} 以及 {序号} 占位符的文件命名模板渲染"""
    res = pattern.replace("{序号}", f"{index_1based:03d}").replace("{{序号}}", f"{index_1based:03d}")

    def _repl(m):
        k, _ = parse_tag_spec(m.group(1))
        if k == "序号":
            return f"{index_1based:03d}"
        return str(row_data.get(k, "")).strip()

    res = PLACEHOLDER_RE.sub(_repl, res)
    return sanitize_filename(res, f"card_{index_1based:03d}")


def generate_a4_imposition_sheets(
    image_paths: List[str],
    card_width_mm: float,
    card_height_mm: float,
    dpi: int,
    output_dir: str,
) -> List[str]:
    """
    将导出的单张图片按真实物理毫米尺寸自动排版到 A4 画布（自动选横版/竖版 A4 中排版张数更多的方向），
    并绘制标准印刷裁切十字线（Crop Marks），同时输出 PNG 与多页汇总打印 PDF！
    """
    if not image_paths or card_width_mm <= 0 or card_height_mm <= 0:
        return []

    imp_dpi = max(dpi, 300)
    mm_to_px = imp_dpi / 25.4
    cw = max(20, round(card_width_mm * mm_to_px))
    ch = max(20, round(card_height_mm * mm_to_px))
    margin = round(8.0 * mm_to_px)
    gap = round(2.0 * mm_to_px)
    mark_len = round(3.5 * mm_to_px)

    # 比较竖版 A4 (210x297) 与横版 A4 (297x210) 容纳数量
    best_cfg = None
    for a4_w_mm, a4_h_mm in [(210.0, 297.0), (297.0, 210.0)]:
        pw = round(a4_w_mm * mm_to_px)
        ph = round(a4_h_mm * mm_to_px)
        cols = max(0, (pw - 2 * margin + gap) // (cw + gap))
        rows = max(0, (ph - 2 * margin + gap) // (ch + gap))
        count = cols * rows
        if best_cfg is None or count > best_cfg[0]:
            best_cfg = (count, cols, rows, pw, ph)

    per_page, cols, rows, page_w, page_h = best_cfg
    if per_page < 1:
        # 单张尺寸超过 A4（例如大型海报），跳过 A4 拼版
        return []

    grid_w = cols * cw + (cols - 1) * gap
    grid_h = rows * ch + (rows - 1) * gap
    start_x = (page_w - grid_w) // 2
    start_y = (page_h - grid_h) // 2

    sheet_images: List[Image.Image] = []
    saved_files: List[str] = []

    for page_idx in range(0, len(image_paths), per_page):
        batch = image_paths[page_idx:page_idx + per_page]
        canvas = Image.new("RGB", (page_w, page_h), (255, 255, 255))
        draw = ImageDraw.Draw(canvas)
        mark_color = (140, 150, 165)

        for idx, img_p in enumerate(batch):
            r = idx // cols
            c = idx % cols
            x = start_x + c * (cw + gap)
            y = start_y + r * (ch + gap)

            with Image.open(img_p) as card_im:
                resized = card_im.convert("RGB").resize((cw, ch), Image.Resampling.LANCZOS)
                canvas.paste(resized, (x, y))

            # 四角绘制精细印刷裁切角线
            offset = max(2, round(0.8 * mm_to_px))
            # 左上
            draw.line([(x - offset - mark_len, y), (x - offset, y)], fill=mark_color, width=1)
            draw.line([(x, y - offset - mark_len), (x, y - offset)], fill=mark_color, width=1)
            # 右上
            draw.line([(x + cw + offset, y), (x + cw + offset + mark_len, y)], fill=mark_color, width=1)
            draw.line([(x + cw, y - offset - mark_len), (x + cw, y - offset)], fill=mark_color, width=1)
            # 左下
            draw.line([(x - offset - mark_len, y + ch), (x - offset, y + ch)], fill=mark_color, width=1)
            draw.line([(x, y + ch + offset), (x, y + ch + offset + mark_len)], fill=mark_color, width=1)
            # 右下
            draw.line([(x + cw + offset, y + ch), (x + cw + offset + mark_len, y + ch)], fill=mark_color, width=1)
            draw.line([(x + cw, y + ch + offset), (x + cw, y + ch + offset + mark_len)], fill=mark_color, width=1)

        sheet_num = page_idx // per_page + 1
        png_out = os.path.join(output_dir, f"A4拼版打印_第{sheet_num}页.png")
        canvas.save(png_out, "PNG", dpi=(imp_dpi, imp_dpi))
        saved_files.append(png_out)
        sheet_images.append(canvas)

    if sheet_images:
        pdf_out = os.path.join(output_dir, "A4拼版打印汇总.pdf")
        sheet_images[0].save(
            pdf_out,
            "PDF",
            resolution=float(imp_dpi),
            save_all=True,
            append_images=sheet_images[1:],
        )
        saved_files.append(pdf_out)

    return saved_files


# ==============================================================================
# 5. 对外主入口：单张实时预览 & 全量批量合成导出
# ==============================================================================

def build_populated_pptx(
    ppt_template_path: str,
    rows_data: List[Dict[str, str]],
    output_pptx_path: str,
    mode: str = "placeholder",  # 'placeholder' 或 'legacy'
    field_configs: Optional[Dict[str, Dict[str, str]]] = None,
    legacy_columns: Optional[List[str]] = None,
    search_dirs: Optional[List[str]] = None,
    target_dpi: int = 300,
    image_fit_mode: str = "cover",
    pad_two_char_name: bool = False,
    auto_shrink: bool = True,
    progress_cb: Optional[Callable[[int, int, str], None]] = None,
    cancel_check: Optional[Callable[[], bool]] = None,
) -> Tuple[List[str], float, float]:
    """
    第一阶段：纯 Python 极速生成替换完成的多页 .pptx（正序排列，毫秒级每页）
    返回：(warnings_list, slide_width_mm, slide_height_mm)
    """
    prs = Presentation(ppt_template_path)
    if len(prs.slides) < 1:
        raise ValueError("PPT 模板至少需要 1 张幻灯片")

    # 若模板有多页，仅保留第 1 页作为母版页，删除多余页防止干扰导出
    while len(prs.slides._sldIdLst) > 1:
        extra_sld = prs.slides._sldIdLst[-1]
        rId = extra_sld.get(qn("r:id"))
        prs.slides._sldIdLst.remove(extra_sld)
        if rId:
            try:
                prs.part.drop_rel(rId)
            except Exception:
                pass

    tpl_slide = prs.slides[0]
    width_mm = prs.slide_width / 36000.0
    height_mm = prs.slide_height / 36000.0

    warnings_out: List[str] = []
    url_cache: Dict[str, str] = {}
    total = len(rows_data)
    dirs = search_dirs or [os.path.dirname(os.path.abspath(ppt_template_path))]

    try:
        for idx, row in enumerate(rows_data):
            if cancel_check and cancel_check():
                raise InterruptedError("用户已停止生成任务")

            new_slide = _duplicate_template_slide(prs, tpl_slide)
            if mode == "legacy":
                cols = legacy_columns or []
                vals = [row.get(c, "") for c in cols]
                _apply_legacy_sequential_slide(new_slide, vals)
            else:
                _process_shapes_container(
                    new_slide.shapes,
                    row,
                    field_configs or {},
                    dirs,
                    url_cache,
                    target_dpi=target_dpi,
                    image_fit_mode=image_fit_mode,
                    pad_two_char_name=pad_two_char_name,
                    auto_shrink=auto_shrink,
                    warnings_out=warnings_out,
                    row_num=idx + 2,
                )

            if progress_cb:
                progress_cb(idx + 1, total, f"正在合成幻灯片数据 ({idx + 1}/{total})...")

        # 移除第 1 张原始模板幻灯片
        _delete_first_slide(prs)
        os.makedirs(os.path.dirname(os.path.abspath(output_pptx_path)), exist_ok=True)
        prs.save(output_pptx_path)
        return warnings_out, width_mm, height_mm
    finally:
        for tmp_f in url_cache.values():
            try:
                os.remove(tmp_f)
            except Exception:
                pass


def render_single_preview(
    ppt_template_path: str,
    row_data: Dict[str, str],
    mode: str = "placeholder",
    field_configs: Optional[Dict[str, Dict[str, str]]] = None,
    legacy_columns: Optional[List[str]] = None,
    search_dirs: Optional[List[str]] = None,
    engine_pref: str = "auto",
    preview_dpi: int = 180,
    image_fit_mode: str = "cover",
    pad_two_char_name: bool = False,
    auto_shrink: bool = True,
) -> Tuple[Image.Image, str, List[str]]:
    """渲染单张实时预览图并返回 (PIL.Image, 使用的引擎名称, 警告列表)"""
    tmp_dir = tempfile.mkdtemp(prefix="ncg_prev_")
    tmp_pptx = os.path.join(tmp_dir, "preview.pptx")
    tmp_png = os.path.join(tmp_dir, "slide_1.png")

    pythoncom.CoInitialize()
    app = None
    pres = None
    should_quit = False
    try:
        warns, _, _ = build_populated_pptx(
            ppt_template_path=ppt_template_path,
            rows_data=[row_data],
            output_pptx_path=tmp_pptx,
            mode=mode,
            field_configs=field_configs,
            legacy_columns=legacy_columns,
            search_dirs=search_dirs,
            target_dpi=preview_dpi,
            image_fit_mode=image_fit_mode,
            pad_two_char_name=pad_two_char_name,
            auto_shrink=auto_shrink,
        )

        app, engine_label, should_quit = _open_ppt_com_engine(engine_pref)
        if should_quit:
            try:
                app.Visible = -1
                app.WindowState = 2  # ppWindowMinimized 最小化运行，不打扰用户
            except Exception:
                pass

        pres = app.Presentations.Open(os.path.abspath(tmp_pptx), -1, 0, -1)
        w_pt = float(pres.PageSetup.SlideWidth)
        h_pt = float(pres.PageSetup.SlideHeight)
        px_w = max(120, round((w_pt / 72.0) * preview_dpi))
        px_h = max(120, round((h_pt / 72.0) * preview_dpi))

        pres.Slides(1).Export(os.path.abspath(tmp_png), "PNG", px_w, px_h)
        with Image.open(tmp_png) as im:
            result_img = im.convert("RGB").copy()
        return result_img, engine_label, warns
    finally:
        if pres is not None:
            try:
                pres.Close()
            except Exception:
                pass
        if app is not None and should_quit:
            try:
                app.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()
        shutil.rmtree(tmp_dir, ignore_errors=True)


def run_batch_pipeline(
    ppt_template_path: str,
    rows_data: List[Dict[str, str]],
    output_dir: str,
    filename_pattern: str = "{{姓名}}",
    mode: str = "placeholder",
    field_configs: Optional[Dict[str, Dict[str, str]]] = None,
    legacy_columns: Optional[List[str]] = None,
    search_dirs: Optional[List[str]] = None,
    engine_pref: str = "auto",
    export_png: bool = True,
    export_jpg: bool = False,
    export_pptx: bool = True,
    export_pdf: bool = False,
    export_a4_sheet: bool = False,
    target_dpi: int = 300,
    image_fit_mode: str = "cover",
    pad_two_char_name: bool = False,
    auto_shrink: bool = True,
    progress_cb: Optional[Callable[[int, int, str], None]] = None,
    cancel_check: Optional[Callable[[], bool]] = None,
) -> Dict[str, Any]:
    """
    全链路批量合成与多格式高清渲染流水线
    """
    if not rows_data:
        raise ValueError("名单数据为空，没有可生成的记录")
    if not any([export_png, export_jpg, export_pptx, export_pdf, export_a4_sheet]):
        raise ValueError("请至少勾选一种导出格式（PNG / JPG / PPTX / PDF / A4拼版）")

    os.makedirs(output_dir, exist_ok=True)
    tmp_dir = tempfile.mkdtemp(prefix="ncg_batch_")
    merged_tmp_pptx = os.path.join(tmp_dir, "merged.pptx")

    total = len(rows_data)
    needs_render = any([export_png, export_jpg, export_pdf, export_a4_sheet]) and engine_pref != "pptx_only"

    pythoncom.CoInitialize()
    app = None
    pres = None
    should_quit = False

    try:
        # 阶段 1：极速合成 PPTX
        def stage1_cb(cur, tot, msg):
            if progress_cb:
                scaled = round((cur / tot) * (35 if needs_render else 100))
                progress_cb(scaled, 100, msg)

        warnings_list, width_mm, height_mm = build_populated_pptx(
            ppt_template_path=ppt_template_path,
            rows_data=rows_data,
            output_pptx_path=merged_tmp_pptx,
            mode=mode,
            field_configs=field_configs,
            legacy_columns=legacy_columns,
            search_dirs=search_dirs,
            target_dpi=target_dpi,
            image_fit_mode=image_fit_mode,
            pad_two_char_name=pad_two_char_name,
            auto_shrink=auto_shrink,
            progress_cb=stage1_cb,
            cancel_check=cancel_check,
        )

        final_pptx_path = None
        if export_pptx or engine_pref == "pptx_only":
            final_pptx_path = os.path.join(output_dir, "批量合成结果.pptx")
            shutil.copy2(merged_tmp_pptx, final_pptx_path)

        exported_images: List[str] = []
        pdf_path = None
        a4_files: List[str] = []
        engine_used = "纯 Python (免 Office 模式)"

        # 阶段 2：调用 PowerPoint / WPS 光栅化高清出图与导出矢量 PDF
        if needs_render:
            if progress_cb:
                progress_cb(38, 100, "正在启动渲染引擎打开合成文稿...")

            app, engine_used, should_quit = _open_ppt_com_engine(engine_pref)
            if should_quit:
                try:
                    app.Visible = -1
                    app.WindowState = 2
                except Exception:
                    pass

            pres = app.Presentations.Open(os.path.abspath(merged_tmp_pptx), -1, 0, -1)
            w_pt = float(pres.PageSetup.SlideWidth)
            h_pt = float(pres.PageSetup.SlideHeight)
            px_w = max(80, round((w_pt / 72.0) * target_dpi))
            px_h = max(80, round((h_pt / 72.0) * target_dpi))

            # 若勾选了矢量印刷 PDF
            if export_pdf:
                if progress_cb:
                    progress_cb(42, 100, "正在导出高清矢量 PDF...")
                raw_pdf_tmp = os.path.join(tmp_dir, "export_print.pdf")
                pdf_dest = os.path.join(output_dir, "批量合成印刷版.pdf")
                try:
                    # 2 = ppFixedFormatTypePDF, 2 = ppFixedFormatIntentPrint
                    pres.ExportAsFixedFormat(os.path.abspath(raw_pdf_tmp), 2, 2)
                except Exception:
                    pres.SaveAs(os.path.abspath(raw_pdf_tmp), 32)  # 32 = ppSaveAsPDF 兼容 WPS
                shutil.copy2(raw_pdf_tmp, pdf_dest)
                pdf_path = pdf_dest

            # 逐页导出高清图片（先输出到纯英文临时文件，再用 Pillow 写入真实物理 DPI 元数据并落盘中文文件名）
            if export_png or export_jpg or export_a4_sheet:
                png_dir = os.path.join(output_dir, f"PNG高清图_{target_dpi}DPI") if export_png else None
                jpg_dir = os.path.join(output_dir, f"JPG高清图_{target_dpi}DPI") if export_jpg else None
                if png_dir:
                    os.makedirs(png_dir, exist_ok=True)
                if jpg_dir:
                    os.makedirs(jpg_dir, exist_ok=True)

                used_names: Dict[str, int] = {}
                for i, row in enumerate(rows_data):
                    if cancel_check and cancel_check():
                        raise InterruptedError("用户已停止生成任务")

                    slide_idx = i + 1
                    raw_slide_png = os.path.join(tmp_dir, f"s_{slide_idx:04d}.png")
                    pres.Slides(slide_idx).Export(os.path.abspath(raw_slide_png), "PNG", px_w, px_h)

                    base_name = render_filename_pattern(filename_pattern, row, slide_idx)
                    key_low = base_name.lower()
                    if key_low in used_names:
                        used_names[key_low] += 1
                        unique_name = f"{base_name}_{used_names[key_low]}"
                    else:
                        used_names[key_low] = 1
                        unique_name = base_name

                    with Image.open(raw_slide_png) as im:
                        if png_dir:
                            p_out = os.path.join(png_dir, f"{unique_name}.png")
                            im.save(p_out, "PNG", dpi=(target_dpi, target_dpi))
                            exported_images.append(p_out)
                        if jpg_dir:
                            j_out = os.path.join(jpg_dir, f"{unique_name}.jpg")
                            im.convert("RGB").save(
                                j_out, "JPEG", quality=95, subsampling=0, dpi=(target_dpi, target_dpi)
                            )
                            if not png_dir:
                                exported_images.append(j_out)
                        if export_a4_sheet and not png_dir and not jpg_dir:
                            exported_images.append(raw_slide_png)

                    if progress_cb:
                        pct = 45 + round(((i + 1) / total) * (48 if export_a4_sheet else 55))
                        progress_cb(pct, 100, f"正在渲染高清图片 ({i + 1}/{total}) [{px_w}×{px_h}px]...")

            if export_a4_sheet and exported_images:
                if progress_cb:
                    progress_cb(95, 100, "正在生成 A4 裁切线拼版打印页...")
                a4_files = generate_a4_imposition_sheets(
                    exported_images, width_mm, height_mm, target_dpi, output_dir
                )
                if not export_png and not export_jpg:
                    exported_images = []

        if progress_cb:
            progress_cb(100, 100, "全部生成完成！")

        return {
            "total_count": total,
            "engine_used": engine_used,
            "output_dir": output_dir,
            "pptx_path": final_pptx_path,
            "pdf_path": pdf_path,
            "image_count": len(exported_images),
            "pixel_size": (
                round((width_mm / 25.4) * target_dpi),
                round((height_mm / 25.4) * target_dpi),
            ),
            "a4_files": a4_files,
            "warnings": warnings_list,
        }
    finally:
        if pres is not None:
            try:
                pres.Close()
            except Exception:
                pass
        if app is not None and should_quit:
            try:
                app.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()
        shutil.rmtree(tmp_dir, ignore_errors=True)
