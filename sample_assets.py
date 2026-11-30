# -*- coding: utf-8 -*-
"""
生成标准示例文件（真实合法的 .xlsx 名单、示例头像图片、名片模板 .pptx、图文海报/工牌模板 .pptx）
既可在打包构建时调用，也可在软件界面内一键生成演示文件供用户参考。
"""
import os
from PIL import Image, ImageDraw, ImageFont
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from pptx import Presentation
from pptx.util import Mm, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE


def _load_pil_font(size: int) -> ImageFont.FreeTypeFont:
    candidates = [
        r"C:\Windows\Fonts\msyhbd.ttc",
        r"C:\Windows\Fonts\msyh.ttc",
        r"C:\Windows\Fonts\simhei.ttf",
        r"C:\Windows\Fonts\arial.ttf",
    ]
    for path in candidates:
        if os.path.exists(path):
            try:
                return ImageFont.truetype(path, size)
            except Exception:
                continue
    return ImageFont.load_default()


def _create_sample_avatar(path: str, label: str, bg_top: tuple, bg_bottom: tuple, badge_text: str):
    """生成高清示例人物头像/产品图，方便用户直接测试图片占位符"""
    os.makedirs(os.path.dirname(path), exist_ok=True)
    w, h = 600, 750
    img = Image.new("RGB", (w, h), bg_top)
    draw = ImageDraw.Draw(img)

    # 渐变背景
    for y in range(h):
        ratio = y / max(h - 1, 1)
        r = int(bg_top[0] * (1 - ratio) + bg_bottom[0] * ratio)
        g = int(bg_top[1] * (1 - ratio) + bg_bottom[1] * ratio)
        b = int(bg_top[2] * (1 - ratio) + bg_bottom[2] * ratio)
        draw.line([(0, y), (w, y)], fill=(r, g, b))

    # 装饰柔和圆环与人物剪影感圆形徽章
    draw.ellipse([110, 95, 490, 475], fill=(255, 255, 255), outline=(230, 240, 255), width=8)
    draw.ellipse([130, 115, 470, 455], fill=bg_top)

    font_big = _load_pil_font(150)
    font_sub = _load_pil_font(38)

    bbox = draw.textbbox((0, 0), label, font=font_big)
    tw, th = bbox[2] - bbox[0], bbox[3] - bbox[1]
    draw.text(((w - tw) / 2, 265 - th / 2 - bbox[1]), label, fill=(255, 255, 255), font=font_big)

    # 底部标签条
    draw.rounded_rectangle([90, 545, 510, 635], radius=22, fill=(255, 255, 255))
    sbbox = draw.textbbox((0, 0), badge_text, font=font_sub)
    sw, sh = sbbox[2] - sbbox[0], sbbox[3] - sbbox[1]
    draw.text(((w - sw) / 2, 590 - sh / 2 - sbbox[1]), badge_text, fill=bg_bottom, font=font_sub)

    img.save(path, "PNG", dpi=(300, 300))


def _set_run_font(run, font_name: str, size_pt: float, color_rgb: RGBColor, bold: bool = False):
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.color.rgb = color_rgb
    # 同步设置东亚字体，避免中文回退成宋体
    from pptx.oxml.ns import qn
    from lxml import etree
    rPr = run._r.get_or_add_rPr()
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = etree.SubElement(rPr, qn("a:ea"))
    ea.set("typeface", font_name)


def create_business_card_template(ppt_path: str):
    """生成标准 90mm x 54mm 商务名片 PPT 模板（含多字段与二维码占位符）"""
    prs = Presentation()
    prs.slide_width = Mm(90)
    prs.slide_height = Mm(54)
    blank_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(blank_layout)

    # 1. 浅米白底色背景框
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Mm(0), Mm(0), Mm(90), Mm(54))
    bg.fill.solid()
    bg.fill.fore_color.rgb = RGBColor(250, 251, 253)
    bg.line.fill.background()

    # 2. 左侧深藏青商务色带 + 金色细装饰条
    side_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Mm(0), Mm(0), Mm(5.5), Mm(54))
    side_bar.fill.solid()
    side_bar.fill.fore_color.rgb = RGBColor(20, 46, 84)
    side_bar.line.fill.background()

    gold_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Mm(5.5), Mm(0), Mm(1.0), Mm(54))
    gold_bar.fill.solid()
    gold_bar.fill.fore_color.rgb = RGBColor(198, 156, 90)
    gold_bar.line.fill.background()

    # 3. 公司与部门抬头
    tb_comp = slide.shapes.add_textbox(Mm(10), Mm(4.8), Mm(56), Mm(7))
    tf_comp = tb_comp.text_frame
    tf_comp.word_wrap = True
    p = tf_comp.paragraphs[0]
    r = p.add_run()
    r.text = "{{公司}} · {{部门}}"
    _set_run_font(r, "微软雅黑", 7.8, RGBColor(198, 145, 65), bold=True)

    # 4. 姓名 + 职位
    tb_name = slide.shapes.add_textbox(Mm(10), Mm(13), Mm(55), Mm(14))
    tf_name = tb_name.text_frame
    tf_name.word_wrap = True
    p_name = tf_name.paragraphs[0]
    r_name = p_name.add_run()
    r_name.text = "{{姓名}}"
    _set_run_font(r_name, "微软雅黑", 16, RGBColor(20, 46, 84), bold=True)

    r_space = p_name.add_run()
    r_space.text = "   "
    _set_run_font(r_space, "微软雅黑", 9, RGBColor(90, 102, 120))

    r_title = p_name.add_run()
    r_title.text = "{{职位}}"
    _set_run_font(r_title, "微软雅黑", 9.5, RGBColor(85, 98, 118), bold=False)

    # 5. 分割细线
    divider = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Mm(10), Mm(27.5), Mm(52), Mm(0.3))
    divider.fill.solid()
    divider.fill.fore_color.rgb = RGBColor(218, 224, 235)
    divider.line.fill.background()

    # 6. 联系信息多行段落
    tb_info = slide.shapes.add_textbox(Mm(10), Mm(30), Mm(56), Mm(20))
    tf_info = tb_info.text_frame
    tf_info.word_wrap = True

    lines = [
        ("电话：", "{{电话}}"),
        ("邮箱：", "{{邮箱}}"),
        ("地址：", "{{地址}}"),
    ]
    for idx, (prefix, tag) in enumerate(lines):
        para = tf_info.paragraphs[0] if idx == 0 else tf_info.add_paragraph()
        para.space_after = Pt(2)
        r1 = para.add_run()
        r1.text = prefix
        _set_run_font(r1, "微软雅黑", 7.5, RGBColor(120, 130, 145), bold=True)
        r2 = para.add_run()
        r2.text = tag
        _set_run_font(r2, "微软雅黑", 7.5, RGBColor(55, 65, 81), bold=False)

    # 7. 右侧二维码占位框（直接画形状写 {{二维码}} 即可！）
    qr_box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Mm(66.5), Mm(15), Mm(18), Mm(18))
    qr_box.adjustments[0] = 0.06
    qr_box.fill.solid()
    qr_box.fill.fore_color.rgb = RGBColor(240, 244, 250)
    qr_box.line.color.rgb = RGBColor(200, 210, 225)
    qr_box.line.width = Pt(0.75)
    qr_box.name = "{{二维码}}"
    tf_qr = qr_box.text_frame
    tf_qr.vertical_anchor = MSO_ANCHOR.MIDDLE
    p_qr = tf_qr.paragraphs[0]
    p_qr.alignment = PP_ALIGN.CENTER
    r_qr = p_qr.add_run()
    r_qr.text = "{{二维码}}"
    _set_run_font(r_qr, "微软雅黑", 7.5, RGBColor(100, 116, 139))

    tb_qr_tip = slide.shapes.add_textbox(Mm(64.5), Mm(33.5), Mm(22), Mm(6))
    p_tip = tb_qr_tip.text_frame.paragraphs[0]
    p_tip.alignment = PP_ALIGN.CENTER
    r_tip = p_tip.add_run()
    r_tip.text = "扫码存通讯录"
    _set_run_font(r_tip, "微软雅黑", 6.5, RGBColor(130, 140, 155))

    os.makedirs(os.path.dirname(os.path.abspath(ppt_path)), exist_ok=True)
    prs.save(ppt_path)


def create_photo_poster_template(ppt_path: str):
    """
    生成 90mm x 135mm 竖版嘉宾介绍卡 / 员工工牌海报模板：
    演示【图片占位符 {{照片}}】+【多行长段落 {{个人简介}}】+【二维码 {{二维码}}】
    """
    prs = Presentation()
    prs.slide_width = Mm(90)
    prs.slide_height = Mm(135)
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # 背景
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Mm(0), Mm(0), Mm(90), Mm(135))
    bg.fill.solid()
    bg.fill.fore_color.rgb = RGBColor(246, 248, 252)
    bg.line.fill.background()

    # 顶部深色头图横幅
    header = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Mm(0), Mm(0), Mm(90), Mm(38))
    header.fill.solid()
    header.fill.fore_color.rgb = RGBColor(24, 52, 94)
    header.line.fill.background()

    # 顶部公司名
    tb_top = slide.shapes.add_textbox(Mm(6), Mm(5), Mm(78), Mm(8))
    p_top = tb_top.text_frame.paragraphs[0]
    p_top.alignment = PP_ALIGN.CENTER
    r_top = p_top.add_run()
    r_top.text = "{{公司}} · 年度核心团队风采"
    _set_run_font(r_top, "微软雅黑", 9.5, RGBColor(235, 200, 135), bold=True)

    # 白色卡片底板（位于头像下方图层）
    card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Mm(6), Mm(28), Mm(78), Mm(100))
    card.fill.solid()
    card.fill.fore_color.rgb = RGBColor(255, 255, 255)
    card.line.color.rgb = RGBColor(226, 232, 240)
    card.line.width = Pt(1)

    # 【核心演示】图片占位符：圆角矩形，直接写 {{照片}}，程序会自动替换为表格里的照片并保持圆角与图层！
    photo_box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Mm(27), Mm(16), Mm(36), Mm(45))
    photo_box.fill.solid()
    photo_box.fill.fore_color.rgb = RGBColor(226, 232, 240)
    photo_box.line.color.rgb = RGBColor(255, 255, 255)
    photo_box.line.width = Pt(2.5)
    photo_box.name = "{{照片}}"
    tf_ph = photo_box.text_frame
    tf_ph.vertical_anchor = MSO_ANCHOR.MIDDLE
    p_ph = tf_ph.paragraphs[0]
    p_ph.alignment = PP_ALIGN.CENTER
    r_ph = p_ph.add_run()
    r_ph.text = "{{照片}}"
    _set_run_font(r_ph, "微软雅黑", 11, RGBColor(71, 85, 105), bold=True)

    # 姓名与头衔
    tb_title = slide.shapes.add_textbox(Mm(10), Mm(63), Mm(70), Mm(16))
    tf_t = tb_title.text_frame
    tf_t.word_wrap = True
    p1 = tf_t.paragraphs[0]
    p1.alignment = PP_ALIGN.CENTER
    rn = p1.add_run()
    rn.text = "{{姓名}}"
    _set_run_font(rn, "微软雅黑", 16, RGBColor(15, 23, 42), bold=True)

    p2 = tf_t.add_paragraph()
    p2.alignment = PP_ALIGN.CENTER
    p2.space_before = Pt(2)
    rt = p2.add_run()
    rt.text = "{{部门}}  |  {{职位}}"
    _set_run_font(rt, "微软雅黑", 9.5, RGBColor(37, 99, 235), bold=True)

    # 【核心演示】多行长段落占位符：{{个人简介}}
    tb_bio = slide.shapes.add_textbox(Mm(11), Mm(81), Mm(68), Mm(26))
    tf_bio = tb_bio.text_frame
    tf_bio.word_wrap = True
    p_bio = tf_bio.paragraphs[0]
    p_bio.line_spacing = 1.35
    r_bio = p_bio.add_run()
    r_bio.text = "{{个人简介}}"
    _set_run_font(r_bio, "微软雅黑", 8.0, RGBColor(71, 85, 105))

    # 底部分割线 + 联系方式 + 二维码
    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Mm(11), Mm(108), Mm(68), Mm(0.3))
    line.fill.solid()
    line.fill.fore_color.rgb = RGBColor(226, 232, 240)
    line.line.fill.background()

    tb_foot = slide.shapes.add_textbox(Mm(11), Mm(111), Mm(48), Mm(14))
    tf_foot = tb_foot.text_frame
    tf_foot.word_wrap = True
    pf1 = tf_foot.paragraphs[0]
    rf1 = pf1.add_run()
    rf1.text = "TEL: {{电话}}"
    _set_run_font(rf1, "微软雅黑", 7.5, RGBColor(100, 116, 139))
    pf2 = tf_foot.add_paragraph()
    rf2 = pf2.add_run()
    rf2.text = "MAIL: {{邮箱}}"
    _set_run_font(rf2, "微软雅黑", 7.5, RGBColor(100, 116, 139))

    qr = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Mm(62), Mm(110), Mm(15), Mm(15))
    qr.fill.solid()
    qr.fill.fore_color.rgb = RGBColor(241, 245, 249)
    qr.line.color.rgb = RGBColor(203, 213, 225)
    qr.name = "{{二维码}}"
    tf_q = qr.text_frame
    tf_q.vertical_anchor = MSO_ANCHOR.MIDDLE
    pq = tf_q.paragraphs[0]
    pq.alignment = PP_ALIGN.CENTER
    rq = pq.add_run()
    rq.text = "{{二维码}}"
    _set_run_font(rq, "微软雅黑", 6.5, RGBColor(100, 116, 139))

    os.makedirs(os.path.dirname(os.path.abspath(ppt_path)), exist_ok=True)
    prs.save(ppt_path)


def create_sample_excel(excel_path: str, avatar_rel_prefix: str = "示例头像"):
    """生成真正标准的 OpenXML .xlsx 文件，包含普通文本、图片相对路径、多行段落与链接"""
    base_dir = os.path.dirname(os.path.abspath(excel_path))
    avatar_dir = os.path.join(base_dir, avatar_rel_prefix)

    # 先生成 3 张配套示例头像图片
    _create_sample_avatar(
        os.path.join(avatar_dir, "zhangsan.png"),
        "张", (30, 64, 175), (15, 23, 42), "张三 · 产品总监"
    )
    _create_sample_avatar(
        os.path.join(avatar_dir, "lisi.png"),
        "李", (13, 148, 136), (17, 94, 89), "李四 · 首席架构师"
    )
    _create_sample_avatar(
        os.path.join(avatar_dir, "wangwu.png"),
        "王", (180, 83, 9), (120, 53, 15), "王五 · 设计负责人"
    )

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "批量出图数据"

    headers = [
        "公司", "部门", "姓名", "职位", "电话", "邮箱", "地址", "照片", "个人简介", "主页链接"
    ]
    ws.append(headers)

    rows = [
        [
            "天翼云科技有限公司",
            "智能产品事业部",
            "张三",
            "高级产品总监",
            "138-0000-0001",
            "zhangsan@example.com",
            "北京市海淀区中关村软件园 88 号",
            f"{avatar_rel_prefix}/zhangsan.png",
            "拥有 10 年企业级云服务与 AI 产品规划经验，主导多款千万级用户产品落地。\n擅长复杂业务抽象与敏捷团队管理。",
            "https://example.com/u/zhangsan",
        ],
        [
            "天翼云科技有限公司",
            "基础架构研发部",
            "李四",
            "首席系统架构师",
            "138-0000-0002",
            "lisi@example.com",
            "上海市浦东新区张江高科技园区 66 号",
            f"{avatar_rel_prefix}/lisi.png",
            "专注于高并发分布式存储与云原生调度引擎设计。\n曾获公司年度技术创新特等奖，开源社区核心贡献者。",
            "https://example.com/u/lisi",
        ],
        [
            "天翼云科技有限公司",
            "品牌与体验设计中心",
            "王五",
            "视觉设计负责人",
            "138-0000-0003",
            "wangwu@example.com",
            "深圳市南山区科技园南区高新南一道",
            f"{avatar_rel_prefix}/wangwu.png",
            "深耕品牌视觉体系与数字化体验设计 8 年。\n致力于将工程效率与东方设计美学融合于企业级产品之中。",
            "https://example.com/u/wangwu",
        ],
    ]

    header_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    header_font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="微软雅黑", size=10, color="1F2937")
    thin_side = Side(style="thin", color="D1D5DB")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    for r_idx, row_vals in enumerate(rows, start=2):
        ws.append(row_vals)
        ws.row_dimensions[r_idx].height = 42
        for c_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=r_idx, column=c_idx)
            cell.font = body_font
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            cell.border = border

    col_widths = [22, 20, 10, 18, 16, 24, 32, 24, 44, 28]
    for idx, width in enumerate(col_widths, start=1):
        col_letter = openpyxl.utils.get_column_letter(idx)
        ws.column_dimensions[col_letter].width = width
    ws.row_dimensions[1].height = 26

    os.makedirs(base_dir, exist_ok=True)
    wb.save(excel_path)


def generate_all_samples(target_dir: str):
    """在指定目录生成全套示例模板（名片模板 + 带照片与段落的海报工牌模板 + 标准 Excel + 示例头像）"""
    os.makedirs(target_dir, exist_ok=True)
    card_tpl = os.path.join(target_dir, "示例模板_商务名片.pptx")
    poster_tpl = os.path.join(target_dir, "示例模板_带照片与简介海报.pptx")
    excel_file = os.path.join(target_dir, "example.xlsx")

    create_business_card_template(card_tpl)
    create_photo_poster_template(poster_tpl)
    create_sample_excel(excel_file, avatar_rel_prefix="示例头像")
    return {
        "card_template": card_tpl,
        "poster_template": poster_tpl,
        "excel": excel_file,
    }


if __name__ == "__main__":
    paths = generate_all_samples(os.path.dirname(os.path.abspath(__file__)))
    print("Generated samples:", paths)
