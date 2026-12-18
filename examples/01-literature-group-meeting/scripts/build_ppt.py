# -*- coding: utf-8 -*-
"""
2026-12-17 大组会文献汇报 PPT 生成脚本（去 AI 味重构版）
风格：高校科研组会原生白底极简风
- 仅用深海蓝(#1B365D)作标题/结构主色、暗红(#C00000)作句内关键数字强调、深灰黑(#222222)作正文
- 零顶边装饰彩条、零右上角变色标签、零大号01/02列表、零卡片框、零四字对偶小标题
- 最大化留给原文高清图，相邻页版式自然变化
"""
from pathlib import Path
from PIL import Image
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.oxml import parse_xml

# 路径配置（运行前请自行准备论文原图素材，放入与 scripts/ 同级的 assets/ 目录）
BASE_DIR = Path(__file__).resolve().parent.parent
ASSETS = BASE_DIR / "assets"
METHOD_PNG = ASSETS / "p05_method.png"
OUT_PPTX = BASE_DIR / "literature-group-meeting.pptx"

# 克制三色学术配色
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
NAVY = RGBColor(0x1B, 0x36, 0x5D)       # 主色：深海蓝（标题、表头、结构小标题）
RED = RGBColor(0xC0, 0x00, 0x00)        # 强调色：暗红（仅用于句中关键数字加粗）
INK = RGBColor(0x22, 0x22, 0x22)        # 正文：深灰黑
MUTED = RGBColor(0x59, 0x59, 0x59)      # 次级文字/图注
GRAY = RGBColor(0x7A, 0x7A, 0x7A)       # 页脚来源与页码
RULE = RGBColor(0xC8, 0xD0, 0xDA)       # 极淡细线（表格线、首页图边框）
ROW_ALT = RGBColor(0xF5, 0xF7, 0xFA)    # 表格极浅斑马纹

SLIDE_W = 13.333
SLIDE_H = 7.5
MARGIN = 0.55
CW = SLIDE_W - 2 * MARGIN  # 12.233 in


def set_run_font(run, size_pt, bold=False, italic=False, color=INK):
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    run.font.name = "微软雅黑"
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is not None:
            rPr.remove(el)
    rPr.append(parse_xml('<a:latin xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" typeface="Arial"/>'))
    rPr.append(parse_xml('<a:ea xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" typeface="微软雅黑"/>'))
    rPr.append(parse_xml('<a:cs xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" typeface="Arial"/>'))


def add_hline(slide, x, y, w, color=NAVY, thickness_pt=1.5):
    h_in = max(thickness_pt / 72.0, 0.012)
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h_in))
    shape.shadow.inherit = False
    spPr = shape._element.spPr
    eff = spPr.find(qn("a:effectLst"))
    if eff is not None:
        spPr.remove(eff)
    spPr.append(parse_xml('<a:effectLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>'))
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    return shape


def add_textbox(slide, x, y, w, h, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = Inches(0.02)
    tf.margin_right = Inches(0.02)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    tf.paragraphs[0].alignment = align
    return tb, tf


def add_para(tf, segments, first=False, space_before=0, space_after=6, line_spacing=1.30, align=PP_ALIGN.LEFT):
    """
    segments: list of tuples (text, size_pt, bold, italic, color)
    """
    p = tf.paragraphs[0] if first else tf.add_paragraph()
    p.alignment = align
    p.space_before = Pt(space_before)
    p.space_after = Pt(space_after)
    p.line_spacing = line_spacing
    for seg in segments:
        text, size_pt, bold, italic, color = seg
        r = p.add_run()
        r.text = text
        set_run_font(r, size_pt, bold=bold, italic=italic, color=color)
    return p


def parse_rich(text, size_pt, base_color=INK, base_bold=False):
    """
    支持轻量标记：
    - 〖...〗 -> 暗红加粗（关键数字/核心数据）
    - 【...】 -> 正文加粗
    - *...*   -> 斜体（期刊名）
    """
    segs = []
    i = 0
    n = len(text)
    buf = []

    def flush():
        if buf:
            segs.append(("".join(buf), size_pt, base_bold, False, base_color))
            buf.clear()

    while i < n:
        ch = text[i]
        if ch == "〖":
            j = text.find("〗", i + 1)
            if j != -1:
                flush()
                segs.append((text[i + 1:j], size_pt, True, False, RED))
                i = j + 1
                continue
        elif ch == "【":
            j = text.find("】", i + 1)
            if j != -1:
                flush()
                segs.append((text[i + 1:j], size_pt, True, False, base_color))
                i = j + 1
                continue
        elif ch == "*":
            j = text.find("*", i + 1)
            if j != -1:
                flush()
                segs.append((text[i + 1:j], size_pt, base_bold, True, base_color))
                i = j + 1
                continue
        buf.append(ch)
        i += 1
    flush()
    return segs


def add_header(slide, title):
    """原生学术页眉：左对齐深海蓝加粗标题 + 一条干净单色细横线，无彩条无右上角小标签"""
    _, tf = add_textbox(slide, MARGIN, 0.28, CW, 0.58)
    add_para(tf, [(title, 24, True, False, NAVY)], first=True, space_after=0, line_spacing=1.1)
    add_hline(slide, MARGIN, 0.92, CW, color=NAVY, thickness_pt=1.5)


def add_footer(slide, source_text, page_num):
    """原生学术页脚：居中灰色来源小字 + 右下角干净页码，不画底线"""
    if source_text:
        _, tf_c = add_textbox(slide, 1.4, 7.12, SLIDE_W - 2.8, 0.28, align=PP_ALIGN.CENTER)
        add_para(tf_c, [(source_text, 10, False, False, GRAY)], first=True, space_after=0, align=PP_ALIGN.CENTER)
    _, tf_r = add_textbox(slide, SLIDE_W - MARGIN - 0.6, 7.12, 0.6, 0.28, align=PP_ALIGN.RIGHT)
    add_para(tf_r, [(str(page_num), 10, False, False, GRAY)], first=True, space_after=0, align=PP_ALIGN.RIGHT)


def add_image_fit(slide, img_path, box_x, box_y, box_w, box_h, border=False, valign="center", halign="center"):
    with Image.open(img_path) as im:
        iw, ih = im.size
    ratio = iw / ih
    box_ratio = box_w / box_h
    if ratio >= box_ratio:
        w = box_w
        h = box_w / ratio
    else:
        h = box_h
        w = box_h * ratio

    if halign == "left":
        x = box_x
    elif halign == "right":
        x = box_x + (box_w - w)
    else:
        x = box_x + (box_w - w) / 2.0

    if valign == "top":
        y = box_y
    elif valign == "bottom":
        y = box_y + (box_h - h)
    else:
        y = box_y + (box_h - h) / 2.0

    pic = slide.shapes.add_picture(str(img_path), Inches(x), Inches(y), width=Inches(w), height=Inches(h))
    if border:
        pic.line.color.rgb = RULE
        pic.line.width = Pt(0.75)
    return x, y, w, h


def add_caption(slide, x, y, w, text, align=PP_ALIGN.CENTER, size_pt=10.5):
    _, tf = add_textbox(slide, x, y, w, 0.30, align=align)
    add_para(tf, [(text, size_pt, False, False, MUTED)], first=True, space_after=0, line_spacing=1.15, align=align)


def add_plain_bullets(slide, x, y, w, h, lines, font_size=14.5, space_after=10, line_spacing=1.32, bullet="• "):
    """直接写自然学术句子，不再强套四字冒号小标题；关键数字用 〖...〗 标红加粗"""
    _, tf = add_textbox(slide, x, y, w, h)
    for idx, line_str in enumerate(lines):
        segs = [(bullet, font_size, True, False, NAVY)] + parse_rich(line_str, font_size, base_color=INK)
        add_para(tf, segs, first=(idx == 0), space_after=space_after, line_spacing=line_spacing)


def set_cell_borders(cell, top=None, bottom=None, left=None, right=None):
    """设置单元格四边边框（三线表专用）"""
    tcPr = cell._tc.get_or_add_tcPr()
    for side, spec in (("lnT", top), ("lnB", bottom), ("lnL", left), ("lnR", right)):
        old = tcPr.find(qn(f"a:{side}"))
        if old is not None:
            tcPr.remove(old)
        if spec is None:
            el = parse_xml(f'<a:{side} xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:noFill/></a:{side}>')
        else:
            w_pt, hex_col = spec
            w_emu = int(w_pt * 12700)
            el = parse_xml(
                f'<a:{side} xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" w="{w_emu}">'
                f'<a:solidFill><a:srgbClr val="{hex_col}"/></a:solidFill></a:{side}>'
            )
        tcPr.append(el)


def build_deck():
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)
    blank_layout = prs.slide_layouts[6]

    def new_slide():
        s = prs.slides.add_slide(blank_layout)
        fill = s.background.fill
        fill.solid()
        fill.fore_color.rgb = WHITE
        return s

    # =========================================================================
    # P01｜封面（高校科研组会极简居中封面，零几何彩条与商业模板感）
    # =========================================================================
    s1 = new_slide()

    _, tf = add_textbox(s1, 1.0, 1.35, SLIDE_W - 2.0, 0.45, align=PP_ALIGN.CENTER)
    add_para(tf, [("大组会文献汇报", 15, False, False, MUTED)], first=True, space_after=0, align=PP_ALIGN.CENTER)

    _, tf = add_textbox(s1, 0.9, 1.98, SLIDE_W - 1.8, 1.35, align=PP_ALIGN.CENTER)
    add_para(tf, [("农业设施遥感监测与光伏潜力评估", 34, True, False, NAVY)], first=True, space_after=14, line_spacing=1.15, align=PP_ALIGN.CENTER)
    add_para(tf, [
        ("两篇 ", 20, False, False, INK),
        ("Nature Food", 20, False, True, INK),
        (" 文献分享", 20, False, False, INK),
    ], first=False, space_after=0, align=PP_ALIGN.CENTER)

    # 居中极克制单色细分隔线
    add_hline(s1, 4.15, 3.62, 5.03, color=NAVY, thickness_pt=1.5)

    _, tf = add_textbox(s1, 1.3, 4.02, SLIDE_W - 2.6, 1.20, align=PP_ALIGN.CENTER)
    add_para(tf, [
        ("文献一：Belton et al. (2025), ", 14, False, False, MUTED),
        ("Nature Food", 14, False, True, MUTED),
        (" — 缅甸仰光禽鱼复合养殖遥感监测", 14, False, False, MUTED),
    ], first=True, space_after=10, line_spacing=1.35, align=PP_ALIGN.CENTER)
    add_para(tf, [
        ("文献二：Xia et al. (2026), ", 14, False, False, MUTED),
        ("Nature Food", 14, False, True, MUTED),
        (" — 全球渔光互补发电与淡水养殖碳足迹抵消潜力", 14, False, False, MUTED),
    ], first=False, space_after=0, line_spacing=1.35, align=PP_ALIGN.CENTER)

    _, tf = add_textbox(s1, 1.0, 5.88, SLIDE_W - 2.0, 0.55, align=PP_ALIGN.CENTER)
    add_para(tf, [
        ("汇报人：XXX", 15.5, False, False, INK),
        ("　　　　202X 年 XX 月", 15.5, False, False, MUTED),
    ], first=True, space_after=0, align=PP_ALIGN.CENTER)

    # =========================================================================
    # P02｜汇报思路与两篇文献概览（学术三线表，彻底替代大号 01/02 网页列表）
    # =========================================================================
    s2 = new_slide()
    add_header(s2, "汇报思路与两篇文献概览")

    _, tf = add_textbox(s2, MARGIN, 1.15, CW, 0.45)
    add_para(
        tf,
        parse_rich("大尺度养殖设施的基础数据较难单靠人工调查全面获取，本次分享的两篇 *Nature Food* 文献展示了遥感的两种推进方式：", 15, base_color=INK),
        first=True, space_after=0, line_spacing=1.25
    )

    # 学术三线表
    rows_data = [
        ["比较维度", "文献一：Belton et al. (2025)", "文献二：Xia et al. (2026)"],
        ["研究对象", "缅甸仰光“鱼塘上建鸡舍”复合养殖场", "全球内陆淡水养殖池塘（渔光互补）"],
        ["现实背景", "疫情与政变导致线下调研中断，常规畜禽统计难以持续", "地面光伏易占耕地、自然水体光伏有生态顾虑，人工养殖池塘成为新方向"],
        ["遥感做法", "用公开高分影像识别鸡舍数量、面积与屋顶材质，结合既有调研参数重建产业兴衰与肉蛋供给", "在已有 10 m 全球养殖池塘底图上，结合气象与光伏模型评估发电潜力、城市供电与碳足迹抵消能力"],
        ["对应环节", "摸清农业设施的空间底数与长期动态", "在空间底图上向下衔接光伏发电与减碳评估"],
    ]
    col_widths = [1.83, 5.20, 5.20]
    row_heights = [0.54, 0.72, 1.05, 1.38, 0.76]
    tbl_shape = s2.shapes.add_table(
        len(rows_data), 3,
        Inches(MARGIN), Inches(1.78),
        Inches(sum(col_widths)), Inches(sum(row_heights))
    )
    tbl = tbl_shape.table
    for j, w in enumerate(col_widths):
        tbl.columns[j].width = Inches(w)

    for i, row in enumerate(rows_data):
        tbl.rows[i].height = Inches(row_heights[i])
        is_hdr = (i == 0)
        is_last = (i == len(rows_data) - 1)
        for j, text in enumerate(row):
            cell = tbl.cell(i, j)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.12)
            cell.margin_right = Inches(0.12)
            cell.margin_top = Inches(0.06)
            cell.margin_bottom = Inches(0.06)

            if is_hdr:
                cell.fill.solid()
                cell.fill.fore_color.rgb = NAVY
                set_cell_borders(cell, top=(1.5, "1B365D"), bottom=(1.0, "1B365D"))
            else:
                cell.fill.solid()
                cell.fill.fore_color.rgb = ROW_ALT if (i % 2 == 0) else WHITE
                bot_spec = (1.5, "1B365D") if is_last else (0.5, "D4DCE6")
                set_cell_borders(cell, bottom=bot_spec)

            tf_c = cell.text_frame
            tf_c.word_wrap = True
            p = tf_c.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER if (is_hdr or j == 0) else PP_ALIGN.LEFT
            p.line_spacing = 1.28
            r = p.add_run()
            r.text = text
            if is_hdr:
                set_run_font(r, 14.5, bold=True, color=WHITE)
            elif j == 0:
                set_run_font(r, 14, bold=True, color=NAVY)
            else:
                set_run_font(r, 14, bold=(i == 4), color=NAVY if i == 4 else INK)

    _, tf_bot = add_textbox(s2, MARGIN, 6.46, CW, 0.45)
    add_para(
        tf_bot,
        [("汇报主线：", 14.5, True, False, NAVY),
         ("先摸清农业设施空间底数，再向下衔接供给估算或光伏潜力评估，最后梳理对牛舍屋顶遥感与光伏研究的参考。", 14.5, False, False, INK)],
        first=True, space_after=0, line_spacing=1.25
    )

    add_footer(s2, "", 2)

    # =========================================================================
    # P03｜1.1 文献一背景：缅甸仰光禽鱼复合养殖遥感监测（左首页图 + 右干净段落）
    # =========================================================================
    s3 = new_slide()
    add_header(s3, "1.1 文献一背景：缅甸仰光禽鱼复合养殖遥感监测")

    # 左侧论文首页图（加极淡细灰框防融底）
    add_image_fit(
        s3, ASSETS / "p03_paper1_cover.png",
        MARGIN, 1.18, 4.35, 5.72, border=True, valign="center", halign="center"
    )

    # 右侧无框清爽学术文字（无多余横向分割线）
    rx, rw = 5.25, SLIDE_W - MARGIN - 5.25
    _, tf = add_textbox(s3, rx, 1.22, rw, 5.65)
    add_para(tf, [("地理空间分析用于脆弱国家（缅甸）禽鱼复合养殖场监测", 18, True, False, NAVY)], first=True, space_after=6, line_spacing=1.22)
    add_para(tf, [
        ("Ben Belton, Peixun Fang, Shuo Liu, Kaifeng Zhang & Xiaobo Zhang, ", 12, False, False, MUTED),
        ("Nature Food", 12, False, True, MUTED),
        (" (2025), 6: 664–667", 12, False, False, MUTED),
    ], first=False, space_after=22, line_spacing=1.25)

    add_para(tf, [("研究背景", 15, True, False, NAVY)], first=False, space_after=8)
    add_para(tf, parse_rich(
        "全球约四分之一的人口和四分之三的极端贫困人口生活在脆弱国家，冲突与政局动荡是粮食不安全的重要诱因，但这类地区很难安全、连续地开展实地农业调查。",
        14.5, base_color=INK
    ), first=False, space_after=10, line_spacing=1.38)
    add_para(tf, parse_rich(
        "疫情期间常用的电话调研往往存在抽样偏差和样本流失问题。在缅甸，2010–2019 年快速发展的禽类养殖业自 2020 年疫情和 2021 年政变后遭受严重冲击，但外界缺乏可靠数据去追踪当地真实的生产与供给变化。",
        14.5, base_color=INK
    ), first=False, space_after=22, line_spacing=1.38)

    add_para(tf, [("本文主要工作", 15, True, False, NAVY)], first=False, space_after=8)
    add_para(tf, parse_rich(
        "结合既有实地调研数据与 2010–2023 年高分遥感影像，利用深度学习监测缅甸仰光地区“鱼塘上建鸡舍”复合养殖场的数量、面积与屋顶材质演变，并据此推算当地肉鸡与鸡蛋供给的长期变化。",
        14.5, base_color=INK
    ), first=False, space_after=0, line_spacing=1.38)

    add_footer(s3, "来源：Belton et al., Nature Food, 2025", 3)

    # =========================================================================
    # P04｜1.2 仰光禽鱼养殖的时空演变与供给变化（左大图 + 右自然要点，红字标数字）
    # =========================================================================
    s4 = new_slide()
    add_header(s4, "1.2 仰光禽鱼养殖的时空演变与供给变化")

    # 左侧 Fig. 1 铺大（占 ~66% 宽）
    add_image_fit(
        s4, ASSETS / "p04_paper1_fig1.png",
        MARGIN, 1.15, 8.15, 5.75, border=False, valign="center", halign="center"
    )

    # 右侧精炼自然要点（无竖线、无四字冒号小标题、数字暗红加粗）
    add_plain_bullets(
        s4, 8.95, 1.38, SLIDE_W - MARGIN - 8.95, 5.40,
        [
            "2010–2020 年养殖场沿通往仰光的主干道聚集扩张，鸡舍数量年均增约 〖10.7%〗，屋顶由茅草逐步转为铁皮。",
            "2020–2023 年受疫情与政变冲击，鸡舍数量年均降约 〖7.9%〗，但单栋平均面积不降反升，说明小户退出、大舍更具韧性。",
            "扩张和萎缩阶段，鸡舍数量与总面积变化幅度并不同步，仅统计栋数容易遗漏规模结构变化。",
            "结合既有调研的单位面积养殖参数，推算出 2020 年后仰光肉鸡与鸡蛋人均供给均明显下降。",
        ],
        font_size=14.2, space_after=16, line_spacing=1.36
    )

    add_footer(s4, "来源：Belton et al., Nature Food, 2025, Fig. 1（2010 与 2020 年仰光禽鱼复合养殖空间分布）", 4)

    # =========================================================================
    # P05｜1.3 遥感识别方法与人工数据验证（上横铺流程图 + 下左图右文，错开版式）
    # =========================================================================
    s5 = new_slide()
    add_header(s5, "1.3 遥感识别方法与人工数据验证")

    # 上部横铺 method.png（ratio=5.82，极适合宽幅横放）
    mx, my, mw, mh = add_image_fit(
        s5, METHOD_PNG,
        0.95, 1.08, 11.43, 1.92, border=False, valign="center", halign="center"
    )
    add_caption(s5, 0.95, my + mh + 0.03, 11.43, "两级遥感识别流程：低分影像检测定位 → 局部高分影像精细分割与聚类（论文开源仓库示意图）")

    # 下部左侧：Supp. Fig. 3 分割效果
    sx, sy, sw, sh = add_image_fit(
        s5, ASSETS / "p05_paper1_supp_fig3.png",
        MARGIN, 3.40, 6.75, 3.25, border=True, valign="center", halign="center"
    )
    add_caption(s5, MARGIN, sy + sh + 0.05, 6.75, "Supp. Fig. 3：U-Net 验证集分割效果（左：绿为铁皮顶、红为茅草顶；右：红为鱼塘）")

    # 下部右侧：4 条自然学术要点
    add_plain_bullets(
        s5, 7.58, 3.42, SLIDE_W - MARGIN - 7.58, 3.55,
        [
            "先在 〖1.19 m〗 低分影像上用 YOLOv4 定位鸡舍，再仅对命中区域用 〖0.59 m〗 高分影像配 U-Net 分割面积与材质。",
            "仅用 〖2018 年〗单年标注即可泛化多年；此任务中 U-Net 优于 SAM，YOLOv11 未明显优于 YOLOv4。",
            "识别结果与 2017 年政府普查、前期实地调研及电话追踪数据交叉吻合。",
            "【观测局限】：卫星影像只能识别建筑外观，无法直接观测舍内空置率，极端冲击期可能高估实际在养规模。",
        ],
        font_size=13.5, space_after=10, line_spacing=1.30
    )

    add_footer(s5, "来源：Belton et al., Nature Food, 2025, Supplementary Information (Supp. Fig. 3) & GitHub", 5)

    # =========================================================================
    # P06｜2.1 文献二背景：全球渔光互补发电与碳足迹抵消潜力（左首页图 + 右干净段落）
    # =========================================================================
    s6 = new_slide()
    add_header(s6, "2.1 文献二背景：全球渔光互补发电与碳足迹抵消潜力")

    add_image_fit(
        s6, ASSETS / "p06_paper2_cover.png",
        MARGIN, 1.18, 4.55, 5.72, border=True, valign="center", halign="center"
    )

    rx, rw = 5.30, SLIDE_W - MARGIN - 5.30
    _, tf = add_textbox(s6, rx, 1.22, rw, 5.65)
    add_para(tf, [("全球渔光互补系统的发电潜力及淡水养殖碳足迹抵消潜力", 18, True, False, NAVY)], first=True, space_after=6, line_spacing=1.22)
    add_para(tf, [
        ("Zilong Xia, Peijun Du 等（南京大学等）, ", 12, False, False, MUTED),
        ("Nature Food", 12, False, True, MUTED),
        (" (2026) / Research Square 预印本", 12, False, False, MUTED),
    ], first=False, space_after=20, line_spacing=1.25)

    add_para(tf, [("研究背景", 15, True, False, NAVY)], first=False, space_after=8)
    add_para(tf, parse_rich(
        "随着水产品消费持续增长，内陆淡水养殖已成为重要的动物蛋白来源，但其集约化与空间扩张也带来了显著的温室气体排放压力。",
        14.2, base_color=INK
    ), first=False, space_after=9, line_spacing=1.35)
    add_para(tf, parse_rich(
        "另一方面，地面光伏大规模扩张易与耕地产生竞争，而湖泊、水库等自然开放水体上的漂浮光伏又面临防洪与生态监管顾虑。",
        14.2, base_color=INK
    ), first=False, space_after=9, line_spacing=1.35)
    add_para(tf, parse_rich(
        "水深浅、水位稳的人工养殖池塘适合架设固定倾角光伏（渔光互补），兼顾绿电生产与水产养殖，但此前缺乏全球尺度的现状摸底与系统评估。",
        14.2, base_color=INK
    ), first=False, space_after=20, line_spacing=1.35)

    add_para(tf, [("本文主要工作", 15, True, False, NAVY)], first=False, space_after=8)
    add_para(tf, parse_rich(
        "融合多源卫星观测产品与气候驱动的光伏模拟，绘制全球渔光互补的时空扩张格局，并评估其在全球养殖池塘推广后的发电潜力、城市供电能力与淡水养殖碳足迹抵消潜力。",
        14.0, base_color=INK
    ), first=False, space_after=0, line_spacing=1.35)

    add_footer(s6, "来源：Xia et al., Nature Food, 2026 (Preprint DOI: 10.21203/rs.3.rs-8376654/v1)", 6)

    # =========================================================================
    # P07｜2.2 全球渔光互补现状与发电潜力（上双图铺满 + 下 3 行自然结论）
    # =========================================================================
    s7 = new_slide()
    add_header(s7, "2.2 全球渔光互补现状与发电潜力")

    # 上部双图等高并列
    add_image_fit(
        s7, ASSETS / "p07_paper2_fig1.png",
        MARGIN, 1.12, 5.55, 3.82, border=False, valign="center", halign="center"
    )
    add_caption(s7, MARGIN, 4.97, 5.55, "Fig. 1(a–c)：全球渔光互补现状分布与年新增面积（2010–2023）")

    add_image_fit(
        s7, ASSETS / "p07_paper2_fig2.png",
        6.35, 1.12, 6.43, 3.82, border=False, valign="center", halign="center"
    )
    add_caption(s7, 6.35, 4.97, 6.43, "Fig. 2：40% 池塘覆盖率下的全球年发电潜力分布与各国对比")

    # 下部 3 条简洁结论（无多余横线，无四字蓝标签）
    add_plain_bullets(
        s7, MARGIN, 5.42, CW, 1.60,
        [
            "截至 2023 年全球渔光互补面积约 〖423 km²〗，其中中国占 〖97%〗，2017 年后年新增规模明显快于其他水面光伏。",
            "直接复用 10 m 全球养殖池塘底图（〖>50,000 km²〗），结合气象与 pvlib 模拟（按纬度定最优倾角，按冬至防遮挡定行距）。",
            "40% 覆盖率下全球年发电潜力约 〖4,143 TWh〗，但高纬度地区单位面积效率偏低（中国为全球均值的 〖76%〗）。",
        ],
        font_size=13.8, space_after=6, line_spacing=1.24
    )

    add_footer(s7, "来源：Xia et al., Nature Food, 2026, Fig. 1(a–c) & Fig. 2", 7)

    # =========================================================================
    # P08｜2.3 城市供电能力与淡水养殖碳足迹抵消（上结论先行 + 下双图铺大，与 P07 上下交替）
    # =========================================================================
    s8 = new_slide()
    add_header(s8, "2.3 城市供电能力与淡水养殖碳足迹抵消")

    # 上部：断言先行，3 条紧凑结论（红字标数字）
    add_plain_bullets(
        s8, MARGIN, 1.12, CW, 1.56,
        [
            "152 个已建光伏的淡水养殖城市中，〖78%〗 的城市超一半光伏用地来自耕地，利用养殖池塘可减少对耕地的挤占。",
            "在配合储能条件下，渔光互补可满足 52 国 〖878 座〗城市的用电需求（其中 〖56%〗 在东南亚，中国 〖32 座〗）。",
            "优先利用高潜力池塘，2022 年基准下 〖63 国〗可完全抵消淡水养殖碳排放，多数达标国仅需利用不到 〖20%〗 池塘（中国为 〖23%〗）。",
        ],
        font_size=13.8, space_after=6, line_spacing=1.24
    )

    # 下部：双图铺大
    add_image_fit(
        s8, ASSETS / "p08_paper2_fig3.png",
        0.65, 2.74, 5.85, 3.92, border=False, valign="center", halign="center"
    )
    add_caption(s8, 0.65, 6.70, 5.85, "Fig. 3：城市渔光互补发电潜力与实际用电需求对比（对数坐标）")

    add_image_fit(
        s8, ASSETS / "p08_paper2_fig4.png",
        6.75, 2.74, 5.95, 3.92, border=False, valign="center", halign="center"
    )
    add_caption(s8, 6.75, 6.70, 5.95, "Fig. 4：各国淡水养殖碳排放及完全抵消所需的池塘利用比例")

    add_footer(s8, "来源：Xia et al., Nature Food, 2026, Fig. 3 & Fig. 4", 8)

    # =========================================================================
    # P09｜2.4 对水产养殖的干扰与研究局限（上横幅大图 + 下左右两栏干净纯文字）
    # =========================================================================
    s9 = new_slide()
    add_header(s9, "2.4 对水产养殖的干扰与研究局限")

    # 上方横幅大图 Fig. 1d
    ix, iy, iw, ih = add_image_fit(
        s9, ASSETS / "p09_paper2_fig1d.png",
        MARGIN, 1.15, CW, 2.15, border=False, valign="center", halign="center"
    )
    add_caption(s9, MARGIN, iy + ih + 0.06, CW, "Fig. 1d：中国、越南、韩国、泰国典型渔光互补遥感样例（红线为光伏边界，可见阵列对水面的密集覆盖）")

    # 下方左右两栏（纯白底自然留白分隔，不画多余十字线）
    col_w = 5.75
    _, tf_lh = add_textbox(s9, MARGIN, 3.92, col_w, 0.42)
    add_para(tf_lh, [("对水产养殖的现实干扰", 16, True, False, NAVY)], first=True, space_after=0)
    add_plain_bullets(
        s9, MARGIN, 4.44, col_w, 2.50,
        [
            "已有实测显示鱼产变化在 〖-13.67% 至 +56.45%〗 之间，受养殖品种与遮光程度影响显著。",
            "光伏板遮光会降低藻类光合作用与水体溶氧，水中打桩也会增加拉网捕捞难度。",
            "现实中易出现“重发电、轻养殖”倾向，落地时需明确净空高度、桩距与覆盖率上限。",
        ],
        font_size=14, space_after=11, line_spacing=1.32
    )

    rx2 = MARGIN + col_w + 0.73
    _, tf_rh = add_textbox(s9, rx2, 3.92, col_w, 0.42)
    add_para(tf_rh, [("本文评估的方法局限", 16, True, False, NAVY)], first=True, space_after=0)
    add_plain_bullets(
        s9, rx2, 4.44, col_w, 2.50,
        [
            "〖10 m〗 池塘空间底图与 〖1°〗 气象辐射数据分辨率差距较大，局部微气候差异难以精细刻画。",
            "测算未纳入水上支架、防腐运维、并网及储能建设成本，结果偏重技术潜力上限。",
            "2050 年碳抵消情景沿用静态电网排放因子，未充分考虑未来电力系统自身脱碳过程。",
        ],
        font_size=14, space_after=11, line_spacing=1.32
    )

    add_footer(s9, "来源：Xia et al., Nature Food, 2026, Fig. 1d & Discussion", 9)

    # =========================================================================
    # P10｜三、对牛舍屋顶遥感与光伏研究的参考（纯白底清爽三段，零卡片零大号数字）
    # =========================================================================
    s10 = new_slide()
    add_header(s10, "三、对牛舍屋顶遥感与光伏研究的参考")

    _, tf = add_textbox(s10, MARGIN, 1.18, CW, 0.48)
    add_para(tf, [
        ("结合两篇文献的技术路径与现实讨论，梳理出三点可直接落到牛舍屋顶遥感与光伏评估中的思路：", 15, False, False, MUTED)
    ], first=True, space_after=0)

    items = [
        (
            "1. 空间底图构建：同时提取数量、面积与屋顶类型，控制遥感与标注成本",
            "不只统计牛舍栋数，应同步获取屋顶面积与结构/材质特征，避免遗漏规模变化；可借鉴“粗定位 + 局部精细分割”的两级流程，在保证边界精度的同时减少高分影像与人工标注开销。"
        ),
        (
            "2. 用地与发电评估：利用既有屋顶避开耕地竞争，沿用“底图 + 气象 + 模拟”框架",
            "牛舍多不在人口稠密城市，但利用既有牛舍屋顶发展光伏同样可减少新增耕地占用；摸清空间底图后，可借鉴“遥感底图 + 气象数据 + 光伏发电模拟”的路径开展区域发电与减碳评估。"
        ),
        (
            "3. 作业与热环境优势：不干扰舍内日常作业，且具大尺度缓解热应激的协同潜力",
            "相比池塘打桩与水面遮光，牛舍屋顶光伏不占地面、不干扰日常饲喂与清粪作业；光伏板还相当于增加屋顶遮阳热阻，后续可进一步探讨其在大尺度上缓解奶牛热应激的协同价值。"
        ),
    ]

    _, tf_body = add_textbox(s10, MARGIN, 1.92, CW, 4.95)
    for idx, (heading, desc) in enumerate(items):
        add_para(
            tf_body,
            [(heading, 16.5, True, False, NAVY)],
            first=(idx == 0),
            space_before=(0 if idx == 0 else 22),
            space_after=8,
            line_spacing=1.22
        )
        add_para(
            tf_body,
            [(desc, 14.5, False, False, INK)],
            first=False,
            space_before=0,
            space_after=0,
            line_spacing=1.42
        )

    add_footer(s10, "", 10)

    prs.save(str(OUT_PPTX))
    print(f"Saved PPTX: {OUT_PPTX} ({OUT_PPTX.stat().st_size / 1024 / 1024:.2f} MB)")


if __name__ == "__main__":
    build_deck()
