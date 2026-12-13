# -*- coding: utf-8 -*-
r"""
基于原 SlidesCarnival 模板（yearend_presentation_Where Did My Money Go This Year_.pptx）
并严格对接《成年子女亲子疏离中的相处选择与关系导向_课程访谈研究报告_重构定稿.md》
生成逻辑严谨、视觉克制、无遮挡无孤字、完全可编辑的 16 页课程汇报 PPTX：
- 输出路径：G:\我的云端硬盘\AAAWORK\S-2026-2027-Fall\家庭心理学\访谈作业\主题分析\05_课程研究报告\成年子女亲子疏离中的相处选择与关系导向_课程汇报PPT_重构定稿.pptx
"""

import copy
from pathlib import Path
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from lxml import etree
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn

TPL_PATH = Path(r"G:\我的云端硬盘\AAAWORK\T-Resources\Presentation-Templates\yearend_presentation_Where Did My Money Go This Year_.pptx")
OUT_DIR = Path(r"G:\我的云端硬盘\AAAWORK\S-2026-2027-Fall\家庭心理学\访谈作业\主题分析\05_课程研究报告")
OUT_PPTX = OUT_DIR / "成年子女亲子疏离中的相处选择与关系导向_课程汇报PPT_重构定稿.pptx"
SCRATCH_DIR = Path(r"C:\Users\goven\.gemini\antigravity\brain\45e255db-2e83-4989-8da0-dc917fb14de8\scratch")
DONUT_PNG = SCRATCH_DIR / "n31_status_donut.png"

# 原模板精确主题色板
C_MAROON = RGBColor(0x6E, 0x2A, 0x22)   # dk1 主深棕
C_ROSE = RGBColor(0xA8, 0x66, 0x5D)     # dk2 浅棕字
C_WHITE = RGBColor(0xFF, 0xFF, 0xFF)    # lt1 白卡底
C_BG = RGBColor(0xD4, 0xEC, 0xEE)       # lt2 冰蓝背景
C_ORANGE = RGBColor(0xF0, 0x7A, 0x4B)   # accent1 珊瑚橙
C_GREEN = RGBColor(0xBF, 0xD8, 0x5E)    # accent2 柠檬绿
C_PINK = RGBColor(0xED, 0xC7, 0xE3)     # accent3 柔粉
C_AMBER = RGBColor(0xE1, 0x74, 0x11)    # accent4 琥珀橙
C_OLIVE = RGBColor(0x90, 0x96, 0x0F)    # accent5 橄榄绿
C_BLUE = RGBColor(0xB8, 0xC5, 0xDD)     # accent6 灰蓝
C_CREAM = RGBColor(0xFA, 0xEA, 0xDD)    # 浅米衬底

FONT_CJK = "Microsoft YaHei"
FONT_LAT = "Microsoft YaHei"
FONT_NUM = "Arial"

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"


def make_donut_chart(out_png: Path):
    """生成高分辨率透明底环形图（n = 31 联系状态分布），精准沿用模板配色。"""
    plt.rcParams["font.sans-serif"] = ["Microsoft YaHei", "SimHei"]
    plt.rcParams["axes.unicode_minus"] = False

    fig, ax = plt.subplots(figsize=(5.6, 5.2), dpi=300)
    fig.patch.set_alpha(0.0)
    ax.patch.set_alpha(0.0)

    sizes = [14, 10, 7]
    colors = ["#F07A4B", "#B8C5DD", "#BFD85E"]
    wedges, _ = ax.pie(
        sizes,
        startangle=90,
        counterclock=False,
        colors=colors,
        radius=0.88,
        wedgeprops=dict(width=0.38, edgecolor="#6E2A22", linewidth=1.8),
    )

    # 扇区百分比标签置于圆环中线上
    import math
    total = sum(sizes)
    ang = 90.0
    for val, txt_col in zip(sizes, ["#FFFFFF", "#6E2A22", "#6E2A22"]):
        sweep = val / total * 360.0
        mid = math.radians(ang - sweep / 2.0)
        r_mid = 0.69
        ax.text(
            r_mid * math.cos(mid),
            r_mid * math.sin(mid),
            f"{val / total * 100:.1f}%",
            ha="center",
            va="center",
            fontsize=15,
            fontweight="bold",
            color=txt_col,
        )
        ang -= sweep

    # 环内总样本数
    ax.text(0, 0.06, "n = 31", ha="center", va="center", fontsize=22, fontweight="bold", color="#6E2A22", fontstyle="italic")
    ax.text(0, -0.13, "有效问卷", ha="center", va="center", fontsize=12.5, color="#A8665D", fontweight="bold")

    ax.set(aspect="equal")
    plt.subplots_adjust(left=0.04, right=0.96, top=0.96, bottom=0.04)
    out_png.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(out_png, transparent=True, dpi=300)
    plt.close(fig)


def set_run_font(run, size_pt, bold=False, italic=False, color=C_MAROON, font_name=FONT_CJK):
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = etree.SubElement(rPr, qn("a:ea"))
    ea.set("typeface", font_name)


def add_paragraphs(tf, items, default_size=19, default_color=C_MAROON, align=PP_ALIGN.LEFT, line_spacing=1.28, space_after=8):
    """
    items: list of dicts or tuples:
      - str -> plain paragraph
      - list of (text, bold, italic, color, size_override)
    """
    tf.word_wrap = True
    for idx, item in enumerate(items):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        p.space_after = Pt(space_after if idx < len(items) - 1 else 0)
        if isinstance(item, str):
            r = p.add_run()
            r.text = item
            set_run_font(r, default_size, False, False, default_color)
        elif isinstance(item, tuple):
            # (segments_list, line_spacing_opt, space_after_opt)
            segs = item[0]
            if len(item) > 1 and item[1] is not None:
                p.line_spacing = item[1]
            if len(item) > 2 and item[2] is not None:
                p.space_after = Pt(item[2])
            for seg in segs:
                txt = seg[0]
                b = seg[1] if len(seg) > 1 else False
                it = seg[2] if len(seg) > 2 else False
                col = seg[3] if len(seg) > 3 and seg[3] is not None else default_color
                sz = seg[4] if len(seg) > 4 and seg[4] is not None else default_size
                r = p.add_run()
                r.text = txt
                set_run_font(r, sz, b, it, col)
        else:
            # list of segments
            for seg in item:
                txt = seg[0]
                b = seg[1] if len(seg) > 1 else False
                it = seg[2] if len(seg) > 2 else False
                col = seg[3] if len(seg) > 3 and seg[3] is not None else default_color
                sz = seg[4] if len(seg) > 4 and seg[4] is not None else default_size
                r = p.add_run()
                r.text = txt
                set_run_font(r, sz, b, it, col)


def clear_shadow(shape):
    spPr = shape._element.find(qn("p:spPr"))
    if spPr is not None:
        eff = spPr.find(qn("a:effectLst"))
        if eff is not None:
            spPr.remove(eff)
        etree.SubElement(spPr, qn("a:effectLst"))


def add_card(slide, x, y, w, h, fill=C_WHITE, border=C_MAROON, border_pt=1.75, rounded=True, radius=0.07):
    stype = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    sh = slide.shapes.add_shape(stype, Inches(x), Inches(y), Inches(w), Inches(h))
    if rounded and len(sh.adjustments) > 0:
        sh.adjustments[0] = radius
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill
    if border is not None and border_pt > 0:
        sh.line.color.rgb = border
        sh.line.width = Pt(border_pt)
    else:
        sh.line.fill.background()
    clear_shadow(sh)
    return sh


def add_topped_card(slide, x, y, w, h, header_h, header_fill, title_text, title_color=C_MAROON, title_size=22, card_fill=C_WHITE, radius=0.06):
    """
    无遮挡拼合双色卡：先画顶部圆角彩块，再叠上底部直角（或微圆角）白卡，
    但文字框严格只置于白卡顶边以上 [y, y + header_h]，且垂直居中，100% 不被压盖！
    """
    hdr = add_card(slide, x, y, w, header_h + 0.28, fill=header_fill, border=C_MAROON, border_pt=1.75, rounded=True, radius=0.14)
    body = add_card(slide, x, y + header_h, w, h - header_h, fill=card_fill, border=C_MAROON, border_pt=1.75, rounded=True, radius=radius)

    # 在顶部区域放独立文字框（严格居于 header 区间，底部不越过 y + header_h）
    tb = slide.shapes.add_textbox(Inches(x + 0.18), Inches(y + 0.03), Inches(w - 0.36), Inches(header_h - 0.06))
    tf = tb.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = Inches(0.08)
    tf.margin_top = tf.margin_bottom = Inches(0.02)
    add_paragraphs(tf, [[(title_text, True, False, title_color, title_size)]], align=PP_ALIGN.CENTER, space_after=0)
    return body, hdr


def add_textbox(slide, x, y, w, h, items, size=19, color=C_MAROON, align=PP_ALIGN.LEFT, v_anchor=MSO_ANCHOR.TOP, line_spacing=1.28, space_after=8):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.vertical_anchor = v_anchor
    tf.margin_left = Inches(0.08)
    tf.margin_right = Inches(0.08)
    tf.margin_top = Inches(0.04)
    tf.margin_bottom = Inches(0.04)
    add_paragraphs(tf, items, default_size=size, default_color=color, align=align, line_spacing=line_spacing, space_after=space_after)
    return tb


def add_header(slide, title, subtitle=None, tag=None):
    """统一内容页页眉：大标题（50 pt）+ 可选右侧/下方副标题或标签"""
    if tag:
        pill = add_card(slide, 0.95, 0.50, 2.55, 0.42, fill=C_GREEN, border=C_MAROON, border_pt=1.5, rounded=True, radius=0.45)
        add_textbox(slide, 0.95, 0.50, 2.55, 0.42, [[(tag, True, False, C_MAROON, 14)]], align=PP_ALIGN.CENTER, v_anchor=MSO_ANCHOR.MIDDLE, space_after=0)
    ty = 0.98 if tag else 0.72
    add_textbox(slide, 0.95, ty, 10.6, 0.95, [[(title, True, False, C_MAROON, 44)]], v_anchor=MSO_ANCHOR.MIDDLE, space_after=0)
    if subtitle:
        add_textbox(slide, 11.45, ty + 0.04, 7.60, 0.90, [[(subtitle, False, False, C_ROSE, 18)]], align=PP_ALIGN.RIGHT, v_anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.25, space_after=0)


def add_footer(slide, page_num, total=16):
    add_textbox(
        slide,
        17.6,
        10.68,
        1.55,
        0.35,
        [[(f"{page_num:02d} / {total:02d}", True, False, C_ROSE, 13)]],
        align=PP_ALIGN.RIGHT,
        v_anchor=MSO_ANCHOR.MIDDLE,
        space_after=0,
    )


def set_bg_iceblue(slide):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = C_BG


def extract_icon_elements(tpl_prs):
    """从原模板第 12 页提取所有 <p:grpSp> 图标 XML 副本并把颜色改为深棕 #6E2A22。"""
    s12 = tpl_prs.slides[11]
    icons = {}
    for idx, sh in enumerate(s12.shapes):
        if sh.shape_type == 6:
            el = copy.deepcopy(sh._element)
            for clr in el.findall(f".//{{{A_NS}}}srgbClr"):
                if clr.attrib.get("val", "").lower() == "000000":
                    clr.set("val", "6E2A22")
            icons[idx] = el
    return icons


def place_icon(slide, icons, idx, x, y, target_h=0.55):
    el = copy.deepcopy(icons[idx])
    spPr = el.find(f"{{{P_NS}}}grpSpPr")
    xfrm = spPr.find(f"{{{A_NS}}}xfrm")
    ext = xfrm.find(f"{{{A_NS}}}ext")
    off = xfrm.find(f"{{{A_NS}}}off")
    orig_w = int(ext.attrib["cx"])
    orig_h = int(ext.attrib["cy"])
    new_h = int(Inches(target_h))
    new_w = int(orig_w * (new_h / orig_h))
    off.set("x", str(int(Inches(x))))
    off.set("y", str(int(Inches(y))))
    ext.set("cx", str(new_w))
    ext.set("cy", str(new_h))
    # 确保 id 不冲突
    for nv in el.findall(f".//{{{P_NS}}}cNvPr"):
        nv.set("id", str(9000 + len(slide.shapes)))
    slide.shapes._spTree.append(el)


def delete_slide(prs, slide_index):
    rId = prs.slides._sldIdLst[slide_index].rId
    prs.part.drop_rel(rId)
    del prs.slides._sldIdLst[slide_index]


def build_presentation():
    make_donut_chart(DONUT_PNG)

    prs = Presentation(str(TPL_PATH))
    icons = extract_icon_elements(prs)
    blank_layout = prs.slide_layouts[14]  # Blank

    # 保留第 1 页封面（index 0），删去原模板第 2–13 页
    for i in range(len(prs.slides) - 1, 0, -1):
        delete_slide(prs, i)

    # =========================================================================
    # P1：封面页（直接沿用模板 P1 原生深棕边框、荧光绿高亮条、橙色断点竖线、胶囊署名）
    # =========================================================================
    s1 = prs.slides[0]
    # 拓宽荧光绿高亮块与橙色断点竖线，以贴合双排中文标题
    # 原模板：highlight [1]/[2] at x=6.35, w=7.29; left bracket [6]/[7] at x=6.29; left dot [8]/[9] at x=6.19; right bracket [10]/[11] at x=13.64; right dot [12]/[13] at x=13.53
    for i in [1, 2]:
        s1.shapes[i].left = Inches(3.85)
        s1.shapes[i].width = Inches(12.30)
        s1.shapes[i].top = Inches(3.48)
        s1.shapes[i].height = Inches(1.48)
    for i in [6, 7]:
        s1.shapes[i].left = Inches(3.79)
        s1.shapes[i].top = Inches(3.38)
        s1.shapes[i].height = Inches(1.68)
    for i in [8, 9]:
        s1.shapes[i].left = Inches(3.69)
        s1.shapes[i].top = Inches(3.22)
    for i in [10, 11]:
        s1.shapes[i].left = Inches(16.15)
        s1.shapes[i].top = Inches(3.38)
        s1.shapes[i].height = Inches(1.68)
    for i in [12, 13]:
        s1.shapes[i].left = Inches(16.05)
        s1.shapes[i].top = Inches(4.92)

    # 主标题（[5]）
    sh_title = s1.shapes[5]
    sh_title.left = Inches(2.2)
    sh_title.width = Inches(15.6)
    sh_title.top = Inches(3.52)
    sh_title.height = Inches(3.25)
    tf = sh_title.text_frame
    tf.clear()
    add_paragraphs(
        tf,
        [
            ([( "成年子女亲子疏离中的", True, False, C_MAROON, 72 )], 1.18, 12),
            ([( "相处选择与关系导向", True, False, C_MAROON, 72 )], 1.18, 0),
        ],
        align=PP_ALIGN.CENTER,
    )

    # 副标题（[14]）
    sh_sub = s1.shapes[14]
    sh_sub.left = Inches(4.0)
    sh_sub.width = Inches(12.0)
    sh_sub.top = Inches(7.20)
    sh_sub.height = Inches(0.85)
    tf_sub = sh_sub.text_frame
    tf_sub.clear()
    add_paragraphs(
        tf_sub,
        [[("基于四例半结构化访谈的质性研究　·　北京师范大学《家庭心理学》", False, False, C_MAROON, 25)]],
        align=PP_ALIGN.CENTER,
        space_after=0,
    )

    # 底部深棕胶囊（[3] 背景，[4] 文字）
    s1.shapes[3].left = Inches(5.3)
    s1.shapes[3].width = Inches(9.4)
    s1.shapes[3].top = Inches(9.35)
    s1.shapes[3].height = Inches(0.72)
    sh_auth = s1.shapes[4]
    sh_auth.left = Inches(5.3)
    sh_auth.width = Inches(9.4)
    sh_auth.top = Inches(9.35)
    sh_auth.height = Inches(0.72)
    tf_auth = sh_auth.text_frame
    tf_auth.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf_auth.clear()
    add_paragraphs(
        tf_auth,
        [[("汇报人：林小宇　苏心淇　　|　　2026 年 12 月 14 日", False, False, C_WHITE, 21)]],
        align=PP_ALIGN.CENTER,
        space_after=0,
    )

    # =========================================================================
    # P2：汇报目录（原模板 P2：2×3 卡片矩阵，第 01 格用直角框强调起点）
    # =========================================================================
    s2 = prs.slides.add_slide(blank_layout)
    set_bg_iceblue(s2)
    add_textbox(s2, 2.0, 0.95, 16.0, 1.15, [[("汇报目录", True, False, C_MAROON, 60)]], align=PP_ALIGN.CENTER, space_after=0)
    add_textbox(s2, 3.0, 2.20, 14.0, 0.55, [[("从表层互动困扰、中层距离把控到深层关系认知的质性探究", False, False, C_ROSE, 22)]], align=PP_ALIGN.CENTER, space_after=0)

    toc_items = [
        ("01", "研究背景与问题", "三方面文献依据与四项研究问题", False, C_WHITE),
        ("02", "样本与分析路径", "问卷初筛 · 目的抽样 · IPA 与 RTA", True, C_WHITE),
        ("03", "主题一：疏离原因", "持续控制与情感支持缺失", True, C_WHITE),
        ("04", "主题二：距离与体验", "现实条件、把控策略与情绪变化", True, C_WHITE),
        ("05", "主题三：关系导向", "亲缘界限、情感归属与冲突缓和", True, C_WHITE),
        ("06", "讨论结论与反思", "理论对话 · 局限 · 学生视角反思", True, C_GREEN),
    ]
    for idx, (num, h, desc, is_rnd, bg_col) in enumerate(toc_items):
        col_i = idx % 3
        row_i = idx // 3
        cx = 1.35 + col_i * 5.95
        cy = 3.30 + row_i * 3.45
        add_card(s2, cx, cy, 5.45, 2.95, fill=bg_col, border=C_MAROON, border_pt=1.75, rounded=is_rnd, radius=0.10)
        add_textbox(s2, cx + 0.30, cy + 0.25, 1.2, 0.45, [[(num, True, False, C_ORANGE, 22)]], space_after=0)
        add_textbox(
            s2,
            cx + 0.35,
            cy + 0.92,
            4.75,
            1.65,
            [
                ([(h, True, False, C_MAROON, 26)], 1.2, 10),
                ([(desc, False, False, C_ROSE if bg_col == C_WHITE else C_MAROON, 18)], 1.25, 0),
            ],
            align=PP_ALIGN.CENTER,
            v_anchor=MSO_ANCHOR.MIDDLE,
        )
    add_footer(s2, 2)

    # =========================================================================
    # P3：研究背景与研究空白（套用模板 P9：左三张横条卡 + 右大标题与亮绿聚焦框）
    # =========================================================================
    s3 = prs.slides.add_slide(blank_layout)
    set_bg_iceblue(s3)
    # 右侧大标题与核心切口
    add_textbox(s3, 12.15, 1.05, 6.8, 1.85, [[("为什么研究", True, False, C_MAROON, 52)], [("成年子女亲子疏离？", True, False, C_MAROON, 52)]], line_spacing=1.18, space_after=0)
    add_textbox(s3, 12.15, 3.05, 6.8, 0.90, [[("成年期日常往来的延续，并不等于情感亲近或体验舒适。", False, False, C_ROSE, 20)]], line_spacing=1.28, space_after=0)
    add_card(s3, 12.15, 4.35, 6.8, 5.50, fill=C_GREEN, border=C_MAROON, border_pt=2.0, rounded=False)
    place_icon(s3, icons, 58, 12.60, 4.75, target_h=0.55)  # Open book
    add_textbox(
        s3,
        12.55,
        5.55,
        6.0,
        3.95,
        [
            ([("既有研究留下的切入空白", True, False, C_MAROON, 25)], 1.2, 14),
            ([("处于低接触、断联与重联不同状态的青年子女，如何在现实条件与家庭格局中动态调校距离？", False, False, C_MAROON, 20)], 1.32, 14),
            ([("为何同处重联状态，却分化出截然不同的心理体验与长远相处取向？", True, False, C_MAROON, 20)], 1.32, 0),
        ],
    )

    # 左侧三张带序号横条卡
    lit_cards = [
        ("(01)", "多维结构与距离维护实践", "Bengtson & Roberts (1991); Blake (2017); Scharp (2019)", "代际联结含交往、情感、共识、功能、规范与结构六维；经济往来延续可与情感疏远长期并存。"),
        ("(02)", "长期脱节累积与动态演变", "Agllias (2016, 2018); Gilligan et al. (2022); Reczek et al. (2023)", "疏离多源于长期养育脱节的累积；重联后紧张未必消解，照料常向可靠子女集中。"),
        ("(03)", "中国文化下的孝亲与自主协调", "Liu (2008); Song & Sun (2026)", "年轻一代需在传统赡养陪伴期待与个人发展间权衡；“阻碍性交流”常引发疏远。"),
    ]
    for i, (num, h, cites, desc) in enumerate(lit_cards):
        cy = 1.05 + i * 3.10
        add_textbox(s3, 0.95, cy - 0.42, 1.0, 0.38, [[(num, True, False, C_ORANGE, 18)]], space_after=0)
        add_card(s3, 0.95, cy, 10.55, 2.52, fill=C_WHITE, border=C_MAROON, border_pt=1.75, rounded=True, radius=0.07)
        add_textbox(
            s3,
            1.28,
            cy + 0.18,
            9.9,
            2.15,
            [
                ([(h, True, False, C_MAROON, 23)], 1.2, 4),
                ([(cites, False, True, C_ROSE, 15)], 1.15, 8),
                ([(desc, False, False, C_MAROON, 18.5)], 1.28, 0),
            ],
        )
    add_footer(s3, 3)

    # =========================================================================
    # P4：核心概念界定与研究问题
    # =========================================================================
    s4 = prs.slides.add_slide(blank_layout)
    set_bg_iceblue(s4)
    add_header(s4, "操作界定与研究问题", "排除纯异地或忙碌所致，聚焦因冲突不适而调整距离的经历", tag="研究界定")

    # 顶部 3 张带帽操作定义卡
    defs = [
        (C_BLUE, "低接触（Low Contact）", "仍保持直接交流，但有意识限制沟通内容，实际交流频率 ≤ 每月 1 次。"),
        (C_ORANGE, "断联（No Contact）", "持续 ≥ 1 年未进行实际交流（学生阶段仅留基础费用给付而无沟通亦纳入）。"),
        (C_GREEN, "重新联系（重联）", "经历 ≥ 1 年断联后，再次恢复直接的实际交流，但不等于关系已修复。"),
    ]
    for i, (hc, htitle, hdesc) in enumerate(defs):
        cx = 0.95 + i * 6.15
        add_topped_card(s4, cx, 2.15, 5.80, 2.45, 0.68, hc, htitle, title_color=C_MAROON, title_size=20)
        add_textbox(s4, cx + 0.24, 2.98, 5.32, 1.45, [[(hdesc, False, False, C_MAROON, 18.5)]], v_anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.3)

    # 下方：左主问题绿卡 + 右 3 个递进子问题
    add_card(s4, 0.95, 5.05, 6.20, 5.15, fill=C_GREEN, border=C_MAROON, border_pt=2.0, rounded=True, radius=0.06)
    place_icon(s4, icons, 53, 1.35, 5.45, target_h=0.58)  # Magnifier
    add_textbox(
        s4,
        1.35,
        6.20,
        5.40,
        3.60,
        [
            ([("研究主问题", True, False, C_MAROON, 26)], 1.2, 14),
            ([("经历亲子疏离的成年子女如何理解与父母的关系，并在具体处境中选择和调整自己与父母的相处方式？", True, False, C_MAROON, 22)], 1.38, 0),
        ],
    )

    sub_qs = [
        (C_PINK, "子问题一 · 共性原因", "成年子女在长期亲子互动中经历了哪些主要困扰，促使他们产生并维持疏远意愿？"),
        (C_BLUE, "子问题二 · 距离与体验", "在怎样的现实条件与契机下调整联系状态，如何把控日常距离，心理体验有何变化？"),
        (C_CREAM, "子问题三 · 关系导向", "如何理解亲缘界限与责任、定位自身角色与情感期待，如何看待冲突缓和可能？"),
    ]
    for i, (tag_c, stitle, sq) in enumerate(sub_qs):
        sy = 5.05 + i * 1.78
        add_card(s4, 7.55, sy, 11.50, 1.56, fill=C_WHITE, border=C_MAROON, border_pt=1.75, rounded=True, radius=0.09)
        add_card(s4, 7.75, sy + 0.22, 3.05, 1.12, fill=tag_c, border=C_MAROON, border_pt=1.25, rounded=True, radius=0.14)
        add_textbox(s4, 7.80, sy + 0.22, 2.95, 1.12, [[(stitle, True, False, C_MAROON, 19)]], align=PP_ALIGN.CENTER, v_anchor=MSO_ANCHOR.MIDDLE, space_after=0)
        add_textbox(s4, 11.02, sy + 0.16, 7.80, 1.24, [[(sq, False, False, C_MAROON, 18.5)]], v_anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.28, space_after=0)
    add_footer(s4, 4)

    # =========================================================================
    # P5：前期问卷筛查与目的性抽样（套用模板 P3 双图卡 + 高清晰环形图）
    # =========================================================================
    s5 = prs.slides.add_slide(blank_layout)
    set_bg_iceblue(s5)
    add_header(s5, "问卷初筛与目的性抽样", "匿名招募避免污名化标签（Blake, 2017; Scharp, 2019）", tag="对象选取")

    # 左卡：n=31 分布环形图
    add_topped_card(s5, 0.95, 2.20, 8.75, 8.05, 0.78, C_MAROON, "(01) 前期筛查问卷分布（n = 31）", title_color=C_WHITE, title_size=22)
    s5.shapes.add_picture(str(DONUT_PNG), Inches(2.55), Inches(3.25), width=Inches(5.55))
    # 图例与人口学小注
    lg_items = [
        (C_ORANGE, "低接触 14 人（45.2%）"),
        (C_BLUE, "重联 10 人（32.3%）"),
        (C_GREEN, "断联 7 人（22.6%）"),
    ]
    for li, (lc, lt) in enumerate(lg_items):
        lx = 1.25 + li * 2.78
        add_card(s5, lx, 8.58, 0.24, 0.24, fill=lc, border=C_MAROON, border_pt=1.0, rounded=False)
        add_textbox(s5, lx + 0.30, 8.50, 2.45, 0.40, [[(lt, True, False, C_MAROON, 14)]], v_anchor=MSO_ANCHOR.MIDDLE, space_after=0)
    add_textbox(
        s5,
        1.35,
        9.10,
        8.00,
        0.95,
        [[("• 年龄与性别：18–34 岁占 96.8%（女 17 人、男 14 人）\n• 关系对象与意愿：51.6% 涉及父母双方；29 人明确愿意受访", False, False, C_ROSE, 16.5)]],
        line_spacing=1.35,
    )

    # 右卡：目的性抽样三条对照标准
    add_topped_card(s5, 10.25, 2.20, 8.80, 8.05, 0.78, C_ORANGE, "(02) 目的性抽样选取 4 位受访者", title_color=C_WHITE, title_size=22)
    crit = [
        (C_BLUE, "标准一：完整覆盖三类联系状态", "纳入低接触（A01）、断联（B04）与重联（C01、C06），涵盖三类核心经历。"),
        (C_PINK, "标准二：重联组内的相反对照", "同属重联组，纳入期待继续改善的 C01 与希望减少交流的 C06 形成对照。"),
        (C_GREEN, "标准三：兼顾人生阶段与家庭结构", "覆盖在校本科生、初入职场与 30 岁群体，以及独生、多子女与离异重组家庭。"),
    ]
    for ci, (cc, ch, cd) in enumerate(crit):
        cy = 3.35 + ci * 2.15
        add_card(s5, 10.65, cy, 8.00, 1.85, fill=C_CREAM, border=C_MAROON, border_pt=1.5, rounded=True, radius=0.08)
        add_card(s5, 10.65, cy, 0.22, 1.85, fill=cc, border=C_MAROON, border_pt=1.5, rounded=False)
        add_textbox(
            s5,
            11.05,
            cy + 0.16,
            7.40,
            1.52,
            [
                ([(ch, True, False, C_MAROON, 21)], 1.2, 8),
                ([(cd, False, False, C_MAROON, 17.5)], 1.30, 0),
            ],
            v_anchor=MSO_ANCHOR.MIDDLE,
        )
    add_footer(s5, 5)

    # =========================================================================
    # P6：四位受访者档案与经历梗概（表 2 + 梗概合一，杜绝后文再重复讲简历）
    # =========================================================================
    s6 = prs.slides.add_slide(blank_layout)
    set_bg_iceblue(s6)
    add_header(s6, "四位受访者概况与经历脉络", "集中交代家庭结构与演变时间线，聚焦核实后的处境", tag="受访者档案")

    cases = [
        (C_BLUE, "A01", "低接触（1–3 年）", "女 · 18–24 岁 · 在读本科住校 · 独生女",
         "小学父母曾因学籍闹离婚且常年轮流离家；中学向父母倾诉仅遭成绩追问；大学住校后压缩至 ≤ 1 次/月例行领生活费与返家。"),
        (C_PINK, "B04", "当前断联（逾 1 年）", "女 · 30 岁 · 线上国外硕士刚毕业 · 离异重组",
         "由姥姥与第一任继父抚养；生父大四拉黑断联至今；生母高考施压指定工科专业，2025 年争执拉黑后彻底断联，仍亲近姥姥与继父。"),
        (C_GREEN, "C01", "断联后重联（约 3 年）", "男 · 30 岁 · 钢厂职工 · 独立外住",
         "高中起父控外出、电话催归；工作后借朋友租房搬离并与父断联 1.5 年（一直联母）；父急病探视后发微信破冰，双向磨合重联。"),
        (C_ORANGE, "C06", "断联后重联（半年–1 年）", "女 · 18–24 岁 · 已工作独立 · 有一兄长",
         "父母偏爱哥哥且轻视女儿；与父亲曾 1–3 年无实际交流，学生期基础费用未断；因哥哥不管家事、老人看病无助而恢复事务协助，问卷欲再减联。"),
    ]
    for idx, (col, code, status, meta, bio) in enumerate(cases):
        ci = idx % 2
        ri = idx // 2
        cx = 0.95 + ci * 9.25
        cy = 2.20 + ri * 4.10
        add_card(s6, cx, cy, 8.85, 3.80, fill=C_WHITE, border=C_MAROON, border_pt=1.75, rounded=True, radius=0.06)
        # 左侧竖向色带徽章
        add_card(s6, cx + 0.25, cy + 0.25, 1.35, 0.72, fill=col, border=C_MAROON, border_pt=1.5, rounded=True, radius=0.18)
        add_textbox(s6, cx + 0.25, cy + 0.25, 1.35, 0.72, [[(code, True, False, C_MAROON, 26)]], align=PP_ALIGN.CENTER, v_anchor=MSO_ANCHOR.MIDDLE, space_after=0)
        add_textbox(
            s6,
            cx + 1.80,
            cy + 0.22,
            6.10,
            0.85,
            [
                ([(status, True, False, C_MAROON, 22)], 1.15, 2),
                ([(meta, False, False, C_ROSE, 16.5)], 1.15, 0),
            ],
        )
        place_icon(s6, icons, 42, cx + 8.05, cy + 0.28, target_h=0.52)  # Person icon
        # 分隔线
        add_card(s6, cx + 0.25, cy + 1.18, 8.35, 0.02, fill=C_ROSE, border=None, border_pt=0, rounded=False)
        add_textbox(s6, cx + 0.28, cy + 1.35, 8.30, 2.25, [[(bio, False, False, C_MAROON, 19)]], line_spacing=1.36, v_anchor=MSO_ANCHOR.TOP)
    add_footer(s6, 6)

    # =========================================================================
    # P7：访谈实施与双路径分析设计（套用模板 P8 三阶梯折线图！仅讲分工，不剧透）
    # =========================================================================
    s7 = prs.slides.add_slide(blank_layout)
    set_bg_iceblue(s7)
    add_textbox(s7, 0.95, 7.60, 10.6, 2.35, [
        ([("资料收集与", True, False, C_MAROON, 50)], 1.15, 4),
        ([("IPA → RTA 双路径设计", True, False, C_MAROON, 50)], 1.15, 10),
        ([("避免无序混用（Braun & Clarke, 2021），由两位研究者独立讨论并完成反思性判断", False, False, C_ROSE, 19)], 1.25, 0),
    ])

    # 折线连接器（完全参考模板 P8 样式）
    # Card 1: (0.95, 0.95, 5.75 x 3.65) -> bottom center x=3.82, y=4.60
    # Card 2: (7.10, 3.30, 5.75 x 3.65) -> left edge x=7.10, y=5.12; bottom center x=9.97, y=6.95
    # Card 3: (13.25, 6.20, 5.80 x 3.75) -> left edge x=13.25, y=8.08
    add_card(s7, 3.82, 4.60, 0.03, 0.54, fill=C_MAROON, border=None, border_pt=0, rounded=False)
    add_card(s7, 3.82, 5.12, 3.28, 0.03, fill=C_MAROON, border=None, border_pt=0, rounded=False)
    add_card(s7, 9.97, 6.95, 0.03, 1.15, fill=C_MAROON, border=None, border_pt=0, rounded=False)
    add_card(s7, 9.97, 8.08, 3.28, 0.03, fill=C_MAROON, border=None, border_pt=0, rounded=False)

    steps_p7 = [
        (0.95, 0.95, 5.75, 3.65, C_WHITE, "(01)", "半结构化访谈与补充",
         "• 4 场语音访谈（24–60 分钟）+ C06 微信文字补充\n• 知情同意、可随时跳过，按 B04 要求脱敏“工科专业”", 54),
        (7.10, 3.30, 5.75, 3.65, C_GREEN, "(02)", "IPA 逐案精读（理清脉络）",
         "• 描述 – 语言 – 概念三层探索性注释\n• 理清生父/继父称谓、时间线及同一人矛盾感受（Smith et al., 2009）", 53),
        (13.25, 6.20, 5.80, 3.75, C_WHITE, "(03)", "RTA 跨案编码（共性差异）",
         "• 打破单案边界归并语义与潜在意义\n• 双人交叉复核候选主题，凝练三层递进主线（Braun & Clarke, 2021）", 60),
    ]
    for sx, sy, sw, sh, scol, snum, stitle, sbody, ic in steps_p7:
        add_textbox(s7, sx, sy - 0.44, 1.0, 0.38, [[(snum, True, False, C_ORANGE, 18)]], space_after=0)
        add_card(s7, sx, sy, sw, sh, fill=scol, border=C_MAROON, border_pt=1.75, rounded=True, radius=0.07)
        place_icon(s7, icons, ic, sx + sw - 0.85, sy + 0.28, target_h=0.50)
        add_textbox(
            s7,
            sx + 0.28,
            sy + 0.30,
            sw - 1.15,
            0.70,
            [[(stitle, True, False, C_MAROON, 23)]],
            v_anchor=MSO_ANCHOR.MIDDLE,
            space_after=0,
        )
        add_textbox(
            s7,
            sx + 0.28,
            sy + 1.12,
            sw - 0.56,
            sh - 1.32,
            [[(sbody, False, False, C_MAROON, 18)]],
            line_spacing=1.35,
        )
    add_footer(s7, 7)

    # =========================================================================
    # P8：主题一 · 疏离：控制欲与情感支持缺失
    # =========================================================================
    s8 = prs.slides.add_slide(blank_layout)
    set_bg_iceblue(s8)
    add_header(s8, "疏离：控制欲与情感支持缺失", "困扰均非源于物质匮乏，而是青少年延续至成年期的两类互动损耗", tag="主题一")

    # 左卡：单向干预（带独立安全标题条 + 引文 + 细读）
    add_topped_card(s8, 0.95, 2.20, 8.80, 6.70, 0.76, C_MAROON, "（一）持续的单向干预与受控体验", title_color=C_WHITE, title_size=22)
    add_textbox(
        s8,
        1.25,
        3.15,
        8.20,
        2.35,
        [
            ([("• 日常管控：", True, False, C_MAROON, 18.5), ("C01 工作后仍遭父亲九点来电催归；C06 经济独立后租房旅行仍被批判甚至锁在家中", False, False, C_MAROON, 18.5)], 1.30, 8),
            ([("• 人生主导：", True, False, C_MAROON, 18.5), ("B04 高考志愿被生母以断供学费指定；A01 已有规划仍被迫同时考公考研实习", False, False, C_MAROON, 18.5)], 1.30, 0),
        ],
    )
    add_card(s8, 1.25, 5.55, 8.20, 1.85, fill=C_CREAM, border=C_ROSE, border_pt=1.25, rounded=True, radius=0.06)
    add_textbox(
        s8,
        1.45,
        5.65,
        7.80,
        1.65,
        [[("“他就不会听你去说这些事儿……他就是不让你去辩解，然后不让你去说些你的道理……也感觉很压抑吧。”（C01）", False, False, C_MAROON, 17.5)]],
        v_anchor=MSO_ANCHOR.MIDDLE,
        line_spacing=1.32,
    )
    add_textbox(
        s8,
        1.25,
        7.58,
        8.20,
        1.10,
        [[("互动核心：", True, False, C_ORANGE, 18), ("权力不对等下独立意愿反复不被尊重，解释无效后只得以减少接触自保。", False, False, C_MAROON, 18)]],
        v_anchor=MSO_ANCHOR.MIDDLE,
        line_spacing=1.28,
    )

    # 右卡：情感支持缺失（重点呈现 A01、C06、B04，不硬塞 C01 凑对仗）
    add_topped_card(s8, 10.25, 2.20, 8.80, 6.70, 0.76, C_PINK, "（二）情感支持缺失下的否定与冷淡回应", title_color=C_MAROON, title_size=22)
    add_textbox(
        s8,
        10.55,
        3.15,
        8.20,
        2.35,
        [
            ([("• 求助与尽孝受挫：", True, False, C_MAROON, 18.5), ("A01 压力下倾诉只遭成绩追问；C06 自费带父母体检添置家用反被骂“浪费钱”", False, False, C_MAROON, 18.5)], 1.30, 8),
            ([("• 养育缺席与迁怒：", True, False, C_MAROON, 18.5), ("B04 生母常吵架后带气回娘家，幼时讨好无效、青春期看淡至害怕母亲回家", False, False, C_MAROON, 18.5)], 1.30, 0),
        ],
    )
    add_card(s8, 10.55, 5.55, 8.20, 1.85, fill=C_CREAM, border=C_ROSE, border_pt=1.25, rounded=True, radius=0.06)
    add_textbox(
        s8,
        10.75,
        5.65,
        7.80,
        1.65,
        [[("“在初高中的时候可能就是学习压力比较大，但是向他们倾诉的时候只会得到关于学业上的询问。对我来说是一种压力吧。”（A01）", False, False, C_MAROON, 17.5)]],
        v_anchor=MSO_ANCHOR.MIDDLE,
        line_spacing=1.32,
    )
    add_textbox(
        s8,
        10.55,
        7.58,
        8.20,
        1.10,
        [[("互动核心：", True, False, C_ORANGE, 18), ("以物质供给代替情感倾听，使靠近家庭反而成为二次消耗与紧张来源。", False, False, C_MAROON, 18)]],
        v_anchor=MSO_ANCHOR.MIDDLE,
        line_spacing=1.28,
    )

    # 底部总结条
    add_card(s8, 0.95, 9.25, 18.10, 0.90, fill=C_GREEN, border=C_MAROON, border_pt=1.75, rounded=True, radius=0.16)
    add_textbox(s8, 1.25, 9.25, 17.50, 0.90, [[("经济宽裕并不等同于支持到位——自主空间受限与情感回应落空，共同催生了拉开距离的意愿。", True, False, C_MAROON, 21)]], align=PP_ALIGN.CENTER, v_anchor=MSO_ANCHOR.MIDDLE, space_after=0)
    add_footer(s8, 8)

    # =========================================================================
    # P9：主题二前半 · 现实条件约束与有选择的距离把控
    # =========================================================================
    s9 = prs.slides.add_slide(blank_layout)
    set_bg_iceblue(s9)
    add_header(s9, "现实约束与距离把控方式", "并非在亲近与彻底断绝间二选一，而是在可承受范围内设立边界", tag="主题二 · 策略")

    # 上方双条件横卡（现实制约 vs 转折契机）
    add_card(s9, 0.95, 2.20, 8.80, 2.15, fill=C_WHITE, border=C_MAROON, border_pt=1.75, rounded=True, radius=0.07)
    place_icon(s9, icons, 51, 1.25, 2.45, target_h=0.52)  # House
    add_textbox(
        s9,
        1.95,
        2.35,
        7.55,
        1.85,
        [
            ([("现实条件制约：经济自给 + 独立住处", True, False, C_MAROON, 21)], 1.2, 6),
            ([("C01 借朋友租房搬离、B04 经济独立且借住继父家；A01 靠生活费借住校压缩接触", False, False, C_MAROON, 17.5)], 1.28, 0),
        ],
        v_anchor=MSO_ANCHOR.MIDDLE,
    )

    add_card(s9, 10.25, 2.20, 8.80, 2.15, fill=C_WHITE, border=C_MAROON, border_pt=1.75, rounded=True, radius=0.07)
    place_icon(s9, icons, 38, 10.55, 2.45, target_h=0.52)  # Clock
    add_textbox(
        s9,
        11.25,
        2.35,
        7.55,
        1.85,
        [
            ([("关系转折契机：父母先行拉黑 / 突发照料", True, False, C_MAROON, 21)], 1.2, 6),
            ([("B04 在生父、生母拉黑后顺势断联；C01 因父急病、C06 因老人办事无助触发重联", False, False, C_MAROON, 17.5)], 1.28, 0),
        ],
        v_anchor=MSO_ANCHOR.MIDDLE,
    )

    # 下方 3 列：有选择的距离把控策略
    strats = [
        (C_PINK, "1. 区分亲属对象", 42, "将高压父母与支持性家人分开",
         "• C01：断父期间始终与母亲微信联系\n• B04：断生母及大姨，保留与姥姥和第一任继父往来"),
        (C_ORANGE, "2. 调节接触时空", 57, "借空间分居与时间错峰降温",
         "• C01：分开居住，仅节假日团聚、平时短视频分享日常\n• B04：避开春节错峰返乡，借住继父家避开生母"),
        (C_GREEN, "3. 限制沟通议题", 50, "锁定必要事务，关闭私生活通道",
         "• A01：只谈生活费与“吃饭吃什么”，其余沉默\n• C06：只做“事与事”就医协调，追问私事即回避"),
    ]
    for si, (sc, st, ic, ssub, sdesc) in enumerate(strats):
        sx = 0.95 + si * 6.15
        add_topped_card(s9, sx, 4.70, 5.80, 5.50, 0.78, sc, st, title_color=C_MAROON, title_size=22)
        place_icon(s9, icons, ic, sx + 2.55, 5.75, target_h=0.62)
        add_textbox(
            s9,
            sx + 0.30,
            6.55,
            5.20,
            3.35,
            [
                ([(ssub, True, False, C_ROSE, 19)], 1.2, 12),
                ([(sdesc, False, False, C_MAROON, 18.5)], 1.38, 0),
            ],
        )
    add_footer(s9, 9)

    # =========================================================================
    # P10：主题二后半 · 心理体验的共同起点与后续差异
    # =========================================================================
    s10 = prs.slides.add_slide(blank_layout)
    set_bg_iceblue(s10)
    add_header(s10, "距离调整中的心理体验变化", "脱离高压互动之初普遍轻松，后续在四类处境中明显分化", tag="主题二 · 体验")

    add_card(s10, 0.95, 2.20, 18.10, 0.92, fill=C_ORANGE, border=C_MAROON, border_pt=1.75, rounded=True, radius=0.16)
    add_textbox(s10, 1.25, 2.20, 17.50, 0.92, [[("共同起点：住校、搬离家庭或停止直接交流之初，四位受访者均体验到明显轻松与释压", True, False, C_WHITE, 22)]], align=PP_ALIGN.CENTER, v_anchor=MSO_ANCHOR.MIDDLE, space_after=0)

    exps = [
        (C_GREEN, "B04 · 持续自在舒展", "彻底断联 + 无经济依赖",
         "免除争吵指责后状态松弛，将精力投入备考博士与个人亲密关系，整体自在愉悦。"),
        (C_BLUE, "C01 · 磨合后趋于平和", "分居重联 + 双向收敛",
         "搬出后因母关心而想家，熬过重联初期字斟句酌的谨慎期，步入自然安稳状态。"),
        (C_PINK, "A01 · 周期性压抑无奈", "校内自在 vs 返家紧绷",
         "日常住校舒适，但每月返家前像经历“体测”般高压，同时对关系疏远感到无奈。"),
    ]
    for ei, (ec, et, esub, edesc) in enumerate(exps):
        ex = 0.95 + ei * 4.25
        add_topped_card(s10, ex, 3.45, 3.95, 6.75, 0.78, ec, et, title_color=C_MAROON, title_size=20)
        add_textbox(
            s10,
            ex + 0.24,
            4.55,
            3.47,
            5.20,
            [
                ([(esub, True, False, C_ROSE, 18.5)], 1.25, 16),
                ([(edesc, False, False, C_MAROON, 19)], 1.40, 0),
            ],
        )

    # 第 4 栏加宽为 C06“内疚与消耗微循环”重点剖析卡 + 真实原话
    add_topped_card(s10, 13.70, 3.45, 5.35, 6.75, 0.78, C_MAROON, "C06 · 反复内疚与消耗", title_color=C_WHITE, title_size=20)
    cyc = ["减联获得轻松", "↓", "怜老对照产生内疚", "↓", "主动关心协助", "↓", "屡遭挑剔想再减联"]
    add_card(s10, 14.00, 4.45, 4.75, 3.25, fill=C_CREAM, border=C_MAROON, border_pt=1.5, rounded=True, radius=0.08)
    add_textbox(
        s10,
        14.15,
        4.55,
        4.45,
        3.05,
        [[(ln, (ln != "↓"), False, C_ORANGE if ln == "↓" else C_MAROON, 17 if ln != "↓" else 15)] for ln in cyc],
        align=PP_ALIGN.CENTER,
        v_anchor=MSO_ANCHOR.MIDDLE,
        line_spacing=1.08,
        space_after=1,
    )
    add_textbox(
        s10,
        14.00,
        7.88,
        4.75,
        2.10,
        [[("“会很轻松啊……但还是有点愧疚，每次这种愧疚，你去关心一下之后又会被打破。”（C06）", False, False, C_MAROON, 17)]],
        v_anchor=MSO_ANCHOR.MIDDLE,
        line_spacing=1.32,
    )
    add_footer(s10, 10)

    # =========================================================================
    # P11：主题三前半 · 亲缘界限与家庭情感归属（深度认知剖析）
    # =========================================================================
    s11 = prs.slides.add_slide(blank_layout)
    set_bg_iceblue(s11)
    add_header(s11, "亲缘界限与情感期待分化", "从表面行为策略转向认知层面，理解四人为何形成不同关系取向", tag="主题三 · 认知")

    # 左：亲缘界限与孝道责任
    add_topped_card(s11, 0.95, 2.20, 8.80, 8.05, 0.76, C_GREEN, "（一）对血缘责任界限的两类认知", title_color=C_MAROON, title_size=22)
    add_textbox(
        s11,
        1.25,
        3.15,
        8.20,
        3.40,
        [
            ([("1. 认同传统子女责任（内部范围有别）", True, False, C_MAROON, 20)], 1.2, 6),
            ([("• C01 视血缘为互相关心根基；A01 限定在经济赡养底线；\n• C06 内化“正常子女”标准，受比较与亲戚舆论触发自责。", False, False, C_MAROON, 18)], 1.32, 12),
            ([("2. 将血缘身份与尊重情感分开（B04）", True, False, C_MAROON, 20)], 1.2, 6),
            ([("得知无血缘继父为保护她拒生二胎、生母却闹离婚，打破血缘预设：", False, False, C_MAROON, 18)], 1.25, 0),
        ],
    )
    add_card(s11, 1.25, 6.90, 8.20, 3.05, fill=C_CREAM, border=C_ROSE, border_pt=1.25, rounded=True, radius=0.06)
    add_textbox(
        s11,
        1.45,
        7.00,
        7.80,
        2.85,
        [[("“他是我的继父，他都知道对我没有任何好处……我那个时候才发现不是这样的，不是说我妈就会要爱我，因为她跟我有血缘关系，所以她就会比别人更爱的。”（B04）", False, False, C_MAROON, 17.5)]],
        v_anchor=MSO_ANCHOR.MIDDLE,
        line_spacing=1.32,
    )

    # 右：家庭格局中的自我定位与情感期待
    add_topped_card(s11, 10.25, 2.20, 8.80, 8.05, 0.76, C_BLUE, "（二）家庭支持格局与情感期待安放", title_color=C_MAROON, title_size=22)
    add_textbox(
        s11,
        10.55,
        3.15,
        8.20,
        3.40,
        [
            ([("1. 归属已安稳，不再向冲突方索求认可", True, False, C_MAROON, 20)], 1.2, 6),
            ([("• B04 从姥姥、早年父爱及第一任继父处获得充分温暖，期望归零；\n• C01 体谅居中的母亲，仅保留适度分居的平和期待。", False, False, C_MAROON, 18)], 1.32, 12),
            ([("2. 缺少替代性长辈支持，仍存期盼或防备", True, False, C_MAROON, 20)], 1.2, 6),
            ([("• C06 羡慕父母对哥哥的偏爱；A01 仍盼港湾但担忧新控制而退守经济底线：", False, False, C_MAROON, 18)], 1.25, 0),
        ],
    )
    add_card(s11, 10.55, 6.90, 8.20, 3.05, fill=C_CREAM, border=C_ROSE, border_pt=1.25, rounded=True, radius=0.06)
    add_textbox(
        s11,
        10.75,
        7.00,
        7.80,
        2.85,
        [[("“如果你让我进行经济上的支持……分一半也好，分一大半也好，经济上是没有问题的。但是情感上的那我只能远走高飞了。”（A01）", False, False, C_MAROON, 17.5)]],
        v_anchor=MSO_ANCHOR.MIDDLE,
        line_spacing=1.32,
    )
    add_footer(s11, 11)

    # =========================================================================
    # P12：主题三后半 · 双向冲突缓和与四例全景对比
    # =========================================================================
    s12 = prs.slides.add_slide(blank_layout)
    set_bg_iceblue(s12)
    add_header(s12, "双向冲突缓和与四例全景对比", "关系走向平稳既看父母改变，也包含子女视角与表达调整", tag="主题三 · 整合")

    # 上半左右对比：C01 双向改变 vs 三例未缓和
    add_card(s12, 0.95, 2.20, 8.80, 2.85, fill=C_GREEN, border=C_MAROON, border_pt=1.75, rounded=True, radius=0.07)
    add_textbox(
        s12,
        1.25,
        2.35,
        8.20,
        2.55,
        [
            ([("C01 走向平稳：父子双向调整缓和冲突", True, False, C_MAROON, 21)], 1.2, 8),
            ([("• 父亲改变：搬离后收敛强硬指令，听完说话、不强求认同；\n• 儿子调整：褪去冲动语气，心平气和沟通并换位理解父亲严厉。", False, False, C_MAROON, 17.5)], 1.32, 0),
        ],
        v_anchor=MSO_ANCHOR.MIDDLE,
    )

    add_card(s12, 10.25, 2.20, 8.80, 2.85, fill=C_WHITE, border=C_MAROON, border_pt=1.75, rounded=True, radius=0.07)
    add_textbox(
        s12,
        10.55,
        2.35,
        8.20,
        2.55,
        [
            ([("A01 / C06 / B04：核心观念冲突未见松动", True, False, C_MAROON, 21)], 1.2, 8),
            ([("• A01 父母缺乏改变经验；C06 父母节俭观与重男轻女倾向犹在；\n• B04 以继父“不支持考博但考上高兴、没考上亦好事”的尊重态度对照生母，决定维持断联。", False, False, C_MAROON, 17.5)], 1.32, 0),
        ],
        v_anchor=MSO_ANCHOR.MIDDLE,
    )

    # 下半：4×5 清晰全景汇总表（原生 PowerPoint 表格，三线配色一致）
    tbl_shape = s12.shapes.add_table(5, 5, Inches(0.95), Inches(5.38), Inches(18.10), Inches(4.85))
    tbl = tbl_shape.table
    col_ws = [1.80, 4.10, 4.20, 4.00, 4.00]
    for ci, cw in enumerate(col_ws):
        tbl.columns[ci].width = Inches(cw)

    rows_data = [
        ["受访者", "亲缘责任界限", "替代支持与情感期待", "双方观念冲突变化", "长期相处取向"],
        ["A01", "认可子女结构义务，但严格限于经济赡养", "亲属整体疏淡，仍盼温暖但防备控制", "父母沟通惯性未松动", "低接触情感退守"],
        ["B04", "血缘名分与相互尊重分开，不觉愧疚", "姥姥、早年父爱与继父提供充足关怀", "对照继父包容，判定生母难改", "平静维持彻底断联"],
        ["C01", "看重血缘亲情纽带与母子互助", "体谅居中母亲，期待适度平和", "父收敛强硬、子平稳表达（缓和）", "分居节假日渐进重联"],
        ["C06", "高度内化传统孝道，易自责内疚", "无替代支持，仍羡慕偏爱盼被善待", "虽仅谈具体事，挑剔仍未退场", "事务性重联，欲再减联"],
    ]
    for ri, rdata in enumerate(rows_data):
        for ci, val in enumerate(rdata):
            cell = tbl.cell(ri, ci)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.14)
            cell.margin_right = Inches(0.14)
            cell.margin_top = Inches(0.08)
            cell.margin_bottom = Inches(0.08)
            cell.fill.solid()
            if ri == 0:
                cell.fill.fore_color.rgb = C_MAROON
            elif ci == 4:
                cell.fill.fore_color.rgb = C_GREEN if ri in (2, 3) else C_CREAM
            else:
                cell.fill.fore_color.rgb = C_WHITE if ri % 2 == 1 else RGBColor(0xF6, 0xFB, 0xFB)
            tf_c = cell.text_frame
            tf_c.word_wrap = True
            add_paragraphs(
                tf_c,
                [[(val, (ri == 0 or ci == 0 or ci == 4), False, C_WHITE if ri == 0 else C_MAROON, 17 if ri > 0 else 18)]],
                align=PP_ALIGN.CENTER if (ri == 0 or ci == 0) else PP_ALIGN.LEFT,
                space_after=0,
                line_spacing=1.2,
            )
    add_footer(s12, 12)

    # =========================================================================
    # P13：综合讨论（套用模板 P9：左三卡与理论对话 + 右大标题与核心学术贡献）
    # =========================================================================
    s13 = prs.slides.add_slide(blank_layout)
    set_bg_iceblue(s13)
    add_textbox(s13, 12.15, 1.05, 6.8, 1.85, [[("综合讨论：", True, False, C_MAROON, 50)], [("与现有理论对话", True, False, C_MAROON, 50)]], line_spacing=1.18, space_after=0)
    add_textbox(s13, 12.15, 3.05, 6.8, 0.90, [[("把四例微观看法放回家庭心理学研究框架", False, False, C_ROSE, 21)]], line_spacing=1.28, space_after=0)

    add_card(s13, 12.15, 4.35, 6.8, 5.50, fill=C_GREEN, border=C_MAROON, border_pt=2.0, rounded=False)
    place_icon(s13, icons, 36, 12.60, 4.75, target_h=0.58)  # Lightbulb
    add_textbox(
        s13,
        12.55,
        5.55,
        6.0,
        3.95,
        [
            ([("本土情境的三点理论启示", True, False, C_MAROON, 25)], 1.2, 14),
            ([("1. 物质功能往来可掩盖情感与规范冲突；", False, False, C_MAROON, 19.5)], 1.32, 10),
            ([("2. 重联并非终点，评估须看日常互动模式；", False, False, C_MAROON, 19.5)], 1.32, 10),
            ([("3. 祖辈、继父的支持对二元研究形成补充。", True, False, C_MAROON, 19.5)], 1.32, 0),
        ],
    )

    disc_cards = [
        ("(01)", "代际团结维度错位", "Agllias (2016); Bengtson & Roberts (1991); Song & Sun (2026)",
         "功能（经济/事务）联结无法替代情感支持；规范与消费观念分歧常使尽孝变成摩擦。"),
        ("(02)", "距离化约束与“重联 ≠ 修复”", "Blake (2017); Scharp (2019); Gilligan et al. (2022); Reczek et al. (2023)",
         "微观三条件（经济、住处、同胞分担）制约距离上限；C01 与 C06 印证照料责任驱动型重联不消解既有紧张。"),
        ("(03)", "孝道协商与扩展家庭支持", "Liu (2008); Agllias (2018); Agllias (2016)",
         "独生与多子女家庭呈现不同孝道压力；B04 证明祖辈及非血缘继父母的情感承接能替代核心父母满足安全归属。"),
    ]
    for i, (num, h, cites, desc) in enumerate(disc_cards):
        cy = 1.05 + i * 3.10
        add_textbox(s13, 0.95, cy - 0.42, 1.0, 0.38, [[(num, True, False, C_ORANGE, 18)]], space_after=0)
        add_card(s13, 0.95, cy, 10.55, 2.52, fill=C_WHITE, border=C_MAROON, border_pt=1.75, rounded=True, radius=0.07)
        add_textbox(
            s13,
            1.28,
            cy + 0.18,
            9.9,
            2.15,
            [
                ([(h, True, False, C_MAROON, 23)], 1.2, 4),
                ([(cites, False, True, C_ROSE, 15)], 1.15, 8),
                ([(desc, False, False, C_MAROON, 18.5)], 1.28, 0),
            ],
        )
    add_footer(s13, 13)

    # =========================================================================
    # P14：研究结论与研究局限（归属研究本身，对应报告 2.4）
    # =========================================================================
    s14 = prs.slides.add_slide(blank_layout)
    set_bg_iceblue(s14)
    add_header(s14, "研究结论与研究局限", "严谨界定 4 例质性探索的研究发现边界", tag="研究收束")

    # 左侧大卡：研究结论
    add_topped_card(s14, 0.95, 2.20, 10.45, 8.05, 0.78, C_GREEN, "研究结论（直接回应主问题）", title_color=C_MAROON, title_size=23)
    concl_items = [
        ("1. 疏离根源与主动调适", "亲子疏离源于长期延续的单向控制与情感支持缺失；子女并非被动逃避，而是在经济、居住与照料约束下主动区分对象、调节频率、限定话题以守护个人边界。"),
        ("2. 接触频次不决定安稳", "停留在形式上的联系多寡或是否重联，不能直接代表关系修复；离开高压互动初期均感轻松，长期体验取决于实际互动质量。"),
        ("3. 关系导向的三重关联", "对血缘责任界限的理解、家庭内其他支持性长辈的存在，以及亲子双方观念与沟通冲突能否双向缓和，共同关联着长期相处取向。"),
    ]
    for ci, (ch, cd) in enumerate(concl_items):
        cy = 3.28 + ci * 2.22
        add_card(s14, 1.35, cy, 9.65, 1.95, fill=C_CREAM, border=C_MAROON, border_pt=1.25, rounded=True, radius=0.07)
        add_textbox(
            s14,
            1.65,
            cy + 0.15,
            9.05,
            1.65,
            [
                ([(ch, True, False, C_MAROON, 20.5)], 1.2, 6),
                ([(cd, False, False, C_MAROON, 17.5)], 1.30, 0),
            ],
            v_anchor=MSO_ANCHOR.MIDDLE,
        )

    # 右侧 3 张小卡：研究局限
    add_topped_card(s14, 11.85, 2.20, 7.20, 8.05, 0.78, C_PINK, "研究局限与未来方向", title_color=C_MAROON, title_size=23)
    lims = [
        ("1. 单方视角边界 (Carr et al., 2015)", "仅采集子女一方叙述，涉及父母意图与偏心的解释均属主观体验，不能等同亲代真实想法。"),
        ("2. 样本规模与年龄局限", "4 例均为 18–30 岁在读或青年群体，未触及已婚育或父母高龄失能阶段，属于探索性分析而非因果推论。"),
        ("3. 横断面回溯时间限制", "过往回忆易受当前关系影响，未来可在严格保密下纳入双边视角与纵向追踪 (Gilligan et al., 2022)。"),
    ]
    for li, (lh, ld) in enumerate(lims):
        ly = 3.28 + li * 2.22
        add_card(s14, 12.20, ly, 6.50, 1.95, fill=C_WHITE, border=C_MAROON, border_pt=1.25, rounded=True, radius=0.07)
        add_textbox(
            s14,
            12.45,
            ly + 0.14,
            6.00,
            1.68,
            [
                ([(lh, True, False, C_MAROON, 19.5)], 1.2, 6),
                ([(ld, False, False, C_MAROON, 17)], 1.28, 0),
            ],
            v_anchor=MSO_ANCHOR.MIDDLE,
        )
    add_footer(s14, 14)

    # =========================================================================
    # P15：访谈收获与反思（跳出研究本身，学生视角，含表 3 精华对照）
    # =========================================================================
    s15 = prs.slides.add_slide(blank_layout)
    set_bg_iceblue(s15)
    add_header(s15, "访谈收获与实践反思", "跳出研究结论本身，复盘心理学学生在工具、沟通与思维上的成长", tag="学生反思")

    # 左侧：初筛问卷与真实处境落差（表 3 精华）
    add_topped_card(s15, 0.95, 2.20, 9.20, 8.05, 0.76, C_MAROON, "1. 工具反思：问卷标签与访谈实况的落差", title_color=C_WHITE, title_size=21)
    q_rows = [
        ("A01", "仅选“轻松自在、安心平静”", "校内轻松，返家前高压如体测"),
        ("B04", "“父亲/母亲”选项；断联 1–3 年", "实际养育者（姥姥、继父）未被覆盖"),
        ("C01", "勾选“进一步改善、增加交流”", "实指维持当前分居的温和联系"),
        ("C06", "勾选涉及父亲；重联 6 个月–1 年", "断联期基础费用未断；文字才吐露受控"),
    ]
    for qi, (qc, qold, qnew) in enumerate(q_rows):
        qy = 3.20 + qi * 1.32
        add_card(s15, 1.25, qy, 8.60, 1.15, fill=C_CREAM if qi % 2 == 0 else C_WHITE, border=C_MAROON, border_pt=1.25, rounded=True, radius=0.08)
        add_textbox(s15, 1.40, qy + 0.12, 0.85, 0.90, [[(qc, True, False, C_ORANGE, 20)]], align=PP_ALIGN.CENTER, v_anchor=MSO_ANCHOR.MIDDLE, space_after=0)
        add_textbox(
            s15,
            2.30,
            qy + 0.08,
            7.40,
            1.00,
            [
                ([("问卷：", True, False, C_ROSE, 16), (qold, False, False, C_ROSE, 16)], 1.15, 2),
                ([("访谈：", True, False, C_MAROON, 17), (qnew, True, False, C_MAROON, 17)], 1.15, 0),
            ],
            v_anchor=MSO_ANCHOR.MIDDLE,
        )
    add_textbox(
        s15,
        1.25,
        8.65,
        8.60,
        1.35,
        [[("改进设想：", True, False, C_MAROON, 18), ("增设祖辈与继父母选项；拆分情感沟通与经济往来；问卷仅作招募线索，需靠访谈核实。", False, False, C_MAROON, 17.5)]],
        v_anchor=MSO_ANCHOR.MIDDLE,
        line_spacing=1.28,
    )

    # 右上：访谈沟通分寸与多渠道
    add_topped_card(s15, 10.60, 2.20, 8.45, 3.85, 0.76, C_ORANGE, "2. 访谈沟通：共情与中立追问的分寸", title_color=C_WHITE, title_size=21)
    add_textbox(
        s15,
        10.90,
        3.15,
        7.85,
        2.70,
        [
            ([("• 避免过早贴标签总结：", True, False, C_MAROON, 18.5), ("A01 两次当场纠正访谈员概括，提醒我们放慢归纳节奏并追问原词细节 (DeJonckheere & Vaughn, 2019)。", False, False, C_MAROON, 17.5)], 1.30, 10),
            ([("• 灵活兼顾文字与安全感：", True, False, C_MAROON, 18.5), ("C06 微信补充细节，B04 严守专业脱敏，体现异步文字通道的价值 (Agllias, 2011)。", False, False, C_MAROON, 17.5)], 1.30, 0),
        ],
        v_anchor=MSO_ANCHOR.MIDDLE,
    )

    # 右下：质性思维与对主题的新认识
    add_topped_card(s15, 10.60, 6.35, 8.45, 3.90, 0.76, C_GREEN, "3. 研究训练与对“疏离”观念的刷新", title_color=C_MAROON, title_size=21)
    add_textbox(
        s15,
        10.90,
        7.30,
        7.85,
        2.75,
        [
            ([("• 分析训练：", True, False, C_MAROON, 18.5), ("经历“复述故事 → 术语黑话 → 平实整合”的弯路后，体会到 IPA 理清个案脉络、RTA 跨案比较的分工价值。", False, False, C_MAROON, 17.5)], 1.30, 10),
            ([("• 观念刷新：", True, False, C_MAROON, 18.5), ("放下“重联即成功、断联即失职”的单一预设，学会理解成年子女在具体家庭约束下的边界调适。", False, False, C_MAROON, 17.5)], 1.30, 0),
        ],
        v_anchor=MSO_ANCHOR.MIDDLE,
    )
    add_footer(s15, 15)

    # =========================================================================
    # P16：结语与致谢（套用模板 P11 居中金句风格 + 两只倾斜呼应小卡）
    # =========================================================================
    s16 = prs.slides.add_slide(blank_layout)
    set_bg_iceblue(s16)

    # 左上 & 右下倾斜装饰卡（沿用模板 P11 斜角意象，内嵌线性图标）
    dec1 = add_card(s16, 1.10, 1.10, 2.30, 2.30, fill=C_WHITE, border=C_MAROON, border_pt=2.0, rounded=False)
    dec1.rotation = -8.0
    place_icon(s16, icons, 34, 1.85, 1.88, target_h=0.72)  # Heart

    dec2 = add_card(s16, 16.55, 7.65, 2.30, 2.30, fill=C_GREEN, border=C_MAROON, border_pt=2.0, rounded=False)
    dec2.rotation = 10.0
    place_icon(s16, icons, 54, 17.25, 8.40, target_h=0.75)  # Chat bubble

    add_textbox(
        s16,
        1.90,
        2.75,
        16.20,
        4.20,
        [
            ([("“理解成年亲子关系的距离，", True, False, C_MAROON, 42)], 1.35, 8),
            ([("不是评判谁更孝顺或谁有错，", True, False, C_MAROON, 42)], 1.35, 8),
            ([("而是看见人在具体处境中如何守住边界、安放自己。”", True, False, C_MAROON, 42)], 1.35, 0),
        ],
        align=PP_ALIGN.CENTER,
        v_anchor=MSO_ANCHOR.MIDDLE,
    )

    add_card(s16, 5.55, 7.95, 8.90, 0.90, fill=C_MAROON, border=None, border_pt=0, rounded=True, radius=0.45)
    add_textbox(
        s16,
        5.55,
        7.95,
        8.90,
        0.90,
        [[("感谢各位老师与同学聆听　·　敬请批评指正", True, False, C_WHITE, 23)]],
        align=PP_ALIGN.CENTER,
        v_anchor=MSO_ANCHOR.MIDDLE,
        space_after=0,
    )
    add_footer(s16, 16)

    OUT_DIR.mkdir(parents=True, exist_ok=True)
    prs.save(str(OUT_PPTX))
    print("Saved 16-slide PPTX cleanly ->", OUT_PPTX)


if __name__ == "__main__":
    build_presentation()
