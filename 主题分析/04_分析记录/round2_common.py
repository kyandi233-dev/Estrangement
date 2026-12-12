# -*- coding: utf-8 -*-
"""
第二轮（v2.0）通用工具模块：
1. 解析编号底稿（支持 P 与 W 编号）
2. 检查并拦截第一轮与第二轮禁用的生硬/夸张/贴标签表述与 em dash（—）
3. 基于官方模板生成标准化 IPA / RTA Excel 工作簿（宋体，纯黑细边框）
4. 生成严格满足 U+2013（Times New Roman 四槽显式设置，无 w:hint）、纯黑表格框线与原生 Word 批注的 .docx 文件
"""
import json
import re
import zipfile
from collections import defaultdict
from pathlib import Path

import openpyxl
from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from lxml import etree
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROOT = Path(r"G:\我的云端硬盘\AAAWORK\S-2026-2027-Fall\家庭心理学\访谈作业\主题分析")
IPA_TEMPLATE_XLSX = ROOT / "00_研究说明" / "表格模板" / "IPA标注表.xlsx"
RTA_TEMPLATE_XLSX = ROOT / "00_研究说明" / "表格模板" / "RTA标注表.xlsx"

# 第一轮 + 第二轮全部禁用词（含“机制”“幻想”等，允许在逐字原句/verbatim quote 内出现，禁止出现在分析正文/注释/代码/主题名称中）
BANNED_ANALYTICAL_TERMS = [
    # 第一轮禁词
    "躯体化", "母系纽带", "母系", "父权", "道德驱动", "道德引擎",
    "道德污点", "道德包袱", "道德绑架", "道德审查", "道德指责", "祛魅",
    "伦理与情感抉择", "伦理庇护", "伦理", "羞耻风险", "羞耻", "高压审查",
    "仰赖", "倒逼", "余痕", "空间撤离", "静默划界", "脚手架", "安全岛",
    "废墟", "双声部", "脱嵌", "规训", "情绪劳动", "文化图式", "文化原型",
    "图式", "原型", "破冰台阶", "破冰", "童话归位", "童话", "剧烈",
    "狂喜", "滚烫", "如履薄冰", "战战兢兢",
    # 第二轮批注禁词
    "国内替代依托", "沟通熄火", "根本不是同一套话", "机制",
    "义务账本", "账本", "线性假设", "重联名单", "剩余重量",
    "剩余心理重量", "小圈子眼光", "内部怎么处理这口气",
    "有托底自足观", "自足观", "托举", "推力", "外围亲戚评价",
    "评价失明", "剥去血缘光环", "血缘光环", "顶回",
    "人一直没出过国", "尚未实地出国", "尚未出过国", "未曾出国", "幻想",
]

# 全文件零容忍字符（包括引号/正文/表格中均不应出现的中文一字线）
FORBIDDEN_CHARS = ["\u2014"]  # em dash —


def parse_transcript(path: Path, case_id: str):
    rows = []
    pat = re.compile(rf"^\[({re.escape(case_id)}-[PW]\d{{3}})\]\s+([^:(：]+?)(?:\(([^)]+)\))?[:：]\s*(.*)$")
    for line in path.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line:
            continue
        m = pat.match(line)
        if not m:
            raise ValueError(f"无法解析底稿行: {line}")
        pid, speaker, ts, content = m.groups()
        rows.append({
            "pid": pid,
            "speaker": speaker.strip(),
            "ts": (ts or "").strip(),
            "content": content,
            "full": line,
        })
    return rows


def check_text_clean(text: str, label: str, allow_huanxiang_in_quotes: bool = False):
    for ch in FORBIDDEN_CHARS:
        if ch in text:
            raise AssertionError(f"[{label}] 发现禁用破折号 U+2014 (—)")
    cleaned = text
    if allow_huanxiang_in_quotes:
        # 移除“我可能还是会幻想”这类原话引文后再查，避免正文误用
        cleaned = re.sub(r"“[^”\n]*幻想[^”\n]*”", "“（原话引文）”", cleaned)
    hits = [w for w in BANNED_ANALYTICAL_TERMS if w in cleaned]
    if hits:
        raise AssertionError(f"[{label}] 命中禁用词: {hits}")


def check_json_clean(data: dict, label: str):
    """递归检查 JSON 中所有分析性字段，允许 raw transcript/quote 原话包含“幻想”，但禁止分析字段中出现。"""
    def walk(obj, path=""):
        if isinstance(obj, dict):
            for k, v in obj.items():
                if k in ("full", "transcript", "原文"):
                    continue
                if k == "quote":
                    # 原话摘录仅查禁 em-dash，其余非逐字转述词除外；实际上只有 A01-P064 原文含“幻想”
                    for ch in FORBIDDEN_CHARS:
                        if isinstance(v, str) and ch in v:
                            raise AssertionError(f"[{label}.{path}.{k}] 原话内含 U+2014")
                    continue
                walk(v, f"{path}.{k}" if path else k)
        elif isinstance(obj, list):
            for i, v in enumerate(obj):
                walk(v, f"{path}[{i}]")
        elif isinstance(obj, str):
            check_text_clean(obj, f"{label}.{path}", allow_huanxiang_in_quotes=True)

    walk(data)


def set_run_fonts(run, cjk_font="宋体", size_pt=10.5, bold=False, force_all_tnr=False, highlight=None):
    run.font.name = "Times New Roman"
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.color.rgb = RGBColor(0, 0, 0)
    if highlight is not None:
        run.font.highlight_color = highlight
    rPr = run._element.get_or_add_rPr()
    rf = rPr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rPr.insert(0, rf)
    for attr in ("ascii", "hAnsi", "cs"):
        rf.set(qn(f"w:{attr}"), "Times New Roman")
    rf.set(qn("w:eastAsia"), "Times New Roman" if force_all_tnr else cjk_font)
    if force_all_tnr and qn("w:hint") in rf.attrib:
        del rf.attrib[qn("w:hint")]
    for k in list(rf.attrib):
        if k.endswith("Theme"):
            del rf.attrib[k]


def configure_styles(doc: Document):
    sec = doc.sections[0]
    sec.page_height = Cm(29.7)
    sec.page_width = Cm(21.0)
    sec.top_margin = sec.bottom_margin = Cm(2.0)
    sec.left_margin = sec.right_margin = Cm(2.2)
    sec.header_distance = sec.footer_distance = Cm(1.0)

    style_specs = {
        "Title": ("黑体", 16, True, 0, 22, 6),
        "Heading 1": ("黑体", 12, True, 0, 18, 4),
        "Heading 2": ("宋体", 10.5, True, 0, 16, 3),
        "Heading 3": ("宋体", 10.5, True, 0, 16, 2),
        "Normal": ("宋体", 10.5, False, 21, 16, 4),
    }
    for name, (cjk, sz, is_bold, indent, line_sp, after) in style_specs.items():
        st = doc.styles[name]
        st.font.name = "Times New Roman"
        st.font.size = Pt(sz)
        st.font.bold = is_bold
        st.font.color.rgb = RGBColor(0, 0, 0)
        rPr = st.element.get_or_add_rPr()
        rf = rPr.find(qn("w:rFonts"))
        if rf is None:
            rf = OxmlElement("w:rFonts")
            rPr.insert(0, rf)
        for attr in ("ascii", "hAnsi", "cs"):
            rf.set(qn(f"w:{attr}"), "Times New Roman")
        rf.set(qn("w:eastAsia"), cjk)
        for k in list(rf.attrib):
            if k.endswith("Theme"):
                del rf.attrib[k]
        pf = st.paragraph_format
        pf.line_spacing = Pt(line_sp)
        pf.space_after = Pt(after)
        pf.first_line_indent = Pt(indent)
        pf.widow_control = True
        if name.startswith("Heading"):
            pf.keep_with_next = True
            pf.space_before = Pt(6)
        for bdr in list(st.element.findall(".//" + qn("w:pBdr"))):
            bdr.getparent().remove(bdr)

    foot = sec.footer.paragraphs[0]
    foot.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    foot._p.append(fld)


def add_text_with_endash_rule(p, text, cjk_font="宋体", size_pt=10.5, bold=False, highlight=None):
    parts = re.split(r"(\u2013)", text)
    runs = []
    for part in parts:
        if not part:
            continue
        r = p.add_run(part)
        if part == "\u2013":
            set_run_fonts(r, cjk_font="Times New Roman", size_pt=size_pt, bold=bold, force_all_tnr=True, highlight=highlight)
        else:
            set_run_fonts(r, cjk_font=cjk_font, size_pt=size_pt, bold=bold, force_all_tnr=False, highlight=highlight)
        runs.append(r)
    return runs


def add_rich_markdown_text(p, text, cjk_font="宋体", size_pt=10.5, base_bold=False):
    cleaned = re.sub(r"`([^`]+)`", r"\1", text)
    cleaned = re.sub(r"\[([^\]]+)\]\(file:///[^)]+\)", r"\1", cleaned)
    tokens = re.split(r"(\*\*.*?\*\*)", cleaned)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            add_text_with_endash_rule(p, tok[2:-2], cjk_font=cjk_font, size_pt=size_pt, bold=True)
        else:
            add_text_with_endash_rule(p, tok, cjk_font=cjk_font, size_pt=size_pt, bold=base_bold)


def add_black_table(doc: Document, rows, col_widths=None):
    ncols = len(rows[0])
    total_w = 16.6
    if col_widths is None:
        if ncols == 2:
            col_widths = [4.0, 12.6]
        elif ncols == 3:
            col_widths = [3.6, 7.6, 5.4]
        elif ncols == 4:
            col_widths = [2.2, 4.0, 6.8, 3.6]
        elif ncols == 5:
            col_widths = [2.4, 3.0, 4.4, 3.4, 3.4]
        else:
            col_widths = [round(total_w / ncols, 2)] * ncols

    t = doc.add_table(rows=0, cols=ncols)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    for col, w in zip(t.columns, col_widths):
        col.width = Cm(w)

    bd = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        z = OxmlElement(f"w:{edge}")
        for k, v in (("val", "single"), ("sz", "6"), ("color", "000000")):
            z.set(qn(f"w:{k}"), v)
        bd.append(z)
    t._tbl.tblPr.append(bd)

    for i, row in enumerate(rows):
        cells = t.add_row().cells
        trPr = t.rows[-1]._tr.get_or_add_trPr()
        trPr.append(OxmlElement("w:cantSplit"))
        if i == 0:
            trPr.append(OxmlElement("w:tblHeader"))
        for c, raw_text, w in zip(cells, row, col_widths):
            c.width = Cm(w)
            c.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            p = c.paragraphs[0]
            pf = p.paragraph_format
            pf.first_line_indent = Pt(0)
            pf.line_spacing = Pt(14.5)
            pf.space_before = Pt(3)
            pf.space_after = Pt(3)
            plain_len = len(re.sub(r"[*`]", "", str(raw_text)))
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if (i == 0 or plain_len < 15) else WD_ALIGN_PARAGRAPH.LEFT
            add_rich_markdown_text(p, str(raw_text), cjk_font="宋体", size_pt=9.5, base_bold=(i == 0))


def build_md_to_docx(md_path: Path, docx_path: Path, subject: str):
    raw_md = md_path.read_text(encoding="utf-8")
    check_text_clean(raw_md, md_path.name, allow_huanxiang_in_quotes=True)
    doc = Document()
    configure_styles(doc)
    lines = raw_md.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].rstrip()
        stripped = line.strip()
        i += 1
        if not stripped or stripped == "---":
            continue
        if stripped.startswith("# "):
            p = doc.add_paragraph(style="Title")
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.first_line_indent = Pt(0)
            add_rich_markdown_text(p, stripped[2:], cjk_font="黑体", size_pt=16, base_bold=True)
        elif stripped.startswith("## "):
            p = doc.add_paragraph(style="Heading 1")
            add_rich_markdown_text(p, stripped[3:], cjk_font="黑体", size_pt=12, base_bold=True)
        elif stripped.startswith("### "):
            p = doc.add_paragraph(style="Heading 2")
            add_rich_markdown_text(p, stripped[4:], cjk_font="宋体", size_pt=10.5, base_bold=True)
        elif stripped.startswith("#### "):
            p = doc.add_paragraph(style="Heading 3")
            add_rich_markdown_text(p, stripped[5:], cjk_font="宋体", size_pt=10.5, base_bold=True)
        elif stripped.startswith("> "):
            quote_lines = [stripped[2:]]
            while i < len(lines) and lines[i].strip().startswith("> "):
                quote_lines.append(lines[i].strip()[2:])
                i += 1
            p = doc.add_paragraph(style="Normal")
            p.paragraph_format.first_line_indent = Pt(0)
            p.paragraph_format.left_indent = Cm(0.8)
            add_rich_markdown_text(p, " ".join(quote_lines), cjk_font="宋体", size_pt=10.0)
        elif stripped.startswith("|"):
            rows = [[c.strip() for c in stripped.strip("|").split("|")]]
            while i < len(lines) and lines[i].strip().startswith("|"):
                rr = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                i += 1
                if all(re.fullmatch(r"[-: ]+", x) for x in rr):
                    continue
                rows.append(rr)
            add_black_table(doc, rows)
        elif re.match(r"^[-*]\s+", stripped):
            item_text = re.sub(r"^[-*]\s+", "• ", stripped)
            p = doc.add_paragraph(style="Normal")
            p.paragraph_format.first_line_indent = Pt(0)
            p.paragraph_format.left_indent = Cm(0.6)
            add_rich_markdown_text(p, item_text, cjk_font="宋体", size_pt=10.5)
        elif re.match(r"^\d+\.\s+", stripped):
            p = doc.add_paragraph(style="Normal")
            p.paragraph_format.first_line_indent = Pt(0)
            p.paragraph_format.left_indent = Cm(0.5)
            add_rich_markdown_text(p, stripped, cjk_font="宋体", size_pt=10.5)
        else:
            p = doc.add_paragraph(style="Normal")
            add_rich_markdown_text(p, stripped, cjk_font="宋体", size_pt=10.5)

    doc.core_properties.title = docx_path.stem
    doc.core_properties.subject = subject
    doc.save(docx_path)
    audit_docx_rules(docx_path)
    return docx_path


def audit_docx_rules(docx_path: Path):
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    with zipfile.ZipFile(docx_path, "r") as zf:
        xml_names = [n for n in zf.namelist() if n in ("word/document.xml", "word/comments.xml")]
        endash_runs = 0
        bad_runs = 0
        comment_nodes = 0
        for name in xml_names:
            tree = etree.fromstring(zf.read(name))
            if name == "word/comments.xml":
                comment_nodes = len(tree.findall(".//w:comment", ns))
            for r in tree.findall(".//w:r", ns):
                txt = "".join(t.text or "" for t in r.findall(".//w:t", ns))
                if "\u2014" in txt:
                    raise AssertionError(f"{docx_path.name} 含禁用 em-dash U+2014: {txt[:40]}")
                if "\u2013" in txt:
                    endash_runs += 1
                    rf = r.find("./w:rPr/w:rFonts", ns)
                    if rf is None:
                        bad_runs += 1
                        continue
                    slots = [rf.get(f"{{{ns['w']}}}{s}") for s in ("ascii", "hAnsi", "eastAsia", "cs")]
                    hint = rf.get(f"{{{ns['w']}}}hint")
                    if slots != ["Times New Roman"] * 4 or hint is not None:
                        bad_runs += 1
        print(f"Audit {docx_path.name}: comments={comment_nodes}, endash_runs={endash_runs}, bad_endash_runs={bad_runs}")
        assert bad_runs == 0, f"Found {bad_runs} non-compliant en-dash runs in {docx_path.name}"
    return comment_nodes


def _g(obj: dict, *keys, default=""):
    for k in keys:
        if k in obj and obj[k] is not None:
            return obj[k]
    return default


def fill_ipa_xlsx(data: dict, out_xlsx: Path):
    wb = openpyxl.load_workbook(IPA_TEMPLATE_XLSX)
    thin = Side(border_style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", fgColor="EFEFEF")
    header_font = Font(name="宋体", size=10.5, bold=True, color="000000")
    body_font = Font(name="宋体", size=10, color="000000")

    def fill_sheet(sheet_name, rows_data, col_widths, center_cols=None):
        ws = wb[sheet_name]
        if ws.max_row > 1:
            ws.delete_rows(2, ws.max_row - 1)
        for r_idx, row_vals in enumerate(rows_data, start=2):
            for c_idx, val in enumerate(row_vals, start=1):
                cell = ws.cell(row=r_idx, column=c_idx, value=val)
                cell.font = body_font
                cell.border = border
                is_center = center_cols and c_idx in center_cols and len(str(val)) < 22
                cell.alignment = Alignment(
                    horizontal="center" if is_center else "left",
                    vertical="top",
                    wrap_text=True,
                )
        for c_idx in range(1, ws.max_column + 1):
            hcell = ws.cell(row=1, column=c_idx)
            hcell.font = header_font
            hcell.fill = header_fill
            hcell.border = border
            hcell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            if c_idx - 1 < len(col_widths):
                ws.column_dimensions[get_column_letter(c_idx)].width = col_widths[c_idx - 1]
        ws.freeze_panes = "A2"

    reading_rows = []
    for r in data["reading_rows"]:
        reading_rows.append([
            _g(r, "pid", "段落编号"),
            _g(r, "full", "原文"),
            _g(r, "status", "阅读情况"),
            _g(r, "check", "待核对内容"),
        ])
    fill_sheet("原文阅读", reading_rows, [14, 64, 34, 42], center_cols={1})

    anns_rows = []
    for a in data["annotations"]:
        anns_rows.append([
            a["id"], a["pid"], a["quote"], a["context"], a["desc"], a["ling"], a["conc"],
            _g(a, "links", "link"), a["refl"], a["date"], a["ver"],
        ])
    fill_sheet("探索性注释", anns_rows, [13, 13, 42, 30, 38, 36, 40, 16, 36, 13, 9], center_cols={1, 2, 8, 10, 11})

    link_rows = []
    for l in data["links"]:
        link_rows.append([
            l["id"], l["pids"], l["quotes"],
            _g(l, "interp", "meaning"),
            _g(l, "change", "shift"),
            l["date"],
        ])
    fill_sheet("片段联系", link_rows, [13, 28, 48, 48, 44, 13], center_cols={1, 6})

    em_rows = []
    for e in data["emergent_themes"]:
        em_rows.append([
            e["id"],
            _g(e, "title", "name"),
            _g(e, "interp", "exp"),
            _g(e, "loc", "locs"),
            e["q"], e["reason"],
        ])
    fill_sheet("初步主题", em_rows, [13, 30, 44, 44, 34, 26], center_cols={1})

    ct_rows = []
    for t in data["case_themes"]:
        ct_rows.append([
            t["id"], t["theme"],
            _g(t, "subtheme", "sub"),
            _g(t, "interp", "exp"),
            _g(t, "loc", "locs"),
            t["tension"], t["reason"],
        ])
    fill_sheet("个案主题", ct_rows, [13, 32, 32, 48, 28, 40, 28], center_cols={1})

    rev_rows = []
    for rv in data["revisions"]:
        rev_rows.append([
            rv["date"],
            _g(rv, "editor", "who"),
            rv["target"], rv["before"], rv["after"],
            _g(rv, "evidence", "basis"),
            rv["reason"],
            _g(rv, "status", "review"),
        ])
    fill_sheet("修改记录", rev_rows, [13, 22, 28, 36, 42, 30, 38, 22], center_cols={1, 8})

    wb.save(out_xlsx)
    print("Wrote IPA Excel:", out_xlsx)


def fill_rta_xlsx(data: dict, out_xlsx: Path):
    wb = openpyxl.load_workbook(RTA_TEMPLATE_XLSX)
    thin = Side(border_style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", fgColor="EFEFEF")
    header_font = Font(name="宋体", size=10.5, bold=True, color="000000")
    body_font = Font(name="宋体", size=10, color="000000")

    def fill_sheet(sheet_name, rows_data, col_widths, center_cols=None):
        ws = wb[sheet_name]
        if ws.max_row > 1:
            ws.delete_rows(2, ws.max_row - 1)
        for r_idx, row_vals in enumerate(rows_data, start=2):
            for c_idx, val in enumerate(row_vals, start=1):
                cell = ws.cell(row=r_idx, column=c_idx, value=val)
                cell.font = body_font
                cell.border = border
                is_center = center_cols and c_idx in center_cols and len(str(val)) < 22
                cell.alignment = Alignment(
                    horizontal="center" if is_center else "left",
                    vertical="top",
                    wrap_text=True,
                )
        for c_idx in range(1, ws.max_column + 1):
            hcell = ws.cell(row=1, column=c_idx)
            hcell.font = header_font
            hcell.fill = header_fill
            hcell.border = border
            hcell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            if c_idx - 1 < len(col_widths):
                ws.column_dimensions[get_column_letter(c_idx)].width = col_widths[c_idx - 1]
        ws.freeze_panes = "A2"

    fill_sheet(
        "代码",
        [[c["id"], c["case"], c["pid"], c["quote"], c["code"], c["meaning"], c["question"], c["refl"], c["reason"], c["ver"]] for c in data["codes"]],
        [13, 8, 13, 44, 34, 42, 38, 34, 30, 9],
        center_cols={1, 2, 3, 10},
    )

    segs = _g(data, "segment_comparisons", "comparisons", default=[])
    fill_sheet(
        "片段比较",
        [[s["id"], _g(s, "locs", "cases_pids"), _g(s, "quotes", "quote"), s["diff"], s["impact"]] for s in segs],
        [13, 28, 46, 46, 42],
        center_cols={1},
    )

    cths = data.get("candidate_themes", [])
    fill_sheet(
        "候选主题",
        [[t["id"], t["name"], _g(t, "meaning", "core"), t["codes"], _g(t, "locs", "loc"), t["scope"], t["reason"]] for t in cths],
        [16, 30, 46, 40, 22, 38, 28],
        center_cols={1},
    )

    cmps = _g(data, "ipa_rta_comparisons", "ipa_rta_cmp", default=[])
    fill_sheet(
        "两种分析的比较",
        [[cmp["id"], cmp["ipa"], cmp["rta"], cmp["locs"], _g(cmp, "diff", "link_diff"), cmp["mod"], cmp["reason"]] for cmp in cmps],
        [13, 38, 38, 24, 44, 36, 30],
        center_cols={1},
    )

    fill_sheet(
        "修改记录",
        [[rv["date"], _g(rv, "editor", "who"), _g(rv, "target", "obj"), rv["before"], rv["after"], _g(rv, "evidence", "basis"), rv["reason"], _g(rv, "status", "review")] for rv in data["revisions"]],
        [13, 24, 30, 34, 40, 28, 36, 22],
        center_cols={1, 8},
    )

    wb.save(out_xlsx)
    print("Wrote RTA Excel:", out_xlsx)


def build_ipa_commented_docx(case_id: str, title: str, meta_rows: list, data: dict, out_path: Path):
    doc = Document()
    configure_styles(doc)

    t = doc.add_paragraph(style="Title")
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    t.paragraph_format.first_line_indent = Pt(0)
    add_text_with_endash_rule(t, title, cjk_font="黑体", size_pt=16, bold=True)

    add_black_table(doc, meta_rows, col_widths=[3.6, 13.0])

    pids = [_g(r, "pid", "段落编号") for r in data["reading_rows"]]
    h = doc.add_paragraph(style="Heading 1")
    add_text_with_endash_rule(h, f"访谈全文与原文批注（{pids[0]} – {pids[-1]}）", cjk_font="黑体", size_pt=12, bold=True)

    anns_by_pid = defaultdict(list)
    for ann in data["annotations"]:
        anns_by_pid[ann["pid"]].append(ann)

    pat = re.compile(rf"^(\[{re.escape(case_id)}-[PW]\d{{3}}\]\s+[^:(：]+?(?:\([^)]+\))?[:：]\s*)(.*)$")
    comment_count = 0

    for row in data["reading_rows"]:
        pid = _g(row, "pid", "段落编号")
        full = _g(row, "full", "原文")
        m = pat.match(full)
        assert m, f"Line parse failed: {full}"
        prefix, content = m.groups()

        p = doc.add_paragraph(style="Normal")
        p.paragraph_format.first_line_indent = Pt(0)
        p.paragraph_format.space_after = Pt(4)
        add_text_with_endash_rule(p, prefix, cjk_font="宋体", size_pt=10.5, bold=True)

        anns = anns_by_pid.get(pid, [])
        if not anns:
            add_text_with_endash_rule(p, content, cjk_font="宋体", size_pt=10.5, bold=False)
            continue

        spans = []
        for ann in anns:
            q = ann["quote"]
            idx = content.find(q)
            assert idx != -1, f"Quote not found in {pid} ({ann['id']}): {q}"
            spans.append((idx, idx + len(q), ann))
        spans.sort(key=lambda x: x[0])
        for k in range(len(spans) - 1):
            assert spans[k][1] <= spans[k + 1][0], f"Overlapping IPA spans in {pid}: {spans[k][2]['id']} vs {spans[k+1][2]['id']}"

        cursor = 0
        for start, end, ann in spans:
            if start > cursor:
                add_text_with_endash_rule(p, content[cursor:start], cjk_font="宋体", size_pt=10.5, bold=False)
            target_runs = add_text_with_endash_rule(p, content[start:end], cjk_font="宋体", size_pt=10.5, bold=False)
            lnk = _g(ann, "links", "link")
            comment_lines = [
                f"[{ann['id']}]（关联：{lnk}｜{ann['ver']} {ann['date']}）",
                f"【描述性】{ann['desc']}",
                f"【语言性】{ann['ling']}",
                f"【概念性】{ann['conc']}",
                f"【反思】{ann['refl']}",
            ]
            cmt = doc.add_comment(runs=target_runs, text="", author="IPA分析（AI辅助）", initials="IPA")
            for c_idx, cline in enumerate(comment_lines):
                cp = cmt.paragraphs[0] if c_idx == 0 else cmt.add_paragraph()
                add_text_with_endash_rule(cp, cline, cjk_font="宋体", size_pt=9.0, bold=(c_idx == 0))
            comment_count += 1
            cursor = end
        if cursor < len(content):
            add_text_with_endash_rule(p, content[cursor:], cjk_font="宋体", size_pt=10.5, bold=False)

    doc.core_properties.title = out_path.stem
    doc.core_properties.subject = f"{case_id} 访谈全文原生 Word 批注本（第二轮 v2.0）"
    doc.save(out_path)
    audit_docx_rules(out_path)
    return comment_count


def build_rta_coded_docx(case_id: str, title: str, meta_rows: list, data: dict, transcript: list, out_path: Path):
    doc = Document()
    configure_styles(doc)

    t = doc.add_paragraph(style="Title")
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    t.paragraph_format.first_line_indent = Pt(0)
    add_text_with_endash_rule(t, title, cjk_font="黑体", size_pt=16, bold=True)

    add_black_table(doc, meta_rows, col_widths=[3.6, 13.0])

    h = doc.add_paragraph(style="Heading 1")
    add_text_with_endash_rule(h, f"访谈全文与 RTA 编码批注（{transcript[0]['pid']} – {transcript[-1]['pid']}）", cjk_font="黑体", size_pt=12, bold=True)

    codes_by_pid = defaultdict(list)
    for c in data["codes"]:
        codes_by_pid[c["pid"]].append(c)

    pat = re.compile(rf"^(\[{re.escape(case_id)}-[PW]\d{{3}}\]\s+[^:(：]+?(?:\([^)]+\))?[:：]\s*)(.*)$")
    comment_count = 0

    for row in transcript:
        pid = row["pid"]
        full = row["full"]
        m = pat.match(full)
        assert m, f"Line parse failed: {full}"
        prefix, content = m.groups()

        p = doc.add_paragraph(style="Normal")
        p.paragraph_format.first_line_indent = Pt(0)
        p.paragraph_format.space_after = Pt(4)
        add_text_with_endash_rule(p, prefix, cjk_font="宋体", size_pt=10.5, bold=True)

        codes = codes_by_pid.get(pid, [])
        if not codes:
            add_text_with_endash_rule(p, content, cjk_font="宋体", size_pt=10.5, bold=False)
            continue

        span_groups = defaultdict(list)
        for c in codes:
            q = c["quote"]
            idx = content.find(q)
            assert idx != -1, f"Quote not found in {pid} ({c['id']}): {q}"
            span_groups[(idx, idx + len(q))].append(c)

        ordered_spans = sorted(span_groups.items(), key=lambda x: x[0][0])
        for k in range(len(ordered_spans) - 1):
            assert ordered_spans[k][0][1] <= ordered_spans[k + 1][0][0], f"Partial overlap in {pid}: {ordered_spans[k]} vs {ordered_spans[k+1]}"

        cursor = 0
        for (start, end), clist in ordered_spans:
            if start > cursor:
                add_text_with_endash_rule(p, content[cursor:start], cjk_font="宋体", size_pt=10.5, bold=False)
            target_runs = add_text_with_endash_rule(
                p, content[start:end], cjk_font="宋体", size_pt=10.5, bold=False, highlight=WD_COLOR_INDEX.YELLOW
            )
            for c in clist:
                comment_lines = [
                    f"[{c['id']}] {c['code']}（{c['ver']}｜{c['reason']}）",
                    f"【意义解释】{c['meaning']}",
                    f"【分析问题】{c['question']}",
                    f"【反思】{c['refl']}",
                ]
                cmt = doc.add_comment(runs=target_runs, text="", author="RTA编码（AI辅助）", initials="RTA")
                for c_idx, cline in enumerate(comment_lines):
                    cp = cmt.paragraphs[0] if c_idx == 0 else cmt.add_paragraph()
                    add_text_with_endash_rule(cp, cline, cjk_font="宋体", size_pt=9.0, bold=(c_idx == 0))
                comment_count += 1
            cursor = end
        if cursor < len(content):
            add_text_with_endash_rule(p, content[cursor:], cjk_font="宋体", size_pt=10.5, bold=False)

    doc.core_properties.title = out_path.stem
    doc.core_properties.subject = f"{case_id} 访谈全文 RTA 高亮与原生 Word 批注编码本（第二轮 v2.0）"
    doc.save(out_path)
    audit_docx_rules(out_path)
    return comment_count
