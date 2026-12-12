# -*- coding: utf-8 -*-
"""
生成 C01 RTA 的三份 Word 交付文件：
1. C01_RTA原文编码_v1.0.docx（保留全文编号与时间戳，高亮编码片段并挂载 58 条原生 Word 批注，支持同片段多重编码）
2. C01_RTA熟悉资料与反思备忘录_v1.0.docx
3. C01_IPA与RTA对照备忘录_v1.0.docx
"""
import json
import re
import zipfile
from collections import defaultdict
from pathlib import Path
from lxml import etree
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

ROOT = Path(r"G:\我的云端硬盘\AAAWORK\S-2026-2027-Fall\家庭心理学\访谈作业\主题分析")
C01_RTA_DIR = ROOT / "04_分析记录" / "02_RTA编码与主题" / "C01"
DATA_JSON = C01_RTA_DIR / "C01_RTA结构化数据_v1.0.json"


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
            plain_len = len(re.sub(r"[*`]", "", raw_text))
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if (i == 0 or plain_len < 15) else WD_ALIGN_PARAGRAPH.LEFT
            add_rich_markdown_text(p, raw_text, cjk_font="宋体", size_pt=9.5, base_bold=(i == 0))


def build_md_to_docx(md_path: Path, docx_path: Path, subject: str):
    doc = Document()
    configure_styles(doc)
    lines = md_path.read_text(encoding="utf-8").splitlines()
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
            p = doc.add_paragraph(style="Normal")
            p.paragraph_format.left_indent = Cm(0.6)
            p.paragraph_format.first_line_indent = Pt(0)
            add_rich_markdown_text(p, stripped[2:], cjk_font="宋体", size_pt=10.5, base_bold=False)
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
    print("Wrote Word:", docx_path)


def build_coded_transcript_docx(data: dict, out_path: Path):
    doc = Document()
    configure_styles(doc)

    t = doc.add_paragraph(style="Title")
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    t.paragraph_format.first_line_indent = Pt(0)
    add_text_with_endash_rule(t, "C01 RTA 原文编码本（v1.0）", cjk_font="黑体", size_pt=16, bold=True)

    meta_rows = [
        ["项目要素", "说明"],
        ["个案与底稿", "C01（30 岁，男，钢厂职工）；底稿：C01_编号底稿_v1.0.txt（C01-P001 – C01-P133）"],
        ["编码展示方式", "依据 Byrne（2022，§3.2.2）：所有被编码原文区间加黄色高亮，并在右侧挂接同编号原生 Word 批注（同段可含多重编码）"],
        ["覆盖统计", f"共 {data['total_paragraphs']} 个话轮，形成 {data['total_codes']} 条系统代码（覆盖 {data['coded_paragraphs']} 个话轮），编号（C01-C001 – C01-C058）与 C01_RTA标注表_v1.0.xlsx 严格一致"],
        ["模型与日期", "Gemini 4 Hydrogen (High)｜2026-12-12（待乙主读与甲复核审阅）"],
    ]
    add_black_table(doc, meta_rows, col_widths=[3.6, 13.0])

    h = doc.add_paragraph(style="Heading 1")
    add_text_with_endash_rule(h, "访谈全文、高亮区间与 RTA 编码批注（P001 – P133）", cjk_font="黑体", size_pt=12, bold=True)

    codes_by_pid = defaultdict(list)
    for c in data["codes"]:
        codes_by_pid[c["pid"]].append(c)

    pat = re.compile(r"^(\[C01-P\d{3}\]\s+[^(]+\([^)]+\):\s*)(.*)$")
    comment_count = 0

    for row in data["transcript"]:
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

        # 按 (start, end) 聚合，支持同片段多重编码
        span_groups = defaultdict(list)
        for c in codes:
            q = c["quote"]
            idx = content.find(q)
            assert idx != -1, f"Quote not found in {pid}: {q}"
            span_groups[(idx, idx + len(q))].append(c)

        ordered_spans = sorted(span_groups.items(), key=lambda x: x[0][0])
        for k in range(len(ordered_spans) - 1):
            assert ordered_spans[k][0][1] <= ordered_spans[k + 1][0][0], f"Partial overlap in {pid}"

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
                cmt = doc.add_comment(
                    runs=target_runs,
                    text="",
                    author="RTA编码（AI辅助）",
                    initials="RTA",
                )
                for c_idx, cline in enumerate(comment_lines):
                    cp = cmt.paragraphs[0] if c_idx == 0 else cmt.add_paragraph()
                    add_text_with_endash_rule(cp, cline, cjk_font="宋体", size_pt=9.0, bold=(c_idx == 0))
                comment_count += 1
            cursor = end
        if cursor < len(content):
            add_text_with_endash_rule(p, content[cursor:], cjk_font="宋体", size_pt=10.5, bold=False)

    doc.core_properties.title = "C01_RTA原文编码_v1.0"
    doc.core_properties.subject = "C01 访谈全文 RTA 高亮与原生 Word 批注编码本"
    doc.save(out_path)
    print(f"Wrote coded Word ({comment_count} comments):", out_path)
    return comment_count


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


def main():
    data = json.loads(DATA_JSON.read_text(encoding="utf-8"))

    coded_docx = C01_RTA_DIR / "C01_RTA原文编码_v1.0.docx"
    n_comments = build_coded_transcript_docx(data, coded_docx)
    assert n_comments == data["total_codes"]
    audit_docx_rules(coded_docx)

    fam_docx = C01_RTA_DIR / "C01_RTA熟悉资料与反思备忘录_v1.0.docx"
    build_md_to_docx(C01_RTA_DIR / "C01_RTA熟悉资料与反思备忘录_v1.0.md", fam_docx, "C01 RTA 熟悉资料与反思备忘录")
    audit_docx_rules(fam_docx)

    cmp_docx = C01_RTA_DIR / "C01_IPA与RTA对照备忘录_v1.0.docx"
    build_md_to_docx(C01_RTA_DIR / "C01_IPA与RTA对照备忘录_v1.0.md", cmp_docx, "C01 IPA 与 RTA 对照备忘录")
    audit_docx_rules(cmp_docx)


if __name__ == "__main__":
    main()
