# -*- coding: utf-8 -*-
"""
生成 C01 IPA 的三份 Word 交付文件：
1. C01_IPA原文批注_v1.0.docx（保留全文编号与时间戳，原生 Word 批注精确挂载到逐字原句）
2. C01_IPA初读与详细备忘录_v1.0.docx（由 MD 转换并严格按项目字体/纯黑表格规范排版）
3. C01_IPA个案分析_v1.0_修订稿.docx（由 MD 转换并严格按项目字体/纯黑表格规范排版）
"""
import json
import re
import zipfile
from pathlib import Path
from lxml import etree
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

ROOT = Path(r"G:\我的云端硬盘\AAAWORK\S-2026-2027-Fall\家庭心理学\访谈作业\主题分析")
C01_DIR = ROOT / "04_分析记录" / "01_IPA个案分析" / "C01"
DATA_JSON = C01_DIR / "C01_IPA结构化数据_v1.0.json"
TRANSCRIPT_PATH = ROOT / "03_访谈材料" / "C01_编号底稿_v1.0.txt"


def set_run_fonts(run, cjk_font="宋体", size_pt=10.5, bold=False, force_all_tnr=False):
    run.font.name = "Times New Roman"
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.color.rgb = RGBColor(0, 0, 0)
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


def add_text_with_endash_rule(p, text, cjk_font="宋体", size_pt=10.5, bold=False):
    """拆分文本，确保包含 U+2013（–）的 run 四槽字体全显式设为 Times New Roman。"""
    parts = re.split(r"(\u2013)", text)
    runs = []
    for part in parts:
        if not part:
            continue
        r = p.add_run(part)
        if part == "\u2013":
            set_run_fonts(r, cjk_font="Times New Roman", size_pt=size_pt, bold=bold, force_all_tnr=True)
        else:
            set_run_fonts(r, cjk_font=cjk_font, size_pt=size_pt, bold=bold, force_all_tnr=False)
        runs.append(r)
    return runs


def add_rich_markdown_text(p, text, cjk_font="宋体", size_pt=10.5, base_bold=False):
    """处理 **加粗** 与 `行内代码` 以及 U+2013 连接号规则。"""
    # 去掉 Markdown 行内反引号保留文字，处理 **加粗**
    cleaned = re.sub(r"`([^`]+)`", r"\1", text)
    # 去掉 markdown 链接 [label](file:///...) 保留 label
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


def build_commented_transcript_docx(data: dict, out_path: Path):
    doc = Document()
    configure_styles(doc)

    # 标题与阅读说明
    t = doc.add_paragraph(style="Title")
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    t.paragraph_format.first_line_indent = Pt(0)
    add_text_with_endash_rule(t, "C01 IPA 原文批注（v1.0）", cjk_font="黑体", size_pt=16, bold=True)

    meta_rows = [
        ["项目要素", "说明"],
        ["个案与底稿", "C01（30 岁，男，钢厂职工）；底稿：C01_编号底稿_v1.0.txt（C01-P001 – C01-P133）"],
        ["批注覆盖", f"共 {data['total_paragraphs']} 个话轮，挂接 {data['total_annotations']} 条探索性注释（覆盖 {data['annotated_paragraphs']} 个实质段落），对应 9 条跨段关联（C01-L01 – C01-L09）"],
        ["表格同步", "本文件中每条 Word 批注均以注释编号（C01-N001 – C01-N071）与 C01_IPA标注表_v1.0.xlsx 严格一一对应"],
        ["模型与日期", "Gemini 4 Hydrogen (High)｜2026-12-12（待乙主读与甲复核审阅）"],
    ]
    add_black_table(doc, meta_rows, col_widths=[3.6, 13.0])

    h = doc.add_paragraph(style="Heading 1")
    add_text_with_endash_rule(h, "访谈全文与原文批注（P001 – P133）", cjk_font="黑体", size_pt=12, bold=True)

    # 索引注释按 pid 分组
    anns_by_pid = {}
    for ann in data["annotations"]:
        anns_by_pid.setdefault(ann["pid"], []).append(ann)

    pat = re.compile(r"^(\[C01-P\d{3}\]\s+[^(]+\([^)]+\):\s*)(.*)$")
    comment_count = 0

    for row in data["reading_rows"]:
        pid = row["pid"]
        full = row["full"]
        m = pat.match(full)
        assert m, f"Line parse failed: {full}"
        prefix, content = m.groups()

        p = doc.add_paragraph(style="Normal")
        p.paragraph_format.first_line_indent = Pt(0)
        p.paragraph_format.space_after = Pt(4)
        # 说话者与编号前缀加粗
        add_text_with_endash_rule(p, prefix, cjk_font="宋体", size_pt=10.5, bold=True)

        anns = anns_by_pid.get(pid, [])
        if not anns:
            add_text_with_endash_rule(p, content, cjk_font="宋体", size_pt=10.5, bold=False)
            continue

        # 定位每个注释在 content 中的精确区间并校验无重叠
        spans = []
        for ann in anns:
            q = ann["quote"]
            idx = content.find(q)
            assert idx != -1, f"Quote not found in {pid}: {q}"
            spans.append((idx, idx + len(q), ann))
        spans.sort(key=lambda x: x[0])
        for k in range(len(spans) - 1):
            assert spans[k][1] <= spans[k + 1][0], f"Overlapping spans in {pid}"

        cursor = 0
        for start, end, ann in spans:
            if start > cursor:
                add_text_with_endash_rule(p, content[cursor:start], cjk_font="宋体", size_pt=10.5, bold=False)
            target_runs = add_text_with_endash_rule(p, content[start:end], cjk_font="宋体", size_pt=10.5, bold=False)
            comment_lines = [
                f"[{ann['id']}]（关联：{ann['links']}｜{ann['ver']} {ann['date']}）",
                f"【描述性】{ann['desc']}",
                f"【语言性】{ann['ling']}",
                f"【概念性】{ann['conc']}",
                f"【反思】{ann['refl']}",
            ]
            cmt = doc.add_comment(
                runs=target_runs,
                text="",
                author="IPA分析（AI辅助）",
                initials="IPA",
            )
            for c_idx, cline in enumerate(comment_lines):
                cp = cmt.paragraphs[0] if c_idx == 0 else cmt.add_paragraph()
                add_text_with_endash_rule(cp, cline, cjk_font="宋体", size_pt=9.0, bold=(c_idx == 0))
            comment_count += 1
            cursor = end
        if cursor < len(content):
            add_text_with_endash_rule(p, content[cursor:], cjk_font="宋体", size_pt=10.5, bold=False)

    doc.core_properties.title = "C01_IPA原文批注_v1.0"
    doc.core_properties.subject = "C01 访谈全文原生 Word 批注本"
    doc.save(out_path)
    print(f"Wrote commented Word ({comment_count} comments):", out_path)
    return comment_count


def audit_docx_rules(docx_path: Path):
    """检查生成的 docx：确认无 em dash/破折号乱用（提示），且所有含 U+2013 的 run 四槽字体全为 Times New Roman，无 w:hint。"""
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

    commented_docx = C01_DIR / "C01_IPA原文批注_v1.0.docx"
    n_comments = build_commented_transcript_docx(data, commented_docx)
    assert n_comments == data["total_annotations"]
    audit_docx_rules(commented_docx)

    memo_docx = C01_DIR / "C01_IPA初读与详细备忘录_v1.0.docx"
    build_md_to_docx(C01_DIR / "C01_IPA初读与详细备忘录_v1.0.md", memo_docx, "C01 IPA 独立初读与详细备忘录")
    audit_docx_rules(memo_docx)

    analysis_docx = C01_DIR / "C01_IPA个案分析_v1.0_修订稿.docx"
    build_md_to_docx(C01_DIR / "C01_IPA个案分析_v1.0_修订稿.md", analysis_docx, "C01 IPA 个案分析（v1.0 修订稿）")
    audit_docx_rules(analysis_docx)


if __name__ == "__main__":
    main()
