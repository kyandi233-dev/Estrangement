from pathlib import Path
import re,json,hashlib
from docx import Document
from docx.shared import Pt,Cm,RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT,WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT

BASE=Path('/workspace/主题分析/研究设计_2026-12-12')
NAME='研究背景、研究问题与IPA—RTA分析流程（当前方案）'
src=BASE/'研究背景、研究问题与分析流程_v1.0.md'
out=BASE.parent/(NAME+'.docx')
doc=Document();sec=doc.sections[0]
sec.page_height=Cm(29.7);sec.page_width=Cm(21)
sec.top_margin=sec.bottom_margin=Cm(1.9)
sec.left_margin=sec.right_margin=Cm(2.2)
sec.header_distance=sec.footer_distance=Cm(.9)

def fonts(obj,cjk='宋体',size=10.5,bold=False):
 obj.font.name='Times New Roman';obj.font.size=Pt(size);obj.font.bold=bold
 obj.font.color.rgb=RGBColor(0,0,0)
 pr=obj._element.get_or_add_rPr();rf=pr.find(qn('w:rFonts'))
 if rf is None:rf=OxmlElement('w:rFonts');pr.insert(0,rf)
 for k in ['ascii','hAnsi','cs']:rf.set(qn('w:'+k),'Times New Roman')
 rf.set(qn('w:eastAsia'),cjk)
 for k in list(rf.attrib):
  if k.endswith('Theme'):del rf.attrib[k]

for nm in ['Normal','Title','Subtitle','Heading 1','Heading 2','Heading 3','Header','Footer']:
 st=doc.styles[nm]
 fonts(st,'黑体' if nm in ['Title','Heading 1'] else '宋体',16 if nm=='Title' else 12 if nm=='Heading 1' else 10.5,nm in ['Title','Heading 1','Heading 2','Heading 3'])
 pf=st.paragraph_format;pf.line_spacing=Pt(16);pf.space_after=Pt(4)
 pf.first_line_indent=Pt(21 if nm=='Normal' else 0)
 pf.widow_control=True
 if nm.startswith('Heading'):
  pf.keep_with_next=True;pf.space_before=Pt(6);pf.space_after=Pt(3)
doc.styles['Title'].paragraph_format.space_after=Pt(5)
doc.styles['Title'].paragraph_format.line_spacing=Pt(23)
doc.styles['Heading 1'].paragraph_format.line_spacing=Pt(19)
for st in doc.styles:
 for border in list(st.element.findall('.//'+qn('w:pBdr'))):border.getparent().remove(border)

def hyperlink(p,label,url):
 h=OxmlElement('w:hyperlink');h.set(qn('r:id'),p.part.relate_to(url,RT.HYPERLINK,is_external=True))
 r=OxmlElement('w:r');pr=OxmlElement('w:rPr');rf=OxmlElement('w:rFonts')
 for k in ['ascii','hAnsi','cs']:rf.set(qn('w:'+k),'Times New Roman')
 rf.set(qn('w:eastAsia'),'宋体');pr.append(rf)
 for tag,val in [('color','000000'),('sz','21')]:
  n=OxmlElement('w:'+tag);n.set(qn('w:val'),val);pr.append(n)
 r.append(pr);t=OxmlElement('w:t');t.text=label;r.append(t);h.append(r);p._p.append(h)

def rich(p,s):
 for t in re.split(r'(\*\*.*?\*\*|https://\S+)',s):
  if not t:continue
  if t.startswith('**'):p.add_run(t[2:-2]).bold=True
  elif t.startswith('https://'):hyperlink(p,t,t)
  else:p.add_run(t)

def paragraph(s,style='Normal'):
 p=doc.add_paragraph(style=style);rich(p,s);return p

def table(rows):
 n=len(rows[0]);widths=[2.9,8.45,5.25] if n==3 else [3.25,13.35]
 t=doc.add_table(rows=0,cols=n);t.alignment=WD_TABLE_ALIGNMENT.CENTER;t.autofit=False
 for c,w in zip(t.columns,widths):c.width=Cm(w)
 bd=OxmlElement('w:tblBorders')
 for edge in ['top','left','bottom','right','insideH','insideV']:
  z=OxmlElement('w:'+edge)
  for k,v in [('val','single'),('sz','6'),('color','000000')]:z.set(qn('w:'+k),v)
  bd.append(z)
 t._tbl.tblPr.append(bd)
 for i,row in enumerate(rows):
  cells=t.add_row().cells
  props=t.rows[-1]._tr.get_or_add_trPr();props.append(OxmlElement('w:cantSplit'))
  if i==0:props.append(OxmlElement('w:tblHeader'))
  for c,s,w in zip(cells,row,widths):
   c.width=Cm(w);c.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
   p=c.paragraphs[0];pf=p.paragraph_format;pf.first_line_indent=Pt(0)
   pf.line_spacing=Pt(15.5);pf.space_before=Pt(3);pf.space_after=Pt(3)
   p.alignment=WD_ALIGN_PARAGRAPH.CENTER if i==0 or len(s)<15 else WD_ALIGN_PARAGRAPH.LEFT
   rich(p,s)
   if i==0:
    for r in p.runs:r.bold=True

lines=src.read_text().splitlines();i=0;refs=False;pending_break=False
while i<len(lines):
 line=lines[i].strip();i+=1
 if not line:continue
 if line=='<!-- PAGEBREAK -->':pending_break=True;continue
 if line.startswith('# '):
  p=paragraph(line[2:],'Title');p.alignment=WD_ALIGN_PARAGRAPH.CENTER
 elif line.startswith('## '):
  refs=line[3:]=='参考文献与项目材料';p=paragraph(line[3:],'Heading 1')
  if pending_break:p.paragraph_format.page_break_before=True;pending_break=False
 elif line.startswith('|'):
  rows=[[x.strip() for x in line.strip('|').split('|')]]
  while i<len(lines) and lines[i].strip().startswith('|'):
   rr=[x.strip() for x in lines[i].strip().strip('|').split('|')];i+=1
   if all(re.fullmatch(r'[-: ]+',x) for x in rr):continue
   rows.append(rr)
  table(rows)
 else:
  p=paragraph(line)
  if i<=4:
   p.alignment=WD_ALIGN_PARAGRAPH.CENTER;p.paragraph_format.first_line_indent=Pt(0)
  if refs and re.match(r'^[A-Z][a-z]+,',line):
   p.paragraph_format.left_indent=Cm(.6);p.paragraph_format.first_line_indent=Cm(-.6)
   p.paragraph_format.space_after=Pt(6)

foot=sec.footer.paragraphs[0];foot.alignment=WD_ALIGN_PARAGRAPH.CENTER
fld=OxmlElement('w:fldSimple');fld.set(qn('w:instr'),'PAGE');foot._p.append(fld)
doc.core_properties.title=NAME;doc.core_properties.author=''
doc.core_properties.subject='亲子关系疏远研究的背景、问题及IPA个案分析与RTA主题分析衔接设计'
doc.save(out)
print(json.dumps({'file':str(out),'bytes':out.stat().st_size,'md5':hashlib.md5(out.read_bytes()).hexdigest()},ensure_ascii=False))
