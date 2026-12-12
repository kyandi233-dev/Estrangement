from pathlib import Path
import re,json,hashlib,datetime,math,shutil,zipfile
from docx import Document
from docx.shared import Pt,Cm,RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT,WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from openpyxl import Workbook,load_workbook
from openpyxl.styles import Font,Border,Side,Alignment,PatternFill
from openpyxl.cell.rich_text import CellRichText,TextBlock
from openpyxl.cell.text import InlineFont

ROOT=Path('/workspace/主题分析/第一轮_个案理解_2026-12-11')
BASE=Path('/workspace/scratch/theme_research')
meta=json.loads((ROOT/'04_过程记录'/'来源清单_v1.0.json').read_text())
pars=json.loads((ROOT/'04_过程记录'/'编号段落_v1.0.json').read_text())
ev=json.loads((ROOT/'04_过程记录'/'引文清单_v1.0.json').read_text())
rel=json.loads((ROOT/'04_过程记录'/'关系时间线与核查_v1.0.json').read_text())
rev=json.loads((ROOT/'04_过程记录'/'修改记录_v1.0.json').read_text())
now=lambda:datetime.datetime.now(datetime.timezone.utc).astimezone(datetime.timezone(datetime.timedelta(hours=8))).isoformat(timespec='seconds')

def newdoc():
    old=(BASE/'build_doc.py').read_text()
    ns={'Document':Document,'Cm':Cm,'Pt':Pt,'RGBColor':RGBColor,'WD_ALIGN_PARAGRAPH':WD_ALIGN_PARAGRAPH,'WD_TABLE_ALIGNMENT':WD_TABLE_ALIGNMENT,'WD_CELL_VERTICAL_ALIGNMENT':WD_CELL_VERTICAL_ALIGNMENT,'OxmlElement':OxmlElement,'qn':qn,'RT':RT,'re':re,'bibs':[]}
    exec(old[old.index('doc=Document();'):old.index('# Cover page')],ns)
    doc=ns['doc'];sec=ns['sec'];sec.top_margin=sec.bottom_margin=Cm(2)
    doc.styles['Normal'].paragraph_format.line_spacing=1.15
    doc.styles['Normal'].paragraph_format.space_after=Pt(4)
    for nm in ['Heading 1','Heading 2']:
        pf=doc.styles[nm].paragraph_format;pf.space_before=Pt(7);pf.space_after=Pt(3);pf.line_spacing=1.15
    ft=sec.footer.paragraphs[0];ft.alignment=WD_ALIGN_PARAGRAPH.CENTER
    f=OxmlElement('w:fldSimple');f.set(qn('w:instr'),'PAGE');ft._p.append(f)
    doc.core_properties.author=''
    return doc,ns

doc,ns=newdoc();para=ns['para']
p=para('第一轮：四份个案理解','Title');p.alignment=WD_ALIGN_PARAGRAPH.CENTER
p=para('v1.0｜AI个案理解稿｜研究者审阅待填写');p.paragraph_format.first_line_indent=Pt(0);p.alignment=WD_ALIGN_PARAGRAPH.CENTER
p=para('编号对应本轮分析底稿；逐字引文、语境和修订见同目录证据与过程记录。');p.paragraph_format.first_line_indent=Pt(0)
for i,c in enumerate(['C01','A01','B04','C06']):
    if i:doc.add_page_break()
    text=(ROOT/'03_复核稿'/(c+'_个案备忘录_v1.0.md')).read_text()
    for line in text.splitlines():
        if line.startswith('# '):para(line[2:],'Heading 1')
        elif line.startswith('## '):para(line[3:],'Heading 2')
        elif line.strip():para(line)
    p=doc.add_paragraph();p.paragraph_format.first_line_indent=Pt(0)
    m=next(x for x in meta if x['case']==c);ns['link'](p,'本个案原始校对稿',m['url'])
doc.core_properties.title='第一轮四份个案理解v1.0'
memo_path=ROOT/'第一轮_四份个案备忘录_v1.0.docx';doc.save(memo_path)

doc,ns=newdoc();para=ns['para']
p=para('第一轮任务与保存说明','Title');p.alignment=WD_ALIGN_PARAGRAPH.CENTER
p=para('2026年12月11日｜v1.0｜范围：个案理解');p.paragraph_format.first_line_indent=Pt(0);p.alignment=WD_ALIGN_PARAGRAPH.CENTER
para('本轮任务','Heading 1')
para('完整阅读C01、A01、B04、C06的校对稿，连同采访者提问和C06微信补充，逐人整理关系对象、时间线、经历、感受、行动及理解变化，形成连贯的个案备忘录。重要理解附原文位置，保留其他可能解释和待核查事项。')
para('所用背景','Heading 1')
para('研究问题：在亲子疏远及联系变化的叙述中，成年子女如何评价与父母的关系，并说明自己对相处方式的期待、取舍与调整？')
para('采用现行简明计划和四份最新可读校对文本。B04是家庭观、人际观较特别的参与者；C01为另一位参与者。B04指定排除的专业及身份细节在工作副本中省略。此前接触的尊重、自主、支持和责任等解释，记为已有前理解。')
para('任务指令与版本','Heading 1')
para('实际任务文本保存在00_任务与背景_v1.0.md。初稿为v0.1；回看原文与上下文后形成v1.0，保留七项修改、原文依据及逐版差异。后续按v1.1等版本追加研究者意见和修改理由。')
para('过程文件','Heading 1')
para('Word保存四份连贯个案理解；工作簿保存来源、阅读范围、关系和时间线、40条关键引文、解释备选、核查事项与运行记录；工作档案ZIP保存编号底稿、任务、初稿、修订稿和核查脚本。原始文件继续通过来源链接定位。')
para('本轮工作由当前Codex会话完成，研究者审阅栏待填写。引文已作文本匹配与AI上下文回看；后续意见直接按个案编号、段落或原句记录。')
p=doc.add_paragraph();p.paragraph_format.first_line_indent=Pt(0)
ns['link'](p,'个案细读参考：Smith与Osborn（2015）','https://doi.org/10.1177/2049463714541642')
doc.core_properties.title='第一轮任务与保存说明v1.0'
task_path=ROOT/'第一轮_任务与保存说明_v1.0.docx';doc.save(task_path)

# Black full-grid workbook, with explicit fonts for Chinese and Latin runs.
wb=Workbook();wb.remove(wb.active)
thin=Side(style='thin',color='000000')
def richcell(text,bold=False):
    text=str(text)
    chunks=re.findall(r'[\x00-\x7f]+|[^\x00-\x7f]+',text)
    return CellRichText([TextBlock(InlineFont(rFont='Times New Roman' if ch.isascii() else '宋体',sz=10.5,b=bold,color='000000'),ch) for ch in chunks]) if chunks else ''
def sheet(name,headers,rows,widths):
    ws=wb.create_sheet(name);ws.freeze_panes='A2';ws.sheet_view.showGridLines=False
    for rownum,row in enumerate([headers]+rows,1):
        h=24
        for col,(value,width) in enumerate(zip(row,widths),1):
            cell=ws.cell(rownum,col);cell.value=richcell(value,rownum==1)
            cell.font=Font(name='宋体',size=10.5,bold=rownum==1,color='000000')
            cell.border=Border(left=thin,right=thin,top=thin,bottom=thin)
            cell.alignment=Alignment(horizontal='center' if rownum==1 else 'left',vertical='top',wrap_text=True)
            units=sum(1 if ord(c)<128 else 2 for c in str(value))
            h=max(h,15*max(1,math.ceil(units/max(1,width-2)))+8)
        ws.row_dimensions[rownum].height=min(300,h)
    for i,w in enumerate(widths,1):ws.column_dimensions[__import__('openpyxl').utils.get_column_letter(i)].width=w
    ws.auto_filter.ref=ws.dimensions;ws.print_options.horizontalCentered=True
    ws.sheet_properties.pageSetUpPr.fitToPage=True;ws.page_setup.orientation='landscape';ws.page_setup.paperSize=ws.PAPERSIZE_A4;ws.page_setup.fitToWidth=1;ws.page_setup.fitToHeight=0
    ws.print_title_rows='1:1'
    return ws

sheet('使用说明',['项目','内容'],[
['本轮范围','四个个案的经历与意义理解；来源与版本、引文和上下文核查。'],
['产出状态','AI个案理解稿v1.0；研究者审阅待填写。'],
['阅读顺序','C01、A01、C06、B04；各个案分别整理，Word按C01、A01、B04、C06展示。'],
['模型记录','当前Codex会话；具体模型产品版本及运行参数未向工具提供；本轮未调用外部模型API。'],
['数据快照','本轮编号底稿与来源校验值见档案；B04隐私相关段落以方括号标记省略。'],
['版本保存','v0.1初稿与v1.0复核稿均保留；今后的v1.1等版本继续追加，修改理由与意见来源一并保存。'],
['意见填写','在研究者意见表按个案／段落写明意见和依据；需要修改的原句可直接粘贴。']
],[22,105])
sheet('来源与范围',['个案','源文件与修改时间','来源链接','原文件MD5','本轮底稿SHA256','阅读范围与状态'],[
[m['case'],m['title']+'\n'+str(m.get('modified_time','')),m['url'],m.get('md5_checksum',''),m['working_text_sha256'],f"{len(pars[m['case']])}条编号记录；"+('P001-P111及W001-W031' if m['case']=='C06' else 'P001-P'+f"{len(pars[m['case']]):03}")+'；AI完整通读，隐私省略保留标记；待研究者审阅'] for m in meta
],[10,38,60,36,66,55])
sheet('关系对象',['个案','关系对象','在叙述中的位置','来源段落'],rel['relations'],[10,24,80,50])
sheet('时间线',['个案','阶段','本人叙述的经过','来源段落','时间与来源说明'],rel['timeline'],[10,26,72,48,58])
sheet('关键引文',['引文编号','位置与说话者','逐字引文','上下文','与个案理解的联系','核查及审阅状态'],[
[q['id'],q['pid']+'\n'+q['time']+'\n'+q['speaker'],q['quote'],q['context'],q['use'],q['quote_check']+'\n'+q['context_check']+'\n'+q['human_review']] for q in ev
],[16,23,66,72,42,42])
sheet('其他理解与核查',['个案','事项','其他理解或问题','依据段落','本轮记录'],rel['checks'],[10,18,80,54,55])
sheet('修改记录',['个案','时间及版本','修改前','修改后','修改理由与依据','执行者及人工状态'],[
[x['case'],x['time']+'\n'+x['from_version']+' → '+x['to_version'],x['before'],x['after'],x['reason'],x['actor']+'\n'+x['human_review']] for x in rev
],[10,35,65,85,75,40])
log=[json.loads(x) for x in (ROOT/'04_过程记录'/'运行记录.jsonl').read_text().splitlines() if x.strip()]
sheet('运行记录',['时间','事件','工作内容','范围或状态'],[[x['time'],x['event'],x.get('detail',''),x.get('range',x.get('scope',x.get('status','')))] for x in log],[31,30,110,75])
sheet('研究者意见',['意见编号','个案／段落','研究者意见','原文依据或替代理解','处理与修改理由','研究者／日期'],[['待填写','','','','','']],[16,24,70,70,70,28])
book_path=ROOT/'第一轮_证据与过程记录_v1.0.xlsx';wb.save(book_path)

# Preserve the production code alongside the data and decisions.
scripts=ROOT/'04_过程记录'/'脚本';scripts.mkdir(exist_ok=True)
for f in ['prepare_round1.py','redact_b04.py','revise_round1.py','build_round1.py']:
    shutil.copyfile(Path('/workspace/scratch/round1_private')/f,scripts/f)
with (ROOT/'04_过程记录'/'运行记录.jsonl').open('a') as f:
    f.write(json.dumps({'time':now(),'event':'生成可编辑成果文件','detail':'生成任务Word、四份个案备忘录Word与证据过程工作簿；保留制作脚本。','status':'准备核对排版与档案'},ensure_ascii=False)+'\n')
print(json.dumps({'memo':str(memo_path),'task':str(task_path),'workbook':str(book_path),'quotes':len(ev),'sheets':len(wb.worksheets)},ensure_ascii=False))
