from pathlib import Path
import json,re,hashlib,datetime,zipfile,math
import fitz
from docx import Document
from docx.oxml.ns import qn
from openpyxl import load_workbook
from openpyxl.cell.rich_text import CellRichText,TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Font,Border,Side,Alignment

R=Path('/workspace/主题分析/第一轮_个案理解_2026-12-11')
P=Path('/workspace/scratch/round1_private')
now=lambda:datetime.datetime.now(datetime.timezone.utc).astimezone(datetime.timezone(datetime.timedelta(hours=8))).isoformat(timespec='seconds')
pars=json.loads((R/'04_过程记录'/'编号段落_v1.0.json').read_text());by={p['id']:p for v in pars.values() for p in v}
quotes=json.loads((R/'04_过程记录'/'引文清单_v1.0.json').read_text())
norm=lambda t:re.sub(r'\s+','',t)
for q in quotes:
    assert norm(q['quote']) in norm(by[q['pid']]['text'])
    assert norm(q['quote']) in norm((P/(q['case']+'_retrieved.txt')).read_text())
ref_count=0
for case in ['C01','A01','B04','C06']:
    t=(R/'03_复核稿'/(case+'_个案备忘录_v1.0.md')).read_text()
    for q in re.findall('“([^”]+)”',t):assert norm(q) in norm('\n'.join(x['text'] for x in pars[case])),(case,q)
    for m in re.finditer(r'(C01|A01|B04|C06)-(P|W)(\d{3})(?:—(P|W)?(\d{3}))?',t):
        start=f'{m[1]}-{m[2]}{m[3]}';assert start in by,start;ref_count+=1
        if m[5]:assert f'{m[1]}-{m[4] or m[2]}{m[5]}' in by
doc_stats=[]
for f in R.glob('*.docx'):
    d=Document(f)
    for nm,cjk,size in [('Title','黑体',32),('Heading 1','黑体',24),('Heading 2','宋体',21),('Normal','宋体',21)]:
        s=d.styles[nm];rf=s.element.find('.//'+qn('w:rFonts'));assert rf.get(qn('w:eastAsia'))==cjk;assert rf.get(qn('w:ascii'))=='Times New Roman';assert s.element.find('.//'+qn('w:sz')).get(qn('w:val'))==str(size)
    pdf=fitz.open(P/'render'/(f.stem+'.pdf'))
    for pi,pg in enumerate(pdf):
        assert len(pg.get_text().strip())>20
        for bl in pg.get_text('dict')['blocks']:
            for ln in bl.get('lines',[]):
                for span in ln['spans']:
                    assert span['bbox'][0]>=15 and span['bbox'][2]<=pg.rect.width-12,(f.name,pi,span['text'])
    doc_stats.append({'file':f.name,'pages':len(pdf),'fonts':'pass','page_bounds':'pass'})
meta=json.loads((R/'04_过程记录'/'来源清单_v1.0.json').read_text())
for m in meta:
    m['redaction_paragraphs']=[p['id'] for p in pars[m['case']] if p['redaction']]
    assert m['working_text_sha256']==hashlib.sha256((R/'01_分析底稿'/(m['case']+'_编号底稿_v1.0.txt')).read_bytes()).hexdigest()
(R/'04_过程记录'/'来源清单_v1.0.json').write_text(json.dumps(meta,ensure_ascii=False,indent=2))
qa={'time':now(),'scope':'第一轮个案理解','cases':4,'numbered_records':sum(len(x) for x in pars.values()),'verified_quotes':len(quotes),'quote_checks':'原始可读文本及分析底稿均匹配','reference_checks':ref_count,'memo_versions':['v0.1','v1.0'],'recorded_revisions':7,'documents':doc_stats,'human_review':'待研究者审阅'}
(R/'04_过程记录'/'核查结果_v1.0.json').write_text(json.dumps(qa,ensure_ascii=False,indent=2))
with (R/'04_过程记录'/'运行记录.jsonl').open('a') as f:
    f.write(json.dumps({'time':now(),'event':'完成文件与证据核查','detail':'40条引文在来源可读文本及编号底稿均匹配；备忘录引语和引用编号检查通过；两份Word字体与分页核查通过。','status':'第一轮AI个案理解v1.0，待研究者审阅'},ensure_ascii=False)+'\n')

# Synchronise the workbook with the final audit events and privacy metadata.
book=R/'第一轮_证据与过程记录_v1.0.xlsx'
wb=load_workbook(book,rich_text=True)
ws=wb['运行记录'];ws.delete_rows(2,ws.max_row)
events=[json.loads(x) for x in (R/'04_过程记录'/'运行记录.jsonl').read_text().splitlines() if x.strip()]
thin=Side(style='thin',color='000000')
def rt(t):
    return CellRichText([TextBlock(InlineFont(rFont='Times New Roman' if s.isascii() else '宋体',sz=10.5,color='000000'),s) for s in re.findall(r'[\x00-\x7f]+|[^\x00-\x7f]+',str(t))])
for rowno,event in enumerate(events,2):
    vals=[event['time'],event['event'],event.get('detail',''),event.get('range',event.get('scope',event.get('status','')))]
    for col,val in enumerate(vals,1):
        c=ws.cell(rowno,col);c.value=rt(val);c.font=Font(name='宋体',size=10.5,color='000000');c.border=Border(left=thin,right=thin,top=thin,bottom=thin);c.alignment=Alignment(vertical='top',horizontal='left',wrap_text=True)
    ws.row_dimensions[rowno].height=65
ws.auto_filter.ref=ws.dimensions
ws=wb['来源与范围']
for i,m in enumerate(meta,2):
    # Cell 6 continues to record the full reading range; privacy identifiers live in JSON.
    assert str(ws.cell(i,1).value)==m['case']
wb.save(book)
wb2=load_workbook(book,rich_text=True)
assert wb2['关键引文'].max_row==41
assert wb2['修改记录'].max_row==8
assert wb2['运行记录'].max_row==len(events)+1
for ws in wb2:
    for row in ws:
        for c in row:
            if c.value is None:continue
            assert c.border.left.color.rgb=='00000000'

readme='''# 第一轮个案理解工作档案 v1.0\n\n本轮范围：C01、A01、B04、C06四份个案的完整经历与意义理解。\n\n主读文件：第一轮_四份个案备忘录_v1.0.docx（8页）。任务说明为1页；工作簿保存来源、关系、时间线、引文、其他理解、核查事项、七项修改及运行记录。\n\n01_分析底稿：实际使用的编号文本。B04身份相关内容以省略标记处理；原文件由来源链接定位。\n02_初稿：四份v0.1原样保留。\n03_复核稿：上下文回看后的四份v1.0。\n04_过程记录：来源版本、校验值、任务背景、引文核查、修改记录和差异文件，以及制作核查脚本。\n\n文档与表格的核查为本轮AI与脚本完成，研究者审阅栏待填写。研究者意见按个案、段落或原句记录；后续修订保存为v1.1等新版本，附修改理由，前版继续保留。\n\n本轮使用的具体任务文本见00_任务与背景_v1.0.md。准备脚本为过程辅助，实际分析输入以本档案中冻结的编号底稿为准。\n'''
(R/'阅读说明.md').write_text(readme)
manifest=[]
for f in sorted(R.rglob('*')):
    if f.is_file() and f.suffix!='.zip' and f.name!='文件校验清单_v1.0.json':manifest.append({'path':str(f.relative_to(R)),'size':f.stat().st_size,'sha256':hashlib.sha256(f.read_bytes()).hexdigest()})
(R/'文件校验清单_v1.0.json').write_text(json.dumps(manifest,ensure_ascii=False,indent=2))
archive=R/'第一轮_可追溯工作档案_v1.0.zip'
with zipfile.ZipFile(archive,'w',zipfile.ZIP_DEFLATED) as z:
    for f in sorted(R.rglob('*')):
        if f.is_file() and f!=archive:z.write(f,arcname=str(f.relative_to(R)))
with zipfile.ZipFile(archive) as z:
    assert z.testzip() is None
    assert all('retrieved' not in x for x in z.namelist())
print(json.dumps({'qa':qa,'archive_files':len(manifest)+1,'archive_size':archive.stat().st_size,'outputs':[{ 'name':f.name,'size':f.stat().st_size,'md5':hashlib.md5(f.read_bytes()).hexdigest()} for f in R.iterdir() if f.suffix in ['.docx','.xlsx','.zip']]},ensure_ascii=False))
