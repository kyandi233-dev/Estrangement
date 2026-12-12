from pathlib import Path
import json,re,hashlib
root=Path('/workspace/主题分析/第一轮_个案理解_2026-12-11')
private=Path('/workspace/scratch/round1_private')
allp=json.loads((private/'original_paragraphs.json').read_text())
repl={
'00:01:10':'B04(00:01:10): 就可以听出来吗？我是个女的，我是个女士，然后我今年30整。［教育与职业身份细节已按要求省略］',
'00:01:27':'Q1(00:01:27): ［涉及教育职业身份的追问已省略］',
'00:01:36':'B04(00:01:36): ［教育、职业与具体个人计划等身份细节已省略］',
'00:12:34':'B04(00:12:34): 主要就是我妈妈，她非常喜欢管我，她明明她不参与我的生活。［其后涉及教育选择与专业的细节已省略，原段由来源链接保留］',
'00:12:59':'B04(00:12:59): 我真的非常讨厌这个专业。［本段其余专业与教育身份细节已按要求省略］',
'00:29:30':'B04(00:29:30): ［职业关系示例中的身份细节已省略］',
'00:41:01':'B04(00:41:01): ［居住地点与教育职业身份细节已省略］'
}
for p in allp['B04']:
    original=p['text']
    if p['time'] in repl:p['text']=repl[p['time']]
    elif p['time']=='00:29:08':p['text']=original.split('导致我所有')[0]+'［后续职业关系示例已省略］'
    else:
        # Keep surrounding relational statements; mark identity-related substitutions explicitly.
        p['text']=re.sub(r'考博士|考博|读博|博士', '［个人计划］',p['text'])
        p['text']=p['text'].replace('国外','［地点省略］')
    if original!=p['text']:
        p['redaction']='专业／教育职业身份相关内容省略或以方括号标记；原文由来源文件保留'
for c,pars in allp.items():
    (root/'01_分析底稿'/(c+'_编号底稿_v1.0.txt')).write_text('\n'.join(f'[{p["id"]}] {p["text"]}' for p in pars))
(root/'04_过程记录'/'编号段落_v1.0.json').write_text(json.dumps(allp,ensure_ascii=False,indent=2))
meta=json.loads((root/'04_过程记录'/'来源清单_v1.0.json').read_text())
for m in meta:
    f=root/'01_分析底稿'/(m['case']+'_编号底稿_v1.0.txt')
    m['working_text_sha256']=hashlib.sha256(f.read_bytes()).hexdigest()
    m['redaction_paragraphs']=[p['id'] for p in allp[m['case']] if p['redaction']]
(root/'04_过程记录'/'来源清单_v1.0.json').write_text(json.dumps(meta,ensure_ascii=False,indent=2))
print('working transcripts saved; B04 identity exclusions marked')
