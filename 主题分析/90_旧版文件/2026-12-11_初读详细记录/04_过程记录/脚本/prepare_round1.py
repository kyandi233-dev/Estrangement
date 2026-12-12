from pathlib import Path
import json,re,hashlib,datetime
root=Path('/workspace/主题分析/第一轮_个案理解_2026-12-11')
private=Path('/workspace/scratch/round1_private')
for d in ['01_分析底稿','02_初稿','03_复核稿','04_过程记录']:(root/d).mkdir(exist_ok=True)
meta=json.loads((private/'source_metadata.json').read_text())
records={}
for case in ['C01','A01','B04','C06']:
    raw=(private/(case+'_retrieved.txt')).read_text()
    lines=[x.strip() for x in raw.splitlines() if x.strip()]
    pars=[];wechat=False;w=0
    for i,line in enumerate(lines,1):
        if line.startswith('后续微信'):wechat=True
        if wechat:
            w+=1;pid=f'{case}-W{w:03}'
        else:pid=f'{case}-P{i:03}'
        t=re.search(r'\((\d{2}:\d{2}:\d{2})\)',line)
        sp=re.match(r'^(Q\d|A01|B04|C01|C06)',line)
        pars.append({'id':pid,'text':line,'time':t[1] if t else '', 'speaker':sp[1] if sp else '', 'redaction':''})
    records[case]=pars
    if case!='B04':
        (root/'01_分析底稿'/(case+'_编号底稿_v1.0.txt')).write_text('\n'.join(f'[{p["id"]}] {p["text"]}' for p in pars))
    m=next(x for x in meta if x['case']==case)
    m['retrieved_text_sha256']=hashlib.sha256(raw.encode()).hexdigest()
    m['paragraph_count']=len(pars)
    m['read_status']='待完整通读'
(private/'original_paragraphs.json').write_text(json.dumps(records,ensure_ascii=False,indent=2))
(root/'04_过程记录'/'来源清单_v1.0.json').write_text(json.dumps(meta,ensure_ascii=False,indent=2))
now=datetime.datetime.now(datetime.timezone.utc).astimezone(datetime.timezone(datetime.timedelta(hours=8))).isoformat(timespec='seconds')
with (root/'04_过程记录'/'运行记录.jsonl').open('a') as f:
    f.write(json.dumps({'time':now,'event':'建立任务与来源版本','detail':'保存用户本轮指令、任务背景、四份最新可读文本来源信息与校验值；C06含微信补充。','status':'第一轮个案理解'},ensure_ascii=False)+'\n')
print({c:len(p) for c,p in records.items()})
