from pathlib import Path
import json,datetime,re,hashlib,difflib
root=Path('/workspace/主题分析/第一轮_个案理解_2026-12-11')
now=lambda:datetime.datetime.now(datetime.timezone.utc).astimezone(datetime.timezone(datetime.timedelta(hours=8))).isoformat(timespec='seconds')
edits={
'C01':[
('联系频率适中、稳定而自然','联系不算频繁、稳定而自然','C01-P011本人说不算频繁；改为贴近原文的频率描述。'),
('父亲态度变化包含本人观察、母亲转述及他对父亲想法的推测。','父亲态度变化包含本人观察、母亲转述及他对父亲想法的推测。早期父亲来电、他在恢复初期推测父亲不会先发消息、当前父亲主动分享，分别放在各自阶段理解。【C01-P044、P113、P011—P018】','回看不同阶段的主动联系，保留时间位置，防止将某阶段推测扩展为父亲始终不主动。')],
'A01':[
('对未来，她愿意继续有限往来，并设想承担经济上的帮助；情感上无微不至的照顾则使她想到进一步远离。','对未来，她愿意继续有限往来，并在有余力时提供经济帮助，甚至愿分出较大比例；情感上无微不至的照顾则使她想到进一步远离。','A01-P078同时说明余力条件及可分一半或一大半；保存这两个限定，区别于采访者P079最基本的概括。'),
('她表达的是对改善方式缺少把握，同时珍惜当前距离带来的轻松。','这些段落可以理解为：她对改善方式缺少把握，同时珍惜当前距离带来的轻松。','将跨段意义联系明确标为本轮提出的理解，与本人明确表述区分。')],
'B04':[
('与母亲停止联系的具体年月存在多次口头修正；后段爸爸或父亲的指称按具体上下文判断；现稿33:15至39:09等时间戳跳跃可结合原始记录核实。','与母亲停止联系的具体年月在2024、2025、2026等回顾中反复修正，先保留她报告的经过与持续距离，年月留待核对；P102、P137明确指继父，其他爸爸或父亲称谓按上下文逐条定位；现稿33:15后转至39:09、48:07后转至52:00的时间戳跳跃，结合原始记录核实。','回看B04-P024—P033、P102、P137、P128—P129及P150—P151，保存日期不确定性与称谓上下文。')],
'C06':[
('目前仍有双向经济往来和照顾。她过去会寻求情感支持，后来逐渐停止，保留事务交流。','目前仍有双向经济往来和照顾。她也确认沟通发生了一点变化：尽量少说引发评判的话，转为“事与事”的沟通。她过去会寻求情感支持，后来逐渐停止，保留事务交流。【C06-P056—P058】','回看C06-P056先犹豫再肯定的回应及P058确认，补充她明确报告的有限变化。'),
('采访者多次用关系蛮好、孝顺和女性责任概括，也在她说有具体事件时转回一般性总结。','她在09:00已主动提出尊重不同生活方式。采访者随后多次用关系蛮好、孝顺和女性责任概括，也在她说有具体事件时转回一般性总结。','对照C06-P040与P049—P070，分清受访者主动提出的尊重与采访者后续概括。')]
}
revisions=[]
for case in ['C01','A01','B04','C06']:
    src=root/'02_初稿'/(case+'_个案备忘录_v0.1.md')
    text=src.read_text();new=text
    for old,replacement,reason in edits[case]:
        assert old in new,old
        new=new.replace(old,replacement,1)
        revisions.append({'time':now(),'case':case,'from_version':'v0.1','to_version':'v1.0','before':old,'after':replacement,'reason':reason,'actor':'当前Codex会话，AI上下文复核','human_review':'待研究者审阅'})
    (root/'03_复核稿'/(case+'_个案备忘录_v1.0.md')).write_text(new)
    (root/'04_过程记录'/(case+'_v0.1至v1.0.diff')).write_text(''.join(difflib.unified_diff(text.splitlines(keepends=True),new.splitlines(keepends=True),fromfile=src.name,tofile=case+'_个案备忘录_v1.0.md')))
(root/'04_过程记录'/'修改记录_v1.0.json').write_text(json.dumps(revisions,ensure_ascii=False,indent=2))
pars=json.loads((root/'04_过程记录'/'编号段落_v1.0.json').read_text())
by={p['id']:p for ps in pars.values() for p in ps}
ev=json.loads((root/'04_过程记录'/'引文清单_v0.1.json').read_text())
norm=lambda s:re.sub(r'\s+','',s)
for case in ['C01','A01','B04','C06']:
    num=0
    for q in ev:
        if q['case']!=case:continue
        num+=1;q['id']=f'{case}-E{num:02}';p=by[q['pid']]
        assert norm(q['quote']) in norm(p['text']),(q['pid'],q['quote'])
        q['time']=p['time'] or '微信／无时间戳';q['speaker']=p['speaker']
        q['quote_check']='逐字匹配通过（仅归一排版空白）'
        q['context_check']='AI已回看所列上下文；供研究者审阅'
        q['human_review']='待研究者审阅'
(root/'04_过程记录'/'引文清单_v1.0.json').write_text(json.dumps(ev,ensure_ascii=False,indent=2))
meta=json.loads((root/'04_过程记录'/'来源清单_v1.0.json').read_text())
for m in meta:
    case=m['case'];f=root/'01_分析底稿'/(case+'_编号底稿_v1.0.txt')
    m['working_text_sha256']=hashlib.sha256(f.read_bytes()).hexdigest()
    m['read_status']='本轮AI完整通读；隐私省略段保留标记'
    m['working_paragraph_count']=len(pars[case])
    m['human_review']='待研究者审阅'
(root/'04_过程记录'/'来源清单_v1.0.json').write_text(json.dumps(meta,ensure_ascii=False,indent=2))
with (root/'04_过程记录'/'运行记录.jsonl').open('a') as f:
    f.write(json.dumps({'time':now(),'event':'完成引文核查与上下文修订','detail':'40条关键引文逐字匹配通过；保存v0.1、v1.0、逐项修改说明及文本差异；研究者审阅状态待填写。','scope':'第一轮个案理解'},ensure_ascii=False)+'\n')
print({'quotes':len(ev),'revisions':len(revisions),'cases':4})
