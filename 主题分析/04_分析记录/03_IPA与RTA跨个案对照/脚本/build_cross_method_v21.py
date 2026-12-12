# -*- coding: utf-8 -*-
"""
生成 IPA 与 RTA 跨个案正式对照备忘录（v2.1 简洁学术修订版）：
- 整合 IPA 跨个案经验分析 v2.1 与 RTA 跨材料主题分析 v2.1
- 依据研究设计方案 v1.2 第六节，使用简洁自然的学术中文撰写
"""
import json
import re
import shutil
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

REC_ROOT = Path(r"G:\我的云端硬盘\AAAWORK\S-2026-2027-Fall\家庭心理学\访谈作业\主题分析\04_分析记录")
sys.path.insert(0, str(REC_ROOT))
import round2_common as r2c

OUT_DIR = REC_ROOT / "03_IPA与RTA跨个案对照" / "v2"

V21_BANNED = [
    "吃不饱", "唬住", "倒打一耙", "兜底", "打转", "浇疲", "破盲", "破防",
    "买断", "咬合", "咬牙", "洗白", "上锁", "微酸", "不卷", "顺势守死", "正合其意",
    "话柄", "皆大欢喜", "止损态", "低接触态", "有限退后态", "分居稳态", "跨出家门",
    "拆块", "切块", "单一坏人", "回到单案核对可见", "本轮已同步落实调整", "遵照研究者",
    "告别表层词", "彻底删去", "严禁再停", "懒惰做法", "零遗漏", "无拼凑", "此事实必须保真",
    "保留原文差异", "双媒介差", "问卷穿透", "重联又欲减", "重联却上锁", "打破好心",
    "无解遗憾", "无解惋惜", "温和港湾支持", "全盘替代支持", "唯一一对父母", "低期待快乐",
    "蓄水池", "填平", "往国外考博", "泼冷水", "托底", "死结", "说人话", "推敲深度",
    "第二轮分析不再把", "严禁再", "摆布", "收摊", "心里想躲", "贴回去", "搭手",
    "模块化", "耗竭", "分化重组", "可得性", "不可通约", "距离协商", "自主门槛",
    "归属威胁", "结构偏斜", "价值贬抑", "自我暴露", "工具性", "替代性支持", "替代支持系统",
    "自反性", "穿透", "主客共构", "双向互证", "成就导向控制", "单向权威", "心理归宿",
    "高密度", "TA 毕竟", "TA毕竟", "非控制性", "物理与沟通区隔", "空间抽离",
    "整合立场", "交互条件", "信念重构", "悬置消耗", "解绑", "理论校验"
]


def check_clean(text: str, label: str):
    r2c.check_text_clean(text, label, allow_huanxiang_in_quotes=True)
    cleaned = re.sub(r"“[^”\n]*(?:幻想|收摊)[^”\n]*”", "“（原话引文）”", text)
    hits = [w for w in V21_BANNED if w in cleaned]
    assert not hits, f"[{label}] 命中禁用表达: {hits}"
    stiff_zhi = re.findall(r"之(?:作用|立场|区别|相劝|需要|论述)", cleaned)
    assert not stiff_zhi, f"[{label}] 命中生硬“之”字结构: {stiff_zhi}"


def build_cross_data():
    data = {
        "title": "IPA 与 RTA 跨个案正式对照备忘录（v2.1）",
        "version": "v2.1",
        "date": "2026-12-12",
        "convergent_findings": [
            {
                "id": "CF-01",
                "claim": "心里产生反感早于实际分开，经济、住处与信息条件决定能退多远",
                "ipa_basis": "IPA-GET-02 还原了每个人反感与行动之间的时间差：C01 高中感觉还是孩子走不掉，直至上班且朋友在外租房才搬离；B04 高三因不了解好大学学费和助学贷款只能听话，本科及工作五年独立加上继父家可住，才有余地维持隔绝并考虑出国考博；A01 依靠住校减少回家但仍领生活费；C06 虽独立谋生却因老人办事无助被牵回。",
                "rta_basis": "RTA-T02 第一部分将收入、住房和信息条件归纳为现实前提，说明拉开距离不光靠态度决心，也受现实资源限制（Reczek et al., 2023）。",
            },
            {
                "id": "CF-02",
                "claim": "磨损沟通意愿的不是缺钱少物，而是以关心为名的控制与代际观念冲突",
                "ipa_basis": "IPA-GET-01 逐案还原了父母如何控制子女：C01 社交被连续电话催归且同伴前难堪；A01 物质充裕却被强加考公考研实习指标；B04 被不管日常的生母胁迫填报志愿；C06 面对偏心与花钱体检建家反遭斥责，并与 B04 继父和姥姥的宽容态度形成反例对比。",
                "rta_basis": "RTA-T01 解释了父母怎样将“关心”转化为不让商量的指令，以及 C06-P052 中两代人对“花钱尽孝”的不同理解如何带来受挫（Bengtson & Roberts, 1991）。",
            },
            {
                "id": "CF-03",
                "claim": "子女把人与事分开安排相处边界，实际状态比问卷分组复杂得多",
                "ipa_basis": "IPA-GET-03 展示各人怎样把亲人对象、给钱、办事与谈心切开：C01 停父联母、分居后借视频日常互动；B04 体谅生父而只隔离生母；A01 约定将来按余力多给钱但拒绝贴身心理照料；C06 经济未断而重联仅限就事论事帮忙、不谈个人生活。",
                "rta_basis": "RTA-T02 第二部分结合 n = 31 问卷核查，指出同在“重联组”的 C01 和 C06 走向相反，单看联系频率会误判关系质量（Scharp, 2019；Gilligan et al., 2022；Song & Sun, 2026）。",
            },
            {
                "id": "CF-04",
                "claim": "“毕竟是父母”的观念与对家庭温暖的向往，共同决定疏离后心理感受的走向",
                "ipa_basis": "IPA-GET-04 细读了四人分岔后的感受：C01 靠分居与父亲改观获得踏实；B04 在早年受挫、继父拒生二胎护她带来的半年震撼及长期思考下看淡血缘，并因一直有姥姥继父爱护而轻松快乐；A01 与 C06 则在缺乏其他亲人替代、父母又未改观的情况下，保留对温暖家的向往同时承受遗憾或愧疚。",
                "rta_basis": "RTA-T03 说明文化规范并不只是旁观压力，同时借助 Agllias（2018）剖析 A01-P064 与 C06-P060/080/106/W018 对温暖家庭支持的真实需要，完整解释了心理结局为何不同。",
            },
        ],
        "bidirectional_revisions": [
            {
                "id": "BR-01",
                "direction": "IPA 帮助 RTA：守住人物关系、时间线与对话背景",
                "ipa_input": "IPA 逐案核对厘清 B04 后半段“爸爸”大多指第一任继父、生父早年另组家庭、C01-P037 晚九点催归只是平时举例，以及 C06 语音害羞回避而微信才说清重男轻女与身体阻拦。",
                "rta_question": "跨材料合并代码时，怎样防止把继父混作生父，又怎样防止把访谈员先提出的“励志”“反哺”“非常孝顺”误当成受访者主动观点？",
                "outcome": "RTA 编码池在每条编码上写明具体人物对象，将访谈互动、语音与文字表达差异及问卷误差单独列在第四节反思，保证三大主题围绕当事人实感展开。",
            },
            {
                "id": "BR-02",
                "direction": "RTA 推动 IPA：拿跨材料问题回头重读单案细节",
                "ipa_input": "RTA 把四个人放在一起比较“物质不缺但缺乏心理支持”（A01 vs C06）、“传统观念下的内疚感”（C06 vs B04）以及“重联真正靠什么维持”（C01 vs C06）。",
                "rta_question": "为什么 A01 觉得轻松却说出“期望得到拯救”（P064）？为什么 B04 传统姥姥也劝和（P071）她却能拒绝得那么干脆？C06 的疲惫里究竟包含哪几层？",
                "outcome": "促使 IPA 回到各单案深挖：把 A01-P064 拆解为压力需要与怕添阴影顾虑，把 C06-P052 与 P060 分层细读，并将 B04 的转变界定为早年失望、震撼经历与长期思考的合力结果。",
            },
        ],
        "open_boundaries": [
            "1. 隐私保留界线：B04 逐字稿中 P128–129（约 6 分钟）、P150–151（约 4 分钟）的间隔及 P163 掩码，属于按本人要求删去隐藏专业信息的结果（P155, P157），分析严守公开文本，不做无据猜测。",
            "2. 单方叙述视角局限：全部材料仅来自成年子女一方，凡涉及子女对他方心理的推测（如 C01 猜父亲为何态度软化、B04 猜生母要钱数额、C06 猜“可能觉得男养老”），均明确标作受访者自身理解（Carr et al., 2015）。",
            "3. 待听录音核对的词：C01-P080 文本中的“逆光风”疑为语音转写误差（结合语境疑指“那功夫”），已在核查清单中保留，供后续对照原录音确认。",
        ],
    }

    def chk(o, p=""):
        if isinstance(o, dict):
            for k, v in o.items():
                chk(v, f"{p}.{k}")
        elif isinstance(o, list):
            for i, v in enumerate(o):
                chk(v, f"{p}[{i}]")
        elif isinstance(o, str):
            check_clean(o, p)

    chk(data, "CROSS_METHOD_JSON")
    return data


def write_xlsx(data: dict, out_xlsx: Path):
    wb = Workbook()
    ws0 = wb.active
    ws0.title = "两法共同结论"
    thin = Side(border_style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hfill = PatternFill("solid", fgColor="EFEFEF")
    hfont = Font(name="宋体", size=10.5, bold=True, color="000000")
    bfont = Font(name="宋体", size=10, color="000000")

    def style(ws, headers, rows, widths, center_cols=None):
        ws.append(headers)
        for r in rows:
            ws.append(r)
        for r_idx in range(1, ws.max_row + 1):
            for c_idx in range(1, len(headers) + 1):
                cell = ws.cell(row=r_idx, column=c_idx)
                cell.border = border
                if r_idx == 1:
                    cell.font = hfont
                    cell.fill = hfill
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                else:
                    cell.font = bfont
                    is_c = center_cols and c_idx in center_cols and len(str(cell.value or "")) < 16
                    cell.alignment = Alignment(horizontal="center" if is_c else "left", vertical="top", wrap_text=True)
        for idx, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(idx)].width = w
        ws.freeze_panes = "A2"

    style(
        ws0,
        ["编号", "共同结论", "IPA 个案证据", "RTA 跨材料论证"],
        [[c["id"], c["claim"], c["ipa_basis"], c["rta_basis"]] for c in data["convergent_findings"]],
        [10, 36, 56, 52],
        center_cols={1},
    )

    ws1 = wb.create_sheet("双向启发与修订")
    style(
        ws1,
        ["编号", "影响方向", "发现的线索", "引发的问题", "最后落实的修改"],
        [[b["id"], b["direction"], b["ipa_input"], b["rta_question"], b["outcome"]] for b in data["bidirectional_revisions"]],
        [10, 30, 44, 44, 48],
        center_cols={1},
    )

    ws2 = wb.create_sheet("材料边界与待核事项")
    style(
        ws2,
        ["序号", "边界说明与核查要求"],
        [[i, txt] for i, txt in enumerate(data["open_boundaries"], 1)],
        [10, 120],
        center_cols={1},
    )

    wb.save(out_xlsx)
    print("Wrote:", out_xlsx)


def build_markdown(data: dict) -> str:
    md = """# IPA 与 RTA 跨个案正式对照备忘录（v2.1）

- **对照材料**：[IPA跨个案经验分析_v2.1_修订稿.md](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/01_IPA个案分析/跨个案经验分析/v2/IPA跨个案经验分析_v2.1_修订稿.md)（245 条逐句注释、37 条跨段联系、4 组跨案经验群组 `IPA-GET-01` – `GET-04`）与 [RTA主题分析_v2.1_修订稿.md](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/02_RTA编码与主题/跨材料主题分析/v2/RTA主题分析_v2.1_修订稿.md)（222 条代码、3 个实质主题 `RTA-T01` – `T03` 及第四节独立方法反思）；详表见 [跨方法对照与修订记录_v2.1.xlsx](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/03_IPA与RTA跨个案对照/v2/跨方法对照与修订记录_v2.1.xlsx)。
- **对照目的**：依照研究方案 `v1.2` 第六节“共享原文、分别分析、相互对照”的要求，总结两种方法共同确立的四项结论，以及它们在分析过程中如何互相提问、彼此补充和修正。

---

## 一、两种方法共同得出的四项主要结论

IPA 侧重顺着每个人的经历理解感受变化，RTA 侧重打散个案、围绕研究问题总结跨材料的共同模式。两套分析完成后，结论清晰汇合在以下四点上：

"""
    for c in data["convergent_findings"]:
        md += f"""### {c['id']}：{c['claim']}
- **IPA 的个人经验证据**：{c['ipa_basis']}
- **RTA 的跨材料分析**：{c['rta_basis']}

"""

    md += """---

## 二、两种方法在回答研究问题上的分工互补

| 对比方面 | IPA（关注具体的人与完整历程） | RTA（关注跨材料的共同模式与道理） | 结合起来的学术收获 |
| --- | --- | --- | --- |
| **人物指代与经历保真** | 守住每位受访者的家庭结构图（分清 `B04` 生父与继父、核对 `C01-P037` 例证位置），保留同一人说话中的迟疑和矛盾 | 归纳“以关心为名的控制”“花钱尽孝遭到否定（`C06-P052`）”及对照个案，提出跨材料的解释命题 | 既看到共同困扰，又不把四个家庭的具体关系写扁 |
| **生活条件与边界变化** | 贴着求学、上班、租房和父母变老等生活节点，看清同一人为什么在不同阶段作出不同选择 | 总结“离开的现实条件”与“把对象、钱、事、谈心分开处理”，并对照 `n = 31` 问卷校对表面分类 | 避免只凭主观态度谈疏远，看清经济和信息对人有多重要 |
| **血缘观念与内心向往** | 保护个案特有的复杂情绪（如 `A01` 既满意又遗憾、`C06` 又愧疚又羡慕、`B04` 多年思辨） | 把“毕竟是父母”放作贯穿线索，结合 Agllias（2018）讲清年轻人为什么一边躲、一边又羡慕家庭温暖 | 看懂“不想回控制里去”和“想要温暖的家”为什么能同时存在 |
| **方法规范与反思** | 每分析完一案写下悬置备忘（bracketing），尽量不拿前一人经历预设后一人 | 把访谈交互引导、语音文字差异与问卷偏差单列在第四节，不混进实质主题 | 各自遵守本身的方法要求，同时一起支撑最后的课程报告 |

---

## 三、两种方法如何互相推动修改

依照“先做 IPA 了解个人 → 做 RTA 编码找共同模式 → 回过头校正 IPA 单案理解”的流程，两边具体促成了以下调整：

"""
    for b in data["bidirectional_revisions"]:
        md += f"""### {b['id']}：{b['direction']}
- **带出的问题来源**：{b['ipa_input']}
- **提出的关键追问**：{b['rta_question']}
- **最后落实的结果**：{b['outcome']}

"""

    md += """---

## 四、研究边界与最后撰写课程报告的建议结构

### （一）必须守住的文本边界
"""
    for ob in data["open_boundaries"]:
        md += f"{ob}\n\n"

    md += """### （二）最后撰写课程研究报告的建议骨架
按照研究方案“以 RTA 主题为正文主线、保留 IPA 个案深度并附带方法反思”的设计，最终课程报告可以直接按这四块来写：
1. **研究背景与方法**：说明研究问题、双方法分工、31 份问卷的背景作用及 4 份深度访谈（含微信补充）的来源，交代 AI 辅助整理与研究者监督的边界（Jowsey et al., 2025；Braun & Clarke, 2019）。
2. **四位受访者基本画像（吸收 IPA 成果）**：用一张简明表交代各人真正疏远谁、实际靠谁生活以及关键经历，作为阅读后文的背景锚点。
3. **主题结果（采用 `RTA-T01` – `T03` 三大主题）**：按“日常控制与标准冲突 → 现实条件与人/钱/事的界限划分 → 血缘观念、支持向往及心理分化”展开，中间穿插四人对比与原话分析。
4. **方法反思与讨论**：单列说明访谈互动带动、语音文字差异与问卷标签限制，并讨论这些发现对理解当代中国青年亲子关系与心理支持的启发。

---

## 五、参考文献

- Agllias, K. (2018). Missing family: The adult child’s experience of parental estrangement. *Journal of Social Work Practice*, *32*(1), 59–72. https://doi.org/10.1080/02650533.2017.1326471
- Bengtson, V. L., & Roberts, R. E. L. (1991). Intergenerational solidarity in aging families: An example of formal theory construction. *Journal of Marriage and the Family*, *53*(4), 856–870. https://doi.org/10.2307/352993
- Braun, V., & Clarke, V. (2019). Reflecting on reflexive thematic analysis. *Qualitative Research in Sport, Exercise and Health*, *11*(4), 589–597. https://doi.org/10.1080/2159676X.2019.1628806
- Braun, V., & Clarke, V. (2021). One size fits all? What counts as quality practice in (reflexive) thematic analysis? *Qualitative Research in Psychology*, *18*(3), 328–352. https://doi.org/10.1080/14780887.2020.1769238
- Byrne, D. (2022). A worked example of Braun and Clarke’s approach to reflexive thematic analysis. *Quality & Quantity*, *56*(3), 1391–1412. https://doi.org/10.1007/s11135-021-01182-y
- Carr, K., Holman, A., Abetz, J., Koenig Kellas, J., & Vagnoni, E. (2015). Giving voice to the silence of family estrangement: Comparing reasons of estranged parents and adult children in a nonmatched sample. *Journal of Family Communication*, *15*(2), 130–140. https://doi.org/10.1080/15267431.2015.1013106
- Gilligan, M., Suitor, J. J., & Pillemer, K. (2022). Patterns and processes of intergenerational estrangement: A qualitative study of mother–adult child relationships across time. *Research on Aging*, *44*(5–6), 436–447. https://doi.org/10.1177/01640275211036966
- Jowsey, T., Braun, V., Clarke, V., Lupton, D., & Fine, M. (2025). We reject the use of generative artificial intelligence for reflexive qualitative research. *Qualitative Inquiry*. Advance online publication. https://doi.org/10.1177/10778004251401851
- Pietkiewicz, I., & Smith, J. A. (2014). A practical guide to using interpretative phenomenological analysis in qualitative research psychology. *Psychological Journal*, *20*(1), 7–14. https://doi.org/10.14691/CPPJ.20.1.7
- Reczek, R., Stacey, L., & Thomeer, M. B. (2023). Parent–adult child estrangement in the United States by gender, race/ethnicity, and sexuality. *Journal of Marriage and Family*, *85*(2), 494–517. https://doi.org/10.1111/jomf.12898
- Scharp, K. M. (2019). “You’re not welcome here”: A grounded theory of family distancing. *Communication Research*, *46*(4), 427–455. https://doi.org/10.1177/0093650217715542
- Smith, J. A., Flowers, P., & Larkin, M. (2009). *Interpretative phenomenological analysis: Theory, method and research*. SAGE Publications.
- Song, X., & Sun, N. (2026). “Like talking to the wall”: Family estrangement of China’s Gen Z. *Family Relations*, *75*(4), 2972–2989. https://doi.org/10.1111/fare.70182
"""
    check_clean(md, "IPA与RTA跨个案正式对照备忘录_v2.1.md")
    return md


def build_process_md() -> str:
    txt = """# IPA 与 RTA 跨个案对照过程记录（v2.1）

- **记录日期**：2026-12-12
- **对照版本**：衔接 `IPA跨个案经验分析_v2.1_修订稿` 与 `RTA主题分析_v2.1_修订稿`。
- **修订说明**：改用简洁流畅的学术中文重写对照结论、方法互补表与双向修订记录，删去生硬长难句，同步更新 Excel 与 Word 交付物。
- **成果清单**：
  - [IPA与RTA跨个案正式对照备忘录_v2.1.md](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/03_IPA与RTA跨个案对照/v2/IPA与RTA跨个案正式对照备忘录_v2.1.md)
  - [IPA与RTA跨个案正式对照备忘录_v2.1.docx](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/03_IPA与RTA跨个案对照/v2/IPA与RTA跨个案正式对照备忘录_v2.1.docx)
  - [跨方法对照与修订记录_v2.1.xlsx](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/03_IPA与RTA跨个案对照/v2/跨方法对照与修订记录_v2.1.xlsx)
  - [IPA与RTA跨个案对照数据_v2.1.json](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/03_IPA与RTA跨个案对照/v2/IPA与RTA跨个案对照数据_v2.1.json)
"""
    check_clean(txt, "IPA与RTA跨个案对照过程记录_v2.1.md")
    return txt


def main():
    data = build_cross_data()
    (OUT_DIR / "IPA与RTA跨个案对照数据_v2.1.json").write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    write_xlsx(data, OUT_DIR / "跨方法对照与修订记录_v2.1.xlsx")

    md_path = OUT_DIR / "IPA与RTA跨个案正式对照备忘录_v2.1.md"
    md_path.write_text(build_markdown(data), encoding="utf-8")
    r2c.build_md_to_docx(md_path, OUT_DIR / "IPA与RTA跨个案正式对照备忘录_v2.1.docx", "IPA 与 RTA 跨个案正式对照备忘录（v2.1）")

    proc_path = OUT_DIR / "IPA与RTA跨个案对照过程记录_v2.1.md"
    proc_path.write_text(build_process_md(), encoding="utf-8")

    pc = REC_ROOT / "__pycache__"
    if pc.exists():
        shutil.rmtree(pc)
    print("Cross-Method v2.1 concise rewrite completed cleanly.")


if __name__ == "__main__":
    main()
