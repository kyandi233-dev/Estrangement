# -*- coding: utf-8 -*-
"""
生成 IPA 与 RTA 跨个案正式对照备忘录（v2.1 修订稿）：
- 整合 IPA 跨个案经验分析 v2.1 与 RTA 跨材料主题分析 v2.1
- 严格遵循研究设计方案 v1.2 第六节四要素要求（双向启发与修订依据），采用规范学术中文写作
- 归档旧版 v2.0 文件至 v2/v2.0_旧稿归档/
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
ARCH_DIR = OUT_DIR / "v2.0_旧稿归档"

V21_BANNED = [
    "吃不饱", "唬住", "倒打一耙", "兜底", "打转", "浇疲", "破盲", "破防",
    "买断", "咬合", "咬牙", "洗白", "上锁", "微酸", "不卷", "顺势守死", "正合其意",
    "话柄", "皆大欢喜", "止损态", "低接触态", "有限退后态", "分居稳态", "跨出家门",
    "拆块", "切块", "单一坏人", "回到单案核对可见", "本轮已同步落实调整", "遵照研究者",
    "告别表层词", "彻底删去", "严禁再停", "懒惰做法", "零遗漏", "无拼凑", "此事实必须保真",
    "保留原文差异", "双媒介差", "问卷穿透", "重联又欲减", "重联却上锁", "打破好心",
    "无解遗憾", "无解惋惜", "温和港湾支持", "全盘替代支持", "唯一一对父母", "低期待快乐",
    "蓄水池", "填平", "往国外考博", "泼冷水", "托底", "死结", "说人话", "推敲深度",
    "第二轮分析不再把", "严禁再", "摆布", "收摊"
]


def check_clean(text: str, label: str):
    r2c.check_text_clean(text, label, allow_huanxiang_in_quotes=True)
    cleaned = re.sub(r"“[^”\n]*(?:幻想|收摊)[^”\n]*”", "“（原话引文）”", text)
    hits = [w for w in V21_BANNED if w in cleaned]
    assert not hits, f"[{label}] 命中非学术禁用表达: {hits}"


def archive_old_v20():
    ARCH_DIR.mkdir(parents=True, exist_ok=True)
    for f in list(OUT_DIR.iterdir()):
        if f.is_file() and "_v2.0" in f.name:
            dst = ARCH_DIR / f.name
            if dst.exists():
                f.unlink()
            else:
                shutil.move(str(f), str(dst))


def build_cross_data():
    data = {
        "title": "IPA 与 RTA 跨个案正式对照备忘录（v2.1）",
        "version": "v2.1",
        "date": "2026-12-12",
        "convergent_findings": [
            {
                "id": "CF-01",
                "claim": "心理疏离形成早于实际抽离，现实条件与关键信息决定了边界落实的幅度",
                "ipa_basis": "IPA-GET-02 还原了每位个案主观厌烦与行动时机之间的时间差：C01 高中因自感年少无法搬离，直至工作且朋友外租住房方获得离开条件；B04 高三受制于学费与助学贷款信息盲区，在本科及五年工作独立并依托继父住处后方具备彻底隔绝乃至考虑出国攻读博士的余地；A01 依赖学校宿舍脱离每周返家却受生活费制约；C06 虽经济独立仍被父母老年事务牵回。",
                "rta_basis": "RTA-T02 第一部分将“经济自主、居所可得与教育/制度信息破局”确立为退出前提，阐明疏远安排不仅反映情感态度，也受生活资源结构制约（Reczek et al., 2023）。",
            },
            {
                "id": "CF-02",
                "claim": "耗竭沟通意愿的核心不是物质匮乏，而是关心背后的单向控制与代际评价错位",
                "ipa_basis": "IPA-GET-01 逐案呈现控制与偏心的具体体验：C01 社交被单向命令并遭同伴旁观羞愧；A01 物质充裕却在自主决定后承受考公考研实习高压；B04 遭缺席养育的生母胁迫志愿；C06 面对兄妹双标与花钱尽孝反遭否定，而 B04 继父与姥姥“非控制性分歧”则构成对照。",
                "rta_basis": "RTA-T01 揭示“以关心为名的控制”和“代际照料标准冲突（C06-P052）”怎样把主动亲近转为持续消耗，与 Bengtson 与 Roberts（1991）区分观点一致与自主尊重形成呼应。",
            },
            {
                "id": "CF-03",
                "claim": "成年子女通过模块化重构亲情义务，实质穿透了招募问卷的静态分类",
                "ipa_basis": "IPA-GET-03 展示各人对对象、金钱与情感披露的精细区别对待（C01 停父联母与分居后磨合；B04 区分生父与生母并重认继父姥姥为家人；A01 承诺高比例经济赡养却拒做情绪贴心“大孝女”；C06 经济未断下的事务性重联与私人生活封闭）。",
                "rta_basis": "RTA-T02 第二部分结合 n = 31 问卷交叉核对，证实同一“重联组”标签下的 C01 与 C06 走向相反，揭示联系频率不能替代关系质量判断（Scharp, 2019；Gilligan et al., 2022；Song & Sun, 2026）。",
            },
            {
                "id": "CF-04",
                "claim": "普遍血缘规范与对温暖支持的向往共同塑造了疏离后的心理分化",
                "ipa_basis": "IPA-GET-04 细读四人在“毕竟是父母”规范下截然不同的内心安放：C01 借分居与父方收敛获得体谅安稳；B04 历经早年受挫、青春期继父拒生二胎冲击及长期思考“设定”，在姥姥继父承托下达成无内疚自足；A01 与 C06 则仍保留对温暖家庭支持功能的向往，并在缺乏替代依靠与父母模式固化中承担遗憾与内疚张力。",
                "rta_basis": "RTA-T03 将“TA 毕竟是你爸/妈”确立为贯穿四案的文化底色，并依托 Agllias（2018）拆解 A01-P064 与 C06-P060/080/106/W018 对家庭实际分担与非控制性温暖的深层需要，完整回答了心理体验何以走向分化。",
            },
        ],
        "bidirectional_revisions": [
            {
                "id": "BR-01",
                "direction": "IPA → RTA：保护人物指代、时间脉络与交互语境不被跨案抽离抹平",
                "ipa_input": "IPA 个案细读厘清 B04 后半段“爸爸”多指第一任继父、生父早年另组家庭且大四被卷入争执拉黑、C01-P037 晚九点催归属日常举例而非出走当晚导火索，以及 C06 语音客气回避下微信补白揭露的重男轻女与身体控制。",
                "rta_question": "跨材料提炼共同模式时，如何避免将异质关系对象混为一谈，并确保不把受访者被访谈员引导附和的用语（如 C01“励志”、A01“反哺”、C06“非常孝顺”）直接当作核心编码依据？",
                "outcome": "RTA 编码池在每条编码上保留具体关系对象锚定，单列 RTA-METH 反思线索并专设第四节讨论共构与媒介差异，防止主题论证脱离人物真实处境。",
            },
            {
                "id": "BR-02",
                "direction": "RTA → IPA：以跨材料维度反观单案隐微经验，触发单案回溯深挖",
                "ipa_input": "RTA 在全库层面比较“物质不缺但缺乏非控制性支持”（A01 vs C06）、“规范内疚结构”（C06 vs B04）及“重联成立前提”（C01 vs C06）时，暴露出单案初读容易停留在表面标签的风险。",
                "rta_question": "为什么 A01 会在满意低接触同时说出“期望得到拯救”（P064）？为什么 B04 家中也存在传统祖母“毕竟是你妈妈”（P071）却未陷入内疚？C06 在 P052 与 P060 的疲惫内疚究竟包含多少层次？",
                "outcome": "推动 IPA 回到各单案进行解释学回溯校准：将 A01-P064 解读推进至三维现实需求与防御顾虑，将 C06-P052/P060 拆分为多维体验，将 B04 观念转变校准为早期观察、冲击事件与长年思辨的多源合流。",
            },
        ],
        "open_boundaries": [
            "1. 隐私删节界限：B04 访谈逐字稿 P128–129（约 6 分钟）、P150–151（约 4 分钟）的时段间隔及 P163 掩码字样，经核实系应受访者本人要求（P155, P157）隐藏特定专业信息所致，全部分析严格恪守既定公开文本范围。",
            "2. 单方叙事视角与归因界定：四份材料均立足于成年子女视角（Carr et al., 2015），受访者对他方未明言动机的判断（如 C01 对父亲沉默心理的揣测、B04 对生母要钱数额的估计、C06 对父母偏心原因“可能觉得男养老”的推测）均明确标记为当事人的主观归因。",
            "3. 待核听录音细节：C01-P080 文本出现疑似语音转写误差（“逆光风”），已在单案核查清单中保留标注，供后续对照原录音复核确认。",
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
    ws0.title = "两法收敛核心发现"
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
        ["编号", "两法共同指向的核心发现", "IPA 特质性经验证据", "RTA 跨材料主题论证"],
        [[c["id"], c["claim"], c["ipa_basis"], c["rta_basis"]] for c in data["convergent_findings"]],
        [10, 36, 56, 52],
        center_cols={1},
    )

    ws1 = wb.create_sheet("双向修订与互证记录")
    style(
        ws1,
        ["编号", "互证方向", "起始发现与触发问题", "提出的方法或解释追问", "最终落实的修订结果"],
        [[b["id"], b["direction"], b["ipa_input"], b["rta_question"], b["outcome"]] for b in data["bidirectional_revisions"]],
        [10, 30, 44, 44, 48],
        center_cols={1},
    )

    ws2 = wb.create_sheet("材料边界与待核事项")
    style(
        ws2,
        ["序号", "研究边界与质控要求"],
        [[i, txt] for i, txt in enumerate(data["open_boundaries"], 1)],
        [10, 120],
        center_cols={1},
    )

    wb.save(out_xlsx)
    print("Wrote:", out_xlsx)


def build_markdown(data: dict) -> str:
    md = f"""# IPA 与 RTA 跨个案正式对照备忘录（v2.1）

- **对照材料**：[IPA跨个案经验分析_v2.1_修订稿.md](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/01_IPA个案分析/跨个案经验分析/v2/IPA跨个案经验分析_v2.1_修订稿.md)（整合 245 条逐句注释、37 条跨段关联与 4 组经验主题群组 `IPA-GET-01` – `GET-04`）与 [RTA主题分析_v2.1_修订稿.md](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/02_RTA编码与主题/跨材料主题分析/v2/RTA主题分析_v2.1_修订稿.md)（整合 222 条跨材料代码、3 项实质主题 `RTA-T01` – `T03` 及独立方法反思 `RTA-METH`）；明细对照见 [跨方法对照与修订记录_v2.1.xlsx](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/03_IPA与RTA跨个案对照/v2/跨方法对照与修订记录_v2.1.xlsx)。
- **方法学定位**：依照研究设计方案 `v1.2` 第六节关于“共享原文、分别分析、双向对照”的原则，本备忘录系统检验解释性现象学分析（IPA）与反思性主题分析（RTA）两条分析路径所收敛的核心结论、各自在解释力上的互补贡献，以及二者在实际推进过程中如何相互校正、深化理解。

---

## 一、两条分析路径收敛的核心经验发现

尽管 IPA 致力于沿循生命历程与主观意义还原四位受访者各自完整的经验世界，而 RTA 致力于打破个案界限、围绕研究问题组织跨材料的共享意义模式，两套独立开展的分析在收敛后一致确立了以下四项稳固发现：

"""
    for c in data["convergent_findings"]:
        md += f"""### {c['id']}：{c['claim']}
- **IPA 特质性支撑**：{c['ipa_basis']}
- **RTA 跨材料论证**：{c['rta_basis']}

"""

    md += """---

## 二、IPA 与 RTA 在研究问题回应上的方法互补

| 分析维度 | IPA（侧重个案经验历程与意义解释） | RTA（侧重跨材料共享模式与概念抽象） | 联合分析的学术增益 |
| --- | --- | --- | --- |
| **关系对象与语境保真** | 坚守每一位受访者的家庭结构图谱（如厘清 `B04` 称谓指代与时间线、`C01-P037` 例证定位），保留同一句话语内的迟疑与张力 | 抽象出“关心与控制错位”“代际评价标准冲突（`C06-P052`）”及内部反例对照组，形成清晰的跨案例解释命题 | 防止跨材料归类抹平人物具体处境，使抽象主题始终扎根于真实关系结构 |
| **条件制约与边界实践** | 结合个体成长节点（就学、就业、住房取得及父母年迈）阐明为何同一人于不同阶段作出不同相处抉择 | 系统归纳“现实独立门槛”与“亲情维度模块化切分”，并对照 `n = 31` 筛选问卷校正名义状态分类 | 避免将距离选择心理化或去语境化，如实呈现结构资源对个体主体性的制约 |
| **文化规范与深层渴望** | 保护个案内部看似矛盾的复合情感（如 `A01` 对安全支持的防备与遗憾、`C06` 对和谐关系的羡慕与疲惫、`B04` 多阶段反思） | 以“毕竟是父母”规范为贯穿轴线，依托 Agllias（2018）剖析疏远者对温暖家庭功能的真实需要与心理归宿分化 | 深刻揭示“拒绝原有控制互动”与“渴望温暖家庭支持”何以在年轻成年子女身上同时并存 |
| **自反性与写作结构** | 通过四案逐层悬置记录（bracketing）与交叉回溯，保持研究者解释边界的透明度 | 严格遵循 Braun 与 Clarke（2019, 2021）区分实质主题与资料生成反思，将共构、媒介与问卷误差单列讨论 | 既保持各自方法哲学与术语体系的纯正性，又为最终主报告提供相互支撑的证据底座 |

---

## 三、双向互证与实质修订过程

依据“IPA 发现 → RTA 追问与编码 → 跨材料比较 → IPA 回溯校准”的往返路径，两套方法在推进中促成了以下两方面的实质校正：

"""
    for b in data["bidirectional_revisions"]:
        md += f"""### {b['id']}：{b['direction']}
- **起始触发与依据**：{b['ipa_input']}
- **形成的方法/解释追问**：{b['rta_question']}
- **最终校准结果**：{b['outcome']}

"""

    md += """---

## 四、研究边界与最终研究报告衔接建议

### （一）严格恪守的材料边界
"""
    for ob in data["open_boundaries"]:
        md += f"{ob}\n\n"

    md += """### （二）课程最终研究报告的组织建议
结合本研究方案“以 RTA 主题为结果主线、完整吸纳 IPA 个案深度与方法反思”之设定，最终课程研究报告可按以下结构直接成稿：
1. **引言与方法部分**：交代研究主问题与双方法设计，阐明 31 份问卷的背景定位与 4 份深度质性材料（含口头与微信双媒介）的互补意义，并回应 AI 辅助编码在人类研究者主读监督下的透明应用边界（Jowsey et al., 2025；Braun & Clarke, 2019）。
2. **个案语境概览（吸纳 IPA 定稿精华）**：以精炼表文先呈现四位受访者的家庭结构、核心疏远对象与实际支持网络，为后续跨材料主题提供可追溯的人物锚点。
3. **结果主体（采纳 `RTA-T01` 至 `RTA-T03` 三主题递进架构）**：依次展开“关心与控制的错位”“有限条件下的距离协商”与“血缘规范、支持向往及心理分化”，在每个主题内部嵌入基于 `IPA` 的跨案对比与 Byrne（2022）式分析性引文细读。
4. **方法学反思与讨论**：单设专节探讨访谈互动共构、表达媒介差异及质性阅读对静态分类标签的穿透价值，并讨论结果在家庭心理咨询与代际沟通理解上的实践启示。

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
- **对照版本**：基于 `IPA跨个案经验分析_v2.1_修订稿` 与 `RTA主题分析_v2.1_修订稿` 同步更新。
- **本轮工作说明**：
  1. 重写对照备忘录正文，按照学术研究体例清晰阐述四项收敛结论、双方法在解释重心上的分工互补以及双向回溯修正关系。
  2. 清理此前版本中遗留的口语词汇与非正式缩写，保留全部原文锚点及边界说明，产出配套结构化 JSON、Excel 对照表与格式化 Word 文档。
- **成果清单**：
  - [IPA与RTA跨个案正式对照备忘录_v2.1.md](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/03_IPA与RTA跨个案对照/v2/IPA与RTA跨个案正式对照备忘录_v2.1.md)
  - [IPA与RTA跨个案正式对照备忘录_v2.1.docx](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/03_IPA与RTA跨个案对照/v2/IPA与RTA跨个案正式对照备忘录_v2.1.docx)
  - [跨方法对照与修订记录_v2.1.xlsx](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/03_IPA与RTA跨个案对照/v2/跨方法对照与修订记录_v2.1.xlsx)
  - [IPA与RTA跨个案对照数据_v2.1.json](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/03_IPA与RTA跨个案对照/v2/IPA与RTA跨个案对照数据_v2.1.json)
"""
    check_clean(txt, "IPA与RTA跨个案对照过程记录_v2.1.md")
    return txt


def main():
    archive_old_v20()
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
    print("Cross-Method Comparison v2.1 completed cleanly.")


if __name__ == "__main__":
    main()
