# -*- coding: utf-8 -*-
"""
生成《家庭心理学》课程正式访谈研究报告（Markdown 与 APA 7 排版 Word 版）：
- 整合前期问卷筛查（n = 31）、四例深描个案 IPA（v3.0）与 RTA（v3.2）双路径三轮分析、跨方法对照（v3.0）
- 严格遵循课程作业格式规范：APA 第 7 版、页边距 1 英寸（2.54 cm）、正文小四号（12 pt）宋体+TNR、
  首行缩进 2 字符（24 pt）、1.5 倍行距；受访者大段原话（block quote）采用小五号（9 pt）宋体并前后空 6 pt
- 严格遵守全局连接号规则：全部连接号采用 Times New Roman 字体 en dash（–, U+2013），零 U+2014
- 自动校验逐字引文保真、1-to-1 文献对应及 DOCX 字体 XML 合规性
"""
import importlib.util
import re
import shutil
import sys
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor

PROJ_ROOT = Path(r"G:\我的云端硬盘\AAAWORK\S-2026-2027-Fall\家庭心理学\访谈作业\主题分析")
MAT_DIR = PROJ_ROOT / "03_访谈材料"
REC_ROOT = PROJ_ROOT / "04_分析记录"
RTA_V3_DIR = REC_ROOT / "02_RTA编码与主题" / "跨材料主题分析" / "v3"
OUT_DIR = PROJ_ROOT / "05_课程研究报告"

sys.path.insert(0, str(REC_ROOT))
import round2_common as r2c

V3_RTA_PY = REC_ROOT / "02_RTA编码与主题" / "跨材料主题分析" / "脚本" / "build_rta_final_v32.py"
spec_v32 = importlib.util.spec_from_file_location("bv32", V3_RTA_PY)
bv32 = importlib.util.module_from_spec(spec_v32)
spec_v32.loader.exec_module(bv32)

REPORT_STEM = "成年子女亲子疏远中的相处选择与关系导向_课程访谈研究报告"


def check_report_clean(text: str, label: str):
    """检查分析正文禁用词与 U+2014（不将附录原始底稿中的访谈员提问波浪号判错，但全报告严禁 U+2014）。"""
    assert "\u2014" not in text, f"[{label}] 存在禁用字符 U+2014"
    before_app = text.split("### 4.3 附录二", 1)[0]
    assert "~" not in before_app, f"[{label}] 正文或附录一存在波浪号 ~"
    # 逐行跳过块引文（已做逐字校验），对分析阐述文字实施严格禁用词检测
    prose_lines = [
        line for line in before_app.splitlines()
        if not line.strip().startswith("> ")
    ]
    bv32.check_clean_strict("\n".join(prose_lines), label)


def load_raw_materials():
    files = {
        "C01": "C01_编号底稿_v1.0.txt",
        "B04": "B04_编号底稿_v1.1.txt",
        "A01": "A01_编号底稿_v1.0.txt",
        "C06": "C06_编号底稿_v1.0.txt",
    }
    return {k: (MAT_DIR / v).read_text(encoding="utf-8") for k, v in files.items()}


def load_clean_finding_body() -> str:
    """从 RTA v3.2 学术版 Finding 读取主题一至主题三正文（确保与定稿一致），并在末尾校验原文引文。"""
    f_md = (RTA_V3_DIR / "新三主题_学术报告版Finding.md").read_text(encoding="utf-8")
    # 截取从 "## 主题一：" 到 "## 参考文献" 之前
    start = f_md.index("## 主题一：")
    end = f_md.index("\n---\n\n## 参考文献")
    body = f_md[start:end].strip()
    # 将主题二级标题调整为报告内的三/四级层级：主题一..三 -> #### `2.2.x`
    body = body.replace("## 主题一：", "#### 2.2.1 主题一：")
    body = body.replace("## 主题二：", "#### 2.2.2 主题二：")
    body = body.replace("## 主题三：", "#### 2.2.3 主题三：")
    body = body.replace("### 1.1 ", "##### （一）")
    body = body.replace("### 1.2 ", "##### （二）")
    body = body.replace("### 2.1 ", "##### （一）")
    body = body.replace("### 2.2 ", "##### （二）")
    body = body.replace("### 2.3 ", "##### （三）")
    body = body.replace("### 3.1 ", "##### （一）")
    body = body.replace("### 3.2 ", "##### （二）")
    body = body.replace("### 3.3 ", "##### （三）")
    return body


def build_report_markdown(raw_map: dict) -> str:
    finding_body = load_clean_finding_body()

    # 汇总 19 篇精确参考文献（正文所引与文末条目必须 1-to-1 完全对应）
    md = f"""# 成年子女亲子疏远中的相处选择与关系导向：<br>基于双路径质性访谈的研究

- **课程信息**：北京师范大学心理学部《家庭心理学》课程访谈研究报告
- **完成日期**：2026 年 12 月 13 日
- **研究材料**：前期招募筛选问卷（`n = 31`）及 4 例深度半结构化访谈文本（`C01`、`B04`、`A01`、`C06`，其中 `C06` 含微信文字补充）

**摘要**：本研究关注当代中国成年子女在与父母经历低接触、断联或断联后重联时，如何理解亲子关系并在现实处境中选择相处距离与关系导向。研究于 2026 年 11 月通过“亲子关系经历调查问卷”筛查 31 名有相关经历的成年子女（女 17 人、男 14 人；低接触组 14 人、当前断联组 7 人、重联组 10 人），据此目的性选取 4 名处于不同阶段、性别与家庭结构的受访者（`A01`、`B04`、`C01`、`C06`）开展半结构化深度访谈（总时长约 24 – 60 分钟不等，辅以 `C06` 微信文字补充）。资料分析严格采用解释性现象学分析（IPA）与反思性主题分析（RTA）双路径三轮迭代，共形成 254 条 IPA 逐句注释与 4 组经验群组、235 条 RTA 代码，并经三轮跨方法双向核校后汇合为三大实质主题及 16 条独立方法反思代码。结果显示：（1）引发成年子女疏远的共同日常损耗，并非物质匮乏，而是自主选择权受到单向挤压与脆弱时刻缺少情感支持（主题一）；（2）受访者从心生反感到实际拉开或调整距离，高度依赖经济、住处、信息获取与老人突发事件等现实条件，并在不同亲属对象、资金往来、必要事务与私人倾诉之间划出清晰边界；脱离压力初期均体验到明显轻松，但长期感受随后大幅分化（主题二）；（3）对血缘是否自带关爱与孝道义务的界限判断、各自在家中格局的定位与对温暖支持的期待，以及父母观念与日常待人行动是否真正松动，共同决定了个体最终走向平和重联、彻底平静退出、保留经济回馈的情感退守或疲惫消耗欲再减联（主题三）。文章同时结合访谈互动、语音与文字媒介差异、前期问卷标签偏差及单方叙事局限进行了方法学反思。

**关键词**：亲子疏远；成年子女；低接触；重联；解释性现象学分析；反思性主题分析

---

## 一、主题介绍、研究背景与方法设计

### 1.1 研究背景、文献基础与研究问题

在中国家庭文化中，成年并不自动意味着子女与父母在居住、经济或日常往来上彼此分离，许多两代人的生活依然通过经济资助、生活照料与节庆责任紧密交织。然而，联系仍在继续并不等同于情感上互相理解或相处舒适；也有一部分成年子女在长期冲突、反复失望或自主权受压后，逐步将往来压缩至最低限度（低接触），或在持续时期内停止直接交流（断联），又在生活变动或危机发生后重新建立部分联系（重联）。既有研究表明，家庭疏远（family estrangement）并非单纯的冷漠或一次性突发决裂，而是沟通质量、沟通频率、物理距离、角色互惠、持续伤痛与规范压力交织演变的过程（Agllias, 2016, 2018；Blake, 2017；Scharp, 2019）。

在具体研究维度上，Bengtson 与 Roberts（1991）提出的代际团结模型提示我们从结构、功能、情感、规范与共识等不同面向拆解代际关系：同一家庭完全可能一面保持频繁的物质供给或事务协助，一面在情感亲近与价值观共识上严重失衡（例如代际围绕节俭消费、子女应当怎样回馈的观念冲突）。西方实证研究进一步指出，亲子疏远往往涉及持续性的自主否定与失落想念（Agllias, 2016, 2018），跨时间追踪更揭示了“重联”不等于旧矛盾已经化解或双方恢复亲密（Gilligan et al., 2022），同时社会性别与资源条件也会改变脱身与照护压力的分配（Reczek et al., 2023）。回到中国当代青年语境，Liu（2008）对独生子女青年如何协商“孝道自我”的分析指出，年轻一代在传统孝亲规范与个体自主追求之间常处于长期权衡；Song 与 Sun（2026）通过对 60 名中国 Z 世代年轻人的访谈，从沟通质量与频率、负面事件以及身心距离、角色互惠、其他家人支持等六个方面描绘了青年亲子疏远的本土形态。

结合上述研究与本项目前期访谈方案中的操作化界定，本研究将焦点锁定于**因相处不适、持续冲突或刻意保持距离而产生的亲子低接触、断联与重新联系**（明确排除纯粹因异地读书、工作忙碌而缺少联系且无主观疏远意图的家庭）：其中，“低接触”指仍保持直接沟通但频率显著压缩且限于必要内容；“断联”指一段持续时间内停止直接交流；“重新联系”指中断交流后再次开启直接往来。经过第一阶段个案试读与三轮材料核对，本研究最终围绕以下研究问题推进分析：

- **工作主问题**：经历亲子关系疏远的成年子女，如何理解与父母的关系，并在具体处境中选择和调整自己与父母的相处方式？
- **子问题一（互动体验与评价）**：他们怎样体验和评价关系中的具体互动？这些理解体现了怎样的期待，以及对自己、父母和家庭的认识？
- **子问题二（距离安排与现实制约）**：他们怎样形成、实践和维持相处安排，又怎样回应父母、其他家人和现实条件？希望、实际做法与可选择的空间之间呈现怎样的联系？
- **子问题三（感受变化与未来导向）**：他们怎样理解行动前后的感受与关系变化，并据此重新评价过去、调整现在或设想未来？

Braun 与 Clarke（2006, pp. 85–86）提醒研究者区分整体研究问题、访谈具体问句以及数据分析中的工作提问，允许随着对材料理解的深入不断精准化核心焦点。据此，上述工作问题在完成首个个案分析与全组多轮编码后反复核验适配性，并贯穿全部质性阐释工作。

### 1.2 前期问卷筛查与深度访谈对象选取

在开展一对一半结构化访谈前，研究小组于 2026 年 11 月 6 日至 11 月 8 日公开投放“亲子关系经历调查问卷”进行匿名招募与初筛。公开招募说明明确采用“成年子女与父母相处方式及联系变化”中性表述，避免使用带污名或先入为主的标签（Agllias, 2011），清楚告知问卷与访谈仅用于北京师范大学心理学课程研究、报告一律使用化名及脱敏处理、不主动联系参与者家人，且深度访谈（预计 20 – 30 分钟）结束后支付人民币 30 元报酬并再次征询录音许可。

筛查问卷共回收有效答卷 `n = 31` 份，其基本人口学与关系分布如表 1 所示。整体上看，样本以 18–34 岁青年成年子女为主体（共 30 人，占 96.8%），女性略多于男性，且过半数填答者（51.6%）同时勾选与母亲和父亲均存在关系困扰；在当时关系状态上，低接触组占比接近一半（45.2%），重联组约占三成（32.3%），当前断联组占比超过两成（22.6%），且绝大多数填答者（93.5%）明确愿意进一步参加访谈。

**表 1 前期招募筛查问卷（n = 31）样本分布与联系状态统计**

| 统计维度 | 具体类别 | 人数（n） | 占总样本比例（%） | 说明与筛查功能定位 |
| --- | --- | --- | --- | --- |
| 年龄分段 | 18–24 岁 | 20 | 64.5% | 涵盖高校在读及初入职场年轻成年期子女 |
|  | 25–34 岁 | 10 | 32.3% | 具备较长独立工作或婚恋/深造经历者 |
|  | 35 岁及以上 | 1 | 3.2% | 长周期家庭关系演变样本参考 |
| 性别构成 | 女性 | 17 | 54.8% | 占样本略半数 |
|  | 男性 | 14 | 45.2% | 男性样本接近半数，便于性别维度对照 |
| 涉及关系对象 | 涉及母亲（含单选与共选） | 24 | 77.4% | 为多选交叉统计，仅涉单一亲代与双亲皆涉均纳入 |
|  | 涉及父亲（含单选与共选） | 23 | 74.2% | 同上 |
|  | 父母双方均涉及 | 16 | 51.6% | 反映过半数问卷填答者同时面对双亲沟通压力 |
| 当前关系分组 | 低接触组 | 14 | 45.2% | 持续限制直接沟通频率及深度，构成近半数样本 |
|  | 断联后重联组 | 10 | 32.3% | 经历中断后再行接通，其中兼含稳定改善与消耗反复者 |
|  | 当前断联组 | 7 | 22.6% | 处于彻底或近乎零直接联系状态 |
| 访谈参与意愿 | 明确愿意参加访谈 | 29 | 93.5% | 另 2 人（6.5%）表示希望先了解具体细节后再作决定 |

为覆盖不同联系状态、年龄跨度与性别处境，研究小组采用目的性抽样（DeJonckheere & Vaughn, 2019），从三组问卷填答者中选取了 4 位具有鲜明对照价值的个体完成深度访谈：来自低接触组的在校女性独生女 `A01`、来自当前断联组的 30 岁女性 `B04`、来自重联组的 30 岁在职男性 `C01` 以及同属重联组却明确勾填“未来希望减少交流”的年轻职场女性 `C06`。经逐字稿核实后的四人完整背景对比见表 2。

**表 2 四位深度访谈受访者的基本背景、问卷自报与访谈核实关系对照表**

| 受访者编号 | 性别与年龄 | 教育与工作近况 | 同胞与重要亲属格局 | 问卷原自报组别与要点 | 访谈实录核实后的关系轨迹与生活事实 |
| --- | --- | --- | --- | --- | --- |
| `A01` | 女，18–24 岁 | 大学住校在读本科生（未言明去外地与否） | 独生女；父系因纠纷绝交、母方仅重成绩 | 低接触 1–3 年；本人主动；当前填轻松自在、安心平静 | 升入大学住校后脱离每周回家，转为每月联系 1–2 次、按月领生活费及回家 1 次；回家前似经历“体测”高压，内心兼有“期望得到拯救”的期待与深刻遗憾 |
| `B04` | 女，30 岁（问卷选 25–34 岁） | 国内本科毕业后工作五年（曾辞国企），疫情期间借时差边上班边上网课读完海外硕士，现兼职教英语并备考博士 | 无同胞提及；由姥姥与第一任继父共同抚养成才 | 当前断联 1–3 年（附注父近 10 年、母 2 年多）；对方先中断；平静解脱、无重联意愿 | 生父于其大四时在母亲争执下拉黑母女（断联至今约十年）；生母在 2025 年初逼迫 85 岁姥姥公证遗产遭拒后率先将她拉黑，7 月彻底零联络。与姥姥、第一任继父（离婚后仍视如亲女）关系密切自信 |
| `C01` | 男，30 岁（问卷选 25–34 岁） | 已迈向社会工作，现为钢厂职工 | 未提及同胞；父亲在家掌握权威，母亲居中柔和 | 重联组（自报前停联与已重联均 3 年以上）；本人主动；希望继续改善 | 实测时间线为走向社会后借朋友外租住房搬出，与父亲停联约一年半（停联期一直与母亲联系微信）；父亲突发结石急诊后经一两个月挣扎主动微信问候，此后在约三年重联磨合中分居过节聚、父亲明显收敛语气，他感到自然安稳 |
| `C06` | 女，18–24 岁 | 专升本毕业，曾自付考研及报班费用，已工作经济独立 | 有一兄长（高中学历、受父母读书支持却失联不管家） | 重联组（涉父；前停 1–3 年、已重 6 个月–1 年）；双方共同中断；因照护事件重联；期待减少联系 | 所谓“断联期”其实基础经济往来一直未断；近半年因老病父母办事受冷眼无助且哥哥彻底失联才回去跑腿。语音初段客气，转向微信文字后详述早年旅行遭“软禁在家”与男女不平等，现限制“事与事”交流且愈发疲惫 |

### 1.3 研究工具、双路径分析设计及研究者/AI 分工

深度访谈以研究者自编半结构化提纲为工具（完整文本见附录一），遵循“当前状况 – 过去经历 – 未来看法”推进，并在核心阶段下设低接触、当前断联、断联后重联三条追问分支与非预设性结束修正条款。所有访谈在取得受访者知情同意及录音许可后完成，实录对话规模分别为：`C01`（访谈员 `Q1`，`00:01:19 – 00:41:15`，约 40 分钟，133 轮）、`B04`（`Q1`，`00:00:32 – 01:00:48`，约 60 分钟，171 轮，远超原定 20–30 分钟预期，中含应本人 `P157` 隐去专业信息要求剪除的片段）、`A01`（访谈员 `Q2`，`00:00:29 – 00:24:13`，约 24 分钟，91 轮）及 `C06`（`Q2`，口头语音 `00:00:11 – 00:25:31`，约 25 分钟，111 轮，加访后主动发来的微信补充 `W001 – W031` 共 31 轮）。文本由研究小组逐句校对形成稳定段落编码（`[个案-P序号]` 与 `[C06-W序号]`），其中 `B04` 按其要求严格保护匿名边界，保留修改后正本 `v1.1` 原貌。

资料分析采用**解释性现象学分析（IPA）与反思性主题分析（RTA）双路径交替推进的三轮迭代设计**（表 3）。一方面，IPA 严格按照 Smith、Flowers 与 Larkin（2009）六阶段及 Pietkiewicz 与 Smith（2014）操作指南，从 `C01` 起步逐案完成“反复重读 → 描述性、语言性与概念性三层次探索性注释 → 发展初步主题（emergent themes）→ 寻找个案联系聚为上层主题 → 写下悬置备忘进入下一案 → 跨个案寻找经验群组”，目的在于保护每份生活经历的具体时序、人物指代（例如区分 `B04` 话语中的生父与第一任继父）与内心复杂体验。另一方面，RTA 依据 Braun 与 Clarke（2006, 2019, 2021）与 Byrne（2022）六阶段框架，打破单案边界对全量句段进行语义与潜在意义双重编码，反复组织、审查并重命名跨材料核心共享意义模式，形成最终研究发现骨架。

**表 3 双路径质性数据分析设计、三轮迭代演变及双向校准方式**

| 分析阶段与版本 | 核心工作任务与操作 | 重要修订、事实纠偏与两法双向收获 | 量化覆盖规模 |
| --- | --- | --- | --- |
| 第一轮（`v1.0 – v1.5`） | `C01` 试行“先 IPA 后 RTA”建档并扩展至 `B04`、`A01`、`C06`；首次尝试跨案归纳 | 完成四案全句定位编码；研究者批注指出部分分析用词存在主观比喻与机械拼凑四大主题痕迹，并提出应细拆代际金钱冲突、内疚与家庭期待的多层次内涵 | IPA 初步逐案注释建池；RTA 初探四个主题雏形 |
| 第二轮（`v2.0 – v2.1`） | 依研究者反思重写语言规范（严守平实、有思辨而不生造概念）；RTA 去标签重编并与 IPA 建立跨方法对照备忘录 | IPA 厘清 `B04` 继父/生父区别、`A01-P060/P062` 对 `Q2` 纠偏、`C06` 语音与文字表达差；RTA 问题促使 IPA 回头深挖 `A01-P064`（需要温暖又怕添阴影）与 `C06-P052`（尽孝花钱冲突），并单独析出方法反思组 | IPA 达到 245 条注释、37 条联系；RTA 整理为 222 码（含反思码） |
| 第三轮（`v3.0 – v3.2`） | 依据新三主题框架及逐条原文核查，完成全部单案 `v3.0` 与跨个案定稿 | **事实全面校准**：确认 `C01` 重联约 3 年里父亲逐渐收敛；`B04` 系工作五年且疫情期借时差网课获海外硕士、`P079` 系站在生父现家庭视角体谅、`P134` 跑步劝慢出自姥姥、`P157` 隐去专业防他人辨认；`A01` 仅确认为住校本科（无外地依据）及孤立亲戚圈；`C06` 实为专升本并自付考研班费且重“反哺”/老式观念。RTA 据最终三主题全量重新归位 | IPA 定稿：254 条注释（`C01` 75、`B04` 76、`A01` 52、`C06` 51）、41 条联系、4 组 GET；RTA 定稿：235 码（`C01` 71、`B04` 58、`A01` 52、`C06` 54）汇入新三主题与 16 条方法反思 |

在**研究分工与工具使用规范**方面，研究由甲、乙两位研究者协同完成：甲负责主读 `A01`、`B04`，乙负责主读 `C01`、`C06`，同时两人均通读全部四份全文并交叉复核关键证据、争议阐释与编码命名。针对 Jowsey 等（2025）近年来明确反对直接用生成式人工智能替代研究者进行“反思性质性分析”的学术立场，本研究在方案与报告中保持方法透明与主动约束：研究者本人直接参与阅读四份全文、界定匿名边界（`B04-P157`）、提出去夸张化与深度反思要求、批注纠偏事实理解（例如修正 `B04` 海外求学方式与继父共育细节）及拍板新三主题结构；AI 辅助工具仅在研究者指令监督下承担辅助性的文献摘要、带原句编号定位的初稿罗列、语言去冗余整理及自动化引文/排版合规校验，不代替研究者作出价值判断或经历诠释，所有编码与论述均由研究者结合全文原文核准负责。

---

## 二、访谈分析与讨论

### 2.1 双路径分析汇合与三主题聚类概览

经过三轮跨方法核查，IPA 的 254 条逐句注释（聚为 `IPA-GET-01` 至 `IPA-GET-04` 四组跨个案经验群组）与 RTA 的 235 条代码自然收束，无强行拼凑也无孤码遗留。最终确立的三个实质主题围绕**“为什么疏远 – 如何调整距离并经历了什么 – 最终形成怎样的关系导向”**逐层推进（各主题与 IPA 经验群组的对接关系见表 4）；其中 16 条关于对话追问、媒介切换、隐私删改与问卷偏差的方法编码从生活实质主题中分离，独立汇入第三部分讨论，保证正文围绕受访者真实关系经验展开。由于三轮分析已彻底消化并核实全量材料，且新三主题实现了 235 码 100% 稳定落地，无须再启动第四轮重新编码。

**表 4 反思性主题分析（v3.2）新三主题结构与解释性现象学分析（v3.0）群组对应总表**

| 主题及子维度 | 对应代码数 | 汇合的 IPA 经验群组 | 核心分析重点 |
| --- | --- | --- | --- |
| **主题一：疏远：控制欲与情感支持缺失** | **56 码** | `IPA-GET-01`（日常关心变成单向控制与评判） | 概括促使成年子女想要回避、保持距离的直接日常互动诱因 |
| 1.1 自主权挤压与受控体验 | 28 码 | 四案受控细节与 `B04` 继父尊重反例 | 揭示自主决定遭剥夺、难以辩解及连带人身/社交受限如何耗损亲密 |
| 1.2 情感支持缺失与评判/缺席替代回应 | 28 码 | 求助撞上分数盘问、情绪批评或偏心对比 | 阐明在压力或尽孝时刻反复经历情感落空、批评或不被爱后的退避前史 |
| **主题二：关系距离的把控与动态心理体验** | **80 码** | `IPA-GET-02` + `IPA-GET-03` | 剖析距离如何在条件制约、精细切分策略与时间推移中发生体验分化 |
| 2.1 关系演变的现实条件与触发契机 | 26 码 | 经济、住房、信息掌握及突发事件触发节点 | 说明疏远意愿化作现实行动的门槛，区分“自己搬走”与“被拉黑/应急重联” |
| 2.2 距离选择与相处模式 | 31 码 | 分对象、分渠道与分议题处理的边界安排 | 呈现四人在停/连之间如何把人、钱、必要事务与私人内心划界切分 |
| 2.3 过程中的动态心理体验 | 23 码 | 脱离后初始轻松向长期四类心态分流的轨迹 | 追踪脱离控制后的短期松弛及后续在稳联、自足、遗憾与消耗之间的分化 |
| **主题三：关系导向：亲缘的界限与自我定位** | **83 码** | `IPA-GET-04`（“毕竟是父母”与支持需求分化） | 解释个体如何分别走向平和重联、彻底退出、情感退守或疲惫消耗欲减联 |
| 3.1 个体对亲缘关系与血缘界限的理解 | 26 码 | “毕竟是父母”牵引 vs 破除血缘必爱预设 | 剖析传统孝道尺度与将法定供养和互相尊重拆分的两套关系准则 |
| 3.2 自我定位与对关系的需求及期待 | 31 码 | 家庭格局站位与对温暖家庭支持的期待/取代 | 解释代际定位及替代亲密支持如何塑就各自保留或归零情感期待的选择 |
| 3.3 父母（及替代养育者）的观念、行动与改变分化 | 26 码 | 父母实改言语（`C01`）、宽容放手（继父/姥姥）与固着不变 | 呈现长辈真实言行转变或顽固延续如何共同决定关系最终的稳定或拉锯 |
| **独立方法反思** | **16 码** | IPA 悬置备忘与第五节方法边界记录 | 单列用于第三部分反思访谈交互、语音/微信表达差、问卷误差及匿名边界 |

### 2.2 研究发现（Finding）

{finding_body}

### 2.3 综合讨论（Discussion）

上述发现直接回应了本研究提出的工作主问题与三个子问题，并与既有家庭疏离实证研究形成具体而清晰的对话。

#### 2.3.1 回应子问题一：日常互动中的控制感磨损与代际理解落差

首先，四位成年子女与父母拉开距离，均源于日常相处中自主判断长期不被当作有效声音，而非单纯缺少吃穿或偶发一次顶嘴（Agllias, 2016；Blake, 2017）。无论是在父母持续提供生活费阶段（`A01`）、同住初入社会阶段（`C01`），还是已经自己打工赚钱独立（`C06`），父母常常习惯将“为你好”的关心翻译为不可反驳的指令、多重压顶的发展考核，或者当众训斥与身体拦阻。与此同时，本组案例具体补充了 Song 与 Sun（2026）在当代中国青年中观察到的“仿佛对墙说话”的处境：在传统重视长幼序次的环境里，冲突往往不止于父母直接禁止，还混合了父母对“孝顺付出”本身的否定或贬抑。如 `C06` 带父母体检或添置家用设施反而挨骂“浪费钱”“就喜欢过一些那种轻松懒日子才需要的东西”（`C06-P052`），这种冲突表面看似代际节俭习惯差异，实质对应 Bengtson 与 Roberts（1991）代际团结模型中“功能支持（出钱出力）”与“规范/共识期待”之间的断裂：父母认可子女必须“反哺”，却拒绝承认子女依照现代生活标准关心自己的方式，致使原本出自善意的靠近变成又一轮受挫与自我怀疑。相反，`B04` 第一任继父即便直白反对她读博，仍然补上一句“考上了，反正爸也高兴，但是你没考上，我觉得是好事儿”（`B04-P137`），清晰地划出了“意见不同”与“否定你做主”的界线所在。

#### 2.3.2 回应子问题二：资源、义务约束与“形式重联/实质隔离”的精细边界

其次，针对成年子女怎样在限制内形成相处安排，本研究清晰验证并延伸了 Scharp（2019）关于家庭距离保持并非非黑即白、而是精细的沟通协商的观点，同时凸显了经济与社会现实条件的决定性杠杆作用（Reczek et al., 2023）。四人从心里萌生远离念头到真正改变相处频率，全都卡在具体条件上：`C01` 等待踏入职场并借由朋友外租房间获得“底气”；`B04` 曾经囿于高三信息闭塞被“就没有人给你交学费”的话吓住，待五年工作和在职海外硕士赋予完全经济自主、加上继父家作为退路才稳稳立住隔绝防线；`A01` 因仍在读领生活费而暂时将退避限定在“月度领钱回家”；`C06` 虽已自力更生，却因哥哥失联、父母老迈跑腿无助而重新被拽进照护事务。

在此约束下，四人都展现出对人、钱、事、心的精准区分：`C01` 与 `B04` 各自将疏远精准隔离在特定一方父母（或大姨），继续维护另一位父母（`C01` 母亲）或替代养育者（`B04` 姥姥与第一任继父）的紧密信任；`A01` 承诺将来可以经济优厚养老却断然拒绝“大孝女式”贴身心理照顾；`C06` 借“相敬如宾”与只谈“事与事”的事务协调筑起内心的护城河。正如 Gilligan 等（2022）的纵贯研究指出的，“恢复联系”完全不能等同于恢复温暖或化解旧伤：同处“断联后重联组”的 `C01` 与 `C06`，仅仅通过外部接触标签看极易混为一谈，深入访谈却揭示前者走向分居平稳与互相关怀，后者则是无助义务驱使下的短暂应急靠近、沟通缩水至极简且身心俱疲欲再度后退。这提醒研究者与心理实践者，判断当代青年亲子关系好坏，不能再单看见面、通话或转账频次。

#### 2.3.3 回应子问题三：从初始轻松到四类去向中的亲缘预设、替代支持与父母实际改变

最后，为何离开紧逼控制后初期大家都觉轻松，长远体验却各自走向平静安顿（`C01`）、自在快乐（`B04`）、隐忍遗憾（`A01`）与内疚疲惫（`C06`）？结合主题三与 Liu（2008）、Agllias（2018）的对话，本组材料呈现出三条交织的解释路径。

第一，**对血缘与“孝道自我”的界限松紧不同**。在 Liu（2008）所描写的中国年轻一代身上，“毕竟是我爸”“正常家庭子女该做的事”这类内化孝道标准依然具有强大黏性（`C01`、`A01`、`C06`）；唯独 `B04` 因自幼见生母情感缺席、又经历无血缘第一任继父为保护她拒生二胎的强烈冲击，外加数年理性追问，成功将法定的基础养育义务与基于相互尊重的情感关系拆离开来，看破亲属称谓背后若只是无法尊重自己的“自然人”便大可退场，由此免除了道德内疚。第二，**自我定位能否获得外部替代支持的承接，以及个人情感期待是否仍悬空**。Agllias（2018）强调，即便在断联多年后，成年子女想念的常常并非控制本身，而是“一个本该有的温暖家庭位置”。本研究印证并推进了这一点：`B04` 在姥姥与继父那里早已拥有“完美的原生家庭”，安全感与肯定自足，故不仅在成年亲密恋爱里同样舒展自信（`B04-P168`），也能彻底将对生母的重联期待清零；而年方二十上下、亲戚圈本就疏离断绝的 `A01` 与背负重男轻女家里独撑局面的 `C06`，身边恰恰缺乏有力的大人替代支持，内心于是难免一边防备父母继续伤人，一边继续为缺失的那份港湾与偏爱感怀遗憾或羡慕（`A01-P064`；`C06-W018`）。第三，**父母观念和具体说话做法是否出现肉眼可见的改观，是重联能否真正暖起来的最后试金石**。`C01` 的父亲虽未全盘变成民主长辈（在妻子面前仍保留威严惯性），但确确实实在儿子脱离接触并重联后学会忍住不插嘴打断、不再硬逼儿子认同自己；正因这份真实行为调整，才反过来触发了儿子的体谅和自我检讨。相比之下，`A01` 的父母缺乏跨出改变步伐的意识与经验，`C06` 的父母依仗身体尚硬朗继续握住“反哺”与挑剔权不放，重联或低接触自然便只能停在紧绷平衡甚至倒退边缘。

---

## 三、访谈收获、方法反思与研究局限

### 3.1 访谈互动与资料生成的反思（基于 16 条方法反思码）

在反思性主题分析与解释性现象学传统中，访谈材料不是客观固定在受访者脑海等待提取的矿藏，而是在特定人际互动、沟通工具与前期框架共同作用下生成的叙述产物（Braun & Clarke, 2019；DeJonckheere & Vaughn, 2019）。对照独立单列出的 16 条反思代码，本研究复盘出四点深刻的方法经验：

第一，**访谈者的共鸣赞许、提前归纳与受访者的当场纠偏共同塑造了文本**。对照 DeJonckheere 与 Vaughn（2019, pp. 2789–2790）关于保持中立开放追问、先邀请补充细节再慎用总结的提醒，本次分析清楚看见访谈互动的双面效应：在积极面上，同为年轻女性的访谈员 `Q2` 在 `C06` 访谈后半程激发了对方强烈的同性共鸣（“因为你也是女孩子嘛”，`C06-P068`），促使受访者从前半段礼貌客套的“两代人表达误会”（`C06-P034`）逐渐转向直指控制与性别不公；`Q1` 对 `B04` 的真诚共鸣（如赞叹其观点“很深刻”“像上了一课”，`B04-P126, P167`）也鼓励受访者充分阐发了对家庭尊重内核的思考，并在受访者主动提醒“原提纲遗漏了重要第一任继父”（`B04-P100`）时及时调整了追问重心。然而，分析也同样察觉，访谈员有时急于用总结性评价接话：例如 `Q1` 对 `C01` 顺着“正能量”立刻归为“励志”并盛赞重联“很有教育意义”（`C01-P005, P006, P121`），或 `Q2` 替 `A01` 概括“像例行公事”“没有得到也很难反哺”、替 `C06` 归因“非常孝顺、作为女性尽责”（`A01-P023, P079`；`C06-P049, P053`）。所幸 `A01` 自主意识清晰、当场两度礼貌纠正 `Q2` 的过度推断（指出家里传统经济供养一直大方，以及自己早已选好发展路径并非需要父母替选，`A01-P060, P062`），`C06` 也在礼貌应声“对”后旋即拉回控制议题（`C06-P054`）。这提醒我们在报告解释中不能把访谈员的先入概括错认成受访者自发的心理关键词。

第二，**语音口述与微信文字之间的“表达媒介差异”值得高度关注**。`C06` 在语音访谈末尾突兀结束道别（`P110`），随即转为通过微信文字向访谈员作补充，并在首条文字便坦承刚才语音里有所忌讳、不太好意思当面全盘说出（`W002`）。相比口头语音阶段较为温和委婉的抱怨，真正极具重量的关键经历（如小学父母支持哥哥却吝啬对己、自己全程自负专升本与考研报班学费、特别是喜欢外出旅行曾屡遭父母“软禁在家，用他们的身体来控制我”，`W008, W011`），直到无声文字屏幕上才得以如实倾诉。对于涉及难为情、怕挨骂或传统家庭敏感评判的中国受访青年，留有异步文字补充通道极大提升了材料的真实厚度。

第三，**前期静态问卷（n = 31）标签与深访实地处境的四重校准落差**。将 4 份访谈带回前期问卷核对，可以发现仅靠定量选择题或单选分组极易产生误读（具体比较见表 5），例如记忆年限偏移、`B04` 现实中根本不在亲生父母结构栏目之内的替代长辈，以及 `A01` 只选正面词背后的真实压抑。

**表 5 前期问卷（n = 31）自报结果与深度访谈核实落差汇总对照表**

| 受访者 | 问卷原勾选记录 | 深度访谈核实发现的真实落差与原因 | 方法启示 |
| --- | --- | --- | --- |
| `A01` | 当前感受仅填“轻松自在、安心平静” | 住校确实舒服，但提及每次回家如同高压“体测”，甚至感到在家宛如“寄人篱下”，压力深处怀有期待遗憾 | 问卷单一情感勾选容易遮蔽“学校轻松”与“回家高压”之间的情境割裂 |
| `B04` | 断联时长选 1–3 年（附注母 2 年多）；涉父、涉母 | 生母 2025 年初争吵、7 月拉黑彻底断联，距招募不足两年；且核心父母角色实由未被问卷选项纳入的姥姥与第一任继父承担 | 标准“父/母”固定栏目难以接住重组及隔代抚养家庭中的真实亲密主轴 |
| `C01` | 断联“3 年以上”，期待“进一步改善、增加交流” | 实际与父亲停联约一年半（搬到社会朋友租处后），至今重联约三年；所盼“改善”实为“循序渐进”保持温和现状、不求天天同住 | 多年后回忆时长易生模糊；勾选“改善关系”并不等同希望恢复高度缠结生活 |
| `C06` | 涉父亲；过往断联 1–3 年、重联 6 月–1 年；仅填事务交流 | 原所谓“断联期”其实持续保有基础经济往来；核心冲突同涉重男轻女母亲及失联哥哥；关键受控经历全在后续微信补齐 | 经济纽带不断与情感彻底不谈可以长期并存，单靠“涉及哪位家长”易挂一漏万 |

第四，**严格恪守受访者匿名边界与转写待核字词诚实存疑**。针对 `B04` 末尾明确提出怕特征太明显被熟悉他人认出、要求隐去具体专业名称的保密请求（`B04-P157`），研究严格按本人确认保存的整理正本 `v1.1` 分析，正文仅按其高压情境特征笼统指涉，对原稿中 `P128–129`（约 6 分钟）与 `P150–151`（约 4 分钟）剪除空白及 `P163` 口语粗话掩码不作无端猜想；对 `C01-P080` 转写稿中疑为误听的“逆光风”（据句意极大可能为方言“那功夫”），忠实按原文形态标出供后续查阅录音留证。

### 3.2 研究局限与后续研究方向

本研究在设计与资料收集上仍存在以下几项客观局限：

第一，**单方子女叙述的视角边界**。参照 Carr 等（2015）对比疏远亲子双方理由的发现，成年子女与父母往往遵循完全不同的道德框架与事件归因。本研究四份访谈完全采集自成年子女单方立场，所有涉及父母为什么这样做的推想（如 `C01` 猜想父亲年岁增长变软化、`C06` 揣测父母或存“男养老”算计、`B04` 回忆生母早年脾气与金钱诉求），一概属于受访者自身经验内的主观推测，而非对未经受访父母真实意图的客观实证。

第二，**样本结构与生命周期覆盖有限**。深度访谈仅聚焦 4 位 18–30 岁未婚/在读或初入职场青年：尚未包含 35 岁以上已育成年子女（前期问卷中虽有 1 名 35 岁以上女性但未进入访谈）、农村留守或极端低保障家庭样本，亦未充分触及父母进入彻底失能高龄照护阶段后“不想重联却无人可替”的尖锐场景。

第三，**缺乏纵贯回访验证动态变化**。目前对时间演变的呈现主要依靠受访者当场追忆（回溯建构本身可能因当前心情而重新着色，如 `C01` 和解后更倾向宽谅当年父亲的严苛管束），尚未能对正处摇摆状态的 `A01`（毕业离校停止领生活费节点）与 `C06`（准备再次抽身节点）开展半年至一年后的追踪回访。未来研究若能在严格保密隔离下尝试独立对比父母与子女双重视角，并对关键生活转型期的青年实施多波次追踪（Gilligan et al., 2022），将更有力地检验“现实独立条件”与“父母真实让步”之间长期作用的因果链条。

### 3.3 研究者访谈实务收获与新见解

结合本次从问卷设计、一线访谈到双路径苦磨文本的全过程，研究团队获得三点直接关乎心理学实务与家庭咨询的新认识：

1. **走出“重联即成功、断联即失职”的二元预设**。许多家庭心理学讨论默认亲子冲突最终应当朝“消除隔阂、团圆和解”靠拢。但在 `C01`、`C06` 与 `B04` 鲜明对照面前，我们切身体会到：不伴随控制收敛的盲目“重联”只会加剧孝道愧疚与情绪消耗；而在替代关爱充足且长期尊重缺位的前提下，有意识保持清静安全的低接触乃至彻底退出，也可以是个体长出健全心理边界与自信爱人能力（如 `B04`）的正向自我保护选择。
2. **重塑深度倾听姿态：慢一点给“积极标签”，多一点追问具象日常**。通过前后三轮自省对比 `Q1`、`Q2` 的追问记录，我们切身学到：在面临受访者复杂甚至沉痛的家庭纠葛时，访谈员越想表现善意去安慰“其实挺励志”“其实很孝顺”，有时反而无意封住了当事人还没来得及吐露的愤怒、嫉妒或伤心；比起急着替对方归纳大主题，安静停留在“当时他具体说了什么话、你在现场是什么反应”以及“后来那个微信你又想了多久”上，反而能让故事里最真实的纹理浮现出来。
3. **理解代际沟通修复的着眼点在于“放手与具体尊重”而非单方面劝孝**。当代青年在意的从来不只是物质回报多寡，而是“我说话你能不能听完”“我不认同你的路时你会不会翻脸断供”。未来面向存在代际疏远困扰的高校学生支持、家庭心理辅导或社会工作干预中，比起笼统劝说子女体谅父母不容易，更值得引导长辈从具体对话里停止“我说了算”，并帮助处境受限的青年识别可依赖的替代支持资源、把“必要义务”与“身心安全线”清醒区分开来。

---

## 四、参考文献与附录

### 4.1 参考文献

- Agllias, K. (2011). Utilizing participants’ strengths to reduce risk of harm in a study of family estrangement. *Qualitative Health Research*, *21*(8), 1136–1146. https://doi.org/10.1177/1049732311405065
- Agllias, K. (2016). Disconnection and decision-making: Adult children explain their reasons for estranging from parents. *Australian Social Work*, *69*(1), 92–104. https://doi.org/10.1080/0312407X.2015.1004355
- Agllias, K. (2018). Missing family: The adult child’s experience of parental estrangement. *Journal of Social Work Practice*, *32*(1), 59–72. https://doi.org/10.1080/02650533.2017.1326471
- Bengtson, V. L., & Roberts, R. E. L. (1991). Intergenerational solidarity in aging families: An example of formal theory construction. *Journal of Marriage and the Family*, *53*(4), 856–870. https://doi.org/10.2307/352993
- Blake, L. (2017). Parents and children who are estranged in adulthood: A review and discussion of the literature. *Journal of Family Theory & Review*, *9*(4), 521–536. https://doi.org/10.1111/jftr.12216
- Braun, V., & Clarke, V. (2006). Using thematic analysis in psychology. *Qualitative Research in Psychology*, *3*(2), 77–101. https://doi.org/10.1191/1478088706qp063oa
- Braun, V., & Clarke, V. (2019). Reflecting on reflexive thematic analysis. *Qualitative Research in Sport, Exercise and Health*, *11*(4), 589–597. https://doi.org/10.1080/2159676X.2019.1628806
- Braun, V., & Clarke, V. (2021). One size fits all? What counts as quality practice in (reflexive) thematic analysis? *Qualitative Research in Psychology*, *18*(3), 328–352. https://doi.org/10.1080/14780887.2020.1769238
- Byrne, D. (2022). A worked example of Braun and Clarke’s approach to reflexive thematic analysis. *Quality & Quantity*, *56*(3), 1391–1412. https://doi.org/10.1007/s11135-021-01182-y
- Carr, K., Holman, A., Abetz, J., Koenig Kellas, J., & Vagnoni, E. (2015). Giving voice to the silence of family estrangement: Comparing reasons of estranged parents and adult children in a nonmatched sample. *Journal of Family Communication*, *15*(2), 130–140. https://doi.org/10.1080/15267431.2015.1013106
- DeJonckheere, M., & Vaughn, L. M.（著）. (2019). 基层保健研究中的半结构化访谈：关系与严谨的平衡（赵新月译）. *中国全科医学*, *22*(23), 2786–2792. https://doi.org/10.12114/j.issn.1007-9572.2019.00.398
- Gilligan, M., Suitor, J. J., & Pillemer, K. (2022). Patterns and processes of intergenerational estrangement: A qualitative study of mother–adult child relationships across time. *Research on Aging*, *44*(5–6), 436–447. https://doi.org/10.1177/01640275211036966
- Jowsey, T., Braun, V., Clarke, V., Lupton, D., & Fine, M. (2025). We reject the use of generative artificial intelligence for reflexive qualitative research. *Qualitative Inquiry*. Advance online publication. https://doi.org/10.1177/10778004251401851
- Liu, F. (2008). Negotiating the filial self: Young-adult only-children and intergenerational relationships in China. *YOUNG*, *16*(4), 409–430. https://doi.org/10.1177/110330880801600404
- Pietkiewicz, I., & Smith, J. A. (2014). A practical guide to using interpretative phenomenological analysis in qualitative research psychology. *Czasopismo Psychologiczne – Psychological Journal*, *20*(1), 7–14. https://doi.org/10.14691/CPPJ.20.1.7
- Reczek, R., Stacey, L., & Thomeer, M. B. (2023). Parent–adult child estrangement in the United States by gender, race/ethnicity, and sexuality. *Journal of Marriage and Family*, *85*(2), 494–517. https://doi.org/10.1111/jomf.12898
- Scharp, K. M. (2019). “You’re not welcome here”: A grounded theory of family distancing. *Communication Research*, *46*(4), 427–455. https://doi.org/10.1177/0093650217715542
- Smith, J. A., Flowers, P., & Larkin, M. (2009). *Interpretative phenomenological analysis: Theory, method and research*. SAGE Publications.
- Song, X., & Sun, N. (2026). “Like talking to the wall”: Family estrangement of China’s Gen Z. *Family Relations*, *75*(4), 2972–2989. https://doi.org/10.1111/fare.70182

<!-- PAGEBREAK -->
### 4.2 附录一：半结构化访谈提纲

**访谈前说明（知情同意核对）**

本次访谈属于北京师范大学心理学课程研究的一部分，旨在了解成年子女与父母经历低接触、断联以及重新建立连接过程中的真实主观体验。访谈全程经同意后录音，录音仅用于文本转写与质性分析；所有个人及家人识别信息均作匿名脱敏处理。您可以完全依照自身真实经历作答，不愿回答的问题可随时跳过，也可随时暂停或撤回部分信息。

**基本信息确认**

年龄、性别、目前学习或工作近况、居住安排、家庭主要成员，以及本次访谈主要涉及的关系对象（父亲、母亲、双方或包含其他实际养育长辈）。

**主问题与分支提纲**

1. 请您介绍一下目前与父亲／母亲的联系和相处情况。
   - **分支 A（低接触／重联后）**：你们通常通过什么方式联系？联系频率与主要内容如何？最近一次交流是什么情况，您当时有什么感受？除直接交流外，是否还有经济往来、生活帮助或通过其他家人保持的联系？
   - **分支 B（当前断联）**：最近一次交流是什么情况？您当时有什么感受？
2. 回顾过去，您与父亲／母亲的联系和相处方式经历了哪些变化？您感觉关系开始发生明显变化大概是什么阶段？在此过程中有没有哪些关键事件，请具体讲讲当时的情况。
3. 现在的关系是如何形成的？请谈谈您的考虑。这是您有意作出的决定，还是逐渐发展的？就您的观察，您的父母对当下关系是什么态度？
4. **不同状态专项追问**：
   - **4.1 低接触组**：您和父母是如何维持当前低接触状态的？一般聊哪些内容、回避哪些话题？哪些往来保留下来、哪些停止了？是否寻求情感或物质支持？维持现状对您个人意味着什么，情绪与自我认知有何变化，保持边界是否需要承受心理压力？
   - **4.2 当前断联组**：维持当前断联状态对您意味着什么？当年选择断联的原因是什么，情绪、认知变化与心理压力如何？断联期间是否曾设想过重新建立联系？哪些场景会触发重联念头、需满足什么条件？父母是否曾尝试联系或经他人传话，您如何处理？
   - **4.3 断联后重联组**：当初为什么选择断联，期间状态如何？是什么契机（本人、父母或第三方推动）促使恢复联系，恢复前的期待与顾虑有哪些？重联后一般沟通什么内容、哪些话题仍易冲突、原矛盾是否解决、现状与期待是否有落差？重联后您的感受怎样变化，是否再次产生疏远想法？
5. 您怎样看待现在与父母的关系？对未来发展有什么看法？希望保留或改变哪些方面（断联者则追问是否希望未来改善或恢复）？
6. 在这些经历中，还有哪些外部或亲友因素发挥作用？旁人如何看待这种相处状态，社会上关于子女应当如何对待父母的看法是否进入过您的考虑？
7. 关于本次访谈的主题，是否还有尚未谈及但希望分享的内容？回顾刚才的交流，有没有需要修正的地方，或者明确不希望写进报告的部分？

### 4.3 附录二：四位受访者脱敏访谈逐字稿（含微信补充文本）

#### 附录 2.1 个案 `C01` 脱敏逐字稿（`00:01:19 – 00:41:15`，共 133 轮）

{raw_map['C01'].strip()}

#### 附录 2.2 个案 `B04` 脱敏逐字稿（`00:00:32 – 01:00:48`，按受访者确认正本 v1.1 保留，共 171 轮）

{raw_map['B04'].strip()}

#### 附录 2.3 个案 `A01` 脱敏逐字稿（`00:00:29 – 00:24:13`，共 91 轮）

{raw_map['A01'].strip()}

#### 附录 2.4 个案 `C06` 脱敏逐字稿（口头语音 `00:00:11 – 00:25:31` 共 111 轮及微信补充 `W001–W031` 共 31 轮）

{raw_map['C06'].strip()}
"""
    check_report_clean(md, REPORT_STEM + ".md")
    verify_citations_1to1(md)
    verify_block_quotes(md, raw_map)
    return md


def verify_citations_1to1(md_text: str):
    main_body = md_text.split("### 4.1 参考文献", 1)[0]
    refs_section = md_text.split("### 4.1 参考文献", 1)[1].split("<!-- PAGEBREAK -->", 1)[0]
    ref_lines = [l.strip() for l in refs_section.splitlines() if l.strip().startswith("- ")]

    expected = [
        ("Agllias", "2011"),
        ("Agllias", "2016"),
        ("Agllias", "2018"),
        ("Bengtson", "1991"),
        ("Blake", "2017"),
        ("Braun", "2006"),
        ("Braun", "2019"),
        ("Braun", "2021"),
        ("Byrne", "2022"),
        ("Carr", "2015"),
        ("DeJonckheere", "2019"),
        ("Gilligan", "2022"),
        ("Jowsey", "2025"),
        ("Liu", "2008"),
        ("Pietkiewicz", "2014"),
        ("Reczek", "2023"),
        ("Scharp", "2019"),
        ("Smith", "2009"),
        ("Song", "2026"),
    ]
    assert len(ref_lines) == len(expected), f"Ref lines count {len(ref_lines)} != {len(expected)}"
    for auth, yr in expected:
        assert auth in main_body and yr in main_body, f"Body missing citation: {auth} {yr}"
        assert any(auth in rl and f"({yr})" in rl for rl in ref_lines), f"Refs missing entry: {auth} ({yr})"

    # 反向检查正文中所有 Author (Year) 或 (Author, Year) 是否全部落在 expected 列表中
    found_years = re.findall(r"(Agllias|Bengtson|Blake|Braun|Byrne|Carr|DeJonckheere|Gilligan|Jowsey|Liu|Pietkiewicz|Reczek|Scharp|Smith|Song)[^()（）\n；;。]{0,25}[（(,\s](\d{4}(?:,\s*\d{4})*)", main_body)
    allowed_set = set(expected)
    for auth, yrs_str in found_years:
        for yr in re.findall(r"\d{4}", yrs_str):
            assert (auth, yr) in allowed_set, f"Body cited unexpected reference: {(auth, yr)}"


def verify_block_quotes(md_text: str, raw_map: dict):
    before_app = md_text.split("### 4.3 附录二", 1)[0]
    raw_flat = re.sub(r"\[[^\]]+\]\s*[A-Z0-9]+(?:\(\d{2}:\d{2}:\d{2}\))?:\s*", "", "\n".join(raw_map.values()))
    misses = []
    for ln_no, line in enumerate(before_app.splitlines(), 1):
        if line.startswith("> "):
            q = re.sub(r"（(?:C01|B04|A01|C06)，[^）]+）\s*$", "", line[2:].strip())
            q = re.sub(r"（(?:哪怕后来走向社会|后|在我青春期之前|现在考博|我想出国|但问我的发展生活，|现在|后来我关心他们，|我妈)）", "", q)
            for seg in re.split(r"……|\.{3,}", q):
                s = seg.strip(" ，。？！、；：“”\"")
                if len(s) >= 5 and s not in raw_flat:
                    misses.append((ln_no, s))
    assert not misses, f"Block quote mismatches found: {misses}"


def _set_run_font_full(run, cjk_font="宋体", size_pt=12.0, bold=False, italic=False, force_all_tnr=False):
    run.font.name = "Times New Roman"
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.italic = italic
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


def add_apa_runs(p, text: str, cjk_font="宋体", size_pt=12.0, base_bold=False, base_italic=False):
    """解析 Markdown 中的行内 `code`、**bold**、*italic* 及连接号 en dash（–），强制 Times New Roman 字体约束。"""
    cleaned = re.sub(r"`([^`]+)`", r"\1", text)
    cleaned = re.sub(r"\[([^\]]+)\]\(file:///[^)]+\)", r"\1", cleaned)
    # 先按 **bold** 切分，再在每个片段内按 *italic* 切分（注意只匹配非空且成对的 *...*）
    bold_parts = re.split(r"(\*\*[^*\n]+\*\*)", cleaned)
    for bp in bold_parts:
        if not bp:
            continue
        is_b = base_bold
        inner = bp
        if bp.startswith("**") and bp.endswith("**") and len(bp) > 4:
            is_b = True
            inner = bp[2:-2]
        ital_parts = re.split(r"(\*[^*\n]+\*)", inner)
        for ip in ital_parts:
            if not ip:
                continue
            is_i = base_italic
            txt = ip
            if ip.startswith("*") and ip.endswith("*") and len(ip) > 2:
                is_i = True
                txt = ip[1:-1]
            for seg in re.split(r"(\u2013)", txt):
                if not seg:
                    continue
                r = p.add_run(seg)
                if seg == "\u2013":
                    _set_run_font_full(r, cjk_font="Times New Roman", size_pt=size_pt, bold=is_b, italic=is_i, force_all_tnr=True)
                else:
                    _set_run_font_full(r, cjk_font=cjk_font, size_pt=size_pt, bold=is_b, italic=is_i, force_all_tnr=False)


def configure_course_report_styles(doc: Document):
    sec = doc.sections[0]
    sec.page_height = Cm(29.7)
    sec.page_width = Cm(21.0)
    # 1 英寸 = 2.54 cm 四周页边距
    sec.top_margin = Inches(1.0)
    sec.bottom_margin = Inches(1.0)
    sec.left_margin = Inches(1.0)
    sec.right_margin = Inches(1.0)
    sec.header_distance = Cm(1.27)
    sec.footer_distance = Cm(1.27)

    # APA 7 页眉右上角页码
    hdr = sec.header.paragraphs[0]
    hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r_fld = hdr.add_run()
    _set_run_font_full(r_fld, cjk_font="Times New Roman", size_pt=10.5, force_all_tnr=True)
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    hdr._p.append(fld)

    style_specs = {
        "Title": ("黑体", 18.0, True, 0, 1.35, 6),
        "Heading 1": ("黑体", 14.0, True, 0, 1.4, 6),
        "Heading 2": ("黑体", 12.0, True, 0, 1.4, 4),
        "Heading 3": ("宋体", 12.0, True, 0, 1.4, 2),
        "Heading 4": ("宋体", 12.0, True, 0, 1.4, 2),
        "Normal": ("宋体", 12.0, False, 24, 1.5, 2),
    }
    for sname, (cjk, sz, is_b, indent_pt, lsp, after_pt) in style_specs.items():
        if sname not in doc.styles:
            continue
        st = doc.styles[sname]
        st.font.name = "Times New Roman"
        st.font.size = Pt(sz)
        st.font.bold = is_b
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
        pf.line_spacing = lsp
        pf.space_after = Pt(after_pt)
        pf.first_line_indent = Pt(indent_pt)
        pf.widow_control = True
        if sname.startswith("Heading"):
            pf.keep_with_next = True
        for bdr in list(st.element.findall(".//" + qn("w:pBdr"))):
            bdr.getparent().remove(bdr)


def add_three_line_table(doc: Document, rows: list):
    """生成 APA 7 标准三线表，总宽 15.8 cm，匹配 1 英寸（2.54 cm）左右页边距。"""
    ncols = len(rows[0])
    total_w = 15.8
    if ncols == 3:
        col_widths = [3.4, 7.2, 5.2]
    elif ncols == 4:
        col_widths = [4.0, 2.0, 6.2, 3.6]
    elif ncols == 5:
        if "人数" in rows[0][2]:
            col_widths = [2.4, 3.8, 1.6, 2.2, 5.8]
        else:
            col_widths = [2.2, 2.6, 3.8, 3.2, 4.0]
    elif ncols == 6:
        col_widths = [1.4, 2.2, 2.8, 2.8, 3.0, 3.6]
    else:
        col_widths = [round(total_w / ncols, 2)] * ncols

    t = doc.add_table(rows=0, cols=ncols)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    for col, w in zip(t.columns, col_widths):
        col.width = Cm(w)

    # 全表外框设为三线表（顶线与底线粗，无左右与内部竖线）
    tblPr = t._tbl.tblPr
    bd = OxmlElement("w:tblBorders")
    for edge, val, sz in [
        ("top", "single", "12"),
        ("bottom", "single", "12"),
        ("left", "none", "0"),
        ("right", "none", "0"),
        ("insideH", "none", "0"),
        ("insideV", "none", "0"),
    ]:
        z = OxmlElement(f"w:{edge}")
        z.set(qn("w:val"), val)
        if val != "none":
            z.set(qn("w:sz"), sz)
            z.set(qn("w:color"), "000000")
        bd.append(z)
    tblPr.append(bd)

    for r_idx, row in enumerate(rows):
        cells = t.add_row().cells
        trPr = t.rows[-1]._tr.get_or_add_trPr()
        trPr.append(OxmlElement("w:cantSplit"))
        if r_idx == 0:
            trPr.append(OxmlElement("w:tblHeader"))
        for c, raw_text, w in zip(cells, row, col_widths):
            c.width = Cm(w)
            c.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            if r_idx == 0:
                tcPr = c._tc.get_or_add_tcPr()
                tcBd = OxmlElement("w:tcBorders")
                btm = OxmlElement("w:bottom")
                btm.set(qn("w:val"), "single")
                btm.set(qn("w:sz"), "6")
                btm.set(qn("w:color"), "000000")
                tcBd.append(btm)
                tcPr.append(tcBd)
            p = c.paragraphs[0]
            pf = p.paragraph_format
            pf.first_line_indent = Pt(0)
            pf.line_spacing = 1.25
            pf.space_before = Pt(4)
            pf.space_after = Pt(4)
            if r_idx == 0 or (len(rows) <= 5 and r_idx < len(rows) - 1):
                pf.keep_with_next = True
            plain_len = len(re.sub(r"[*`]", "", str(raw_text)))
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if (r_idx == 0 or plain_len < 12) else WD_ALIGN_PARAGRAPH.LEFT
            add_apa_runs(p, str(raw_text), cjk_font="宋体", size_pt=9.5, base_bold=(r_idx == 0))

    spacer = doc.add_paragraph(style="Normal")
    spacer.paragraph_format.first_line_indent = Pt(0)
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.space_after = Pt(4)
    spacer.paragraph_format.line_spacing = Pt(6)


def build_course_report_docx(md_text: str, docx_path: Path):
    doc = Document()
    configure_course_report_styles(doc)

    lines = md_text.splitlines()
    i = 0
    in_references = False
    in_transcript_appendix = False
    first_metadata_block = True

    while i < len(lines):
        line = lines[i].rstrip()
        stripped = line.strip()
        i += 1
        if not stripped or stripped == "---":
            continue
        if stripped == "<!-- PAGEBREAK -->":
            doc.add_page_break()
            continue

        if stripped.startswith("# "):
            p = doc.add_paragraph(style="Title")
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.first_line_indent = Pt(0)
            p.paragraph_format.space_before = Pt(4)
            p.paragraph_format.space_after = Pt(6)
            title_parts = stripped[2:].split("<br>")
            for idx_t, t_part in enumerate(title_parts):
                add_apa_runs(p, t_part, cjk_font="黑体", size_pt=16.5, base_bold=True)
                if idx_t < len(title_parts) - 1:
                    p.add_run().add_break()
            continue

        if stripped.startswith("- **") and first_metadata_block:
            p = doc.add_paragraph(style="Normal")
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.first_line_indent = Pt(0)
            p.paragraph_format.line_spacing = 1.3
            p.paragraph_format.space_after = Pt(2)
            add_apa_runs(p, stripped[2:], cjk_font="宋体", size_pt=10.5)
            continue

        first_metadata_block = False

        if stripped.startswith("## "):
            in_references = False
            p = doc.add_paragraph(style="Heading 1")
            p.paragraph_format.space_before = Pt(14)
            p.paragraph_format.space_after = Pt(6)
            add_apa_runs(p, stripped[3:], cjk_font="黑体", size_pt=14.0, base_bold=True)
        elif stripped.startswith("### "):
            title_txt = stripped[4:]
            in_references = title_txt.startswith("4.1 参考文献")
            in_transcript_appendix = title_txt.startswith("4.3 附录二")
            p = doc.add_paragraph(style="Heading 2")
            p.paragraph_format.space_before = Pt(10)
            p.paragraph_format.space_after = Pt(4)
            add_apa_runs(p, title_txt, cjk_font="黑体", size_pt=12.0, base_bold=True)
        elif stripped.startswith("#### "):
            p = doc.add_paragraph(style="Heading 3")
            p.paragraph_format.space_before = Pt(10 if in_transcript_appendix else 8)
            p.paragraph_format.space_after = Pt(3)
            add_apa_runs(p, stripped[5:], cjk_font="宋体", size_pt=12.0, base_bold=True)
        elif stripped.startswith("##### "):
            p = doc.add_paragraph(style="Heading 4")
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(2)
            add_apa_runs(p, stripped[6:], cjk_font="宋体", size_pt=12.0, base_bold=True)
        elif stripped.startswith("> "):
            # 用户明确要求：受访者原话引文字号小五（9 pt）且前后空一点点（6 pt）
            q_lines = [stripped[2:]]
            while i < len(lines) and lines[i].strip().startswith("> "):
                q_lines.append(lines[i].strip()[2:])
                i += 1
            p = doc.add_paragraph(style="Normal")
            pf = p.paragraph_format
            pf.first_line_indent = Pt(0)
            pf.left_indent = Cm(0.8)
            pf.right_indent = Cm(0.4)
            pf.space_before = Pt(6)
            pf.space_after = Pt(6)
            pf.line_spacing = 1.35
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            add_apa_runs(p, " ".join(q_lines), cjk_font="宋体", size_pt=9.0)
        elif stripped.startswith("|"):
            rows = [[c.strip() for c in stripped.strip("|").split("|")]]
            while i < len(lines) and lines[i].strip().startswith("|"):
                rr = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                i += 1
                if all(re.fullmatch(r"[-: ]+", x) for x in rr):
                    continue
                rows.append(rr)
            add_three_line_table(doc, rows)
        elif in_references and re.match(r"^-\s+", stripped):
            p = doc.add_paragraph(style="Normal")
            pf = p.paragraph_format
            pf.left_indent = Cm(0.75)
            pf.first_line_indent = Cm(-0.75)
            pf.line_spacing = 1.5
            pf.space_after = Pt(4)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            add_apa_runs(p, stripped[2:], cjk_font="宋体", size_pt=12.0)
        elif in_transcript_appendix:
            p = doc.add_paragraph(style="Normal")
            pf = p.paragraph_format
            pf.first_line_indent = Pt(0)
            pf.line_spacing = 1.25
            pf.space_after = Pt(1.5)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            add_apa_runs(p, stripped, cjk_font="宋体", size_pt=9.0)
        elif stripped.startswith("**表 ") or stripped.startswith("**访谈前说明") or stripped.startswith("**基本信息") or stripped.startswith("**主问题") or stripped.startswith("**摘要**") or stripped.startswith("**关键词**"):
            is_tbl_cap = stripped.startswith("**表 ")
            is_sec_lbl = is_tbl_cap or stripped.startswith("**访谈前说明") or stripped.startswith("**基本信息") or stripped.startswith("**主问题")
            p = doc.add_paragraph(style="Normal")
            pf = p.paragraph_format
            pf.first_line_indent = Pt(0)
            pf.space_before = Pt(6 if is_sec_lbl else 4)
            pf.space_after = Pt(3)
            if is_sec_lbl:
                pf.keep_with_next = True
            add_apa_runs(p, stripped, cjk_font="黑体" if is_tbl_cap else "宋体", size_pt=10.5 if is_tbl_cap else 12.0)
        elif re.match(r"^\d+\.\s+", stripped) or re.match(r"^[-•]\s+", stripped):
            p = doc.add_paragraph(style="Normal")
            pf = p.paragraph_format
            indent_lvl = len(line) - len(line.lstrip())
            pf.first_line_indent = Pt(0)
            pf.left_indent = Cm(0.75 if indent_lvl == 0 else 1.35)
            pf.line_spacing = 1.5
            pf.space_after = Pt(2)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if indent_lvl > 0 else WD_ALIGN_PARAGRAPH.JUSTIFY
            item_txt = re.sub(r"^-\s+", "• ", stripped)
            add_apa_runs(p, item_txt, cjk_font="宋体", size_pt=12.0)
        else:
            p = doc.add_paragraph(style="Normal")
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            add_apa_runs(p, stripped, cjk_font="宋体", size_pt=12.0)

    doc.core_properties.title = REPORT_STEM
    doc.core_properties.subject = "《家庭心理学》课程访谈研究报告"
    doc.save(docx_path)
    r2c.audit_docx_rules(docx_path)


def audit_report_formatting(docx_path: Path):
    """直接解析生成后的 DOCX XML，验证边距、正文字号缩进、小五号原话引文与前后留空。"""
    doc = Document(docx_path)
    sec = doc.sections[0]
    assert abs(sec.top_margin.cm - 2.54) < 0.02
    assert abs(sec.left_margin.cm - 2.54) < 0.02
    assert abs(sec.right_margin.cm - 2.54) < 0.02

    normal = doc.styles["Normal"]
    assert normal.font.size == Pt(12.0), f"Normal font size {normal.font.size} != 12pt"
    assert normal.paragraph_format.first_line_indent == Pt(24), "Normal indent != 24pt"
    assert abs(normal.paragraph_format.line_spacing - 1.5) < 0.01, "Normal line_spacing != 1.5"

    block_quote_count = 0
    for p in doc.paragraphs:
        pf = p.paragraph_format
        if pf.left_indent is not None and pf.right_indent is not None:
            if abs(pf.left_indent.cm - 0.8) < 0.02 and abs(pf.right_indent.cm - 0.4) < 0.02:
                block_quote_count += 1
                assert pf.space_before == Pt(6) and pf.space_after == Pt(6), "Block quote spacing != Pt(6)"
                for r in p.runs:
                    assert r.font.size == Pt(9.0), f"Block quote run font size {r.font.size} != 9pt"

    assert block_quote_count == 14, f"Expected 14 verbatim block quotes in Finding, got {block_quote_count}"
    print(f"Verified DOCX layout strictly: margins=2.54cm, body=12pt/24pt/1.5x, block_quotes={block_quote_count} (all 9pt + Pt(6) spacing).")


def main():
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    raw_map = load_raw_materials()
    md_text = build_report_markdown(raw_map)

    md_path = OUT_DIR / f"{REPORT_STEM}.md"
    docx_path = OUT_DIR / f"{REPORT_STEM}.docx"
    md_path.write_text(md_text, encoding="utf-8")
    build_course_report_docx(md_text, docx_path)
    audit_report_formatting(docx_path)

    for pc in [REC_ROOT / "__pycache__", REC_ROOT / "02_RTA编码与主题" / "跨材料主题分析" / "脚本" / "__pycache__"]:
        if pc.exists():
            shutil.rmtree(pc)
    print("Complete course report built & verified cleanly:", docx_path)


if __name__ == "__main__":
    main()
