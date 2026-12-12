# -*- coding: utf-8 -*-
"""
生成 IPA 与 RTA 跨个案正式对照备忘录（v3.0 定稿）：
- 严格衔接 IPA 跨个案经验分析 v3.0（254 条逐句注释、41 条跨段联系、IPA-GET-01 – GET-04）
  与 RTA 主题分析 v3.2 定稿（235 条代码、新三主题 56+80+83 及 16 条独立方法反思）
- 依据研究方案 v1.2 第六节要求，沉淀 v1 -> v2 -> v3 双向对照修订实录与写入课程报告前定界
"""
import importlib.util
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

V3_RTA_PY = REC_ROOT / "02_RTA编码与主题" / "跨材料主题分析" / "脚本" / "build_rta_final_v32.py"
spec_v32 = importlib.util.spec_from_file_location("bv32", V3_RTA_PY)
bv32 = importlib.util.module_from_spec(spec_v32)
spec_v32.loader.exec_module(bv32)

OUT_DIR = REC_ROOT / "03_IPA与RTA跨个案对照" / "v3"


def check_clean(text: str, label: str):
    bv32.check_clean_strict(text, label)


def build_cross_data() -> dict:
    data = {
        "title": "IPA 与 RTA 跨个案正式对照备忘录（v3.0）",
        "version": "v3.0",
        "date": "2026-12-13",
        "source_versions": {
            "ipa": "IPA v3.0（C01 75 / B04 76 / A01 52 / C06 51，合计 254 条注释、41 条联系、38 项初步主题、32 项个案主/子主题、4 组 GET）",
            "rta": "RTA v3.2（C01 71 / B04 58 / A01 52 / C06 54，合计 235 条代码；新三主题 56 + 80 + 83 + 独立方法反思 16 码）",
        },
        "convergent_findings": [
            {
                "id": "CF-01",
                "claim": "磨损关系的是以关心为名的控制与情感支持缺失，而非物质匮乏",
                "ipa_basis": "IPA-GET-01 逐案保留了四家截然不同的受控与冷漠场景：C01 成年后社交仍遭父亲电话催归并在朋友前挨训；A01 家中经济宽裕，倾诉只换来学业追问且回家屡遭考公考研实习叠压；B04 由极少管日常的生母以断学费相逼填报不喜欢的理工专业并当众羞辱男友；C06 在大学兼职并自付专升本与考研报班费用后仍受限于身体阻拦与旅游消费批评，带父母体检与投入家里反被斥责浪费。B04 第一任继父虽口头不支持考博仍肯言高兴，构成对照（Agllias, 2016；Song & Sun, 2026）。",
                "rta_basis": "RTA 新主题一（56 码：1.1 自主权挤压 28 码 + 1.2 情感支持缺失 28 码）提炼出两类常见耗损方式：父母在重大与日常问题上单向代做决定、缺乏商量空间，同时在子女求助或主动尽孝时以情绪批判、成绩考核或男女偏心（C06 哥哥对比）替代倾听理解（Blake, 2017；Bengtson & Roberts, 1991）。",
            },
            {
                "id": "CF-02",
                "claim": "离开意愿早于实际行动，现实条件、触发事件与精细边界决定相处走向",
                "ipa_basis": "IPA-GET-02 与 GET-03 还原了每个人反感与脱身的时间差及策略分工：C01 纠正自己并非高中离家，而是上班后靠朋友外租住房搬走、停父联母并在约三年重联期里以分居聚节与微信抖音互动稳住局面；B04 曾因高三信息闭塞不知助学贷款而妥协，待本科工作五年、疫情期借时差网课读完海外硕士及可借住继父家后彻底不受牵制，并随 2025 年初被拉黑实现错峰探亲、零打扰边界；A01 借大学住校摆脱每周回家但仍靠生活费而只给钱不交心；C06 则因兄长失联、父母老病办事无助而被牵回“事与事”重联（Gilligan et al., 2022；Reczek et al., 2023）。",
                "rta_basis": "RTA 新主题二（80 码：2.1 条件与契机 26 码 + 2.2 距离选择与相处模式 31 码 + 2.3 动态心理体验 23 码）在跨材料与前期 31 份问卷核对后指出：刚拉开距离时四人普遍轻松，但同在重联组的 C01 逐渐踏实，C06 却陷入愧疚与挑剔消耗并打算减联，证明不能用接触频率简单衡量关系质量（Scharp, 2019；Agllias, 2018）。",
            },
            {
                "id": "CF-03",
                "claim": "亲缘界限、家庭格局站位、支持替代与父母是否真改，共同拉开四种关系导向",
                "ipa_basis": "IPA-GET-04 从全人生历程解释分化：C01 亲历父亲在三年重联互动中收敛强硬语气（C01-P089, P126），才使“毕竟是我爸”的血缘挂念（P091）重新落地并反思己冲（P097）；B04 因生母长期不改且多年自问、外加继父为护她拒生二胎（P149）与姥姥持续疼爱（P131–134），坚定切断血缘绑架并在亲密关系里自信（P168）；A01 在孤立亲戚圈（P068）与无力改变的父母（P086）间守住“给钱不贴心”界限；C06 内化“反哺”与传统女儿规范，又面对“老式”且“还没到完全依附儿女年纪”的双亲（P022, P096, W026），进退两难。",
                "rta_basis": "RTA 新主题三（83 码：3.1 亲缘界限理解 26 码 + 3.2 自我定位与需求期待 31 码 + 3.3 父母观念与行动分化 26 码）阐明：能否安顿关系不仅看子女是否愿意退让或孝顺，更受个体对亲缘与尊重底线的判断、是否保有用爱与理解的心理期待（Agllias, 2018；Liu, 2008），以及父母一方是否真正做出尊重成年子女的日常改变所支配。",
            },
        ],
        "bidirectional_revisions": [
            {
                "id": "BR-01",
                "direction": "v1 -> v2（IPA 校准 RTA：守住人物指代、对话背景与去标签）",
                "ipa_input": "IPA 逐案批注指明 B04 后半段“爸爸”指第一任继父、生父大四连带拉黑母女；C01 并非高中搬家；A01-P079/085 和 C06 语音早期评价均受访谈员总结引导影响。",
                "rta_question": "跨材料并入编码后，如何避免把继父误作生父，避免把访谈员先讲的“反哺”“非常孝顺”当成受访者自然想法，并去掉生硬分析标签？",
                "outcome": "RTA 在 v2.1 中全面清洗比喻与学术套话，每条代码注明对应父母对象与时间节点，且设立独立方法反思组（后增补至 16 码）专门收留访谈交互与双重媒介线索（Braun & Clarke, 2019, 2021；DeJonckheere & Vaughn, 2019）。",
            },
            {
                "id": "BR-02",
                "direction": "v2 -> v3（IPA v3.0 核实事实细节并反向补充 RTA v3.2）",
                "ipa_input": "v3.0 单案深度核读修正五项事实：C01 重联互动历时约 3 年且父亲已收敛语气；B04 系工作五年且在疫情期借时差上网课完成海外硕士，P079 系站在生父现家庭视角体谅，P134 跑步劝慢出自姥姥；A01 为住校读本科且外围亲戚孤立（P068）；C06 实为专升本且自付考研报班费用、重男轻女之外还面临父母明确看重“反哺”与“老式”固着（P022, P096）。",
                "rta_question": "当个人身份经历、时间跨度与代际相处方式完全落定后，RTA 新三主题如何既呈现个体细节差异，又合理解释四种关系结局而非泛泛归纳共性？",
                "outcome": "RTA 在 v3.0 – v3.2 阶段重编新三主题 235 码聚类表与学术版 Finding：主题三从原本笼统的“期待与规范冲突”精炼为“3.1 亲缘界限理解 – 3.2 自我定位与需求期待 – 3.3 父母观念、行动与改变分化”，并将上述 IPA 新增注释全部吸收入比较论证中。",
            },
            {
                "id": "BR-03",
                "direction": "RTA 推动 IPA：以跨材料问题重审个案深层张力",
                "ipa_input": "RTA 提出四项跨材料问题：为什么同样经济自主的 B04 与 C06 情绪差那么大？为什么 A01 说住校轻松却在 P064 提及“期望得到拯救”？C06 从客气“代际误会”到微信披露“软禁”中间经历了什么？C01 的“正能量”背后有哪些未明说的压抑？",
                "rta_question": "单纯把某个案当成“彻底决裂”或“平和重联”的典型，是否会漏掉当事人内心的真实矛盾与动态调整？",
                "outcome": "推动 IPA v3.0 回看原句与上下文，在各案增补关键注释与联系（如 C01-N052/055/066+L11、B04-N074/075/076+L11、A01-ANN-051/052+L10、C06-ANN-048–051+LNK-009），区分“对温暖支持的需要”与“不敢赌父母重演控制的退守”，也把单人视角的心理猜度（Carr et al., 2015）显式留存。",
            },
        ],
        "theme_bridge": [
            {
                "rta_theme": "主题一：疏远：控制欲与情感支持缺失（56 码）",
                "subthemes": "1.1 自主权挤压与受控体验（28 码）；1.2 情感支持缺失与评判/缺席替代回应（28 码）",
                "ipa_groups": "IPA-GET-01（日常关心变成单向控制与评判）",
                "report_role": "在最终报告第二部分开篇定位“为什么疏远”：四人的疏远源于主体决定权遭侵害及压力时缺乏倾听回应，并通过 B04 继父与姥姥“不逼学习、尊重尝试”的正面实践作对比参照（Pietkiewicz & Smith, 2014；Smith et al., 2009）。",
            },
            {
                "rta_theme": "主题二：关系距离的把控与动态心理体验（80 码）",
                "subthemes": "2.1 关系演变的现实条件与触发契机（26 码）；2.2 距离选择与相处模式（31 码）；2.3 过程中的动态心理体验（23 码）",
                "ipa_groups": "IPA-GET-02（离开条件制约）+ IPA-GET-03（分对象/渠道/议题处理往来）",
                "report_role": "承接“如何调整距离并经历了什么”：展开经济住房信息门槛、突发事件契机、人/钱/事/心精准拆开，以及脱离压力后“皆大轻松 → 踏实/自足/遗憾/消耗分化”的过程轨线，回应 31 份前期问卷静态分组的局限。",
            },
            {
                "rta_theme": "主题三：关系导向：亲缘的界限与自我定位（83 码）",
                "subthemes": "3.1 个体对亲缘关系与血缘界限的理解（26 码）；3.2 自我定位与对关系的需求及期待（31 码）；3.3 父母（及替代养育者）的观念、行动与改变分化（26 码）",
                "ipa_groups": "IPA-GET-04（“毕竟是父母”观念、支持替代与结局分化）",
                "report_role": "回答“最终形成怎样的关系导向”：从血缘是否自带爱与孝道义务拆开点（B04 vs C01/A01/C06）、家中责任定位与情感诉求，以及父母有没有真实放手/改变，说清为什么四人走向四类长远选择。",
            },
            {
                "rta_theme": "独立方法反思组（16 码）",
                "subthemes": "M 资料生成与方法边界（16 码：问卷反差、访谈者共构、语音与微信文字差异、隐私遮蔽与单方视角）",
                "ipa_groups": "IPA 悬置备忘与第五节方法反思",
                "report_role": "整体并入课程报告第一部分方法透明声明与第三部分访谈反思、局限，并据此正面回应 Jowsey 等（2025）关于质性研究中使用生成式 AI 的质疑：交代人工主导阅读、AI 仅作带定位草稿与核对工具的分工（Braun & Clarke, 2019；Byrne, 2022）。",
            },
        ],
        "open_boundaries": [
            "1. 隐私边界与 B04 文本原貌：遵循研究者决定与 B04 本人意愿（P155, P157），`B04_编号底稿_v1.1.txt` 原文完整保留获准信息与删改空白（P128–129 约 6 分钟、P150–151 约 4 分钟跳空及 P163 粗话掩码）；正文仅概括其高三曾被指定填报毫无兴趣的理工科专业及疫情期海外在职硕士经历，绝不做未获授权的推测或再编辑。",
            "2. 视角与语音核查保留：全部访谈仅采集成年子女一方口述（Carr et al., 2015），父母的真实考虑（如 C01 猜测父亲收敛源自怕老或反省、C06 猜测父母觉得“男养老”、B04 生母当年要钱原由）一概标明为受访者主观理解；C01-P080 疑为语音误识别的“逆光风”（语境指“那功夫”）如实说明不强改。",
            "3. 语言规范定界：所有写入课程报告的访谈引文须通过原底稿逐字比对，不得将分析概括词加上双引号当作原话；遵循课程要求，Word 报告中 block 引文统一用小五号宋体并前后留空，正文与文献所有连接号统一采用 Times New Roman 字体 en dash（`–`）。",
        ],
    }

    def walk(obj, p="CROSS_V3"):
        if isinstance(obj, dict):
            for k, v in obj.items():
                walk(v, f"{p}.{k}")
        elif isinstance(obj, list):
            for idx, v in enumerate(obj):
                walk(v, f"{p}[{idx}]")
        elif isinstance(obj, str):
            check_clean(obj, p)

    walk(data)
    return data


def write_xlsx(data: dict, out_xlsx: Path):
    wb = Workbook()
    thin = Side(border_style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hfill = PatternFill("solid", fgColor="EFEFEF")
    hfont = Font(name="宋体", size=10.5, bold=True, color="000000")
    bfont = Font(name="宋体", size=10, color="000000")

    def fill_sheet(ws, headers, rows, widths, center_cols=None):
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
                    is_c = center_cols and c_idx in center_cols and len(str(cell.value or "")) < 18
                    cell.alignment = Alignment(horizontal="center" if is_c else "left", vertical="top", wrap_text=True)
        for idx, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(idx)].width = w
        ws.freeze_panes = "A2"

    ws0 = wb.active
    ws0.title = "两法共同结论"
    fill_sheet(
        ws0,
        ["编号", "核心共同结论", "IPA v3.0 个案经验证据", "RTA v3.2 跨材料论证"],
        [[c["id"], c["claim"], c["ipa_basis"], c["rta_basis"]] for c in data["convergent_findings"]],
        [10, 36, 58, 56],
        center_cols={1},
    )

    ws1 = wb.create_sheet("三轮双向修订实录")
    fill_sheet(
        ws1,
        ["编号", "轮次与影响方向", "发现或带出的线索", "引发的分析追问", "最终落实的结果"],
        [[b["id"], b["direction"], b["ipa_input"], b["rta_question"], b["outcome"]] for b in data["bidirectional_revisions"]],
        [10, 32, 46, 46, 52],
        center_cols={1},
    )

    ws2 = wb.create_sheet("新三主题与IPA汇合表")
    fill_sheet(
        ws2,
        ["RTA v3.2 主题", "子维度与码数", "对应的 IPA v3.0 群组", "最终课程报告分工定位"],
        [[t["rta_theme"], t["subthemes"], t["ipa_groups"], t["report_role"]] for t in data["theme_bridge"]],
        [32, 38, 32, 56],
    )

    ws3 = wb.create_sheet("材料边界与写稿定界")
    fill_sheet(
        ws3,
        ["序号", "写稿须恪守的方法与材料边界"],
        [[idx, txt] for idx, txt in enumerate(data["open_boundaries"], 1)],
        [10, 120],
        center_cols={1},
    )

    wb.save(out_xlsx)
    print("Wrote:", out_xlsx)


def build_markdown(data: dict) -> str:
    md = """# IPA 与 RTA 跨个案正式对照备忘录（v3.0 定稿）

- **对照材料**：[IPA跨个案经验分析_v3.0_修订稿.md](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/01_IPA个案分析/跨个案经验分析/v3/IPA跨个案经验分析_v3.0_修订稿.md)（254 条逐句注释、41 条跨段联系、4 组跨案经验群组 `IPA-GET-01` – `GET-04`）与 [RTA主题分析_v3.2_定稿.md](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/02_RTA编码与主题/跨材料主题分析/v3/RTA主题分析_v3.2_定稿.md) / [新三主题_学术报告版Finding.md](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/02_RTA编码与主题/跨材料主题分析/v3/新三主题_学术报告版Finding.md)（235 条代码归位至新三主题 56 + 80 + 83 码及 16 条独立方法反思）；全量对照详表见 [跨方法对照与修订记录_v3.0.xlsx](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/03_IPA与RTA跨个案对照/v3/跨方法对照与修订记录_v3.0.xlsx)。
- **对照目标**：依据研究方案 `v1.2` 第六节“共享原文、分别分析、相互对照”原则，在 `v2.1` 基础上结合三轮事实核准与新三主题重组，汇合两套质性路径的主要结论、三轮双向修订轨迹，以及写入完整课程报告前的最终定界。

---

## 一、双路径汇合确立的三项主要结论

IPA 依据 Smith、Flowers 与 Larkin（2009）及 Pietkiewicz 与 Smith（2014）贴近个体具体经历与意义变化；RTA 依据 Braun 与 Clarke（2006, 2019, 2021）及 Byrne（2022）重组全组核心模式与文化/家庭层面的规律。两法历经三轮互审后，稳定收束于以下三项主要结论（亦与新三主题一一对应）：

"""
    for c in data["convergent_findings"]:
        md += f"""### {c['id']}：{c['claim']}
- **IPA v3.0 个人经验证据**：{c['ipa_basis']}
- **RTA v3.2 跨材料论证**：{c['rta_basis']}

"""

    md += """---

## 二、新三主题与 IPA 经验群组的对接与写作分工

| RTA v3.2 主题 | 子维度与码数 | 对应的 IPA v3.0 群组 | 最终课程报告分工定位 |
| --- | --- | --- | --- |
"""
    for t in data["theme_bridge"]:
        md += f"| {t['rta_theme']} | {t['subthemes']} | {t['ipa_groups']} | {t['report_role']} |\n"

    md += """
---

## 三、三轮互审中的双向推动与修订实录

遵循“先做 IPA 守住个案生活脉络 → 再做 RTA 提炼跨材料规律 → 持跨材料问题回溯增补 IPA”的三轮往返，两套方法具体促成以下三层关键修改：

"""
    for b in data["bidirectional_revisions"]:
        md += f"""### {b['id']}：{b['direction']}
- **发现或带出的线索**：{b['ipa_input']}
- **引发的分析追问**：{b['rta_question']}
- **最终落实的结果**：{b['outcome']}

"""

    md += """---

## 四、写入最终课程报告的边界要求与结构衔接

### （一）必须恪守的方法与材料边界
"""
    for ob in data["open_boundaries"]:
        md += f"{ob}\n\n"

    md += """### （二）向课程研究报告的无缝衔接
结合课程作业指南要求，最终课程报告按四大部分完整落地：
1. **第一部分（主题介绍与方法设计）**：综述文献依据（Agllias, 2016, 2018；Blake, 2017；Scharp, 2019；Song & Sun, 2026）、工作主问题与三个子问题；详述 `n = 31` 问卷筛查结果、四位受访者基本画像（吸收 IPA 核实成果）、IPA 与 RTA 双路径三轮流程，以及甲/乙两人分工与 AI 辅助声明（直接回应 Jowsey et al., 2025）。
2. **第二部分（访谈分析与讨论）**：先汇报双路径聚类与 235 码汇合结果；主体完整呈现经逐字检验与语言打磨的研究发现（Finding，块引文严格采用小五号宋体、前后留空），随后结合文献（Bengtson & Roberts, 1991；Gilligan et al., 2022；Liu, 2008；Reczek et al., 2023）逐一回答主问题与三个子问题。
3. **第三部分（访谈收获、反思与研究局限）**：整合 16 条反思码与 DeJonckheere 与 Vaughn（2019）讨论追问交互、语音/微信双重媒介、`n = 31` 问卷偏差与匿名删节边界，并依据 Carr 等（2015）指明单方子女视角局限及研究者倾听实践收获。
4. **第四部分（参考文献与附录）**：列出正文一一对应的 APA 第 7 版参考文献目录，并完整附入访谈提纲脉络与四份脱敏逐字稿（包含 `B04_编号底稿_v1.1.txt` 原样及 `C06` 微信文字补充 `W001–W031`）。

---

## 五、参考文献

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
"""
    check_clean(md, "IPA与RTA跨个案正式对照备忘录_v3.0.md")
    verify_citations_1to1(md)
    return md


def verify_citations_1to1(md_text: str):
    body, refs = md_text.split("## 五、参考文献", 1)
    expected_authors_years = [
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
    ref_lines = [l for l in refs.strip().splitlines() if l.strip().startswith("- ")]
    assert len(ref_lines) == len(expected_authors_years), f"Ref line count {len(ref_lines)} != {len(expected_authors_years)}"
    for auth, yr in expected_authors_years:
        assert auth in body and yr in body, f"Missing in body: {auth} {yr}"
        assert any(auth in rl and f"({yr})" in rl for rl in ref_lines), f"Missing in refs: {auth} ({yr})"


def build_process_md() -> str:
    txt = """# IPA 与 RTA 跨个案对照过程记录（v3.0）

- **记录日期**：2026-12-13
- **版本衔接**：完整对照 `IPA v3.0`（254 条逐句注释、41 条联系、4 组 GET）与 `RTA v3.2`（235 条代码、新三主题与独立方法反思 16 码 + 学术版 Finding），承接 `v1 -> v2 -> v3` 全部双向修改。
- **本轮新增工作**：
  1. 将 `v2.1` 对照更新至新三主题框架，显式对齐 `IPA-GET-01 – GET-04` 与 `新三主题（56+80+83+16）`。
  2. 记录 `v3.0` 中纠正后的具体事实（`C01` 三年重联过程、`B04` 疫情在职网课海外硕士与生父家庭体谅、`A01` 住校与孤立亲戚圈、`C06` 专升本自付费用与偏心/反哺期待）如何具体汇合入两套分析结论。
  3. 增加《新三主题与IPA汇合表》工作表及报告写作边界核定，检验全引文、`U+2013` TNR 规则与 18 项参考文献 1-to-1 一致性。
- **交付清单**：
  - [IPA与RTA跨个案正式对照备忘录_v3.0.md](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/03_IPA与RTA跨个案对照/v3/IPA与RTA跨个案正式对照备忘录_v3.0.md)
  - [IPA与RTA跨个案正式对照备忘录_v3.0.docx](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/03_IPA与RTA跨个案对照/v3/IPA与RTA跨个案正式对照备忘录_v3.0.docx)
  - [跨方法对照与修订记录_v3.0.xlsx](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/03_IPA与RTA跨个案对照/v3/跨方法对照与修订记录_v3.0.xlsx)
  - [IPA与RTA跨个案对照数据_v3.0.json](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/03_IPA与RTA跨个案对照/v3/IPA与RTA跨个案对照数据_v3.0.json)
"""
    check_clean(txt, "IPA与RTA跨个案对照过程记录_v3.0.md")
    return txt


def main():
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    data = build_cross_data()
    (OUT_DIR / "IPA与RTA跨个案对照数据_v3.0.json").write_text(
        json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    write_xlsx(data, OUT_DIR / "跨方法对照与修订记录_v3.0.xlsx")

    md_path = OUT_DIR / "IPA与RTA跨个案正式对照备忘录_v3.0.md"
    md_path.write_text(build_markdown(data), encoding="utf-8")
    r2c.build_md_to_docx(
        md_path,
        OUT_DIR / "IPA与RTA跨个案正式对照备忘录_v3.0.docx",
        "IPA 与 RTA 跨个案正式对照备忘录（v3.0）",
    )

    proc_path = OUT_DIR / "IPA与RTA跨个案对照过程记录_v3.0.md"
    proc_path.write_text(build_process_md(), encoding="utf-8")

    for pc in [REC_ROOT / "__pycache__", REC_ROOT / "02_RTA编码与主题" / "跨材料主题分析" / "脚本" / "__pycache__"]:
        if pc.exists():
            shutil.rmtree(pc)
    print("Cross-Method v3.0 completed cleanly.")


if __name__ == "__main__":
    main()
