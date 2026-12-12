# -*- coding: utf-8 -*-
"""
生成《03_IPA与RTA跨个案对照》全部结构化比较与修订记录数据（JSON + Excel）。
对照对象：IPA 跨个案经验分析（v1.0）与 RTA 主题分析（v1.0）。
"""
import json
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

ROOT = Path(r"G:\我的云端硬盘\AAAWORK\S-2026-2027-Fall\家庭心理学\访谈作业\主题分析")
OUT_DIR = ROOT / "04_分析记录" / "03_IPA与RTA跨个案对照"
OUT_JSON = OUT_DIR / "IPA与RTA跨个案对照数据_v1.0.json"
OUT_XLSX = OUT_DIR / "跨方法对照与修订记录_v1.0.xlsx"

BANNED_WORDS = [
    "躯体化", "母系纽带", "父权", "道德驱动", "道德引擎", "伦理与情感抉择",
    "伦理庇护", "羞耻风险", "高压审查", "仰赖", "倒逼", "余痕", "空间撤离",
    "静默划界", "脚手架", "安全岛", "废墟", "双声部", "脱嵌", "规训",
    "情绪劳动", "文化图式", "文化原型", "破冰台阶", "童话归位", "剧烈",
    "狂喜", "滚烫", "如履薄冰", "战战兢兢",
]


def build_data():
    rq_alignment = [
        {
            "rq": "主问题：经历疏远的成年子女如何理解关系、选择并调整相处方式？",
            "ipa_view": "通过四位具体受访者各自的生活线（C01 借朋友住房走开又回联、B04 另立替代家庭绝断生母、A01 在生活费和校舍间保持月度打卡与对等划界、C06 在心疼父母无助和偏心受挫间拉扯），展示每一步选择如何嵌入个人处境。",
            "rta_view": "把四位受访者整合成四个跨材料意义模式：条件门槛（RTA-F01）、失衡权威机制（RTA-F02）、血缘义务拆分重组（RTA-F03）与轻松背后的余重及讲述塑形（RTA-F04）。",
            "joint": "两者一致证明成年子女既不是被动断联也不是冷漠逃避，而是在资源许可下通过精细划界来平衡自身喘气空间与家庭责任。",
        },
        {
            "rq": "子问题1：疏远怎样发生并被经历（转折点与情感体验）？",
            "ipa_view": "IPA-GET-01 与 GET-02 保留各案独特事件与语言质感（如 C01 电话在朋友面前丢面子、A01 回家如“体测”、C06 软禁与“男养老”猜测、B04 报志愿受骗与继父拒二胎反衬）。",
            "rta_view": "RTA-F01 与 F02 进一步抽象出跨个案过程规则：早年积累 vs 外部空间落地的时间差，以及单向指令/结果考核/道德评价如何熄灭沟通欲望，并用 B04 继父作无控制支持对照。",
            "joint": "高度互补：IPA 看清事件本身让人有多委屈难受，RTA 提炼出“经济自立+居住脱离”如何门槛化地释放了退后行动。",
        },
        {
            "rq": "子问题2：距离改变之后如何看待自己、父母及未来责任？",
            "ipa_view": "IPA-GET-03 与 GET-04 守护每人体内同时存在的矛盾：C01 的“有点压抑/严厉也是爱”、B04 的“自然人交友标准”、A01 的“满意轻松＋幻想拯救＋遗憾”、C06 的“最后依靠＋准备再次减联”。",
            "rta_view": "RTA-F03 与 F04 将这些复杂处境归结为“把捆绑式孝道拆成钱、办事与私生活三块重组”，并系统对比周边亲戚反应及年龄（30 岁 vs 18–24 岁）与托底差异。",
            "joint": "两者共同打破“问卷 A/B/C 分组等同于真实关系好坏”的简化认知。",
        },
        {
            "rq": "子问题3：研究材料与访谈互动怎样参与呈现了这些经验？",
            "ipa_view": "在单案主题四与跨个案逆向核校中逐人保留：C01 正能量合谋、B04“我爸”指代与空白跳转、A01 两次纠偏 Q2、C06 语音害羞与微信坦言。",
            "rta_view": "将“访谈媒介与交互共构”正式纳入 RTA-F04 内部核心维度，并在编码层标记 10 余条共构/纠偏码与 2 级问卷交叉核查。",
            "joint": "两套分析均完成完整透明的证据溯源，无脱离问答情境的空洞概括。",
        },
    ]

    convergences = [
        {
            "id": "CON-01",
            "finding": "行为退后滞后于心理疏远：离开需要独立生计与居住支点",
            "evidence": "IPA-GET-01 与 RTA-F01 完全一致（C01 友屋底气、B04 五年工作与兼职备考独立且有继父住处可去，人仍在国内并计划将来考博出国、A01 大学宿舍、C06 自费升学独立）。",
        },
        {
            "id": "CON-02",
            "finding": "破坏沟通的不是家长不关心，而是包办、指标压迫与不听解释的控制感",
            "evidence": "IPA-GET-02 与 RTA-F02 在四个个案上均得到直接原文支持，且 B04 继父成为清晰对比标尺。",
        },
        {
            "id": "CON-03",
            "finding": "推翻问卷分组静态刻板印象：“断联未绝经，重联分两路”",
            "evidence": "IPA-GET-03 与 RTA-F03 共同揭示 C06 经济未断却预计再减联、C01 只断父不断母并稳步磨合、A01 钱情分账、B04 靠替代父母实现无愧疚绝断。",
        },
        {
            "id": "CON-04",
            "finding": "语言与互动自反纪律：两法均拒绝脱离访谈员影响作单向解释",
            "evidence": "统一清除了理论生造词，并标注 Q1/Q2 引导、受访者当场纠偏与语音/微信差异。",
        },
    ]

    ipa_unique = [
        {
            "id": "IPA-ONLY-01",
            "strength": "保住每个具体个体的完整生命连贯与关系对象真实指向",
            "detail": "RTA 把代码拆入四个主题，容易让读者模糊“谁的父亲是谁”；而 IPA 明确守住 B04 里几乎所有“我爸”指第一任继父，A01 的“遗憾”与“家里算很好”连着小学未真离婚背景，C01 的住院探望退走紧接着在朋友房里的两月权衡。",
        },
        {
            "id": "IPA-ONLY-02",
            "strength": "护住同一个人在同一刻同时抱持的对立感受而不急着替她归类",
            "detail": "如 A01 在 P054/P064/P082 同时“非常轻松”“幻想拯救”和“叹气遗憾”，C06 在 P048/P016 同时“很烦很不公平”与“心里心疼老人遇冷眼”。IPA 把这种矛盾的体温直接作为个案主轴保留。",
        },
    ]

    rta_unique = [
        {
            "id": "RTA-ONLY-01",
            "strength": "跨材料看穿“亲戚舆论结构”与“社会位置比较”的整体规律",
            "detail": "跨材料汇总代码后更清晰显现：A01 遭“亲戚更糟与成绩谈资”导致的隐形失语、C06 面对“传统亲戚必定挨骂”的群体制裁、B04 直接连同施压亲戚一起断交，三者共同组成影响年轻人敢不敢边界划线的社会外围环境。",
        },
        {
            "id": "RTA-ONLY-02",
            "strength": "显影出“年龄阶段（30岁 vs 18–24岁）与物质代际依赖阶段（W026）”的结构约束",
            "detail": "RTA-F01 与 F04 并照指出，C01 与 B04 两位 30 岁已经彻底自食其力，分别靠真稳态和真替代稳定下来；A01 和 C06 处于刚成年与父母未完全依附阶段，所以拉扯和消耗最强烈。",
        },
        {
            "id": "RTA-ONLY-03",
            "strength": "在整体 178 条代码尺度上完成《问卷结果说明.md》四重实质纠偏",
            "detail": "通过第二层全代码回检，正式梳理出问卷分类与实际文本之间的四组核心落差（C06 拟撤回、A01 轻松下的体测压迫、C01 稳态诉求、B04 年份差与继父缺项），直接服务课程最终讨论章撰写。",
        },
    ]

    bidirectional_revs = [
        {
            "id": "BI-01", "dir": "RTA -> IPA",
            "content": "RTA 对 A01“结构位置/生活费制度纽带”和 C06“公共窗口被冷眼激发角色翻转＋父母未到完全依附阶段（W026）”的潜藏编码，反哺并充实了 IPA 跨个案分析和单案子主题中的处境条件深度，使原本看似纯粹情绪化的纠结落地到权力与经济依赖阶段上。",
        },
        {
            "id": "BI-02", "dir": "IPA -> RTA",
            "content": "IPA 守住的“具体个案不能被平均化”原则，在 RTA 第一层审视时阻止了强行统一病因——迫使 RTA 在主题二显式单列 B04 继父无控制反例，在主题三严分 C01 与 C06 两种相反重联，在主题四严禁抹去 A01 的内省遗憾，且全面淘汰早期抽象理论词，改回清晰“说人话”命名。",
        },
        {
            "id": "BI-03", "dir": "双向保留的未决张力（供甲乙审定与报告写作注意）",
            "content": "（1）经研究者核实确认，B04 文本两处较大时间戳跳空（P128–129、P150–151）及 P163 掩码均系按受访者本人要求删除隐藏专业信息（见 P155、P157），同时核定其尚未出过国（国内/线上读研毕业，正在备考国外博士）；（2）A01-P064 的“幻想得到拯救”究竟偏重父母改好接住她还是自我脱离，以及 C06-W022“男养老”的家庭实际沟通状况，因材料未再追问，两边报告均明文保留为开放疑问而不加臆测。",
        },
    ]

    all_text = json.dumps({
        "rq_alignment": rq_alignment, "convergences": convergences,
        "ipa_unique": ipa_unique, "rta_unique": rta_unique,
        "bidirectional_revs": bidirectional_revs
    }, ensure_ascii=False)
    for w in BANNED_WORDS:
        assert w not in all_text, f"检测到禁用词: {w}"

    data = {
        "title": "IPA 与 RTA 跨个案正式对照结构化数据（v1.0）",
        "rq_alignment": rq_alignment,
        "convergences": convergences,
        "ipa_unique": ipa_unique,
        "rta_unique": rta_unique,
        "bidirectional_revs": bidirectional_revs,
    }
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    OUT_JSON.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    return data


def export_excel(data):
    wb = Workbook()
    wb.remove(wb.active)

    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    body_font = Font(name="宋体", size=10, color="000000")
    head_font = Font(name="黑体", size=10.5, bold=True, color="000000")
    head_fill = PatternFill("solid", fgColor="EFEFEF")

    def add_sheet(title, headers, rows):
        ws = wb.create_sheet(title)
        for c, h in enumerate(headers, start=1):
            cell = ws.cell(1, c, h)
            cell.font = head_font
            cell.fill = head_fill
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for r_idx, row_vals in enumerate(rows, start=2):
            for c_idx, val in enumerate(row_vals, start=1):
                cell = ws.cell(r_idx, c_idx, val)
                cell.font = body_font
                cell.border = border
                cell.alignment = Alignment(vertical="top", wrap_text=True)
        ws.freeze_panes = "A2"

    add_sheet(
        "研究问题回应对照",
        ["研究问题维度", "IPA 跨个案回应焦点", "RTA 主题分析回应焦点", "双方法合并结论"],
        [[r["rq"], r["ipa_view"], r["rta_view"], r["joint"]] for r in data["rq_alignment"]],
    )
    add_sheet(
        "共同收敛发现",
        ["编号", "共同稳固发现", "跨方法与四案证据支撑"],
        [[c["id"], c["finding"], c["evidence"]] for c in data["convergences"]],
    )
    add_sheet(
        "IPA特有贡献",
        ["编号", "IPA 独特保护与洞察", "具体防扁平化表现"],
        [[x["id"], x["strength"], x["detail"]] for x in data["ipa_unique"]],
    )
    add_sheet(
        "RTA特有贡献",
        ["编号", "RTA 独特拓展与洞察", "跨材料社会/结构视角体现"],
        [[x["id"], x["strength"], x["detail"]] for x in data["rta_unique"]],
    )
    add_sheet(
        "双向修订与悬置保留",
        ["编号", "修订或交互方向", "具体校准动作与保留张力"],
        [[b["id"], b["dir"], b["content"]] for b in data["bidirectional_revs"]],
    )

    wb.save(OUT_XLSX)


if __name__ == "__main__":
    d = build_data()
    export_excel(d)
    print("Cross-method comparison JSON/Excel generated successfully.")
