# -*- coding: utf-8 -*-
"""
汇总 C01(58) + B04(42) + A01(40) + C06(38) 共 178 条 RTA 代码，
完成第三至五阶段（候选主题生成 -> 两层审视 -> 定名与范围界定），
生成《RTA跨材料结构化数据_v1.0.json》与《RTA跨材料主题分析表_v1.0.xlsx》。
严格校验全 178 条代码悉数归档/交代（无遗漏），并严禁禁用词。
"""
import json
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

ROOT = Path(r"G:\我的云端硬盘\AAAWORK\S-2026-2027-Fall\家庭心理学\访谈作业\主题分析")
RTA_BASE = ROOT / "04_分析记录" / "02_RTA编码与主题"
OUT_DIR = RTA_BASE / "跨材料主题分析"
OUT_JSON = OUT_DIR / "RTA跨材料结构化数据_v1.0.json"
OUT_XLSX = OUT_DIR / "RTA跨材料主题分析表_v1.0.xlsx"

BANNED_WORDS = [
    "躯体化", "母系纽带", "父权", "道德驱动", "道德引擎", "伦理与情感抉择",
    "伦理庇护", "羞耻风险", "高压审查", "仰赖", "倒逼", "余痕", "空间撤离",
    "静默划界", "脚手架", "安全岛", "废墟", "双声部", "脱嵌", "规训",
    "情绪劳动", "文化图式", "文化原型", "破冰台阶", "童话归位", "剧烈",
    "狂喜", "滚烫", "如履薄冰", "战战兢兢",
]


def load_all_codes():
    all_codes = {}
    for cid in ["C01", "B04", "A01", "C06"]:
        d = json.loads((RTA_BASE / cid / f"{cid}_RTA结构化数据_v1.0.json").read_text(encoding="utf-8"))
        for c in d["codes"]:
            all_codes[c["id"]] = c
    return all_codes


def build_data():
    all_codes = load_all_codes()
    assert len(all_codes) == 178, f"Expected 178 codes, got {len(all_codes)}"

    candidate_themes = [
        {
            "id": "RTA-CT-01",
            "name": "退后需要现实依托：从心里受困到真正拉开距离的资源门槛",
            "central_concept": "核心意思不是“何时讨厌父母”，而是子女在何时才拥有工作收入、单独住处、求学距离或替代亲人等现实条件，得以把心里早已发生的疏离变成实际减少来往；缺乏独立条件者，则在保留经济往来的夹缝里暂时退居低接触。",
            "codes": [
                "C01-C018", "C01-C019", "C01-C034", "C01-C035",
                "B04-C001", "B04-C013", "B04-C024", "B04-C027", "B04-C035",
                "A01-C006", "A01-C007", "A01-C008", "A01-C010", "A01-C011", "A01-C012", "A01-C024",
                "C06-C009", "C06-C026", "C06-C032", "C06-C033", "C06-C034",
            ],
            "cases": "C01, B04, A01, C06（4/4）",
            "review_note": "两层审视发现：需将‘想退后但拿生活费只能停在每月打卡回家’的 A01 与‘靠自费独立挣脱过往软禁’的 C06 并置，突出条件对退后幅度的约束，防止写成所有人都靠同一种离开路线。",
        },
        {
            "id": "RTA-CT-02",
            "name": "以“为你好、看成绩、尽规矩”出现的单向控制与评价失衡",
            "central_concept": "核心意思不是单纯的亲子代沟，而是父母把关心做成不听子女辩解或自主选择、只盯指标对错且随时道德批判的单边规矩，致使子女原本试图倾诉和解释的努力反复碰壁并关上交流之门。",
            "codes": [
                "C01-C011", "C01-C012", "C01-C013", "C01-C014", "C01-C015", "C01-C016", "C01-C017", "C01-C020", "C01-C024", "C01-C025", "C01-C041", "C01-C042", "C01-C045",
                "B04-C006", "B04-C008", "B04-C009", "B04-C010", "B04-C011", "B04-C012", "B04-C014", "B04-C019", "B04-C037", "B04-C040",
                "A01-C004", "A01-C013", "A01-C014", "A01-C015", "A01-C025", "A01-C026", "A01-C027", "A01-C028", "A01-C029", "A01-C030",
                "C06-C006", "C06-C010", "C06-C011", "C06-C012", "C06-C016", "C06-C017", "C06-C022", "C06-C023", "C06-C028", "C06-C030", "C06-C031",
            ],
            "cases": "C01, B04, A01, C06（4/4，含 B04 继父无控制反例对比）",
            "review_note": "经第一层摘录审视：把 B04 继父‘表态不支持但仍祝福兜底’纳入反例对照，并显式标出 A01 父母给钱大方及 C06 兄妹双标是不同家庭里不能混淆的构造。",
        },
        {
            "id": "RTA-CT-03",
            "name": "把血缘责任拆块重组：选择性联络、钱情切割与“重联却仍锁门”",
            "central_concept": "核心意思在于打破问卷上“低接触/断联/重联”静态隔绝的分类假象，揭示子女在现实里按关系对象、经济往来、事务照料和私人隐私逐块拆开处理，各自订出不致吞没自我的实际交往边界。",
            "codes": [
                "C01-C007", "C01-C008", "C01-C009", "C01-C021", "C01-C022", "C01-C023", "C01-C026", "C01-C028", "C01-C033", "C01-C038", "C01-C039", "C01-C043", "C01-C044", "C01-C057",
                "B04-C002", "B04-C003", "B04-C004", "B04-C005", "B04-C007", "B04-C015", "B04-C016", "B04-C021", "B04-C022", "B04-C023", "B04-C026", "B04-C028", "B04-C029", "B04-C030", "B04-C034", "B04-C036", "B04-C038",
                "A01-C001", "A01-C002", "A01-C003", "A01-C005", "A01-C018", "A01-C020", "A01-C032", "A01-C035", "A01-C036",
                "C06-C001", "C06-C002", "C06-C003", "C06-C004", "C06-C005", "C06-C007", "C06-C008", "C06-C014", "C06-C015", "C06-C019", "C06-C027", "C06-C036",
            ],
            "cases": "C01, B04, A01, C06（4/4）",
            "review_note": "两层审视关键验证：直接对照《问卷结果说明.md》发现问卷名义‘断联’实可包含持续经济来往（C06）或仅断父不断母（C01），同名‘重联’一端走向平稳安全（C01）、一端卡在照料不公与封锁私事中拟再减联（C06）。",
        },
        {
            "id": "RTA-CT-04",
            "name": "松口气之后的心事安顿：内疚、遗憾、周边眼光与访谈讲述立场",
            "central_concept": "核心意思聚焦于减少摩擦带来即时轻松之后，子女如何在周围亲戚标准、传统孝道要求与害怕再受伤的防备之间消化不圆满；以及访谈媒介与访谈员引导怎样参与塑造了不同版本的心理结局。",
            "codes": [
                "C01-C001", "C01-C002", "C01-C003", "C01-C004", "C01-C005", "C01-C006", "C01-C010", "C01-C027", "C01-C029", "C01-C030", "C01-C031", "C01-C032", "C01-C036", "C01-C037", "C01-C040", "C01-C046", "C01-C047", "C01-C048", "C01-C049", "C01-C050", "C01-C051", "C01-C052", "C01-C053", "C01-C054", "C01-C055", "C01-C056", "C01-C058",
                "B04-C017", "B04-C018", "B04-C020", "B04-C025", "B04-C031", "B04-C032", "B04-C033", "B04-C039", "B04-C041", "B04-C042",
                "A01-C009", "A01-C016", "A01-C017", "A01-C019", "A01-C021", "A01-C022", "A01-C023", "A01-C027", "A01-C029", "A01-C031", "A01-C033", "A01-C034", "A01-C037", "A01-C038", "A01-C039", "A01-C040",
                "C06-C013", "C06-C018", "C06-C020", "C06-C021", "C06-C024", "C06-C025", "C06-C029", "C06-C035", "C06-C037", "C06-C038",
            ],
            "cases": "C01, B04, A01, C06（4/4）",
            "review_note": "经第二层返回全原文审视：将早年家族底色（A01-C033/034/039/040）、事后追述淡化/升华与访谈员交互（C01-C002/003/053/055、B04-C025/042、A01-C009/037、C06-C029/038）合并成完整主题内部维度，既看清情绪收束差异，也守住质性材料采集自反性。",
        },
    ]

    # 检验全 178 条代码均被主题覆盖（无漏网代码）
    covered_ids = set()
    for ct in candidate_themes:
        for cid in ct["codes"]:
            assert cid in all_codes, f"Unknown code id {cid}"
            covered_ids.add(cid)
    missing = sorted(set(all_codes.keys()) - covered_ids)
    assert not missing, f"Uncovered code IDs: {missing}"

    two_level_review = [
        {
            "level": "第一层：回到编码摘录本身检查内在一致与反常边界",
            "target": "RTA-CT-01 & RTA-CT-02",
            "finding": "如果只看控制感，容易把四位父母全写成一个模子；回看全部摘录发现，B04 继父的尊重祝福（B04-C037）、A01 父母对传统生活费的毫不吝啬（A01-C027）以及 C06 哥哥独得宠爱而女儿自费读书还被软禁（C06-C030/032/033），彼此差异极深。",
            "decision": "不在主题二下强求统一病因，而是保留两类对照内部子结构：‘经济充足/学业控管 vs 日常缺席/重大索取 vs 偏心双标/实体限制’，并单列 B04 继父作为反例标尺。",
        },
        {
            "level": "第一层：合并原拟分散的‘访谈交互与外部亲戚眼光’进入主题四",
            "target": "RTA-CT-04",
            "finding": "原本草拟了“亲戚评价”和“访谈交互”两散落簇；对照摘录发现两者都围绕“本人怎么在周围眼神与讲述场合中安顿并表达这段不圆满关系”运作（比如 A01 因成绩作谈资而不被骂却感遗憾，C06 因传统亲戚会骂及语音害羞转微信才吐实情，C01 顺着 Q1 说正能量）。",
            "decision": "归并为主题四的两个明确内部维度：社会/亲戚眼光里的自我安顿机制，与媒介/访谈互动对结尾讲述的共同塑形。",
        },
        {
            "level": "第二层：返回全四份逐字稿（537段）检验故事覆盖与遗漏",
            "target": "全四份底稿整体覆盖度",
            "finding": "核对 178 条代码已 100% 覆盖全部四个主题且无孤立残留；返回全文确认了 B04 两处时间戳跳空（P128–129、P150–151，已由研究者确认系删去隐藏专业信息）、B04 仍在国内尚未实地出国、A01 小学闹离婚未真离异背景（P084）、C01 高中未能搬离而工作后借朋友屋搬出（P035/P072）、C06 语音与微信表达落差（P110 vs W002–W008）均无遗漏。",
            "decision": "在主题叙事写作时随正文与表格同步明文保留上述语境线索。",
        },
        {
            "level": "第二层：对比《问卷结果说明.md》发现关键反常与分类穿透",
            "target": "问卷分类 A / B / C 与访谈实际对比",
            "finding": "（1）C06 在问卷属 C 组重联，却填预计再减联，访谈显示经济未断、重联纯为办实事看病、私下拒绝分享；（2）A01 问卷感受填‘轻松平静’，访谈除满足轻松外仍有回家如体测压力、幻想被拯救及遗憾；（3）C01 问卷‘想继续改善’，访谈指顺其自然维持分开住后的平稳；（4）B04 问卷填断联‘两年多’，口述核对出 25 年初拉黑，且问卷根本容不下继父和姥姥构成的真正原生家庭。",
            "decision": "将主题三确立为本研究最具方法论突破价值的主题——论证“断联/重联/低接触”必须从操作性的界限重组、而不只是按接触频率来理解。",
        },
    ]

    final_themes = [
        {
            "id": "RTA-F01",
            "name": "走出去的条件：独立生计、物理空间与替代依靠决定关系能退多远",
            "core_meaning": "子女对家庭控制或冷漠的厌烦多半积累于未成年时期，但内心疏远能否转成行动拉开距离，受制于何时拥有住房、学费/生活费自主或替代亲人撑腰；尚未经济独立者往往只能退守有限的低接触平衡。",
            "sub_facets": "1. 早年憋屈与滞后行动的时间差（C01 高中未走成、A01 初高中忍耐至大学、B04 高中受制于学费信息差）；2. 推开家门的外部支点（朋友租屋、校舍空间、兼职自费求学、工作积累及备考国外博士计划）；3. 经济仍牵连对退后边界的限制（A01 拿生活费故每月打卡回家，C06 经济从未彻底断）。",
            "key_quotes": "C01-P074/P076（朋友有房子给了底气）；B04-P053/P108（大学学费信息差与继父躲避处）；A01-P030/P022（期待一生的巨浪、生活费例行交流）；C06-W008/W011（软禁控制与自费升本考研）",
            "boundary": "重点说明不是所有离开都需要“彻底高额经济自由”（C01 借朋友房即可搬出），也不是经济独立就自然不受父母控制（C06 自赚自花仍遭审批和道德贬抑）。",
        },
        {
            "id": "RTA-F02",
            "name": "失衡的权威与沟通熄火：当长辈关心只剩单边指令、指标加压或偏心批判",
            "core_meaning": "四份材料一致指向沟通之所以失效、子女之所以闭嘴，不是子女天生抵触亲情，而是长辈把关心、教导和传统权威用成了单向打压：不许辩解、只问结果、越过个人决定硬压计划，或一味否定偏心，耗尽了耐心解释后的沟通意愿。",
            "sub_facets": "1. 单边命令与社交羞耻（C01 父亲电话催归、大男子主义不许辩解）；2. 重指标轻情绪的越界施压（A01 倾诉换成绩追问、父母强插考公考研实习）；3. 不担责任却高控或重男轻女的挑剔贬低（B04 生母少养育却控志愿和骂恋人、C06 做好不夸做差必骂且供兄不供妹）；4. 与不控制型支持的对照（B04 继父与姥姥“不管成败都兜底”）。",
            "key_quotes": "C01-P089（不听你讲完）；A01-P058/P062（一手抓三样、企图控制我）；C06-P038/P076/W005（没拿钱也批判、做好不夸做差必骂）；B04-P052/P137（报志愿威胁 vs 继父祝福）",
            "boundary": "严防把父母简化成单一“恶人”：须保真 A01 认可父母钱大方、C01 确认父亲后来软化听话、B04 生父曾陪伴且再婚后互相体谅。",
        },
        {
            "id": "RTA-F03",
            "name": "拆分血缘与义务账本：成年子女重划“低接触 / 断联 / 重联”的实际边界",
            "core_meaning": "面对难解的家庭处境，受访者不是简单维持“亲或断”两极，而是把亲属对象、经济账目、突发照料和私人近况拆开配对——断父不断母、断聊不断钱、办老病实事却锁死私人生活、或干脆另立替代家庭与经济免情界线。",
            "sub_facets": "1. 对象拆分与替代（C01 断父不断母、B04 剥离生母并由姥姥继父构成真原生家庭）；2. 钱归钱、情归情的现实折算（A01 有余力愿分大半钱但拒绝当贴心大孝女，C06 断联期经济未断且受催“反哺”）；3. 两条走岔的重联轨迹（C01 分居+父改态度走向自然安稳 vs C06 看不下去老人无助回办实事、相敬如宾不谈近况、计划再减联）。",
            "key_quotes": "C01-P046/P014（只断父、分开住安稳）；B04-P087/P131（自然人交友标准、完美原生家庭）；A01-P078（分大半钱没问题、心理关怀就远走高飞）；C06-P006/P012/P056/P090（相敬如宾、事与事、不想回答、有经济往来）",
            "boundary": "直接冲破仅凭问卷频率标签下结论的局限，提示未来研究应区隔“生活事务照料维系”与“个人心理自我敞开”。",
        },
        {
            "id": "RTA-F04",
            "name": "轻松之后的剩余重量：余情幻想、愧疚循环、外人目光与访谈里的各自自洽",
            "core_meaning": "拉远距离后固然都会先松一口气，但各自怎么咽下传统观念、亲戚议论和内心的失落期待，走出了四条不同的心理出路；与此同时，语音还是文字、受访者与访谈员间的共鸣或纠偏，直接决定了讲出来的是“正能量圆满”还是“说不尽的疲惫”。",
            "sub_facets": "1. 年龄和支撑带来的不同安顿（C01 30 岁和解回看淡化当年压抑；B04 30 岁替代家庭撑出主动快乐观；A01 18–24 岁满意轻松但藏拯救幻想与无解遗憾；C06 18–24 岁受父母对比拉回愧疚与心疼耗损循环）；2. 周边亲戚参照的反差（A01 家因更糟或成绩成谈资而隐形，C06 遭传统亲戚一面倒责骂，B04 拆穿歪曲并切断施压亲戚）；3. 媒介与访谈共构反思（C01 正能量合谋、B04 社科赞叹与空白跳转、A01 当场纠偏 Q2、C06 语音含蓄而微信坦言软禁）。",
            "key_quotes": "C01-P116（有点压抑/严厉是爱）；B04-P123（我要快乐就能快乐）；A01-P064/P082（幻想拯救、家人算好却遗憾）；C06-P044/P082/W002/W008（轻松愧疚打破循环、要挨骂、文字敢说完/软禁）",
            "boundary": "明确把“研究交互如何参与成品叙述”写为主题内在构成，不做无语境抽取。",
        },
    ]

    revisions = [
        {
            "date": "2026-12-12", "who": "AI辅助主题建构（待甲乙审定）",
            "target": "全四案 178 条 RTA 代码汇总 -> 4 个跨材料候选与最终主题",
            "before": "四份单案各自完成代码表（C01: 58, B04: 42, A01: 40, C06: 38），尚未跨案成题",
            "after": "将全部 178 条代码（零遗漏校验通过）归拢为围绕中心组织概念的 4 大主题，完成 Braun & Clarke 两层审视（比对代码摘录 + 核对 537 段全文及《问卷结果说明.md》）",
            "basis": "C01/B04/A01/C06 全部 RTA JSON/底稿与问卷档案",
            "reason": "严格遵守方案 v1.2 第三至五阶段顺序，确保主题是跨材料的意义模式而非按问卷题纲拼盘。",
            "review": "待甲、乙共同审定主题命名与定稿文本",
        },
    ]

    all_text = json.dumps({
        "candidate_themes": candidate_themes, "two_level_review": two_level_review,
        "final_themes": final_themes, "revisions": revisions
    }, ensure_ascii=False)
    for w in BANNED_WORDS:
        assert w not in all_text, f"检测到禁用词: {w}"

    data = {
        "title": "RTA 跨材料主题分析结构化数据（v1.0）",
        "code_pool_counts": {"C01": 58, "B04": 42, "A01": 40, "C06": 38, "total": 178},
        "candidate_themes": candidate_themes,
        "two_level_review": two_level_review,
        "final_themes": final_themes,
        "revisions": revisions,
    }
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    OUT_JSON.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    return data, all_codes


def export_excel(data, all_codes):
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

    # Sheet 1: 跨材料全代码汇总池（178条）
    code_to_theme = {}
    for ct in data["candidate_themes"]:
        for cid in ct["codes"]:
            code_to_theme.setdefault(cid, []).append(ct["id"])
    add_sheet(
        "跨材料全代码汇总池",
        ["代码编号", "个案", "段落", "逐字原句", "当前代码", "归入候选主题"],
        [[
            cid, c["case"], c["pid"], c["quote"], c["code"], ", ".join(code_to_theme[cid])
        ] for cid, c in all_codes.items()],
    )
    add_sheet(
        "候选主题与代码聚拢",
        ["候选编号", "候选主题名称", "核心组织概念", "覆盖个案", "纳入代码数", "纳入代码清单", "初步审视线索"],
        [[
            ct["id"], ct["name"], ct["central_concept"], ct["cases"], str(len(ct["codes"])), ", ".join(ct["codes"]), ct["review_note"]
        ] for ct in data["candidate_themes"]],
    )
    add_sheet(
        "两层审视与反常核查",
        ["审视层级", "审视对象", "核查发现（含反常个案与问卷对比）", "据此作出的调整决定"],
        [[r["level"], r["target"], r["finding"], r["decision"]] for r in data["two_level_review"]],
    )
    add_sheet(
        "最终定名与主题结构",
        ["最终编号", "正式主题命名", "核心组织概念", "内部子层面与差异维度", "代表性原文定位", "适用边界与防泛化提醒"],
        [[f["id"], f["name"], f["core_meaning"], f["sub_facets"], f["key_quotes"], f["boundary"]] for f in data["final_themes"]],
    )
    add_sheet(
        "修改记录",
        ["日期", "操作者", "涉及主题", "修改前", "修改后", "材料依据", "理由", "审阅情况"],
        [[r["date"], r["who"], r["target"], r["before"], r["after"], r["basis"], r["reason"], r["review"]] for r in data["revisions"]],
    )

    wb.save(OUT_XLSX)


if __name__ == "__main__":
    d, ac = build_data()
    export_excel(d, ac)
    print(f"RTA cross-material JSON/Excel generated: total_codes={d['code_pool_counts']['total']}, candidate={len(d['candidate_themes'])}, final={len(d['final_themes'])}")
