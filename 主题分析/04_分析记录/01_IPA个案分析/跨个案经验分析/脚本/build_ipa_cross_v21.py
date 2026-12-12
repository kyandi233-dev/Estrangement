# -*- coding: utf-8 -*-
"""
生成 IPA 跨个案经验分析（v2.1 修订稿）：
- 严格遵循 Smith, Flowers & Larkin (2009) 第 6 步与 Pietkiewicz & Smith (2014) 跨个案整合规范
- 使用严谨学术中文写作，杜绝口语俗语、生造拼接词与 AI 自述腔
- 输出 JSON / Excel / MD / DOCX，并将旧版 v2.0 文件归档至 v2/v2.0_旧稿归档/
"""
import json
import re
import shutil
import sys
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BASE = Path(r"G:\我的云端硬盘\AAAWORK\S-2026-2027-Fall\家庭心理学\访谈作业\主题分析\04_分析记录")
sys.path.insert(0, str(BASE))
import round2_common as r2c

OUT_DIR = BASE / "01_IPA个案分析" / "跨个案经验分析" / "v2"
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


def load_case_stats():
    stats = {}
    for c in ["C01", "B04", "A01", "C06"]:
        j = json.loads((BASE / "01_IPA个案分析" / c / "v2" / f"{c}_IPA结构化数据_v2.1.json").read_text(encoding="utf-8"))
        stats[c] = {
            "annotations": len(j["annotations"]),
            "links": len(j["links"]),
            "emergent": len(j["emergent_themes"]),
            "case_themes": len(j["case_themes"]),
        }
    return stats


def build_ipa_cross_data():
    stats = load_case_stats()
    data = {
        "title": "成年子女亲子关系疏远中的经验理解与相处选择：IPA 跨个案分析（v2.1）",
        "version": "v2.1",
        "date": "2026-12-12",
        "stats": stats,
        "cases": [
            {
                "case": "C01",
                "profile": "30 岁男性，在钢铁企业稳定就业；招募问卷归入“重新连接组”（曾与父亲断联约一年半，重新联系约三年）",
                "targets": "核心疏远与重联对象为父亲（管束严厉、拒绝辩解）；断联期间持续与在家庭中处于弱势的母亲保持微信沟通",
                "trajectory": "步入社会后因难以承受日常社交管控（如外出至晚九点余即遭电话催归，且同伴在场令其尴尬），借朋友外租住房搬离家庭；年半后父亲因结石住院，出于“毕竟是我爸”赴院探望，确认无虞后先行离开；回到朋友住处权衡一至两个月，因不愿母亲继续夹在中间受苦且心生想念，主动发送微信问候打破僵局。现今与父母分居、逢节团聚，依托父亲态度软化与不再强迫认同的改变，借日常家常与美食短视频维持平和安稳的关系。",
            },
            {
                "case": "B04",
                "profile": "30 岁女性，国内完成本科并工作五年（含自国企辞职）后经线上涉外项目完成硕士学业，现于国内兼职英语教学并备考博士（考虑出国攻读）；招募问卷归入“断联组”",
                "targets": "彻底切断与长期缺席日常养育却强势干预重大选择的生母之往来；对早年另组家庭、大四时因母方经济冲突而拉黑联系的生父抱持体谅；将自幼抚育自己的姥姥与离婚后仍持续担责的第一任继父视为真正的原生家庭",
                "trajectory": "高三时因缺乏高等教育学费与助学贷款信息，被迫服从生母“电气工程”志愿安排，惟在生母当面羞辱其男友时爆发正面冲突；工作独立后彻底脱离经济制约。2025 年初生母因遗产纠纷要求其评理遭拒后率先拉黑，B04 顺势承接这一结果，随后以拒接试探来电、举证微信规则拆穿大姨不实指责、婉拒传统姥姥劝和、春节错峰返乡并借住继父家等方式稳固边界。依托姥姥不施压学业的陪伴及继父长期给予的信任承托，加之多年对“血缘必然绑定爱”之预设的反思，确立起不依赖身份义务的平和心境。",
            },
            {
                "case": "A01",
                "profile": "18–24 岁女性，独生女，外地在读本科生；招募问卷归入“低接触组”（低接触 1–3 年，自评日常较为轻松平静）",
                "targets": "将父母双方置于同质互动模式之中：每月联系一至两次，内容高度集中于按月发放生活费与通知返家",
                "trajectory": "小学阶段经历父母因学籍问题闹离婚（未实际离异）及工作轮流缺席，形成缺少日常照顾的家庭底色；中学尝试向父母倾诉学业压力，却屡次换回单一结果追问，逐步停止自我暴露；将升入大学脱离每周返家视作“期待一生的巨浪”，从入学第一周起主动减少归家。当前在校园独处中感到轻松舒展，但每月例行返家仍伴随如临“体测”般的考核重压；内心在清醒预判父母难以改变的同时，仍保留对实际支持与非控制性温暖的隐微期盼及遗憾，并以“有余力时承担高比例经济赡养、拒绝无微不至的情感贴近”界定未来责任。",
            },
            {
                "case": "C06",
                "profile": "18–24 岁女性，有一兄长，自费完成专升本并备考研究生（兼有口头访谈与微信文字补充）；招募问卷归入“重新连接组”（唯一预计未来再度减少联系者）",
                "targets": "矛盾主要指向重男轻女、控制欲强且常予情绪化批评的双亲（尤以父女对话冲突为甚）；受宠且获得家庭教育资助的兄长完全脱离照料责任",
                "trajectory": "因与父母缺乏话题且常因琐事争执，对方提出“没事不要联系”后转入名义断联（基础经济往来从未完全中断）；近年因兄长撒手不管，目睹年迈父母在工作事务及就医办理中屡遭外界冷眼而深感不忍，出于心软与传统子女责任感恢复跑腿协助。然而重联严格限定于“就事论事”的工具性层面，对个人近况完全封闭；因带父母体检与出钱改善家居仍遭“浪费”“贪图轻松”之指责，加之内疚与羡慕同伴家庭温暖的交织，陷入持续消耗，并在察觉父母尚未进入完全依附阶段后筹划再次收窄距离。",
            },
        ],
        "gets": [
            {
                "id": "IPA-GET-01",
                "name": "单向权威与失衡回应：日常“关心”何以被体验为关系消耗",
                "meaning": "四位参与者疏远父母的经验起点均非物质匮乏，而是长期在互动中丧失被平等倾听、自主决策或公正对待的空间。当父母将“关心”等同于不容商量的指令、单一化的成就考核、性别偏斜的资源分配，或否定子女善意付出的价值标准时，亲近本身便转化为持续的心理损耗。",
                "cases": "C01（交友后父方单向命令催归、不许辩解，且在同伴面前责骂令其尴尬羞愧：P021–P039, P089）；A01（物质供给充裕却在倾诉时遭遇功利追问，大学已自主规划仍被强加考公考研实习要求，返家犹如体测：P034, P056–P062）；C06（自费独立仍事事须经批判批准，早年因旅行遭身体阻拦“软禁”，付出关心却遭“浪费”“贪图轻松”否定，与兄长获宠形成鲜明双标：P038, P052, P076, W003–W008）；B04（长期缺席日常抚养的生母在志愿填报与伴侣选择上强行干预，并以断绝学费及“全家失望”相胁：P044–P057, P065）。",
                "divergence": "四例在压迫结构上呈明显分化：C01 集中于青春期后社交自主权与父亲权威的碰撞；A01 表现为高经济供给包裹下的成就导向控制；C06 交织着多子女家庭的性别资源倾斜与照护失衡；B04 则表现为缺席养育后的突发支配，且因第一任继父“不支持考博但肯定成败均属好事”（P137）的反例对照，更加凸显“问题不在意见分歧，而在是否附带强迫顺从”。",
            },
            {
                "id": "IPA-GET-02",
                "name": "退离的现实门槛：经济自主、居住去处与信息条件对行动空间的制约",
                "meaning": "内在反感往往早在少年或青年初期便已成形，但成年子女能否将心理距离转化为实际生活区隔，高度依赖就业收入、独立住处、关键制度信息以及替代性支持网络等现实前提。",
                "cases": "C01（清晰澄清高中阶段自感“还是个孩子”无法独立离开，直至步入社会且朋友外租住房提供落脚条件才搬离家庭：P035, P072–P076）；B04（高三因不了解重点大学较低学费与助学贷款制度而被迫顺从，直至完成本科学业、连续工作五年并辞去国企职务实现全面独立，加之继父家随时容身，方具备彻底保持距离甚至考虑出国攻读博士的余地：P053, P059, P092–P094, P108, P143）；A01（升入大学获得宿舍安稳空间后立即减少返家，但因在读期间仍依赖每月生活费，不得不维持按月返家的义务打卡：P022, P028–P030, P040）；C06（虽借兼职与自费升学赢得空间自主，却因年老父母办事受挫无助而重新被牵回日常照料：P014, P048, W008–W014）。",
                "divergence": "自主经济并非在所有家庭自动换来边界尊重：A01 的经济依赖使其守在低接触平衡中；B04 的经济与信息破局加上替代住房支撑了彻底断联；而早已自力更生的 C06 却证明，在亲情牵绊与父母尚未失去主导权威的情况下，经济独立本身仍无法自动终止父母的越界评判（P038, W026）。",
            },
            {
                "id": "IPA-GET-03",
                "name": "亲情义务的模块化协商：对象区分、经济切割与沟通范围限定",
                "meaning": "在简单的“联系”或“断联”二元之外，成年子女在日常生活中通过精细的沟通实践（Scharp, 2019），将以往捆绑在一起的“对象关系、金钱往来、事务协助与私人交心”拆分为可分别调节的板块，呈现出高度分化且具可操作性的边界形态。",
                "cases": "C01（对父母实施对象区分：与父断联一年半间持续与母微信互动，重联后则依托分居安排、父亲只对独立儿子收敛权威及日常短视频转发维持低冲突交流：P011–P018, P046, P087–P089）；B04（区分早年另组家庭且大四因外部冲突断联的生父与 2025 年初争执后率先拉黑自己的生母，对前者予以理解体谅，对后者借拒接、举证微信规则反驳亲属及错峰返乡彻底隔离，同时将姥姥与第一任继父界定为真正家人：P063–P089, P104, P108）；A01（将未来孝道明确切分为“愿在有余力时提供高比例经济赡养”与“拒绝承担无微不至的情感贴近”：P022, P078）；C06（澄清断联期经济联系未绝，重联则严格限制在协助老人办事的“就事论事”，严密封闭个人发展与私人近况并筹备再度减联：P006, P012, P056, P090, W026）。",
                "divergence": "同样标注为“重联”，C01 因父亲倾听态度转变而走向日常舒缓，C06 则因旧有控制与不公未改而困于功能性协作后的再度疏离；同样表现为较少情感交互，B04 将义务边界与经济依赖彻底归零于生母，A01 则预留高额物质回报以置换自身的情感自主权。",
            },
            {
                "id": "IPA-GET-04",
                "name": "血缘规范的普遍牵制与疏离后心理体验的分化：体谅、自足或持续消耗",
                "meaning": "四位参与者同样置身于“父母毕竟是父母、子女理应体谅照护”的文化规范之中，且内心并非天然排斥家庭温情。决定他们最终归于平和安稳、坚定自足抑或陷入内疚与遗憾拉扯的，是个人对血缘规范的重新审视、对温暖支持的现实替代来源以及父母互动方式是否实质调整。",
                "cases": "C01（疾病危机中因“毕竟是我爸”赶赴医院，重联三年后在分居空间与父亲态度软化基础上，吸收母亲劝慰与“中国式父亲”理解框架而归于安稳：P054, P115–P122）；B04（即便面对最亲近的传统姥姥“毕竟是你妈妈”之相劝，仍能冷静坚守“当不了这个闺女”的立场，其无内疚的从容源于早年对母期待落空、继父为护自己拒生二胎引起的深切震撼与长期反思“为何默认血缘必须相爱”，更有姥姥与继父无条件的情感承接作依托：P071, P117–P127, P149–P153）；A01（日常享受远离控制之余，在“期望得到拯救”背后深藏学业高压下盼人实质分担、希望安全接触却忧惧再添阴影的防备，以及对物质优渥却关系尴尬的深深遗憾：P034, P040, P052, P060, P064, P082）；C06（一方面以“正常家庭子女准则”自省内疚、羡慕同伴与父母同住融洽及兄长获享宽容，另一方面反复付出的关心屡遭否定贬低，只能在心疼与疲惫的交替中再次准备后撤：P044, P052, P060, P062, P080, P106, W018）。",
                "divergence": "跨案比较清晰照出两条分水岭：步入而立之年的 C01 与 B04 分别依托“父母局部调整与分居”或“完整的替代性亲情网络”走出内在消耗；而仍缺乏替代支持系统且面对父母固化控制方式的 A01 与 C06，则不得不在保留对温暖家庭支持之向往的同时，独自承担现实设防带来的遗憾与愧疚张力。",
            },
        ],
        "dimensions": [
            ["主要疏远对象与家庭结构", "单指向父亲（大男子主义、主导家庭决策）；母亲长期居中缓冲但在家缺乏话语权", "生母（缺席日常养育却强势控制重大选择）；生父早年另组家庭且大四被卷入冲突拉黑，仍受平静体谅；姥姥与第一任继父承担实际父母职责", "双亲在互动中被高度同质化（每月固定联系一至两次，共同维持高学业与职业期望压力）", "矛盾最集中于父亲，整体指向重男轻女且批评控制强的双亲；受宠并获资源倾斜的兄长完全退出照料"],
            ["“毕竟是父母”规范的作用方式", "高度内化且发挥正面修补动力：危急时刻以血缘赴院探视，事后借“中国式父亲”完成谅解", "外在面对亲属（大姨指责与传统姥姥劝和）反复援引此规范，但经长年反思与替代亲情支持成功解绑，转以具体人格品质作为关系标准", "承认处于独生子女结构位置应尽责，但在行动上将纯粹经济赡养与无法承受的情感贴身陪伴严格剥离", "内化“传统女孩子”与“正常家庭子女准则”，在父母横向比较与亲戚舆论中持续承受内疚感与责任拉扯"],
            ["调整距离与维持界线的现实支点", "步入社会独立就业加之外租朋友住房提供去处，打破高中阶段无力搬离的困境", "国内完成重点大学与五年工作实现全面经济独立（含从国企辞职），消除当年学费信息盲区，外加继父居所随时提供退路", "外地求学入住校内宿舍获得日常物理喘息；因尚未毕业仍领取生活费，保持每月按期返家", "兼职与自费完成专升本、考研赢得空间自由，但年老父母面对外部办事窗口的无助感仍将其牵回"],
            ["对家庭温暖支持的内心向往与安放", "一度担忧主动发消息遭拒，重联后从分居状态与父亲发送的视频家常中获得含蓄而平顺的情感连接", "已在姥姥不重分数的陪伴与继父包容试错中获足安全感，无需向生母索求情感回馈，得以轻松自洽", "日常轻松之外，内心在压力下仍盼望实际承接与安全无伤的倾听依靠，因预判父母难以改变而转为克制防备与深切叹息", "坦言羡慕朋友同住融洽及兄长所得的宽松善意，渴望遇到困境时家人能成为安全依靠，却因现实每次靠近皆遭否定而精疲力竭"],
            ["代际金钱往来与照料认知错位", "经济不再成为控制手段；母亲“有没有钱花”的日常问候与父亲分享美食视频共同传递实质善意", "高三阶段曾遭断绝学费威胁；现今经济彻底独立，生母仅存底线抚养评价，继父更主动豁免其未来养老送终顾虑", "父母在金钱上慷慨且反复强调不缺钱，却缺少现实困惑上的实质指导；女儿承诺未来愿分出高比例收入以经济方式履行赡养", "所谓断联期间基础费用并未断绝；女儿出钱带体检及改善家居本欲尽孝，反被视为铺张浪费与贪图轻松，折射深层代际观念鸿沟"],
        ],
        "revisions": [
            {
                "case": "C01",
                "trigger": "置于 B04 生母长期不改与 C06 父母持续挑剔的跨案比较中，反观 C01 所谓“重联平稳”的真正成立边界",
                "finding": "回溯 C01 全文（P014, P087, P089, P113）可见，其“不再压抑”的感受并非单纯源于个人心境成熟或血缘亲情唤醒，而高度依赖两项前提：其一，父子已确立分居界线，日常接触减少至节庆与轻量短视频交流；其二，父亲的改变具有高度条件性：仅在儿子经济独立且曾彻底断联后才收敛威严、允许把话说完，而对无法脱离家庭的母亲仍保留“大男子主义”专断惯性。同时，P037 中“晚上九点多催回家”实为日常严管之例证，并非离家当晚的单一导火索。",
                "impact": "在单案解释与跨案整合中同步取消简单化“和解欢喜”叙事，将 C01 精确界定为“以分居空间和儿子独立身份换取局部交互松动”的条件性改善，并与访谈开篇结尾共构的正能量框架保持审慎距离。",
            },
            {
                "case": "B04",
                "trigger": "结合 A01 与 C06 共同承受的血缘规范重压，重新审视 B04 如何在同一文化氛围下建立“无内疚的轻松”",
                "finding": "重读 B04（P041–P046, P071, P079, P092–P094, P127, P149–P150）澄清三项关键脉络：首先，传统血缘规范在她家中同样存在：连最疼爱她的姥姥也曾以“毕竟是你妈妈”劝和（P071），B04 并非免于文化压力，而是靠坚定回绝才使姥姥停劝；其次，她脱离对血缘预设的认同并非单一突发事件所致，而是幼时多次目睹生母带气回家致讨好失效（P044）、青春期得知无血缘继父为护自己拒生二胎遭生母闹离婚带来的半年信念冲击（P149–P150），与本人长年自问“为何大家会有这个设定”（P127）三股力量汇合的结果；最后，严格校正生父早年另组家庭（P079）、2025 年初生母拉黑（P024–P027）及考虑出国考博仍属开放设想（P092–P094）的精确事实边界。",
                "impact": "全面消除单点决定论与绝对化未来判断，将其“自我界定快乐”放回早期心理撞击、长年思辨与姥姥继父无条件支持的完整生态中加以解释。",
            },
            {
                "case": "A01",
                "trigger": "对照 C06 在相似年龄段公开表达的“羡慕家庭和谐与依靠感”，回溯重读 A01 在 P064 留下的“期望得到拯救”之真实所指",
                "finding": "将 A01-P064 并置于其学业考核重压（P040, P058）、中学倾诉碰壁（P034）、担忧弥补方式再添阴影（P052）及结尾为“关系尴尬”连续叹息（P082）之间细读可见：此处“期望得到拯救”绝非抽象空洞的感伤，而是由“学业社会重压下对实质性分担与倾听的需要”“盼望父母以安全非控制方式靠近的愿望”及“明白父母难改后不得不压抑期待的叹息”三层心理经验共同构成，直接呼应 Agllias（2018）关于“想念家庭应有功能”与“拒绝重回受损互动”的区分。",
                "impact": "摒弃将其简称为“表面幻想”的浅层概括，转化为紧扣心理防御、支持渴望与现实判断的三维现象学解释。",
            },
            {
                "case": "C06",
                "trigger": "受 A01“父母给钱却缺实际支持”照见，重新打开 C06 在 P052 与 P060 中被压在“孝顺/内疚”单一标签下的多维体验",
                "finding": "回到 C06-P052 与 P060 逐层解剖发现：P052 绝非单纯的口角抱怨，而是女儿“怀着让父母开心之期待主动付出 → 遭遇体检无用与消费观念冲撞 → 善意家居投入反被贴上贪图懒散的价值指责 → 极度心累仍盼被理解”的四重错位体验；而 P060 也同时交织着“以正常家庭子女标准自省”“父母日常横向比较施加的内疚压力”以及“目睹朋友同父母融洽相处时生出的真实羡慕”。",
                "impact": "大幅扩展单案解释与跨案对照在“代际照料观念冲突”及“女性内疚结构”上的经验纵深，防止被访谈中礼貌克制的语音语调所掩盖。",
            },
        ],
        "reflexivity": [
            "1. 问卷动态穿透校验：本研究结合招募阶段 31 份背景问卷对照发现，静态接触分类容易掩盖关键的关系现实。同在“重新连接组”的 C01 与 C06 处于几乎相反的心理走向（前者趋于舒缓稳定，后者则停留在工具性往来并计划再次减少联系）；自报与生母断联“两年多”的 B04 经口述时间线校准实为 2025 年初拉黑，且标准化父母栏目未能容纳实际承担养育的姥姥与继父；声称曾断联一至三年的 C06 亦证实基本经济联系从未完全终止（P090）。因此，质性深入阅读对于辨识名义状态背后的真实关系意义至关重要。",
            "2. 访谈交互共构的审慎剥离：文本并非脱离互动场景的静态证言。在 C01 中，受访者入场即期望传递“正能量”，访谈者 Q1 在开头“挺励志”（P006）与结尾“很有教育意义”“退一步海阔天空”（P121, P129）的积极赞赏，明显巩固了其结尾的平和反省叙述，分析必须将中段的压抑、尴尬与父亲对母亲的专断惯性同步保留；在 B04 中，Q1 多次以“受益匪浅”“像上了一课”表达赞叹（P126, P145, P167），促进了后半段价值观的深度哲学化展开；在 A01（P060, P062）与 C06（P054, P062）中，面对访谈员 Q2 偏向温情或简化的总结试探，两位受访者均展现出主动或委婉回调至自身实际感受的修正动作，分析严格遵循原始话轮归属，不将访谈员引导语误作受访者自发陈述。",
            "3. 表达媒介差异与隐私界线：C06 案例突显了访谈媒介对敏感家庭议题可见度的决定性影响：口头通话期间因“不好意思、不敢说完”（W002）维持的温厚表象，直到转向微信文字输入后才得以披露兄妹资源双标、长期情绪化批评及早年遭身体控制“软禁在家”等核心冲突。此外，B04 文本中 P128–129（约 6 分钟）、P150–151（约 4 分钟）的时段间隔及 P163 掩码，均系经研究者核实的专业隐私删节（P155, P157），全部分析严格恪守既定文本边界，绝不越界推论。",
        ],
        "references": [
            "Agllias, K. (2016). Disconnection and decision-making: Adult children explain their reasons for estranging from parents. Australian Social Work, 69(1), 92–104. https://doi.org/10.1080/0312407X.2015.1004355",
            "Agllias, K. (2018). Missing family: The adult child’s experience of parental estrangement. Journal of Social Work Practice, 32(1), 59–72. https://doi.org/10.1080/02650533.2017.1326471",
            "Bengtson, V. L., & Roberts, R. E. L. (1991). Intergenerational solidarity in aging families: An example of formal theory construction. Journal of Marriage and the Family, 53(4), 856–870. https://doi.org/10.2307/352993",
            "Gilligan, M., Suitor, J. J., & Pillemer, K. (2022). Patterns and processes of intergenerational estrangement: A qualitative study of mother–adult child relationships across time. Research on Aging, 44(5–6), 436–447. https://doi.org/10.1177/01640275211036966",
            "Liu, F. (2008). Negotiating the filial self: Young-adult only-children and intergenerational relationships in China. YOUNG, 16(4), 409–430. https://doi.org/10.1177/110330880801600404",
            "Pietkiewicz, I., & Smith, J. A. (2014). A practical guide to using interpretative phenomenological analysis in qualitative research psychology. Psychological Journal, 20(1), 7–14. https://doi.org/10.14691/CPPJ.20.1.7",
            "Scharp, K. M. (2019). “You’re not welcome here”: A grounded theory of family distancing. Communication Research, 46(4), 427–455. https://doi.org/10.1177/0093650217715542",
            "Smith, J. A., Flowers, P., & Larkin, M. (2009). Interpretative phenomenological analysis: Theory, method and research. SAGE Publications.",
            "Song, X., & Sun, N. (2026). “Like talking to the wall”: Family estrangement of China’s Gen Z. Family Relations, 75(4), 2972–2989. https://doi.org/10.1111/fare.70182",
        ],
    }

    # Check every string in data
    def walk_chk(o, p=""):
        if isinstance(o, dict):
            for k, v in o.items(): walk_chk(v, f"{p}.{k}")
        elif isinstance(o, list):
            for i, v in enumerate(o): walk_chk(v, f"{p}[{i}]")
        elif isinstance(o, str):
            check_clean(o, p)
    walk_chk(data, "IPA_CROSS_JSON")
    return data


def write_xlsx(data: dict, out_xlsx: Path):
    wb = openpyxl.Workbook()
    ws0 = wb.active
    ws0.title = "四案基本处境定位"
    thin = Side(border_style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", fgColor="EFEFEF")
    hfont = Font(name="宋体", size=10.5, bold=True, color="000000")
    bfont = Font(name="宋体", size=10, color="000000")

    def style_sheet(ws, headers, rows, widths, center_cols=None):
        ws.append(headers)
        for r in rows:
            ws.append(r)
        for r_idx in range(1, ws.max_row + 1):
            for c_idx in range(1, len(headers) + 1):
                cell = ws.cell(row=r_idx, column=c_idx)
                cell.border = border
                if r_idx == 1:
                    cell.font = hfont
                    cell.fill = header_fill
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                else:
                    cell.font = bfont
                    is_c = center_cols and c_idx in center_cols and len(str(cell.value or "")) < 18
                    cell.alignment = Alignment(horizontal="center" if is_c else "left", vertical="top", wrap_text=True)
        for idx, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(idx)].width = w
        ws.freeze_panes = "A2"

    style_sheet(
        ws0,
        ["个案编号", "基本背景与去向", "实际疏远与依靠对象", "经历脉络与当下体会"],
        [[c["case"], c["profile"], c["targets"], c["trajectory"]] for c in data["cases"]],
        [12, 34, 38, 66],
        center_cols={1},
    )

    ws1 = wb.create_sheet("跨个案经验主题群组")
    style_sheet(
        ws1,
        ["群组编号", "经验主题群组命名", "核心现象学意义", "四案具体经验与原文位置", "特质性分叉与理论对话"],
        [[g["id"], g["name"], g["meaning"], g["cases"], g["divergence"]] for g in data["gets"]],
        [14, 34, 42, 54, 50],
        center_cols={1},
    )

    ws2 = wb.create_sheet("四案核心维度比较")
    style_sheet(
        ws2,
        ["比较维度", "C01（30岁男 · 重联）", "B04（30岁女 · 断联）", "A01（18–24岁女 · 低接触）", "C06（18–24岁女 · 重联欲减）"],
        data["dimensions"],
        [24, 38, 42, 38, 42],
        center_cols={1},
    )

    ws3 = wb.create_sheet("跨案解释性回溯校准")
    style_sheet(
        ws3,
        ["校准个案", "跨案对照触发点", "文本重读与解释更新", "对整体研究结论的影响"],
        [[r["case"], r["trigger"], r["finding"], r["impact"]] for r in data["revisions"]],
        [12, 38, 60, 44],
        center_cols={1},
    )

    wb.save(out_xlsx)
    print("Wrote:", out_xlsx)


def build_markdown(data: dict) -> str:
    stats = data["stats"]
    tot_ann = sum(s["annotations"] for s in stats.values())
    tot_lnk = sum(s["links"] for s in stats.values())
    tot_em = sum(s["emergent"] for s in stats.values())
    tot_ct = sum(s["case_themes"] for s in stats.values())

    lines = [
        "# IPA 跨个案经验分析（v2.1 修订稿）",
        "",
        f"- **分析材料基础**：四份已完成逐句深化与回溯核查的个案分析定稿（[C01_IPA个案分析_v2.1_修订稿.md](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/01_IPA个案分析/C01/v2/C01_IPA个案分析_v2.1_修订稿.md)、[B04_IPA个案分析_v2.1_修订稿.md](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/01_IPA个案分析/B04/v2/B04_IPA个案分析_v2.1_修订稿.md)、[A01_IPA个案分析_v2.1_修订稿.md](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/01_IPA个案分析/A01/v2/A01_IPA个案分析_v2.1_修订稿.md)、[C06_IPA个案分析_v2.1_修订稿.md](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/01_IPA个案分析/C06/v2/C06_IPA个案分析_v2.1_修订稿.md)），共计 **{tot_ann} 条**探索性逐句注释、**{tot_lnk} 条**跨段关联、**{tot_em} 项**初步主题与 **{tot_ct} 项**个案主/子主题归并条目（详表见 [IPA跨个案主题与经验比较表_v2.1.xlsx](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/01_IPA个案分析/跨个案经验分析/v2/IPA跨个案主题与经验比较表_v2.1.xlsx)）。",
        "- **方法学定位**：依据 Smith、Flowers 与 Larkin（2009）第六阶段“寻找跨个案模式”及 Pietkiewicz 与 Smith（2014）的操作原则，本研究坚持特质性（idiographic）整合立场：既通过跨个案经验主题群组揭示成年子女在疏远过程中的共性张力，又严格保留每一位受访者不可通约的家庭结构、关系对象分化与生命历程脉络。",
        "",
        "---",
        "",
        "## 一、研究样本的个案定位与关系脉络",
        "",
        "跨个案分析的前提不是将四位参与者的叙述压缩为均值画像，而是先在各自具体的关系网络与时间线上准确定位其“疏远对象”与“实际依靠对象”：",
        "",
        "| 个案 | 基本背景与当前去向 | 实际疏远与依靠对象 | 关键历程与当下体会 |",
        "| --- | --- | --- | --- |",
    ]
    for c in data["cases"]:
        lines.append(f"| {c['case']} | {c['profile']} | {c['targets']} | {c['trajectory']} |")

    lines += [
        "",
        "---",
        "",
        "## 二、跨个案经验主题群组（IPA-GET-01 – GET-04）",
        "",
        "沿循“日常消耗如何积累 → 离开或调整距离依赖何种现实前提 → 边界如何按维重划 → 血缘规范与温暖期待如何在个体心里安放”的内在经验流向，四位受访者展现出以下四组核心经验主题：",
        "",
    ]
    for idx, g in enumerate(data["gets"], 1):
        lines += [
            f"### 群组 {idx}（`{g['id']}`）：{g['name']}",
            "",
            g["meaning"],
            "",
            f"- **个案具体呈现与原文定位**：{g['cases']}",
            f"- **特质性分叉与解释边界**：{g['divergence']}",
            "",
        ]

    lines += [
        "---",
        "",
        "## 三、四案核心经验维度横向对照",
        "",
        "| 对比维度 | C01（30 岁男 · 重联） | B04（30 岁女 · 断联） | A01（18–24 岁女 · 低接触） | C06（18–24 岁女 · 重联欲减） |",
        "| --- | --- | --- | --- | --- |",
    ]
    for row in data["dimensions"]:
        lines.append("| " + " | ".join(row) + " |")

    lines += [
        "",
        "---",
        "",
        "## 四、解释学循环下的跨案回溯与理解校准",
        "",
        "依照 IPA 在“局部片段”与“整体语境”之间往返推敲的解释学循环原则，将四例置于同一参照框架下并置阅读，推动了以下四项实质性的理解深挖与事实校订：",
        "",
    ]
    for i, r in enumerate(data["revisions"], 1):
        lines += [
            f"#### {i}. `{r['case']}` 案例：{r['trigger']}",
            f"- **重读与解释厘清**：{r['finding']}",
            f"- **解释意义**：{r['impact']}",
            "",
        ]

    lines += [
        "---",
        "",
        "## 五、方法学反思：问卷校准、访谈共构与文本界限",
        "",
    ]
    for item in data["reflexivity"]:
        lines.append(f"{item}\n")

    lines += [
        "---",
        "",
        "## 六、参考文献",
        "",
    ]
    for ref in data["references"]:
        lines.append(f"- {ref}")

    md_text = "\n".join(lines)
    check_clean(md_text, "IPA跨个案经验分析_v2.1_修订稿.md")
    return md_text


def build_process_md(data: dict) -> str:
    txt = f"""# IPA 跨个案过程记录（v2.1）

- **记录日期**：2026-12-12
- **输入基础**：四例 `v2.1` IPA 个案结构化数据与修订报告（共 {sum(s['annotations'] for s in data['stats'].values())} 条注释、{sum(s['links'] for s in data['stats'].values())} 条片段联系）。
- **本轮核心工作**：
  1. **去口语化与学术体例统一**：全面清除此前初稿/过渡稿中夹杂的非学术俗语、拼接简称及工作日志自述体，恢复符合家庭心理学实证论文规范的陈述方式。
  2. **强化特质性比较逻辑**：围绕四组经验群组（`IPA-GET-01` – `GET-04`）深化理论对话（Smith et al., 2009；Scharp, 2019；Agllias, 2016, 2018；Gilligan et al., 2022；Song & Sun, 2026；Liu, 2008），明确区分“结构相似性”与“个体分化条件”。
  3. **事实与引文复核**：全量核对 `B04` 生父再婚时间与出国考量表述、`C01-P037` 例证定位、`A01-P064` 深层支持需要拆解及 `C06-P052/P060` 多维体验，确保与单案 `v2.1` JSON 100% 同步。
- **成果清单**：
  - [IPA跨个案经验分析_v2.1_修订稿.md](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/01_IPA个案分析/跨个案经验分析/v2/IPA跨个案经验分析_v2.1_修订稿.md)
  - [IPA跨个案经验分析_v2.1_修订稿.docx](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/01_IPA个案分析/跨个案经验分析/v2/IPA跨个案经验分析_v2.1_修订稿.docx)
  - [IPA跨个案主题与经验比较表_v2.1.xlsx](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/01_IPA个案分析/跨个案经验分析/v2/IPA跨个案主题与经验比较表_v2.1.xlsx)
  - [IPA跨个案结构化数据_v2.1.json](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/01_IPA个案分析/跨个案经验分析/v2/IPA跨个案结构化数据_v2.1.json)
"""
    check_clean(txt, "IPA跨个案过程记录_v2.1.md")
    return txt


def main():
    archive_old_v20()
    data = build_ipa_cross_data()
    (OUT_DIR / "IPA跨个案结构化数据_v2.1.json").write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    write_xlsx(data, OUT_DIR / "IPA跨个案主题与经验比较表_v2.1.xlsx")

    md_path = OUT_DIR / "IPA跨个案经验分析_v2.1_修订稿.md"
    md_path.write_text(build_markdown(data), encoding="utf-8")
    r2c.build_md_to_docx(md_path, OUT_DIR / "IPA跨个案经验分析_v2.1_修订稿.docx", "IPA 跨个案经验分析报告（v2.1）")

    proc_path = OUT_DIR / "IPA跨个案过程记录_v2.1.md"
    proc_path.write_text(build_process_md(data), encoding="utf-8")

    pc = BASE / "__pycache__"
    if pc.exists():
        shutil.rmtree(pc)
    print("IPA Cross-Case v2.1 completed cleanly.")


if __name__ == "__main__":
    main()
