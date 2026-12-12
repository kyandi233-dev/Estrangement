# -*- coding: utf-8 -*-
"""
生成 IPA 跨个案经验分析（v2.1 简洁学术修订版）：
- 依据 Smith, Flowers & Larkin (2009) 第 6 步与 Pietkiewicz & Smith (2014) 规范
- 使用简洁、平实且严谨的学术中文写作，消除拗口名词堆砌与俗语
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
                "profile": "30 岁男性，钢厂稳定就业；招募问卷属于“重新连接组”（曾与父亲断联约一年半，重联约三年）",
                "targets": "主要疏远并重联的对象是父亲（管束严厉、不听辩解）；断联期间一直与在家里做不了主的母亲保持微信联系",
                "trajectory": "进入社会工作后，因受不了父亲日常严管（如外出到晚九点多被催回家、在朋友面前挨训觉着尴尬），借朋友外租的住房搬出家庭。一年半后父亲结石住院，他想着“毕竟是我爸”去探望，但心里仍抵触，确认无大碍后先行离开。回朋友住处想了一两个月，因不忍母亲夹在中间难受也挺想家，主动发微信问候试探。现在父子分开居住、过节才聚，父亲对他态度软化、不再强迫认同，平时互发家常与美食短视频，他觉得自然安稳。",
            },
            {
                "case": "B04",
                "profile": "30 岁女性，国内本科毕业并工作五年（包括从国企辞职）后，经线上涉外项目完成硕士学业，现兼职教英语并备考博士（考虑出国攻读）；招募问卷属于“断联组”",
                "targets": "与不参与日常抚养却喜欢插手重大选择的生母彻底断联；对早年另组家庭、大四时因母亲争执将这边拉黑的生父抱持体谅；把自小带大她的姥姥和离婚后仍一直照顾她的第一任继父视作真正父母",
                "trajectory": "高三因不知重点大学学费不高且有助学贷款，被生母以断学费相逼填报了不喜欢的专业；只在生母当众羞辱她男友时大吵过一架。2025 年初生母因遗产公证要求评理遭拒后率先将她拉黑，B04 顺势维持分离，并通过不接电话、用微信显示规则向大姨自证清白、婉拒传统姥姥劝和、春节错峰回乡并借住继父家等办法守住边界。靠着姥姥不逼成绩的陪伴、继父不讲条件的照顾，加上多年思考血缘预设问题，她内心轻松自足。",
            },
            {
                "case": "A01",
                "profile": "18–24 岁女性，独生女，外地在读本科生；招募问卷属于“低接触组”（低接触 1–3 年，自评日常较为轻松平静）",
                "targets": "对父母双方采取一致的低频联系模式，每月联系一至两次，内容基本就是发生活费和通知回家",
                "trajectory": "小学时父母因学籍闹过离婚（未实际离异）且工作轮流不在家；初高中向父母倾诉学习压力，总被反复追问成绩结果，从此慢慢冷淡。上大学离开每周回家被她视作“期待一生的巨浪”，从第一周就尽量留在宿舍。目前她在学校觉得舒服自在，但每月回家仍像去“体测”一样紧张。她清醒预判父母很难改变，平时满足现状，内心却仍为压力大时缺少实际帮助及关系尴尬而遗憾；未来在有余力时愿分出一半以上收入养老，但拒绝贴身的情感关怀要求。",
            },
            {
                "case": "C06",
                "profile": "18–24 岁女性，有一位哥哥，自费完成专升本并备考研究生（兼有口头访谈和微信文字补充）；招募问卷属于“重新连接组”（唯一预计未来再次减少联系）",
                "targets": "主要针对重男轻女、控制欲强又经常指责的双亲（父女矛盾最明显）；得到家里资助却完全不联系父母的哥哥置身事外",
                "trajectory": "早期因话不投机常吵架，父母提出“没事别联系”后转入冷处理，但基本经济往来并未全断。近半年因年迈父母在工作事务和看病办事时遭到冷眼太无助，哥哥又彻底不管，她因为心疼与传统女儿责任感回去帮忙跑腿。但她把交流严格限定在“就事论事”和“相敬如宾”，不谈自己的近况。每当带着好心带父母体检或出钱改善家里时，仍被指责浪费钱、贪图轻松日子，让她在内疚、羡慕朋友家庭融洽与极度心累中徘徊，目前计划之后再减少联系。",
            },
        ],
        "gets": [
            {
                "id": "IPA-GET-01",
                "name": "日常关心变成单向控制与评判：消耗沟通意愿的共同经验",
                "meaning": "四位受访者感到受伤和想远离，都不是因为家里不给饭吃或不给钱花，而是因为日常说话没有商量余地。父母常把担心和要求变成必须听从的命令、单一的成绩和前途考核、偏心对待，甚至否认子女花钱尽孝的好意，让每一次靠近都变得疲惫压抑。",
                "cases": "C01（交友后父亲连续打电话催回家，不听解释，在朋友面前训斥让他非常尴尬：P021–P039, P089）；A01（家里经济上很大方，但中学倾诉被当成成绩追问，大学自己选好路了还被逼着同时准备考公考研实习，回家如同体测：P034, P056–P062）；C06（自费独立后旅游、租房仍要被批评，早年喜欢旅游甚至被身体拦阻“软禁”，带父母体检和改善家里被说成浪费和懒散，与被纵容的哥哥形成强烈反差：P038, P052, P076, W003–W008）；B04（生母从不管日常，高考却以不交学费逼报不喜欢的专业，并当面侮辱她男友：P044–P057, P065）。",
                "divergence": "四家的具体冲突并不相同：C01 主要是男青年社交自由与父亲权威的冲突；A01 是金钱宽裕下的学业与前途施压；C06 叠加了明显的男女不平等；B04 则是长期缺位下的强行控场。旁边的反例是 B04 的第一任继父，即使明说不支持她考博，也随即肯定“考上高兴、没考上也是好事儿”（P137），说明问题不在于父母意见不一样，而在于是否拿命令和脸色强迫子女服从。",
            },
            {
                "id": "IPA-GET-02",
                "name": "从心里厌烦到实际分开：经济、住处与信息条件对行动的限制",
                "meaning": "心里觉得压抑往往早在中学时就已经开始，但能不能真正在生活里拉远距离，非常依赖现实条件是否具备：自己有没有工作收入、外面有没有落脚的房子、了不了解学费和助学贷款，以及背后是否需要照顾无人协助的老人。",
                "cases": "C01（明确纠正自己不是高中离开，高中觉得还是孩子走不掉，直到上班、朋友外租了房子才有了搬走的现实条件：P035, P072–P076）；B04（高三因不懂名校学费低和助学贷款只能妥协，后来工作五年并辞去国企、经济彻底独立，加上继父家随时能住，才真正不怕断联并能考虑出国考博：P053, P059, P092–P094, P108, P143）；A01（住进大学宿舍终于不用每周回家，但因在读仍领每月生活费，还是按月回家打卡：P022, P028–P030, P040）；C06（早就兼职赚钱并自费考研独立，却因年老父母出门办事受委屈太无助、哥哥不管而重新被拉回来帮忙：P014, P048, W008–W014）。",
                "divergence": "B04 与 A01 说明了赚钱和信息带来的行动差异；而 C06 则说明，在父母依然坚持控制、且家里老病大事没人分担的时候，光有经济独立也未必能让人彻底洒脱抽身（P038, W026）。",
            },
            {
                "id": "IPA-GET-03",
                "name": "把“要不要往来”分开处理：区别对待不同亲人，分离钱、事与谈心",
                "meaning": "问卷只分成“低接触、断联、重联”三类，但在实际生活里，四个人都没有按一个死标准来办，而是各自根据实际情况，把联系哪个亲人、给不给钱、出事帮不帮忙、跟父母聊不聊心里话拆开来安排（Scharp, 2019）。",
                "cases": "C01（与父亲断联一年半期间一直与母亲正常聊微信；重联后靠分开住、父亲只对独立后的儿子收敛脾气以及转发家常视频保持平稳：P011–P018, P046, P087–P089）；B04（对早就另组家庭、大四时因母方争执才被动拉黑的生父抱持体谅；对 2025 年初先拉黑她的生母则顺势彻底隔绝，用拒接来电、微信截图自证清白和错峰回乡守住界线，同时把姥姥与继父当作真家人：P063–P089, P104, P108）；A01（把未来责任切得很清：有余力时愿给一半以上收入赡养，但若逼她做贴身照顾感情的“大孝女”，就直接断联离开：P022, P078）；C06（承认断联期经济其实未断，如今重联也严格限制在替父母跑腿办事和“就事论事”，个人私事坚决不说，并正考虑再次减少往来：P006, P012, P056, P090, W026）。",
                "divergence": "同在问卷重联组里，C01 朝温和安定发展，C06 却感到越帮越累、准备再次后退；同样情感距离很远，B04 是零往来、零期待，A01 则打算用高比例给钱来平衡情感上的退缩。",
            },
            {
                "id": "IPA-GET-04",
                "name": "“毕竟是父母”的观念与对温暖支持的向往：从安稳体谅、自足到愧疚消耗",
                "meaning": "四个人同样生活在中国重视血缘和孝道的环境里，也都在不同程度上在乎家庭应有的情感温度。后来为什么有人心里安定、有人轻松自足、有人仍带着愧疚和遗憾，关键看三件事：怎么看待“父母就该体谅”的观念、心里那份对温暖支持的渴望有没有安放处，以及父母自己到底有没有改。",
                "cases": "C01（危机时因“毕竟是我爸”赶去医院，后来因为真分居且父亲软化，才顺理成章接纳了母亲劝说与“中国式父亲”的体谅视角：P054, P115–P122）；B04（家里传统姥姥也劝过“毕竟是你妈妈”，但她从小在姥姥与继父的无条件关爱里长大，又目睹生母不爱自己、经历继父为护她拒生二胎的震撼与长期自问“为什么有这个设定”，最终干脆地看淡身份要求，感到无内疚且快乐：P071, P117–P127, P149–P153）；A01（表面满意轻松，心里却在压力大时想有一个“传统意义上的港湾”听自己说话，同时不敢赌父母用老方式来弥补，面对家里算不错却落得尴尬局面深深叹息：P034, P040, P052, P060, P064, P082）；C06（一边照着“正常家庭子女准则”自责，被父母念叨比别人和朋友融洽同住引发的愧疚与羡慕牵引着去关心，一边反复被指责伤透而想再度缩手：P044, P052, P060, P062, P080, P106, W018）。",
                "divergence": "30 岁的 C01 与 B04 分别靠“分居与父亲收敛”或“姥姥继父长期支持”安稳下来；而正值二十岁上下的 A01 与 C06，身边没有别的替代长辈，面对的又是没打算改变的父母，因此依然保留着对温暖支持的向往与随之而来的遗憾、内疚。",
            },
        ],
        "dimensions": [
            ["主要疏远对象与家庭结构", "仅针对父亲（说话专断、大男子主义）；母亲温和居中但在家说不上话", "彻底隔绝少养育又强控的生母；体谅早年另组家庭且大四因外部争执拉黑的生父；真正养育靠姥姥与第一任继父", "父母双方合在一起成为同一套压力来源（每月一两次联系，共同施压前途）", "冲突重点指向上游支配且重男轻女的双亲（尤以父亲为甚）；获宠获资助的兄长彻底撒手不管"],
            ["“毕竟是父母”观念如何发生作用", "既促成生病时探望，也在分居三年后帮他把严厉理解成关心", "传统姥姥也曾如此劝和，但被她用多年经历、自省和坚定立场拒绝掉，转而只看具体为人", "认可处于独生子女结构位置有责任回去，但坚持只以经济回馈履行义务，不作贴身陪伴", "内化“正常家庭子女准则”与传统女孩责任感，在父母横向对比和亲戚舆论下反复内疚"],
            ["改变距离与守住边界的生活依靠", "步入社会独立工作，朋友在外面租房给了他搬走的现实落脚点", "考上好大学打破信息盲区并工作五年独立（含从国企辞职），加上继父家随时可住", "大学住宿脱离每周回家，但每月生活费仍依靠父母，因此维持每月回家一次", "靠兼职和自费升学赢得居住自由，但父母老迈不会在外办事仍旧把她牵回来"],
            ["对家庭温暖支持的向往与现实安排", "重联初期小心谨慎，后来通过分居和转发美食视频感受到温和自然的亲情", "早就从姥姥和继父身上得到充足爱护与自由，因此不需要再向生母要爱", "表面轻松之余，压力下仍渴望实际分担与倾诉港湾，因怕再添阴影选择克制退守并感到遗憾", "坦言羡慕朋友与父母融洽同住、渴望有最后依靠、羡慕哥哥不被挑剔，可每次伸手关心都被骂累"],
            ["金钱往来与照料认知冲突", "经济不再被用来压人；母亲问“有没有钱花”让他在外感到想家暖意", "高中时被断学费吓住；如今完全独立，生母仅尽到基本喂养，继父甚至豁免未来送终顾虑", "父母给钱极爽快，她却感受不到生活里的实用帮助；将来有余力愿分出大半收入给父母", "名义断联期基本费用未断；女儿主动出钱带体检、建家里，反被斥为浪费与贪图享懒"],
        ],
        "revisions": [
            {
                "case": "C01",
                "trigger": "放到 B04 生母不改和 C06 父母依然挑剔的对照里，重新看 C01 的“重联和解”靠什么成立",
                "finding": "重读 C01（P014, P087, P089, P113）会发现，他如今觉得舒心安稳，并不单纯因为时间久了、心智成熟，而高度依托两条现实条件：一是父子分开居住、只有过节才聚；二是父亲仅在儿子已独立且断联一年半之后才收敛态度、愿意听他把话说完（对家里离不开的母亲依然保留大男子主义惯性，P087）。同时确认 P037“晚上九点多催回家”是平日里管的例子，不是搬家当晚突发事件。",
                "impact": "在个人分析与跨案比较中同时去掉简单化的圆满和解色彩，准确写出这种平稳是“有条件的局部改善”，并与访谈开篇结尾共构的“正能量”叙事保持距离。",
            },
            {
                "case": "B04",
                "trigger": "参考 A01 与 C06 普遍经历的血缘内疚感，重新核实 B04 为何不内疚以及经历的完整脉络",
                "finding": "复查 B04（P041–P046, P071, P079, P092–P094, P127, P149–P150）确认三点：第一，血缘观念在她家同样存在，最疼她的传统姥姥也曾拿“毕竟是你妈妈”劝她（P071），她是靠态度坚定才劝退了老人；第二，她看破血缘不是某一次单独事件决定的，而是幼时见生母带气回家讨好没用（P044）、青春期知道继父为护她拒生二胎引起的半年冲击（P149–P150），以及多年反复自问“为什么有这个设定”（P127）三股力量一起促成的；第三，严格区分生父早已再婚（上大学时弟弟快上初中）、2025 年初生母先拉黑，以及出国考博目前仍停留在“我有考虑”的阶段。",
                "impact": "取消单点决定论与绝对化未来判断，把她的轻松自足放回早年冲击、自我思辨与姥姥继父稳定支持的完整过程里理解。",
            },
            {
                "case": "A01",
                "trigger": "对照 C06 对和谐亲情的直接向往，回头细究 A01 在 P064 说的“期望得到拯救”",
                "finding": "将 A01-P064 放回她被考公考研实习催促的疲惫（P040, P058）、中学倾诉只换来成绩追问（P034）、不敢确定父母弥补会不会更添阴影（P052）以及结尾叹气“家里算很好却这么尴尬”（P082）连起来读：这句话指的并不是虚无空想，而是重压下想有真正分担倾听的依靠、想父母换一种不控制的方式靠近，同时清醒克制、只能退而自保。",
                "impact": "用具体的生活压力和防备顾虑解释了她的矛盾心情，防止只给 P064 贴上空泛情绪词。",
            },
            {
                "case": "C06",
                "trigger": "结合 A01“钱不少给但缺实用帮助”的对照，重新打开 C06 在 P052 与 P060 里的多层次感受",
                "finding": "逐句拆开看，C06-P052 体现了她想通过带看病体检和改善家里环境尽孝，反被贴上浪费钱和贪图懒散指责后的失望与疲惫；P060 则同时揉进了自问“正常家庭子女该做什么”的愧疚、父母每日对比施加的压力，以及看见身边朋友和父母同住融洽时生出的真实羡慕。",
                "impact": "补足了两性照料负担与代际消费观念碰撞的细致过程，不再只看口头礼貌的“相敬如宾”。",
            },
        ],
        "reflexivity": [
            "1. 前期筛选问卷的局限：结合 31 份问卷对照可见，单看联系频率会掩盖真实处境。同在重联组的 C01 与 C06 走向相反；B04 填母断联“两年多”经口述核实实为 2025 年初拉黑，且问卷栏装不下实际抚养她的姥姥和继父；A01 问卷感觉得轻松平静，回家实则非常压抑；C06 曾报断联但经济其实没断。",
            "2. 访谈员与受访者的当场互相影响：C01 开头就想讲“正能量”，Q1 的“挺励志”“很有教育意义”助推了结尾平和反思；B04 受 Q1 多次赞赏哲学观影响充分展开生活观念；A01 与 C06 面对 Q2 偏向正面的归纳时则主动或委婉拉回真实不满。研究严格分辨哪些话是受访者自己提出的，哪些是回应访谈员追问的。",
            "3. 语音与微信文字差异及隐私边界：C06 在语音中因害羞礼貌保留了许多，转到微信才坦言重男轻女与过往软禁细节。B04 原文中 P128–129（约 6 分钟）、P150–151（约 4 分钟）与 P163 掩码属于按本人意愿删去的专业隐私信息（P155, P157），分析严守公开文本，不妄加推测。",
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

    def walk_chk(o, p=""):
        if isinstance(o, dict):
            for k, v in o.items():
                walk_chk(v, f"{p}.{k}")
        elif isinstance(o, list):
            for i, v in enumerate(o):
                walk_chk(v, f"{p}[{i}]")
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
        ["群组编号", "经验主题群组命名", "核心意思", "四案具体呈现与原文位置", "个体差异与边界说明"],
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

    ws3 = wb.create_sheet("跨案回溯校准记录")
    style_sheet(
        ws3,
        ["个案", "跨案对比引发的追问", "原文重读后的发现", "如何修正原有理解"],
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
        f"- **分析基础**：四份单案深度分析定稿（[C01_IPA个案分析_v2.1_修订稿.md](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/01_IPA个案分析/C01/v2/C01_IPA个案分析_v2.1_修订稿.md)、[B04_IPA个案分析_v2.1_修订稿.md](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/01_IPA个案分析/B04/v2/B04_IPA个案分析_v2.1_修订稿.md)、[A01_IPA个案分析_v2.1_修订稿.md](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/01_IPA个案分析/A01/v2/A01_IPA个案分析_v2.1_修订稿.md)、[C06_IPA个案分析_v2.1_修订稿.md](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/01_IPA个案分析/C06/v2/C06_IPA个案分析_v2.1_修订稿.md)），共计 **{tot_ann} 条**逐句注释、**{tot_lnk} 条**跨段联系、**{tot_em} 项**初步主题与 **{tot_ct} 项**个案主/子主题（详表见 [IPA跨个案主题与经验比较表_v2.1.xlsx](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/01_IPA个案分析/跨个案经验分析/v2/IPA跨个案主题与经验比较表_v2.1.xlsx)）。",
        "- **方法要求**：依据 Smith、Flowers 与 Larkin（2009）第六步与 Pietkiewicz 与 Smith（2014）的操作规范，跨个案比较既总结四位受访者的共同经历，也如实保留各人不同的家庭结构、生活条件和心理体验，不把四人平均成一个样子。",
        "",
        "---",
        "",
        "## 一、四位受访者的真实处境定位",
        "",
        "作跨案比较前，必须先分清每个人真正疏远谁、又实际依靠谁生活：",
        "",
        "| 个案 | 基本背景与当前去向 | 实际疏远与依靠对象 | 关键经过与当下感受 |",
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
        "顺着“平时相处怎么令人厌烦 → 离开需要什么条件 → 边界具体怎么划 → 血缘观念与情感向往如何影响各自结局”这条线索，四份访谈形成四组经验主题：",
        "",
    ]
    for idx, g in enumerate(data["gets"], 1):
        lines += [
            f"### 群组 {idx}（`{g['id']}`）：{g['name']}",
            "",
            g["meaning"],
            "",
            f"- **四案具体呈现与原文定位**：{g['cases']}",
            f"- **个体差异与解释边界**：{g['divergence']}",
            "",
        ]

    lines += [
        "---",
        "",
        "## 三、四案核心维度横向比较",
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
        "## 四、跨案对比触发的单案回看与修正",
        "",
        "IPA 强调“局部片段”和“整体语境”来回对照。把四个人并排放在一起后，以下几处原本容易看偏的细节得到纠正：",
        "",
    ]
    for i, r in enumerate(data["revisions"], 1):
        lines += [
            f"#### {i}. `{r['case']}`：{r['trigger']}",
            f"- **重读发现**：{r['finding']}",
            f"- **理解更新**：{r['impact']}",
            "",
        ]

    lines += [
        "---",
        "",
        "## 五、方法反思：问卷限制、访谈互动与隐私界线",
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
- **输入基础**：四份 `v2.1` 单案结构化数据（共 {sum(s['annotations'] for s in data['stats'].values())} 条注释、{sum(s['links'] for s in data['stats'].values())} 条片段联系）。
- **修订重点**：改用简洁平实的学术中文重新表述四组跨案主题、对比表与单案回溯结论，剔除晦涩术语堆砌，同时完整保留文献对话和原文定位。
- **成果清单**：
  - [IPA跨个案经验分析_v2.1_修订稿.md](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/01_IPA个案分析/跨个案经验分析/v2/IPA跨个案经验分析_v2.1_修订稿.md)
  - [IPA跨个案经验分析_v2.1_修订稿.docx](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/01_IPA个案分析/跨个案经验分析/v2/IPA跨个案经验分析_v2.1_修订稿.docx)
  - [IPA跨个案主题与经验比较表_v2.1.xlsx](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/01_IPA个案分析/跨个案经验分析/v2/IPA跨个案主题与经验比较表_v2.1.xlsx)
  - [IPA跨个案结构化数据_v2.1.json](file:///g:/我的云端硬盘/AAAWORK/S-2026-2027-Fall/家庭心理学/访谈作业/主题分析/04_分析记录/01_IPA个案分析/跨个案经验分析/v2/IPA跨个案结构化数据_v2.1.json)
"""
    check_clean(txt, "IPA跨个案过程记录_v2.1.md")
    return txt


def main():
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
    print("IPA Cross-Case v2.1 concise rewrite completed cleanly.")


if __name__ == "__main__":
    main()
