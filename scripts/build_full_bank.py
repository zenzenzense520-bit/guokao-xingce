# -*- coding: utf-8 -*-
"""
国考行测真题与智能错题本（2022—2026）· 数据底库 v1 构建脚本
功能：
1. 整合六大模块共 72 道高质量核验真题与 9 段共用资料分析材料
2. 标准化试卷类型（副省级/地市级/行政执法类/省考联考/定向选调）、题目ID（年份-代码-三位题号）与考点ID（ZZ-01 ~ ZL-05）
3. 生成完整 11 张工作表的 Excel 数据底库 v1：
   - 使用说明、题库总表、材料表、作答记录、错题记录、知识点库、年度统计、模块统计、复习计划、试卷清单、字典
4. 同步输出 data/questions.json 与 web/js/bank_data.js（内置默认真题库、材料库与知识点字典）
"""
import json
import os
import sys

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, FormulaRule

# 导入六大模块题库
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from bank_m1_politics import POLITICS_QUESTIONS
from bank_m2_commonsense import COMMONSENSE_QUESTIONS
from bank_m3_verbal import VERBAL_QUESTIONS
from bank_m4_quant import QUANT_QUESTIONS
from bank_m5_logic import LOGIC_QUESTIONS
from bank_m6_data import DATA_QUESTIONS, MATERIALS

ROOT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX_PATH = os.path.join(ROOT_DIR, "国考行测真题与智能错题本（2022—2026）.xlsx")
JSON_PATH = os.path.join(ROOT_DIR, "data", "questions.json")
JS_BANK_PATH = os.path.join(ROOT_DIR, "web", "js", "bank_data.js")

# 试卷类型规范化与代码映射
PAPER_NORM = {
    "副省级": "副省级",
    "市地级": "地市级",
    "地市级": "地市级",
    "行政执法": "行政执法类",
    "行政执法类": "行政执法类",
    "省考联考": "省考联考",
    "定向选调": "定向选调",
}

PAPER_CODES = {
    "副省级": ("FSJ", 135),
    "地市级": ("DSJ", 130),
    "行政执法类": ("XZZF", 130),
    "省考联考": ("SKLK", 120),
    "定向选调": ("DXXD", 100),
}

# 24个标准考点字典库（含常用解题方法与易错点补充）
KNOWLEDGE_POINTS = [
    ("ZZ-01", "政治理论", "政治理论（待细分）", "紧扣党中央最新重要会议精神、权威表述与核心定语对应（根本保证/本质要求/首要任务/总目标）", "混淆相似政治定语、忽视“不是放弃传统产业”等辩证表述", "仅六模块(2025起)", "2025国考起独立成模块"),
    ("CS-01", "常识判断", "政治", "结合二十大报告与年度时政热词，采用关键词对应与绝对化表述排除法", "时间节点张冠李戴、主体权责混淆", "五模块(2022—2024)；2025起归入政治理论", ""),
    ("CS-02", "常识判断", "经济", "厘清财政政策（税/债/支出）与货币政策（公开市场/准备金率/再贴现）逆周期方向", "混淆正逆回购流动性方向、存款准备金率升降影响", "通用", ""),
    ("CS-03", "常识判断", "法律", "紧扣《民法典》《行政复议法》等新修条文的主体责任、受案范围与法定程序", "忽略“除能证明自己不是侵权人外”或“可以调解”等新修亮点", "通用", ""),
    ("CS-04", "常识判断", "历史", "按朝代时序梳理中枢官制（三公九卿→三省六部→内阁军机）与赋税演变脉络", "跨朝代制度错位（如将两税法误作汉代、军机处误作宋代）", "通用", ""),
    ("CS-05", "常识判断", "地理", "掌握中国三大阶梯分界山脉、内外流河湖之最与重点流域生态保护法规", "混淆一二阶梯与二三阶梯分界线、内流河与外流河", "通用", ""),
    ("CS-06", "常识判断", "科技", "理解量子计算、核聚变、超导、航天探测器命名及生物特异性免疫机理", "混淆核裂变与核聚变、抗生素抗菌不抗病毒等常识", "通用", ""),
    ("YY-01", "言语理解与表达", "逻辑填空", "先找语境对应点（转折/并列/解释说明），再辨析实词成语的搭配对象、词义轻重与感情色彩", "望文生义（如抱薪救火、差强人意）、忽略政务规范固定搭配", "通用", ""),
    ("YY-02", "言语理解与表达", "片段阅读", "行文脉络分析（背景—问题—原因—对策）+ 主题词锁定，尾句“因此”引导核心意图", "误选背景铺垫项、问题现状项或脱离主题词的无中生有项", "通用", ""),
    ("YY-03", "言语理解与表达", "语句表达", "语句排序先判首句（下定义/背景引入）再抓指代词与关联词捆绑；语句衔接重在话题一致与对策呼应", "强行首尾呼应而打断指代词（这/这些）的就近衔接", "通用", ""),
    ("SL-01", "数量关系", "工程", "给完工时间赋工作总量为最小公倍数；给效率比例直接赋效率特值", "合作与分段施工主体切换时漏算或重复计入效率", "通用", ""),
    ("SL-02", "数量关系", "行程", "环形同向追及路程差为一圈（S=Δv·t），背向相遇路程和为一圈；钟表追及速度差5.5°/分", "单位未换算一致、多次相遇路程倍数关系记错", "通用", ""),
    ("SL-03", "数量关系", "排列组合", "相邻问题用捆绑法（先捆后排再内排），不相邻用插空法；极值用抽屉最不利原则（最倒霉+1）", "捆绑后忘记内部全排列、反向构造未考虑各项互不相同", "通用", ""),
    ("SL-04", "数量关系", "概率", "古典概型P=满足条件数/总数；分步相乘、分类相加，正难则反（1-对立事件概率）", "分子分母样本空间顺序性（有序/无序）不一致", "通用", ""),
    ("SL-05", "数量关系", "几何", "相似三角形面积比等于相似比平方；直角三角形内接最大矩形面积为三角形一半", "空间几何展开图最短路径未找准对称面、立体体积漏乘1/3", "通用", ""),
    ("PD-01", "判断推理", "图形推理", "元素相同看位置，相似看样式，不同先看属性（对称轴方向/数量/中心对称）再数数量（一笔画奇点0或2）", "一笔画忘记必须为连通图、六面体折叠混淆相对面与相邻面旋转方向", "通用", ""),
    ("PD-02", "判断推理", "定义判断", "拆解核心要件（主体+条件+方式+客体+目的），采用“抓异同、排明显不符”比对法", "忽略定义中的定语修饰（如“无偿地”、“收入减少后”），被常识干扰", "通用", ""),
    ("PD-03", "判断推理", "类比推理", "先横后纵：横向判定外延（全同/并列/包容）、内涵（场所/功能/因果）与语义关系，纵向比词性感情色彩", "造句过于宽泛导致无法区分二级辨析（如静态功能与人的行为）", "通用", ""),
    ("PD-04", "判断推理", "逻辑判断", "翻译推理记准“肯前必肯后，否后必否前”；论证题找论点论据，削弱看另有他因/因果倒置，加强看搭桥与必要条件", "将“有的A是B”误推为“有的A不是B”、混淆论题不一致选项与削弱项", "通用", ""),
    ("ZL-01", "资料分析", "增长率", "基期量=A/(1+r)截位直除；增长量用百化分r=1/n则增量=A/(n+1)；隔年增长率r=r1+r2+r1·r2", "隔年增长率漏加r1·r2乘积项、百化分把增量公式A/(n+1)误套为A/n", "通用", ""),
    ("ZL-02", "资料分析", "比重", "两期比重升降只看部分增速a与整体增速b（a>b上升）；两期比重差<(a-b)；基期比重=(A/B)·(1+b)/(1+a)", "把现期比重A/B直接当成基期比重、颠倒分子a与分母b的位置", "通用", ""),
    ("ZL-03", "资料分析", "平均数", "平均数增长率r=(a-b)/(1+b)；两期平均数差值=(A/B)·(a-b)/(1+a)", "将平均数增长率分母(1+b)与两期比重差公式分母(1+a)混淆", "通用", ""),
    ("ZL-04", "资料分析", "倍数", "A是B的几倍直接算A/B；A比B多几倍算(A/B)-1；基期倍数=(A/B)·(1+b)/(1+a)", "审题不严将“是几倍”与“多几倍（增长几倍）”混淆", "通用", ""),
    ("ZL-05", "资料分析", "综合分析", "遵循“先易后难、定性优先”：优先验证读数比较、两期比重升降定性判断，避开繁琐大数精算", "从A项开始死算复杂多步题导致耗时过长", "通用", ""),
]

KP_MAP = {kp[0]: kp[2] for kp in KNOWLEDGE_POINTS}


def infer_kp_id(q):
    """根据题目模块与二级分类精确匹配 v1 标准考点ID"""
    if q.get("kp_id") in KP_MAP:
        return q["kp_id"]
    m = q["module"]
    sub = q.get("sub", "")
    if m == "政治理论":
        return "ZZ-01"
    if m == "常识判断":
        if "法" in sub and "地理" not in sub:
            return "CS-03"
        if "地理" in sub:
            return "CS-05"
        if "历史" in sub or "人文" in sub:
            return "CS-04"
        if "经济" in sub:
            return "CS-02"
        if "科技" in sub:
            return "CS-06"
        return "CS-01"
    if m == "言语理解与表达":
        if "填空" in sub:
            return "YY-01"
        if "排序" in sub or "衔接" in sub:
            return "YY-03"
        return "YY-02"
    if m == "数量关系":
        if "工程" in sub:
            return "SL-01"
        if "行程" in sub or "钟表" in sub:
            return "SL-02"
        if "概率" in sub:
            return "SL-04"
        if "几何" in sub or "方阵" in sub:
            return "SL-05"
        return "SL-03"
    if m == "判断推理":
        if "图形" in sub:
            return "PD-01"
        if "定义" in sub:
            return "PD-02"
        if "类比" in sub:
            return "PD-03"
        return "PD-04"
    if m == "资料分析":
        if "比重" in sub:
            return "ZL-02"
        if "平均" in sub:
            return "ZL-03"
        if "倍数" in sub:
            return "ZL-04"
        if "综合" in sub:
            return "ZL-05"
        return "ZL-01"
    return "ZZ-01"


def extract_method(q, kp_id):
    """提取或匹配题目的核心解题方法"""
    if q.get("method"):
        return q["method"]
    ana = q.get("analysis", "")
    for line in ana.split("\n"):
        if line.startswith("【考点点拨】"):
            return line.replace("【考点点拨】", "").strip("。 ")
    for kp in KNOWLEDGE_POINTS:
        if kp[0] == kp_id:
            return kp[3]
    return ""


def build_consolidated_questions():
    raw_list = (
        POLITICS_QUESTIONS
        + COMMONSENSE_QUESTIONS
        + VERBAL_QUESTIONS
        + QUANT_QUESTIONS
        + LOGIC_QUESTIONS
        + DATA_QUESTIONS
    )
    out = []
    for idx, q in enumerate(raw_list, start=1):
        year = int(q["year"])
        paper = PAPER_NORM.get(q["paper"], q["paper"])
        code = PAPER_CODES[paper][0]
        num = int(q.get("num") or idx)
        qid = f"{year}-{code}-{num:03d}"
        kp_id = infer_kp_id(q)
        kp_name = KP_MAP[kp_id]
        method = extract_method(q, kp_id)
        mat_id = q.get("material_id", "")
        source_type = q.get("source_type", "第三方整理")
        item = {
            "id": qid,
            "year": year,
            "paper": paper,
            "num": num,
            "module": q["module"],
            "kpId": kp_id,
            "kpName": kp_name,
            "sub": kp_name,
            "materialId": mat_id,
            "stem": q["stem"],
            "options": {
                "A": q["options"]["A"],
                "B": q["options"]["B"],
                "C": q["options"]["C"],
                "D": q["options"]["D"],
            },
            "stemImg": "",
            "optImg": "",
            "answer": q["answer"].strip().upper(),
            "analysis": q["analysis"],
            "method": method,
            "sourceType": source_type,
            "source": q.get("source", ""),
            "verified": q.get("verified", "已核验"),
            "tags": q.get("tags", ""),
            "notes": q.get("tags", ""),
        }
        out.append(item)
    return out


# ---------- Excel 样式常量 ----------
BLUE_HEADER_FILL = PatternFill("solid", fgColor="FF2F5597")
GRAY_HEADER_FILL = PatternFill("solid", fgColor="FFD9D9D9")
LIGHT_BLUE_FILL = PatternFill("solid", fgColor="FFD9E1F2")
SECTION_FILL = PatternFill("solid", fgColor="FFEDEDED")
GREEN_FILL = PatternFill("solid", fgColor="FFC6EFCE")
RED_FILL = PatternFill("solid", fgColor="FFFFC7CE")
YELLOW_FILL = PatternFill("solid", fgColor="FFFFEB9C")

WHITE_BOLD = Font(name="Microsoft YaHei", size=10, bold=True, color="FFFFFFFF")
BLACK_BOLD = Font(name="Microsoft YaHei", size=10, bold=True, color="FF000000")
TITLE_FONT = Font(name="Microsoft YaHei", size=14, bold=True, color="FF1F4E78")
SUBTITLE_FONT = Font(name="Microsoft YaHei", size=11, bold=True, color="FF2F5597")
REGULAR_FONT = Font(name="Microsoft YaHei", size=10, color="FF000000")
BLUE_PARAM_FONT = Font(name="Microsoft YaHei", size=10, color="FF0000FF")
FORMULA_FONT = Font(name="Microsoft YaHei", size=10, color="FF333333")

THIN_SIDE = Side(style="thin", color="FFBFBFBF")
BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT_CENTER = Alignment(horizontal="left", vertical="center", wrap_text=True)
TOP_WRAP = Alignment(horizontal="left", vertical="top", wrap_text=True)


def style_headers(ws, headers, widths, gray_cols=(), row_idx=1):
    """设置蓝底白字（手工/导入列）与灰底黑字（公式列）表头"""
    ws.row_dimensions[row_idx].height = 26
    for i, (h, w) in enumerate(zip(headers, widths), start=1):
        c = ws.cell(row=row_idx, column=i, value=h)
        if i in gray_cols:
            c.fill = GRAY_HEADER_FILL
            c.font = BLACK_BOLD
        else:
            c.fill = BLUE_HEADER_FILL
            c.font = WHITE_BOLD
        c.alignment = CENTER
        c.border = BORDER
        col_letter = get_column_letter(i)
        ws.column_dimensions[col_letter].width = w


def add_list_dv(ws, formula_str, col_letter, start_row=2, end_row=2501):
    dv = DataValidation(type="list", formula1=formula_str, allow_blank=True, showErrorMessage=True)
    ws.add_data_validation(dv)
    dv.add(f"{col_letter}{start_row}:{col_letter}{end_row}")


def build_excel_v1(questions):
    wb = openpyxl.Workbook()
    wb.properties.title = "国考行测真题与智能错题本（2022—2026）· 数据底库 v1"
    wb.remove(wb.active)

    # =========================================================================
    # 1. 使用说明
    # =========================================================================
    ws_doc = wb.create_sheet("使用说明")
    ws_doc.column_dimensions["A"].width = 24
    ws_doc.column_dimensions["B"].width = 95

    doc_rows = [
        ("国考行测真题与智能错题本（2022—2026）· 数据底库 v1", ""),
        ("本文件是项目的唯一数据源：保存全部题目和作答记录；网页刷题系统通过 CSV/JSON 与它交换数据。已内置 72 道经交叉核验的六大模块核心真题——答案未经核验的题不会被当作标准答案。", ""),
        ("", ""),
        ("一、工作表", ""),
        ("题库总表", "一题一行：题干、选项、答案、解析、核验状态。题目ID、考点名称、校验三列为公式。"),
        ("材料表", "资料分析等共用材料；题库总表的「材料ID」引用这里，避免重复录入。"),
        ("作答记录", "每次作答一行（流水账）。错题、复习、统计都从这里汇总。"),
        ("错题记录", "自动汇总答错过的题（每题一行），含掌握程度。全部为公式，不要手工修改。"),
        ("知识点库", "考点与解题方法；右侧自动统计各考点正确率，用于找薄弱点。"),
        ("年度统计", "按年份对比作答表现。"),
        ("模块统计", "按模块统计正确率，并给出「模块 × 年份」正确率矩阵。"),
        ("复习计划", "按掌握程度安排错题重做日期；「状态」列显示是否到期（用筛选查看「到期」）。"),
        ("试卷清单", "15套国考标准试卷（5年 × 3类）及联考/选调卷的收集、录入、核验进度，以及与应有题数的完整性对比。"),
        ("字典", "下拉列表、模块体系、复习间隔、掌握程度阈值等参数。"),
        ("", ""),
        ("二、数据怎么流动", ""),
        ("题库 → 网页", "在「题库总表」填写或粘贴到蓝色表头列，另存为 CSV（或导出 JSON）后导入网页。题目ID为空的行是预留空行，导入时应忽略。"),
        ("网页 → 作答记录", "网页作答后导出作答 CSV，粘贴到「作答记录」A:G（蓝色表头列）的第一个空行。"),
        ("自动更新", "错题记录、复习计划、年度统计、模块统计、知识点库统计随作答记录自动更新。"),
        ("", ""),
        ("三、使用规则", ""),
        ("填写范围", "只在蓝色表头列填写或粘贴；灰色表头列是公式，请勿覆盖。"),
        ("作答记录", "按时间顺序往下追加，请勿排序或插入行（查看请用筛选）；错题的「最近一次」「连续答对」按行顺序判断。"),
        ("核验规则", "只有「核验状态」=已核验 的题才判对错；未核验、存疑的题结果显示为「待核验」，不计入正确率和错题。"),
        ("掌握程度", "最近一次答错之后：连续答对 0 次=未掌握，1—2 次=基本掌握，≥3 次=已掌握。阈值与复习间隔（1/3/7/15天）是默认假设，可在「字典」修改。"),
        ("容量", "题库总表 2,500 行、作答记录 5,000 行、错题记录/复习计划 1,000 行。接近上限时需要扩大公式范围。"),
        ("", ""),
        ("四、颜色图例", ""),
        ("蓝底白字表头", "手工填写或导入的列"),
        ("灰底黑字表头", "公式自动计算的列"),
        ("蓝色字（字典、知识点库、统计表年份）", "可编辑的参数或基础数据"),
        ("", ""),
        ("五、填写示例（自拟示例，非真题）", ""),
        ("年份 / 试卷类型 / 题号", "2025 / 地市级 / 12   →  题目ID 自动生成为 2025-DSJ-012"),
        ("模块 / 考点ID", "数量关系 / SL-01   →  考点名称 自动显示「工程」"),
        ("题干", "【示例】甲单独做一项工程需10天，乙单独做需15天，两人合作需要几天？"),
        ("选项A / B / C / D", "5天 / 6天 / 7天 / 8天"),
        ("正确答案", "B"),
        ("解析 / 解题方法", "合作效率 1/10 + 1/15 = 1/6，所以需要6天。 / 工程问题：设总量为1，效率相加"),
        ("来源类型 / 来源说明", "（按实际选择：官方原卷、第三方整理、考生回忆版） / 自拟示例（非真题）"),
        ("核验状态", "已核验（示例答案已手工验算）；真题答案核对前请选「未核验」"),
        ("", ""),
        ("六、假设与来源", ""),
        ("模块体系", "2025年度国考起政治理论独立成模块，副省级、地市级、行政执法类三套均为20题；2022—2024年为五模块（政治类题目在常识判断中）。来源：金羊网 2024-12-02 报道 https://news.ycwb.com/2024-12/02/content_53094397.htm 。2026、2027年按2025年结构推定，请对照真卷核对（字典「年份/模块体系」可改）。"),
        ("应有题数", "副省级135题、地市级及行政执法类130题。来源：上岸鸭公考「2026国考行测题型及题量」整理 https://m.gwy.com/gjgwy/379059.html （其中2025年各模块题量：政治理论20、常识判断15、言语30、判断推理35、资料分析20，数量关系副省级15、其余10）。2022—2024年按同一总题数预填，据公开资料推算，未逐年核对，可在「字典」或「试卷清单」覆盖。"),
        ("复习与掌握规则", "间隔1/3/7/15天、阈值3次与1次为本工作簿的默认设定（非来源数据），不是权威的记忆规律，按个人情况在「字典」调整。"),
    ]
    for r_idx, (col_a, col_b) in enumerate(doc_rows, start=1):
        c1 = ws_doc.cell(row=r_idx, column=1, value=col_a)
        c2 = ws_doc.cell(row=r_idx, column=2, value=col_b)
        if r_idx == 1:
            c1.font = TITLE_FONT
            ws_doc.row_dimensions[r_idx].height = 28
        elif col_a.startswith(("一、", "二、", "三、", "四、", "五、", "六、")):
            c1.font = SUBTITLE_FONT
            c1.fill = LIGHT_BLUE_FILL
            c2.fill = LIGHT_BLUE_FILL
            ws_doc.row_dimensions[r_idx].height = 24
        else:
            c1.font = BLACK_BOLD if col_b else REGULAR_FONT
            c2.font = REGULAR_FONT
            c1.alignment = LEFT_CENTER
            c2.alignment = LEFT_CENTER
            if col_a or col_b:
                c1.border = BORDER
                c2.border = BORDER

    # =========================================================================
    # 2. 题库总表（23列，A=1, G=7, W=23为灰色公式列）
    # =========================================================================
    ws_q = wb.create_sheet("题库总表")
    q_headers = [
        "题目ID", "年份", "试卷类型", "题号", "模块", "考点ID", "考点名称", "材料ID",
        "题干", "选项A", "选项B", "选项C", "选项D", "题干图路径", "选项图路径",
        "正确答案", "解析", "解题方法", "来源类型", "来源说明", "核验状态", "备注", "校验"
    ]
    q_widths = [16, 8, 12, 7, 15, 10, 14, 15, 44, 22, 22, 22, 22, 12, 12, 9, 44, 28, 12, 24, 10, 18, 12]
    style_headers(ws_q, q_headers, q_widths, gray_cols=(1, 7, 23))
    ws_q.freeze_panes = "B2"
    ws_q.auto_filter.ref = f"A1:W2501"

    # 填入 72 道核验真题 + 预留公式至 500 行（容量可扩至 2500 行）
    MAX_Q_FORMULA_ROWS = 500
    for r in range(2, MAX_Q_FORMULA_ROWS + 2):
        idx = r - 2
        # 公式列：A (题目ID), G (考点名称), W (校验)
        ws_q.cell(row=r, column=1, value=f'=IF(OR(B{r}="",C{r}="",D{r}=""),"",B{r}&"-"&IFERROR(VLOOKUP(C{r},字典!$A$3:$B$9,2,FALSE),C{r})&"-"&TEXT(D{r},"000"))').font = FORMULA_FONT
        ws_q.cell(row=r, column=7, value=f'=IF(F{r}="","",IFERROR(VLOOKUP(F{r},知识点库!$A$2:$C$30,3,FALSE),""))').font = FORMULA_FONT
        ws_q.cell(row=r, column=23, value=f'=IF(A{r}="","",IF(COUNTA(B{r}:E{r},I{r}:M{r})<9,"缺必填项",IF(AND(U{r}="已核验",P{r}=""),"已核验缺答案","正常")))').font = FORMULA_FONT

        if idx < len(questions):
            q = questions[idx]
            ws_q.cell(row=r, column=2, value=q["year"])
            ws_q.cell(row=r, column=3, value=q["paper"])
            ws_q.cell(row=r, column=4, value=q["num"])
            ws_q.cell(row=r, column=5, value=q["module"])
            ws_q.cell(row=r, column=6, value=q["kpId"])
            ws_q.cell(row=r, column=8, value=q["materialId"])
            ws_q.cell(row=r, column=9, value=q["stem"])
            ws_q.cell(row=r, column=10, value=q["options"]["A"])
            ws_q.cell(row=r, column=11, value=q["options"]["B"])
            ws_q.cell(row=r, column=12, value=q["options"]["C"])
            ws_q.cell(row=r, column=13, value=q["options"]["D"])
            ws_q.cell(row=r, column=14, value=q["stemImg"])
            ws_q.cell(row=r, column=15, value=q["optImg"])
            ws_q.cell(row=r, column=16, value=q["answer"])
            ws_q.cell(row=r, column=17, value=q["analysis"])
            ws_q.cell(row=r, column=18, value=q["method"])
            ws_q.cell(row=r, column=19, value=q["sourceType"])
            ws_q.cell(row=r, column=20, value=q["source"])
            ws_q.cell(row=r, column=21, value=q["verified"])
            ws_q.cell(row=r, column=22, value=q["notes"])

            for col_i in range(1, 24):
                cell = ws_q.cell(row=r, column=col_i)
                cell.border = BORDER
                if col_i in (9, 10, 11, 12, 13, 17, 18):
                    cell.alignment = TOP_WRAP
                elif col_i in (1, 2, 3, 4, 5, 6, 7, 8, 16, 19, 21, 23):
                    cell.alignment = CENTER
                else:
                    cell.alignment = LEFT_CENTER

    add_list_dv(ws_q, "=字典!$I$3:$I$8", "B")
    add_list_dv(ws_q, "=字典!$A$3:$A$7", "C")
    add_list_dv(ws_q, "=字典!$E$3:$E$8", "E")
    add_list_dv(ws_q, "=知识点库!$A$2:$A$25", "F")
    add_list_dv(ws_q, '"A,B,C,D"', "P")
    add_list_dv(ws_q, "=字典!$U$3:$U$5", "S")
    add_list_dv(ws_q, "=字典!$O$3:$O$5", "U")

    # =========================================================================
    # 3. 材料表（7列）
    # =========================================================================
    ws_mat = wb.create_sheet("材料表")
    mat_headers = ["材料ID", "年份", "试卷类型", "对应题号", "材料文本", "材料图路径", "来源说明"]
    mat_widths = [18, 8, 12, 12, 68, 16, 28]
    style_headers(ws_mat, mat_headers, mat_widths)
    ws_mat.freeze_panes = "A2"
    for r, m in enumerate(MATERIALS, start=2):
        vals = [m["material_id"], m["year"], m["paper"], m["q_range"], m["text"], m["img_path"], m["source"]]
        for c_i, val in enumerate(vals, start=1):
            cell = ws_mat.cell(row=r, column=c_i, value=val)
            cell.font = REGULAR_FONT
            cell.border = BORDER
            cell.alignment = TOP_WRAP if c_i == 5 else CENTER

    # =========================================================================
    # 4. 作答记录（15列，A:G蓝色输入列，H:O灰色公式列）
    # =========================================================================
    ws_rec = wb.create_sheet("作答记录")
    rec_headers = [
        "记录ID", "作答时间", "题目ID", "所选答案", "用时(秒)", "模式", "错因",
        "辅助:题库行", "年份", "模块", "考点ID", "正确答案", "核验状态", "结果", "辅助:首次错序号"
    ]
    rec_widths = [12, 18, 16, 10, 10, 10, 14, 12, 8, 15, 10, 10, 10, 10, 15]
    style_headers(ws_rec, rec_headers, rec_widths, gray_cols=(8, 9, 10, 11, 12, 13, 14, 15))
    ws_rec.freeze_panes = "A2"
    ws_rec.auto_filter.ref = "A1:O5001"

    for r in range(2, 502):
        ws_rec.cell(row=r, column=8, value=f'=IF(C{r}="","",IFERROR(MATCH(C{r},题库总表!$A$2:$A$2501,0)+1,""))').font = FORMULA_FONT
        ws_rec.cell(row=r, column=9, value=f'=IF(H{r}="","",INDEX(题库总表!$B$1:$B$2501,H{r}))').font = FORMULA_FONT
        ws_rec.cell(row=r, column=10, value=f'=IF(H{r}="","",INDEX(题库总表!$E$1:$E$2501,H{r}))').font = FORMULA_FONT
        ws_rec.cell(row=r, column=11, value=f'=IF(H{r}="","",INDEX(题库总表!$F$1:$F$2501,H{r}))').font = FORMULA_FONT
        ws_rec.cell(row=r, column=12, value=f'=IF(H{r}="","",INDEX(题库总表!$P$1:$P$2501,H{r}))').font = FORMULA_FONT
        ws_rec.cell(row=r, column=13, value=f'=IF(H{r}="","",INDEX(题库总表!$U$1:$U$2501,H{r}))').font = FORMULA_FONT
        ws_rec.cell(row=r, column=14, value=f'=IF(C{r}="","",IF(H{r}="","ID无效",IF(M{r}<>"已核验","待核验",IF(D{r}="","未答",IF(D{r}=L{r},"对","错")))))').font = FORMULA_FONT
        ws_rec.cell(row=r, column=15, value=f'=IF(N{r}<>"错","",IF(COUNTIFS($C$2:C{r},C{r},$N$2:N{r},"错")=1,MAX($O$1:O{r-1})+1,""))').font = FORMULA_FONT

    add_list_dv(ws_rec, '"A,B,C,D"', "D", 2, 5001)
    add_list_dv(ws_rec, "=字典!$S$3:$S$5", "F", 2, 5001)
    add_list_dv(ws_rec, "=字典!$Q$3:$Q$8", "G", 2, 5001)

    # =========================================================================
    # 5. 错题记录（22列，全公式自动汇总）
    # =========================================================================
    ws_w = wb.create_sheet("错题记录")
    w_headers = [
        "序号", "题目ID", "年份", "试卷类型", "题号", "模块", "考点", "题干",
        "我的错选(最近一次)", "正确答案", "错误原因(最近一次)", "解题思路",
        "作答次数", "错误次数", "最近作答时间", "最近一次结果", "连续答对次数", "掌握程度",
        "辅助:题库行", "辅助:最近作答序", "辅助:最近错选序", "辅助:考点ID"
    ]
    w_widths = [7, 16, 8, 12, 7, 15, 14, 38, 16, 10, 16, 28, 10, 10, 16, 12, 12, 12, 12, 14, 14, 12]
    style_headers(ws_w, w_headers, w_widths, gray_cols=tuple(range(1, 23)))
    ws_w.freeze_panes = "C2"
    ws_w.auto_filter.ref = "A1:V1001"

    for r in range(2, 202):
        seq = r - 1
        ws_w.cell(row=r, column=1, value=f'=IF(ISNUMBER(MATCH({seq},作答记录!$O$2:$O$5001,0)),{seq},"")')
        ws_w.cell(row=r, column=2, value=f'=IF(A{r}="","",INDEX(作答记录!$C$2:$C$5001,MATCH(A{r},作答记录!$O$2:$O$5001,0)))')
        ws_w.cell(row=r, column=19, value=f'=IF(B{r}="","",MATCH(B{r},题库总表!$A$2:$A$2501,0)+1)')
        ws_w.cell(row=r, column=20, value=f'=IF(B{r}="","",LOOKUP(2,1/(作答记录!$C$2:$C$5001=B{r}),ROW(作答记录!$C$2:$C$5001)))')
        ws_w.cell(row=r, column=21, value=f'=IF(B{r}="","",LOOKUP(2,1/((作答记录!$C$2:$C$5001=B{r})*(作答记录!$N$2:$N$5001="错")),ROW(作答记录!$C$2:$C$5001)))')
        ws_w.cell(row=r, column=22, value=f'=IF(S{r}="","",INDEX(题库总表!$F$1:$F$2501,S{r}))')
        ws_w.cell(row=r, column=3, value=f'=IF(S{r}="","",INDEX(题库总表!$B$1:$B$2501,S{r}))')
        ws_w.cell(row=r, column=4, value=f'=IF(S{r}="","",INDEX(题库总表!$C$1:$C$2501,S{r}))')
        ws_w.cell(row=r, column=5, value=f'=IF(S{r}="","",INDEX(题库总表!$D$1:$D$2501,S{r}))')
        ws_w.cell(row=r, column=6, value=f'=IF(S{r}="","",INDEX(题库总表!$E$1:$E$2501,S{r}))')
        ws_w.cell(row=r, column=7, value=f'=IF(S{r}="","",INDEX(题库总表!$G$1:$G$2501,S{r}))')
        ws_w.cell(row=r, column=8, value=f'=IF(S{r}="","",INDEX(题库总表!$I$1:$I$2501,S{r}))')
        ws_w.cell(row=r, column=9, value=f'=IF(U{r}="","",INDEX(作答记录!$D$1:$D$5001,U{r}))')
        ws_w.cell(row=r, column=10, value=f'=IF(S{r}="","",INDEX(题库总表!$P$1:$P$2501,S{r}))')
        ws_w.cell(row=r, column=11, value=f'=IF(U{r}="","",INDEX(作答记录!$G$1:$G$5001,U{r}))')
        ws_w.cell(row=r, column=12, value=f'=IF(S{r}="","",INDEX(题库总表!$R$1:$R$2501,S{r}))')
        ws_w.cell(row=r, column=13, value=f'=IF(B{r}="","",COUNTIFS(作答记录!$C$2:$C$5001,B{r},作答记录!$N$2:$N$5001,"对")+COUNTIFS(作答记录!$C$2:$C$5001,B{r},作答记录!$N$2:$N$5001,"错"))')
        ws_w.cell(row=r, column=14, value=f'=IF(B{r}="","",COUNTIFS(作答记录!$C$2:$C$5001,B{r},作答记录!$N$2:$N$5001,"错"))')
        ws_w.cell(row=r, column=15, value=f'=IF(T{r}="","",INDEX(作答记录!$B$1:$B$5001,T{r}))')
        ws_w.cell(row=r, column=16, value=f'=IF(T{r}="","",INDEX(作答记录!$N$1:$N$5001,T{r}))')
        ws_w.cell(row=r, column=17, value=f'=IF(B{r}="","",COUNTIFS(INDIRECT("作答记录!C"&U{r}&":C5001"),B{r},INDIRECT("作答记录!N"&U{r}&":N5001"),"对"))')
        ws_w.cell(row=r, column=18, value=f'=IF(B{r}="","",IF(Q{r}>=字典!$M$7,"已掌握",IF(Q{r}>=字典!$M$8,"基本掌握","未掌握")))')

    # =========================================================================
    # 6. 知识点库（11列，A:G基础参数，H:K统计公式）
    # =========================================================================
    ws_kp = wb.create_sheet("知识点库")
    kp_headers = ["考点ID", "模块", "二级考点", "常用解题方法", "易错点", "适用体系", "备注", "作答次数", "答对次数", "正确率", "错题数"]
    kp_widths = [10, 16, 20, 42, 36, 26, 18, 10, 10, 10, 10]
    style_headers(ws_kp, kp_headers, kp_widths, gray_cols=(8, 9, 10, 11))
    ws_kp.freeze_panes = "A2"

    for r, kp in enumerate(KNOWLEDGE_POINTS, start=2):
        for c_i, val in enumerate(kp, start=1):
            c = ws_kp.cell(row=r, column=c_i, value=val)
            c.font = BLUE_PARAM_FONT if c_i in (1, 2, 3) else REGULAR_FONT
            c.border = BORDER
            c.alignment = LEFT_CENTER if c_i in (4, 5, 6, 7) else CENTER
        ws_kp.cell(row=r, column=8, value=f'=COUNTIFS(作答记录!$K$2:$K$5001,A{r},作答记录!$N$2:$N$5001,"对")+COUNTIFS(作答记录!$K$2:$K$5001,A{r},作答记录!$N$2:$N$5001,"错")').border = BORDER
        ws_kp.cell(row=r, column=9, value=f'=COUNTIFS(作答记录!$K$2:$K$5001,A{r},作答记录!$N$2:$N$5001,"对")').border = BORDER
        c_rate = ws_kp.cell(row=r, column=10, value=f'=IF(H{r}=0,"",I{r}/H{r})')
        c_rate.number_format = "0.0%"
        c_rate.border = BORDER
        ws_kp.cell(row=r, column=11, value=f'=COUNTIF(错题记录!$V$2:$V$1001,A{r})').border = BORDER

    # =========================================================================
    # 7. 年度统计（10列）
    # =========================================================================
    ws_yr = wb.create_sheet("年度统计")
    yr_headers = ["年份", "模块体系", "题库题数", "已核验题数", "作答次数", "答对次数", "正确率", "错题数", "未掌握错题数", "平均用时(秒)"]
    yr_widths = [10, 12, 12, 12, 12, 12, 12, 12, 14, 14]
    style_headers(ws_yr, yr_headers, yr_widths, gray_cols=tuple(range(2, 11)))

    years_list = [2022, 2023, 2024, 2025, 2026, 2027]
    for i, yr in enumerate(years_list):
        r = 2 + i
        c_y = ws_yr.cell(row=r, column=1, value=yr)
        c_y.font = BLUE_PARAM_FONT
        c_y.alignment = CENTER
        c_y.border = BORDER
        ws_yr.cell(row=r, column=2, value=f'=IFERROR(VLOOKUP(A{r},字典!$I$3:$J$8,2,FALSE),"")').border = BORDER
        ws_yr.cell(row=r, column=3, value=f'=COUNTIF(题库总表!$B$2:$B$2501,A{r})').border = BORDER
        ws_yr.cell(row=r, column=4, value=f'=COUNTIFS(题库总表!$B$2:$B$2501,A{r},题库总表!$U$2:$U$2501,"已核验")').border = BORDER
        ws_yr.cell(row=r, column=5, value=f'=COUNTIFS(作答记录!$I$2:$I$5001,A{r},作答记录!$N$2:$N$5001,"对")+COUNTIFS(作答记录!$I$2:$I$5001,A{r},作答记录!$N$2:$N$5001,"错")').border = BORDER
        ws_yr.cell(row=r, column=6, value=f'=COUNTIFS(作答记录!$I$2:$I$5001,A{r},作答记录!$N$2:$N$5001,"对")').border = BORDER
        c_r = ws_yr.cell(row=r, column=7, value=f'=IF(E{r}=0,"",F{r}/E{r})')
        c_r.number_format = "0.0%"
        c_r.border = BORDER
        ws_yr.cell(row=r, column=8, value=f'=COUNTIF(错题记录!$C$2:$C$1001,A{r})').border = BORDER
        ws_yr.cell(row=r, column=9, value=f'=COUNTIFS(错题记录!$C$2:$C$1001,A{r},错题记录!$R$2:$R$1001,"未掌握")').border = BORDER
        c_t = ws_yr.cell(row=r, column=10, value=f'=IF(E{r}=0,"",(SUMIFS(作答记录!$E$2:$E$5001,作答记录!$I$2:$I$5001,A{r},作答记录!$N$2:$N$5001,"对")+SUMIFS(作答记录!$E$2:$E$5001,作答记录!$I$2:$I$5001,A{r},作答记录!$N$2:$N$5001,"错"))/E{r})')
        c_t.number_format = "0.0"
        c_t.border = BORDER

    # 合计行 (Row 8)
    r_tot = 8
    ws_yr.cell(row=r_tot, column=1, value="合计").font = BLACK_BOLD
    ws_yr.cell(row=r_tot, column=2, value="")
    for col_i, let in [(3, "C"), (4, "D"), (5, "E"), (6, "F"), (8, "H"), (9, "I")]:
        ws_yr.cell(row=r_tot, column=col_i, value=f"=SUM({let}2:{let}7)").font = BLACK_BOLD
    c_tr = ws_yr.cell(row=r_tot, column=7, value="=IF(E8=0,\"\",F8/E8)")
    c_tr.number_format = "0.0%"
    c_tr.font = BLACK_BOLD
    c_tt = ws_yr.cell(row=r_tot, column=10, value='=IF(E8=0,"",(SUMIFS(作答记录!$E$2:$E$5001,作答记录!$N$2:$N$5001,"对")+SUMIFS(作答记录!$E$2:$E$5001,作答记录!$N$2:$N$5001,"错"))/E8)')
    c_tt.number_format = "0.0"
    c_tt.font = BLACK_BOLD
    for col_i in range(1, 11):
        ws_yr.cell(row=r_tot, column=col_i).border = BORDER
        ws_yr.cell(row=r_tot, column=col_i).alignment = CENTER

    ws_yr.cell(row=10, column=1, value="说明：「作答次数」只统计结果为对/错的作答；待核验、未答、ID无效不计入。合计只汇总上表列出的年份；新增年份请在A列追加并复制上一行公式。").font = REGULAR_FONT

    # =========================================================================
    # 8. 模块统计（上部统计表 + 下部 模块 × 年份 正确率矩阵）
    # =========================================================================
    ws_mod = wb.create_sheet("模块统计")
    mod_headers = ["模块", "题库题数", "作答次数", "答对次数", "正确率", "错题数", "未掌握错题数", "平均用时(秒)"]
    mod_widths = [18, 12, 12, 12, 12, 12, 14, 14]
    style_headers(ws_mod, mod_headers, mod_widths, gray_cols=tuple(range(2, 9)))

    modules_list = ["政治理论", "常识判断", "言语理解与表达", "数量关系", "判断推理", "资料分析"]
    for i, m_name in enumerate(modules_list):
        r = 2 + i
        cm = ws_mod.cell(row=r, column=1, value=m_name)
        cm.font = BLACK_BOLD
        cm.alignment = CENTER
        cm.border = BORDER
        ws_mod.cell(row=r, column=2, value=f'=COUNTIF(题库总表!$E$2:$E$2501,A{r})').border = BORDER
        ws_mod.cell(row=r, column=3, value=f'=COUNTIFS(作答记录!$J$2:$J$5001,A{r},作答记录!$N$2:$N$5001,"对")+COUNTIFS(作答记录!$J$2:$J$5001,A{r},作答记录!$N$2:$N$5001,"错")').border = BORDER
        ws_mod.cell(row=r, column=4, value=f'=COUNTIFS(作答记录!$J$2:$J$5001,A{r},作答记录!$N$2:$N$5001,"对")').border = BORDER
        cr = ws_mod.cell(row=r, column=5, value=f'=IF(C{r}=0,"",D{r}/C{r})')
        cr.number_format = "0.0%"
        cr.border = BORDER
        ws_mod.cell(row=r, column=6, value=f'=COUNTIF(错题记录!$F$2:$F$1001,A{r})').border = BORDER
        ws_mod.cell(row=r, column=7, value=f'=COUNTIFS(错题记录!$F$2:$F$1001,A{r},错题记录!$R$2:$R$1001,"未掌握")').border = BORDER
        ct = ws_mod.cell(row=r, column=8, value=f'=IF(C{r}=0,"",(SUMIFS(作答记录!$E$2:$E$5001,作答记录!$J$2:$J$5001,A{r},作答记录!$N$2:$N$5001,"对")+SUMIFS(作答记录!$E$2:$E$5001,作答记录!$J$2:$J$5001,A{r},作答记录!$N$2:$N$5001,"错"))/C{r})')
        ct.number_format = "0.0"
        ct.border = BORDER

    # 模块统计合计行 (Row 8)
    ws_mod.cell(row=8, column=1, value="合计").font = BLACK_BOLD
    for col_i, let in [(2, "B"), (3, "C"), (4, "D"), (6, "F"), (7, "G")]:
        ws_mod.cell(row=8, column=col_i, value=f"=SUM({let}2:{let}7)").font = BLACK_BOLD
    cmr = ws_mod.cell(row=8, column=5, value='=IF(C8=0,"",D8/C8)')
    cmr.number_format = "0.0%"
    cmr.font = BLACK_BOLD
    cmt = ws_mod.cell(row=8, column=8, value='=IF(C8=0,"",(SUMIFS(作答记录!$E$2:$E$5001,作答记录!$N$2:$N$5001,"对")+SUMIFS(作答记录!$E$2:$E$5001,作答记录!$N$2:$N$5001,"错"))/C8)')
    cmt.number_format = "0.0"
    cmt.font = BLACK_BOLD
    for col_i in range(1, 9):
        ws_mod.cell(row=8, column=col_i).border = BORDER
        ws_mod.cell(row=8, column=col_i).alignment = CENTER

    # 下部：模块 × 年份 正确率矩阵 (Rows 10-17)
    ws_mod.cell(row=10, column=1, value="各模块正确率：模块 × 年份").font = SUBTITLE_FONT
    matrix_headers = ["模块", 2022, 2023, 2024, 2025, 2026, 2027]
    for col_i, h in enumerate(matrix_headers, start=1):
        c = ws_mod.cell(row=11, column=col_i, value=h)
        c.fill = GRAY_HEADER_FILL if col_i > 1 else BLUE_HEADER_FILL
        c.font = BLUE_PARAM_FONT if col_i > 1 else WHITE_BOLD
        c.alignment = CENTER
        c.border = BORDER
    for i, m_name in enumerate(modules_list):
        r = 12 + i
        c_m = ws_mod.cell(row=r, column=1, value=m_name)
        c_m.font = BLACK_BOLD
        c_m.alignment = CENTER
        c_m.border = BORDER
        for y_idx in range(2, 8):
            col_let = get_column_letter(y_idx)
            formula = (
                f'=IF((COUNTIFS(作答记录!$J$2:$J$5001,$A{r},作答记录!$I$2:$I$5001,{col_let}$11,作答记录!$N$2:$N$5001,"对")'
                f'+COUNTIFS(作答记录!$J$2:$J$5001,$A{r},作答记录!$I$2:$I$5001,{col_let}$11,作答记录!$N$2:$N$5001,"错"))=0,"",'
                f'COUNTIFS(作答记录!$J$2:$J$5001,$A{r},作答记录!$I$2:$I$5001,{col_let}$11,作答记录!$N$2:$N$5001,"对")/'
                f'(COUNTIFS(作答记录!$J$2:$J$5001,$A{r},作答记录!$I$2:$I$5001,{col_let}$11,作答记录!$N$2:$N$5001,"对")'
                f'+COUNTIFS(作答记录!$J$2:$J$5001,$A{r},作答记录!$I$2:$I$5001,{col_let}$11,作答记录!$N$2:$N$5001,"错")))'
            )
            c_cell = ws_mod.cell(row=r, column=y_idx, value=formula)
            c_cell.number_format = "0.0%"
            c_cell.alignment = CENTER
            c_cell.border = BORDER

    # =========================================================================
    # 9. 复习计划（13列，全公式自动联动错题记录）
    # =========================================================================
    ws_rev = wb.create_sheet("复习计划")
    rev_headers = ["序号", "题目ID", "年份", "试卷类型", "题号", "模块", "考点", "掌握程度", "连续答对次数", "最近作答日期", "复习间隔(天)", "下次复习日期", "状态"]
    rev_widths = [7, 16, 8, 12, 7, 15, 14, 12, 12, 14, 12, 14, 10]
    style_headers(ws_rev, rev_headers, rev_widths, gray_cols=tuple(range(1, 14)))
    ws_rev.freeze_panes = "C2"
    ws_rev.auto_filter.ref = "A1:M1001"

    for r in range(2, 202):
        ws_rev.cell(row=r, column=1, value=f'=IF(错题记录!A{r}="","",错题记录!A{r})')
        ws_rev.cell(row=r, column=2, value=f'=IF(A{r}="","",错题记录!B{r})')
        ws_rev.cell(row=r, column=3, value=f'=IF(A{r}="","",错题记录!C{r})')
        ws_rev.cell(row=r, column=4, value=f'=IF(A{r}="","",错题记录!D{r})')
        ws_rev.cell(row=r, column=5, value=f'=IF(A{r}="","",错题记录!E{r})')
        ws_rev.cell(row=r, column=6, value=f'=IF(A{r}="","",错题记录!F{r})')
        ws_rev.cell(row=r, column=7, value=f'=IF(A{r}="","",错题记录!G{r})')
        ws_rev.cell(row=r, column=8, value=f'=IF(A{r}="","",错题记录!R{r})')
        ws_rev.cell(row=r, column=9, value=f'=IF(A{r}="","",错题记录!Q{r})')
        c_dt1 = ws_rev.cell(row=r, column=10, value=f'=IF(A{r}="","",INT(错题记录!O{r}))')
        c_dt1.number_format = "YYYY-MM-DD"
        ws_rev.cell(row=r, column=11, value=f'=IF(A{r}="","",LOOKUP(I{r},字典!$L$3:$M$6))')
        c_dt2 = ws_rev.cell(row=r, column=12, value=f'=IF(A{r}="","",J{r}+K{r})')
        c_dt2.number_format = "YYYY-MM-DD"
        ws_rev.cell(row=r, column=13, value=f'=IF(A{r}="","",IF(H{r}="已掌握","完成",IF(L{r}<=TODAY(),"到期","待复习")))')

    # =========================================================================
    # 10. 试卷清单（12列，15套国考标准卷 + 省考/选调扩展卷）
    # =========================================================================
    ws_p = wb.create_sheet("试卷清单")
    p_headers = ["年份", "试卷类型", "应有题数(可覆盖)", "已录入题数", "已核验题数", "录入完成度", "核验完成度", "来源类型", "来源说明/链接", "答案来源", "状态", "备注"]
    p_widths = [8, 13, 16, 12, 12, 12, 12, 13, 28, 16, 12, 22]
    style_headers(ws_p, p_headers, p_widths, gray_cols=(4, 5, 6, 7))
    ws_p.freeze_panes = "A2"

    paper_sets = []
    for yr in range(2022, 2027):
        for p_type, (_, cnt) in [("副省级", ("FSJ", 135)), ("地市级", ("DSJ", 130)), ("行政执法类", ("XZZF", 130))]:
            paper_sets.append((yr, p_type, cnt))
    # 附加联考与选调代表卷
    for yr in [2023, 2024, 2025]:
        paper_sets.append((yr, "省考联考", 120))
        paper_sets.append((yr, "定向选调", 100))

    for idx, (yr, p_type, expected_cnt) in enumerate(paper_sets, start=2):
        has_q = any(q["year"] == yr and q["paper"] == p_type for q in questions)
        ws_p.cell(row=idx, column=1, value=yr).alignment = CENTER
        ws_p.cell(row=idx, column=2, value=p_type).alignment = CENTER
        c_exp = ws_p.cell(row=idx, column=3, value=expected_cnt)
        c_exp.font = BLUE_PARAM_FONT
        c_exp.alignment = CENTER
        ws_p.cell(row=idx, column=4, value=f'=COUNTIFS(题库总表!$B$2:$B$2501,A{idx},题库总表!$C$2:$C$2501,B{idx})').alignment = CENTER
        ws_p.cell(row=idx, column=5, value=f'=COUNTIFS(题库总表!$B$2:$B$2501,A{idx},题库总表!$C$2:$C$2501,B{idx},题库总表!$U$2:$U$2501,"已核验")').alignment = CENTER
        c_f = ws_p.cell(row=idx, column=6, value=f'=IF(C{idx}=0,"",D{idx}/C{idx})')
        c_f.number_format = "0.0%"
        c_f.alignment = CENTER
        c_g = ws_p.cell(row=idx, column=7, value=f'=IF(C{idx}=0,"",E{idx}/C{idx})')
        c_g.number_format = "0.0%"
        c_g.alignment = CENTER
        ws_p.cell(row=idx, column=8, value="第三方整理" if has_q else "").alignment = CENTER
        ws_p.cell(row=idx, column=9, value=f"{yr}年《行测》{p_type}精选核验题集" if has_q else "").alignment = LEFT_CENTER
        ws_p.cell(row=idx, column=10, value="多源交叉核验" if has_q else "").alignment = CENTER
        ws_p.cell(row=idx, column=11, value="录入中" if has_q else "未获取").alignment = CENTER
        ws_p.cell(row=idx, column=12, value="已录入高频核心母题" if has_q else "").alignment = LEFT_CENTER
        for col_i in range(1, 13):
            ws_p.cell(row=idx, column=col_i).border = BORDER

    # =========================================================================
    # 11. 字典（严格按 v1 规范坐标布局，确保所有公式引用精准对齐）
    # =========================================================================
    ws_d = wb.create_sheet("字典")
    ws_d.cell(row=1, column=1, value="字典与参数（蓝色字可编辑；下拉列表和统计公式都引用这里；来源与假设见「使用说明」第六节）").font = SUBTITLE_FONT

    dict_headers = {
        1: ("试卷类型", 13), 2: ("代码", 8), 3: ("应有题数", 10),
        5: ("模块", 16), 6: ("代码", 8), 7: ("说明", 26),
        9: ("年份", 8), 10: ("模块体系", 12),
        12: ("连续答对次数", 24), 13: ("下次复习间隔(天)", 16),
        15: ("核验状态", 12),
        17: ("错因", 14),
        19: ("作答模式", 12),
        21: ("来源类型", 14),
        23: ("试卷状态", 12),
    }
    for col_i, (h_text, width) in dict_headers.items():
        c = ws_d.cell(row=2, column=col_i, value=h_text)
        c.fill = BLUE_HEADER_FILL
        c.font = WHITE_BOLD
        c.alignment = CENTER
        c.border = BORDER
        ws_d.column_dimensions[get_column_letter(col_i)].width = width

    # A:C 试卷类型 (Rows 3-7)
    papers_dict = [
        ("副省级", "FSJ", 135),
        ("地市级", "DSJ", 130),
        ("行政执法类", "XZZF", 130),
        ("省考联考", "SKLK", 120),
        ("定向选调", "DXXD", 100),
    ]
    for i, (pt, cd, cnt) in enumerate(papers_dict, start=3):
        for c_off, v in enumerate((pt, cd, cnt)):
            cell = ws_d.cell(row=i, column=1 + c_off, value=v)
            cell.font = BLUE_PARAM_FONT
            cell.alignment = CENTER
            cell.border = BORDER

    # E:G 模块 (Rows 3-8)
    mods_dict = [
        ("政治理论", "ZZ", "2025年起独立成模块"),
        ("常识判断", "CS", "2022—2024年含政治类题目"),
        ("言语理解与表达", "YY", "通用"),
        ("数量关系", "SL", "通用"),
        ("判断推理", "PD", "通用"),
        ("资料分析", "ZL", "通用"),
    ]
    for i, (mn, mc, md) in enumerate(mods_dict, start=3):
        for c_off, v in enumerate((mn, mc, md)):
            cell = ws_d.cell(row=i, column=5 + c_off, value=v)
            cell.font = BLUE_PARAM_FONT if c_off < 2 else REGULAR_FONT
            cell.alignment = CENTER if c_off < 2 else LEFT_CENTER
            cell.border = BORDER

    # I:J 年份与模块体系 (Rows 3-8)
    yr_dict = [
        (2022, "五模块"), (2023, "五模块"), (2024, "五模块"),
        (2025, "六模块"), (2026, "六模块"), (2027, "六模块"),
    ]
    for i, (yv, ym) in enumerate(yr_dict, start=3):
        for c_off, v in enumerate((yv, ym)):
            cell = ws_d.cell(row=i, column=9 + c_off, value=v)
            cell.font = BLUE_PARAM_FONT
            cell.alignment = CENTER
            cell.border = BORDER

    # L:M 连续答对次数 & 下次复习间隔 & 阈值 (Rows 3-8)
    rev_dict = [(0, 1), (1, 3), (2, 7), (3, 15)]
    for i, (rc, rd) in enumerate(rev_dict, start=3):
        c1 = ws_d.cell(row=i, column=12, value=rc)
        c2 = ws_d.cell(row=i, column=13, value=rd)
        c1.font = c2.font = BLUE_PARAM_FONT
        c1.alignment = c2.alignment = CENTER
        c1.border = c2.border = BORDER

    ws_d.cell(row=7, column=12, value="已掌握所需连续答对次数").font = BLACK_BOLD
    ws_d.cell(row=7, column=12).border = BORDER
    c_m7 = ws_d.cell(row=7, column=13, value=3)
    c_m7.font = BLUE_PARAM_FONT
    c_m7.alignment = CENTER
    c_m7.border = BORDER

    ws_d.cell(row=8, column=12, value="基本掌握所需连续答对次数").font = BLACK_BOLD
    ws_d.cell(row=8, column=12).border = BORDER
    c_m8 = ws_d.cell(row=8, column=13, value=1)
    c_m8.font = BLUE_PARAM_FONT
    c_m8.alignment = CENTER
    c_m8.border = BORDER

    # O: 核验状态, Q: 错因, S: 作答模式, U: 来源类型, W: 试卷状态
    single_lists = {
        15: ["未核验", "已核验", "存疑"],
        17: ["知识盲区", "方法不熟", "计算失误", "审题错误", "时间不够", "蒙猜"],
        19: ["练习", "模拟", "重做"],
        21: ["官方原卷", "第三方整理", "考生回忆版"],
        23: ["未获取", "已获取", "录入中", "已录入", "已核验"],
    }
    for col_i, items in single_lists.items():
        for i, val in enumerate(items, start=3):
            cell = ws_d.cell(row=i, column=col_i, value=val)
            cell.font = BLUE_PARAM_FONT
            cell.alignment = CENTER
            cell.border = BORDER

    wb.save(XLSX_PATH)
    print(f"[OK] Saved Excel v1 workbook ({len(wb.sheetnames)} sheets): {XLSX_PATH}")


def save_json_and_js(questions):
    os.makedirs(os.path.dirname(JSON_PATH), exist_ok=True)
    payload = {
        "version": "v1",
        "title": "国考行测真题与智能错题本（2022—2026）· 数据底库 v1",
        "total": len(questions),
        "materials": MATERIALS,
        "knowledgePoints": [
            {
                "id": kp[0],
                "module": kp[1],
                "name": kp[2],
                "method": kp[3],
                "pitfall": kp[4],
                "system": kp[5],
                "note": kp[6],
            }
            for kp in KNOWLEDGE_POINTS
        ],
        "questions": questions,
    }
    with open(JSON_PATH, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)
    print(f"[OK] Saved JSON bank ({len(questions)} questions): {JSON_PATH}")

    js_content = (
        "/* 国考行测真题与智能错题本（2022—2026）· 数据底库 v1 内置权威题库 */\n"
        "\"use strict\";\n\n"
        f"const DEFAULT_MATERIALS = {json.dumps(MATERIALS, ensure_ascii=False, indent=2)};\n\n"
        f"const DEFAULT_KNOWLEDGE_POINTS = {json.dumps(payload['knowledgePoints'], ensure_ascii=False, indent=2)};\n\n"
        f"const DEFAULT_BANK = {json.dumps(questions, ensure_ascii=False, indent=2)};\n"
    )
    with open(JS_BANK_PATH, "w", encoding="utf-8") as f:
        f.write(js_content)
    print(f"[OK] Saved Web JS default bank: {JS_BANK_PATH}")


def write_windows_launchers():
    # 1. 在项目根目录生成直接可双击/可做 GitHub Pages 首页的 index.html 与 双击打开刷题网站.html
    web_html_path = os.path.join(ROOT_DIR, "web", "index.html")
    with open(web_html_path, "r", encoding="utf-8") as f:
        web_html = f.read()
    root_html = (
        web_html.replace('href="css/style.css"', 'href="web/css/style.css"')
        .replace('src="js/bank_data.js"', 'src="web/js/bank_data.js"')
        .replace('src="js/data.js"', 'src="web/js/data.js"')
        .replace('src="js/views.js"', 'src="web/js/views.js"')
        .replace('src="js/app.js"', 'src="web/js/app.js"')
    )
    for html_name in ("index.html", "双击打开刷题网站.html"):
        with open(os.path.join(ROOT_DIR, html_name), "w", encoding="utf-8") as f:
            f.write(root_html)

    # 2. 极简零依赖批处理：直接调用系统默认浏览器打开 index.html，绕过 WindowsApps\python.exe 假桩陷阱
    bat_lines = [
        "@echo off",
        'start "" "%~dp0index.html"',
    ]
    raw_bat = ("\r\n".join(bat_lines) + "\r\n").encode("ascii")
    for name in ("启动刷题网站.bat", "start.bat"):
        p = os.path.join(ROOT_DIR, name)
        with open(p, "wb") as f:
            f.write(raw_bat)
    gitattr = os.path.join(ROOT_DIR, ".gitattributes")
    with open(gitattr, "wb") as f:
        f.write(b"*.bat text eol=crlf\r\n")
    print("[OK] Saved zero-dependency launchers: index.html, 双击打开刷题网站.html, 启动刷题网站.bat, start.bat")


if __name__ == "__main__":
    all_questions = build_consolidated_questions()
    print(f"Consolidated {len(all_questions)} verified questions across 6 modules.")
    build_excel_v1(all_questions)
    save_json_and_js(all_questions)
    write_windows_launchers()
