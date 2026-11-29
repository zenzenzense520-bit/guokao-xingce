# 国考行测真题与智能错题本（2022—2026）数据底库
try:
    import openpyxl
except ImportError:
    import subprocess, sys
    subprocess.check_call([sys.executable, "-m", "pip", "install", "--quiet", "openpyxl>=3.1.0"])
    import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.chart import BarChart, Reference

import os
OUT = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "国考行测真题与智能错题本（2022—2026）.xlsx")
MODULES = ["政治理论", "常识判断", "言语理解与表达", "数量关系", "判断推理", "资料分析"]
PAPER_TYPES = "副省级,市地级,行政执法"

def xl_color(css_hex: str) -> str:
    value = css_hex.removeprefix("#").upper()
    if len(value) != 6:
        raise ValueError(f"Expected #RRGGBB, got: {css_hex}")
    return "FF" + value

XL_PRIMARY = xl_color("#4472C4")
XL_LIGHT = xl_color("#D9E2F3")
XL_BORDER = xl_color("#BFBFBF")
XL_WHITE = xl_color("#FFFFFF")
XL_GREEN_BG = xl_color("#C6EFCE")
XL_GREEN_FG = xl_color("#006100")
XL_RED_BG = xl_color("#FFC7CE")
XL_RED_FG = xl_color("#9C0006")

thin = Side(style="thin", color=XL_BORDER)
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
HEADER_FONT = Font(bold=True, color=XL_WHITE, size=11)
HEADER_FILL = PatternFill("solid", fgColor=XL_PRIMARY)
TITLE_FONT = Font(bold=True, size=14, color=XL_PRIMARY)
CENTER = Alignment(horizontal="center", vertical="center")
WRAP = Alignment(vertical="top", wrap_text=True)

wb = openpyxl.Workbook()
wb.properties.title = "国考行测真题与智能错题本（2022—2026）"
wb.remove(wb.active)

def make_sheet(name, headers, widths, wrap_cols=()):
    ws = wb.create_sheet(name)
    for i, (h, w) in enumerate(zip(headers, widths), start=1):
        c = ws.cell(row=1, column=i, value=h)
        c.font, c.fill, c.alignment, c.border = HEADER_FONT, HEADER_FILL, CENTER, BORDER
        ws.column_dimensions[c.column_letter].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{ws.cell(row=1, column=len(headers)).column_letter}1"
    for col in wrap_cols:
        for r in range(2, 1001):
            ws.cell(row=r, column=col).alignment = WRAP
    return ws

def add_dv(ws, options, col_letter, end=1000):
    dv = DataValidation(type="list", formula1=f'"{options}"', allow_blank=True, showErrorMessage=True)
    ws.add_data_validation(dv)
    dv.add(f"{col_letter}2:{col_letter}{end}")

# ---------- 题库总表（空库，等待核验后录入） ----------
q = make_sheet("题库总表",
    ["题目ID", "年份", "试卷类型", "模块", "二级分类", "题号", "题干",
     "选项A", "选项B", "选项C", "选项D", "正确答案", "解析", "考点标签", "来源", "核验状态"],
    [20, 8, 11, 15, 12, 7, 40, 22, 22, 22, 22, 9, 40, 16, 18, 10],
    wrap_cols=(7, 8, 9, 10, 11, 13))
add_dv(q, "2022,2023,2024,2025,2026", "B")
add_dv(q, PAPER_TYPES, "C")
add_dv(q, ",".join(MODULES), "D")
add_dv(q, "A,B,C,D", "L")
add_dv(q, "未核验,已核验,存疑", "P")
q.conditional_formatting.add("P2:P1000", CellIsRule(operator="equal", formula=['"存疑"'],
    fill=PatternFill("solid", fgColor=XL_RED_BG), font=Font(color=XL_RED_FG)))

# ---------- 错题记录（网页端导出后粘贴/导入） ----------
w = make_sheet("错题记录",
    ["题目ID", "年份", "试卷类型", "模块", "我的答案", "正确答案", "错误原因",
     "掌握程度", "复习次数", "最近作答日期", "下次复习日期", "备注"],
    [20, 8, 11, 15, 9, 9, 12, 11, 9, 14, 14, 34], wrap_cols=(12,))
add_dv(w, "A,B,C,D", "E"); add_dv(w, "A,B,C,D", "F")
add_dv(w, "知识盲区,计算失误,审题错误,时间不足,其他", "G")
add_dv(w, "未掌握,基本掌握,已掌握", "H")
for r in range(2, 1001):
    w.cell(row=r, column=10).number_format = "YYYY-MM-DD"
    w.cell(row=r, column=11).number_format = "YYYY-MM-DD"
w.conditional_formatting.add("H2:H1000", CellIsRule(operator="equal", formula=['"已掌握"'],
    fill=PatternFill("solid", fgColor=XL_GREEN_BG), font=Font(color=XL_GREEN_FG)))
w.conditional_formatting.add("H2:H1000", CellIsRule(operator="equal", formula=['"未掌握"'],
    fill=PatternFill("solid", fgColor=XL_RED_BG), font=Font(color=XL_RED_FG)))

# ---------- 年度统计（第1行标题，第2行表头，第3~7行数据，第8行合计） ----------
y = wb.create_sheet("年度统计")
y["A1"] = "各年度错题统计（数据源：错题记录）"; y["A1"].font = TITLE_FONT
for i, h in enumerate(["年份", "错题数", "已掌握数", "掌握率"], start=1):
    c = y.cell(row=2, column=i, value=h)
    c.font, c.fill, c.alignment, c.border = HEADER_FONT, HEADER_FILL, CENTER, BORDER
for i, yr in enumerate(range(2022, 2027)):
    r = 3 + i
    y.cell(row=r, column=1, value=yr)
    y.cell(row=r, column=2, value=f"=COUNTIF(错题记录!$B:$B,A{r})")
    y.cell(row=r, column=3, value=f'=COUNTIFS(错题记录!$B:$B,A{r},错题记录!$H:$H,"已掌握")')
    y.cell(row=r, column=4, value=f'=IF(OR(B{r}="",B{r}=0),"",C{r}/B{r})').number_format = "0.00%"
y["A8"] = "合计"; y["B8"] = "=SUM(B3:B7)"; y["C8"] = "=SUM(C3:C7)"
y["D8"] = '=IF(OR(B8="",B8=0),"",C8/B8)'; y["D8"].number_format = "0.00%"
for col, wd in zip("ABCD", [10, 12, 12, 12]):
    y.column_dimensions[col].width = wd
for r in range(2, 9):
    for cidx in range(1, 5):
        y.cell(row=r, column=cidx).border = BORDER
        if r == 8:
            y.cell(row=r, column=cidx).font = Font(bold=True)

# ---------- 模块统计（第1行标题，第2行表头，第3~8行数据，第9行合计） ----------
m = wb.create_sheet("模块统计")
m["A1"] = "各模块错题统计（2025年起含政治理论独立模块）"; m["A1"].font = TITLE_FONT
for i, h in enumerate(["模块", "错题数", "已掌握数", "掌握率"], start=1):
    c = m.cell(row=2, column=i, value=h)
    c.font, c.fill, c.alignment, c.border = HEADER_FONT, HEADER_FILL, CENTER, BORDER
for i, mod in enumerate(MODULES):
    r = 3 + i
    m.cell(row=r, column=1, value=mod)
    m.cell(row=r, column=2, value=f'=COUNTIF(错题记录!$D:$D,A{r})')
    m.cell(row=r, column=3, value=f'=COUNTIFS(错题记录!$D:$D,A{r},错题记录!$H:$H,"已掌握")')
    m.cell(row=r, column=4, value=f'=IF(OR(B{r}="",B{r}=0),"",C{r}/B{r})').number_format = "0.00%"
m["A9"] = "合计"; m["B9"] = "=SUM(B3:B8)"; m["C9"] = "=SUM(C3:C8)"
m["D9"] = '=IF(OR(B9="",B9=0),"",C9/B9)'; m["D9"].number_format = "0.00%"
for col, wd in zip("ABCD", [18, 12, 12, 12]):
    m.column_dimensions[col].width = wd
for r in range(2, 10):
    for cidx in range(1, 5):
        m.cell(row=r, column=cidx).border = BORDER
        if r == 9:
            m.cell(row=r, column=cidx).font = Font(bold=True)
chart = BarChart(); chart.type = "col"; chart.title = "各模块错题数"; chart.height = 8; chart.width = 16
chart.add_data(Reference(m, min_col=2, min_row=2, max_row=8), titles_from_data=True)
chart.set_categories(Reference(m, min_col=1, min_row=3, max_row=8))
chart.legend = None
m.add_chart(chart, "F2")

# ---------- 知识点库（预填分类体系） ----------
k = make_sheet("知识点库", ["模块", "二级分类", "考点", "解题方法", "易错点"],
    [16, 16, 24, 40, 40], wrap_cols=(3, 4, 5))
taxonomy = {"政治理论": ["政治理论综合"], "常识判断": ["政治", "经济", "法律", "历史", "地理", "科技"],
    "言语理解与表达": ["逻辑填空", "片段阅读", "语句表达"],
    "判断推理": ["图形推理", "定义判断", "类比推理", "逻辑判断"],
    "资料分析": ["增长率", "比重", "平均数", "倍数", "综合分析"],
    "数量关系": ["工程", "行程", "排列组合", "概率", "几何"]}
r = 2
for mod in MODULES:
    for sub in taxonomy[mod]:
        k.cell(row=r, column=1, value=mod).fill = PatternFill("solid", fgColor=XL_LIGHT)
        k.cell(row=r, column=2, value=sub)
        for cidx in range(1, 6):
            k.cell(row=r, column=cidx).border = BORDER
        r += 1

# ---------- 复习计划 ----------
p = make_sheet("复习计划", ["题目ID", "模块", "优先级", "计划复习日期", "状态", "完成日期", "备注"],
    [20, 16, 9, 14, 10, 14, 34], wrap_cols=(7,))
add_dv(p, ",".join(MODULES), "B"); add_dv(p, "高,中,低", "C"); add_dv(p, "未开始,已完成", "E")
for r in range(2, 1001):
    p.cell(row=r, column=4).number_format = "YYYY-MM-DD"
    p.cell(row=r, column=6).number_format = "YYYY-MM-DD"
p.conditional_formatting.add("E2:E1000", CellIsRule(operator="equal", formula=['"已完成"'],
    fill=PatternFill("solid", fgColor=XL_GREEN_BG), font=Font(color=XL_GREEN_FG)))
p.conditional_formatting.add("D2:D1000", FormulaRule(
    formula=['AND($D2<>"",$D2<TODAY(),$E2<>"已完成")'], font=Font(color=XL_RED_FG)))

# ---------- 说明 ----------
s = wb.create_sheet("说明")
notes = [
    "国考行测真题与智能错题本（2022—2026）使用说明",
    "1. 题库总表为唯一题目数据源，初始为空；真题须经至少两个来源交叉核对后再录入，核验状态标为已核验。",
    "2. 题目ID规则：年份-试卷类型-三位题号，如 2024-副省级-001；网页端按此ID关联作答记录。",
    "3. 2025年起政治理论为独立模块，不再并入常识判断；2022—2024年试卷按当年实际结构归类。",
    "4. 网页端（web/index.html）刷题后，可在「我的错题」导出JSON/CSV，粘贴到「错题记录」；年度统计与模块统计自动联动。",
    "5. 知识点库已预填六大模块分类体系，考点、解题方法、易错点由使用者补充。",
    "6. 复习计划：优先级高/中/低；计划日期已过且未完成时日期自动标红。",
]
for i, t in enumerate(notes, start=1):
    s.cell(row=i, column=1, value=t).alignment = Alignment(wrap_text=True, vertical="top")
s.column_dimensions["A"].width = 100
s["A1"].font = TITLE_FONT

wb._sheets = [wb[n] for n in ["年度统计", "模块统计", "题库总表", "错题记录", "知识点库", "复习计划", "说明"]]
wb.save(OUT)
print("saved:", OUT)
