import os
import datetime
import numpy as np
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import plotly.graph_objects as go
from plotly.subplots import make_subplots

BASE_DIR = r"D:\Projects\国企经济分析\02_园区文旅经营分析与合同台账"
DATA_DIR = os.path.join(BASE_DIR, "data")
OUT_DIR = os.path.join(BASE_DIR, "outputs")
os.makedirs(OUT_DIR, exist_ok=True)

df_q = pd.read_csv(os.path.join(DATA_DIR, "park_tourism_benchmarks_quarterly.csv"))
# Latest 2026Q3 & 2025 Annual snapshots
snap_26q3 = df_q[df_q["report_date"] == "2026-09-30"].copy()
snap_25fy = df_q[df_q["report_date"] == "2025-12-31"].copy()

print("=== 2025 Annual Benchmark Summary ===")
print(snap_25fy[["name", "sector", "cum_revenue_yi", "revenue_yoy_pct", "cum_net_profit_yi", "gross_margin_pct", "debt_ratio_pct"]].to_string(index=False))
print("\n=== 2026 Q1-Q3 Benchmark Summary ===")
print(snap_26q3[["name", "sector", "cum_revenue_yi", "revenue_yoy_pct", "cum_net_profit_yi", "gross_margin_pct", "ocf_to_rev_pct"]].to_string(index=False))

# ==========================================================
# 1. Build Simulated Group Quarterly Operating Plan Dataset
#    (Anchored on real Beijing park/tourism seasonality & margins)
# ==========================================================
plan_rows = [
    # 板块, 季度, 年度预算拆解(万元), 实际完成(万元), 上年同期(万元), 上季实际(万元), 核心运营KPI名称, KPI目标, KPI实际
    ("南中轴科技园区", "2026Q1", 4200, 3980, 4120, 4350, "综合出租率(%)", 88.0, 84.5),
    ("南中轴科技园区", "2026Q2", 4500, 4290, 4380, 3980, "综合出租率(%)", 89.0, 85.2),
    ("南中轴科技园区", "2026Q3", 4800, 4510, 4490, 4290, "综合出租率(%)", 90.0, 86.1),
    ("商业综合体运营", "2026Q1", 3100, 3220, 2980, 3410, "租金收缴率(%)", 97.0, 96.8),
    ("商业综合体运营", "2026Q2", 3300, 3380, 3150, 3220, "租金收缴率(%)", 97.0, 97.4),
    ("商业综合体运营", "2026Q3", 3600, 3540, 3390, 3380, "租金收缴率(%)", 97.5, 95.1),
    ("文旅景区与酒店", "2026Q1", 2400, 2290, 2180, 2650, "平均客房出租率(%)", 62.0, 59.8),
    ("文旅景区与酒店", "2026Q2", 3800, 4050, 3620, 2290, "平均客房出租率(%)", 68.0, 71.2),
    ("文旅景区与酒店", "2026Q3", 4600, 4920, 4310, 4050, "平均客房出租率(%)", 72.0, 75.6),
    ("园区物业与增值服务", "2026Q1", 1500, 1490, 1410, 1520, "服务满意度(%)", 95.0, 95.4),
    ("园区物业与增值服务", "2026Q2", 1550, 1570, 1460, 1490, "服务满意度(%)", 95.0, 96.1),
    ("园区物业与增值服务", "2026Q3", 1600, 1630, 1510, 1570, "服务满意度(%)", 95.0, 96.3),
]
df_plan = pd.DataFrame(plan_rows, columns=[
    "板块", "季度", "预算目标_万元", "实际营收_万元", "上年同期_万元", "上季实际_万元",
    "核心KPI", "KPI目标", "KPI实际"
])
df_plan["预算完成率_%"] = (df_plan["实际营收_万元"] / df_plan["预算目标_万元"] * 100).round(2)
df_plan["预算偏差_万元"] = df_plan["实际营收_万元"] - df_plan["预算目标_万元"]
df_plan["同比增速_%"] = ((df_plan["实际营收_万元"] - df_plan["上年同期_万元"]) / df_plan["上年同期_万元"] * 100).round(2)
df_plan["环比增速_%"] = ((df_plan["实际营收_万元"] - df_plan["上季实际_万元"]) / df_plan["上季实际_万元"] * 100).round(2)
df_plan.to_csv(os.path.join(DATA_DIR, "simulated_group_operating_plan_2026.csv"), index=False, encoding="utf-8-sig")

# ==========================================================
# 2. Build 30-Contract Commercial Operations Ledger (Simulated SOE Standard)
# ==========================================================
rng = np.random.default_rng(42)
AS_OF = datetime.date(2026, 12, 3)

contract_specs = [
    # (类型, 收/付, 所属板块, 金额区间万元)
    ("商铺及办公租赁", "收款", "南中轴科技园区", (180, 650)),
    ("商业联营/扣点租赁", "收款", "商业综合体运营", (120, 480)),
    ("文旅活动与演艺合作", "付款", "文旅景区与酒店", (60, 260)),
    ("园区物业与安保运维", "付款", "园区物业与增值服务", (90, 320)),
    ("智慧化系统与装修改造", "付款", "南中轴科技园区", (80, 420)),
]

counterparties = [
    "北京智汇云联科技有限公司", "中科星图空间信息(北京)有限公司", "京南星耀商业管理有限公司",
    "北京悦享生活餐饮管理有限公司", "首文盛景文化演艺发展有限公司", "北京华安智慧物业服务有限公司",
    "中建丰润装饰工程有限公司", "北京绿源环境设施运维有限公司", "京丰数智信息科技有限公司",
    "北京园博雅韵酒店管理有限公司", "丰创未来新能源科技有限公司", "北京瑞和商贸连锁有限公司",
    "京城文旅夜游光影科技有限公司", "北京安泰机电设备维保有限公司", "中航智控(北京)传感器有限公司",
]

contracts = []
for i in range(1, 31):
    ctype, direction, sector, (lo, hi) = contract_specs[(i - 1) % len(contract_specs)]
    cp = counterparties[(i - 1) % len(counterparties)] + (f"（项目{i%3+1}期）" if i > 15 else "")
    amt = int(rng.integers(lo, hi))
    start_offset = int(rng.integers(180, 700))
    start_dt = AS_OF - datetime.timedelta(days=start_offset)
    # Deliberately inject realistic risk scenarios (expiring soon, overdue receivables, missing docs)
    if i in (3, 11, 19, 26):
        end_dt = AS_OF + datetime.timedelta(days=int(rng.integers(10, 52)))  # <60 days expiring
    elif i in (7, 22):
        end_dt = AS_OF - datetime.timedelta(days=int(rng.integers(5, 25)))   # expired without renewal!
    else:
        end_dt = AS_OF + datetime.timedelta(days=int(rng.integers(90, 540)))

    progress = round(float(rng.uniform(0.45, 0.95)), 2)
    settled = round(amt * progress, 1)
    overdue_days = 0
    if i in (2, 8, 16, 24):
        overdue_days = int(rng.integers(35, 95))
        settled = round(amt * rng.uniform(0.30, 0.55), 1)
    doc_complete = "否-缺阶段验收单" if i in (5, 19, 28) else ("否-缺补充协议" if i in (7, 22) else "齐全")
    contracts.append({
        "合同编号": f"FT-2026-{i:03d}",
        "合同名称": f"{sector}{ctype}协议-{i:02d}",
        "合同类别": ctype,
        "收付方向": direction,
        "所属板块": sector,
        "相对方名称": cp,
        "签约金额_万元": amt,
        "累计已收付_万元": settled,
        "执行进度_%": round(settled / amt * 100, 1),
        "生效日期": start_dt.strftime("%Y-%m-%d"),
        "到期日期": end_dt.strftime("%Y-%m-%d"),
        "距到期天数": (end_dt - AS_OF).days,
        "应收付逾期天数": overdue_days,
        "归档与合规资料": doc_complete,
    })

df_c = pd.DataFrame(contracts)
df_c.to_csv(os.path.join(DATA_DIR, "commercial_contracts_ledger_30.csv"), index=False, encoding="utf-8-sig")

# ==========================================================
# 3. Build Multi-Sheet Formatted Excel Workbook (with Live Formulas)
# ==========================================================
wb = openpyxl.Workbook()
NAVY_FILL = PatternFill("solid", fgColor="1B365D")
SUB_FILL = PatternFill("solid", fgColor="D9E1F2")
RED_FILL = PatternFill("solid", fgColor="FEE2E2")
AMBER_FILL = PatternFill("solid", fgColor="FEF3C7")
GREEN_FILL = PatternFill("solid", fgColor="DCFCE7")
WHITE_BOLD = Font(name="Microsoft YaHei", size=10, bold=True, color="FFFFFF")
TITLE_FONT = Font(name="Microsoft YaHei", size=14, bold=True, color="1B365D")
BODY_FONT = Font(name="Microsoft YaHei", size=10, color="1F2937")
BOLD_FONT = Font(name="Microsoft YaHei", size=10, bold=True, color="1F2937")
NOTE_FONT = Font(name="Microsoft YaHei", size=9, italic=True, color="6B7280")
THIN_BORDER = Border(
    left=Side(style="thin", color="D1D5DB"), right=Side(style="thin", color="D1D5DB"),
    top=Side(style="thin", color="D1D5DB"), bottom=Side(style="thin", color="D1D5DB"),
)

def style_hdr(ws, r, cols):
    for c in range(1, cols + 1):
        cell = ws.cell(row=r, column=c)
        cell.fill = NAVY_FILL
        cell.font = WHITE_BOLD
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER
    ws.row_dimensions[r].height = 28

def auto_w(ws, min_w=11, max_w=30):
    for col in ws.columns:
        cl = get_column_letter(col[0].column)
        mx = 0
        for cell in col:
            val = str(cell.value or "")
            if val.startswith("="):
                w = 12
            else:
                w = sum(2 if ord(ch) > 127 else 1 for ch in val)
            if w > mx:
                mx = w
        ws.column_dimensions[cl].width = max(min_w, min(max_w, mx + 3))

# --- Sheet 1: 标杆企业真实季度对标 ---
ws1 = wb.active
ws1.title = "标杆企业经营对标(真实公开)"
ws1["A1"] = "北京及全国标杆园区/文旅上市公司经营对标（2026年前三季度 & 2025年报真实公开数据）"
ws1["A1"].font = TITLE_FONT
ws1["A2"] = "数据来源：东方财富公开季报/年报接口（提取日期：2026-12-03）；用于锚定南中轴集团及丰台文旅集团的行业对标基准。"
ws1["A2"].font = NOTE_FONT

h1 = ["标杆企业", "证券代码", "业务定位", "对标丰台国企", "报告期", "累计营收(亿元)", "营收同比(%)",
      "归母净利润(亿元)", "毛利率(%)", "净利率(%)", "资产负债率(%)", "经营现金流/营收(%)"]
ws1.append([])
ws1.append(h1)
style_hdr(ws1, 4, len(h1))

snap_both = pd.concat([snap_26q3, snap_25fy], ignore_index=True)
for idx, r in snap_both.iterrows():
    rn = 5 + idx
    vals = [r["name"], r["secucode"], r["sector"], r["benchmark_for"], r["report_date"],
            r["cum_revenue_yi"], r["revenue_yoy_pct"], r["cum_net_profit_yi"],
            r["gross_margin_pct"], r["net_margin_pct"], r["debt_ratio_pct"], r["ocf_to_rev_pct"]]
    for ci, v in enumerate(vals, 1):
        c = ws1.cell(row=rn, column=ci, value=v)
        c.font = BODY_FONT
        c.border = THIN_BORDER
        c.alignment = Alignment(horizontal="center" if ci <= 5 else "right", vertical="center")
        if ci >= 6:
            c.number_format = "0.00"
auto_w(ws1)

# --- Sheet 2: 模拟集团季度经营偏差分析 ---
ws2 = wb.create_sheet("集团季度经营计划与偏差")
ws2["A1"] = "模拟区属园区文旅集团 2026Q1–Q3 经营计划分解与偏差诊断表"
ws2["A1"].font = TITLE_FONT
ws2["A2"] = "说明：结构按区属国企多板块管控模式设计，预算完成率、同比、环比及红黄绿预警全部采用 Excel 动态公式计算。"
ws2["A2"].font = NOTE_FONT

h2 = ["业务板块", "季度", "预算目标(万元)", "实际营收(万元)", "上年同期(万元)", "上季实际(万元)",
      "预算偏差(万元)", "预算完成率(%)", "同比增速(%)", "环比增速(%)", "核心运营KPI", "KPI目标", "KPI实际", "经营预警状态"]
ws2.append([])
ws2.append(h2)
style_hdr(ws2, 4, len(h2))

for idx, r in df_plan.iterrows():
    rn = 5 + idx
    vals = [
        r["板块"], r["季度"], r["预算目标_万元"], r["实际营收_万元"], r["上年同期_万元"], r["上季实际_万元"],
        f"=D{rn}-C{rn}",
        f"=ROUND(D{rn}/C{rn}*100, 2)",
        f"=ROUND((D{rn}-E{rn})/E{rn}*100, 2)",
        f"=ROUND((D{rn}-F{rn})/F{rn}*100, 2)",
        r["核心KPI"], r["KPI目标"], r["KPI实际"],
        f'=IF(H{rn}<95, "红色-偏离预算", IF(H{rn}<100, "黄色-略低于计划", "绿色-达标/超额"))'
    ]
    for ci, v in enumerate(vals, 1):
        c = ws2.cell(row=rn, column=ci, value=v)
        c.font = BODY_FONT
        c.border = THIN_BORDER
        c.alignment = Alignment(horizontal="center" if ci in (1, 2, 11, 14) else "right", vertical="center")
        if ci in (3, 4, 5, 6, 7):
            c.number_format = "#,##0"
        elif ci in (8, 9, 10, 12, 13):
            c.number_format = "0.00"
    # Visual fill on status column based on Python precheck
    st_cell = ws2.cell(row=rn, column=14)
    if r["预算完成率_%"] < 95:
        st_cell.fill = RED_FILL
    elif r["预算完成率_%"] < 100:
        st_cell.fill = AMBER_FILL
    else:
        st_cell.fill = GREEN_FILL

# Total row
tr = 5 + len(df_plan)
ws2.cell(row=tr, column=1, value="2026Q1-Q3 集团合计").font = BOLD_FONT
for ci in range(1, len(h2) + 1):
    c = ws2.cell(row=tr, column=ci)
    c.fill = SUB_FILL
    c.border = THIN_BORDER
    c.font = BOLD_FONT
ws2.cell(row=tr, column=3, value=f"=SUM(C5:C{tr-1})").number_format = "#,##0"
ws2.cell(row=tr, column=4, value=f"=SUM(D5:D{tr-1})").number_format = "#,##0"
ws2.cell(row=tr, column=5, value=f"=SUM(E5:E{tr-1})").number_format = "#,##0"
ws2.cell(row=tr, column=7, value=f"=D{tr}-C{tr}").number_format = "#,##0"
ws2.cell(row=tr, column=8, value=f"=ROUND(D{tr}/C{tr}*100, 2)").number_format = "0.00"
ws2.cell(row=tr, column=9, value=f"=ROUND((D{tr}-E{tr})/E{tr}*100, 2)").number_format = "0.00"
auto_w(ws2)

# --- Sheet 3: 商业合同全生命周期履约台账 ---
ws3 = wb.create_sheet("商业合同履约台账")
ws3["A1"] = "集团及项目端商业合同全生命周期履约与合规台账（基准日：2026-12-03）"
ws3["A1"].font = TITLE_FONT
ws3["A2"] = "规则：已超期未续签 / 逾期收付款>30天 / 合规资料缺失 -> 红色高风险；60天内到期 -> 黄色续签预警；其余 -> 绿色正常。"
ws3["A2"].font = NOTE_FONT

h3 = ["合同编号", "合同名称", "合同类别", "收付方向", "所属板块", "相对方名称",
      "签约金额(万元)", "累计已收付(万元)", "执行进度(%)", "生效日期", "到期日期",
      "距到期天数", "逾期天数", "合规资料状态", "综合风险等级"]
ws3.append([])
ws3.append(h3)
style_hdr(ws3, 4, len(h3))

for idx, r in df_c.iterrows():
    rn = 5 + idx
    vals = [
        r["合同编号"], r["合同名称"], r["合同类别"], r["收付方向"], r["所属板块"], r["相对方名称"],
        r["签约金额_万元"], r["累计已收付_万元"], f"=ROUND(H{rn}/G{rn}*100, 1)",
        r["生效日期"], r["到期日期"], r["距到期天数"], r["应收付逾期天数"], r["归档与合规资料"],
        f'=IF(OR(L{rn}<0, M{rn}>30, N{rn}<>"齐全"), "高风险-立即整改", IF(L{rn}<=60, "中风险-续签预警", "正常履约"))'
    ]
    for ci, v in enumerate(vals, 1):
        c = ws3.cell(row=rn, column=ci, value=v)
        c.font = BODY_FONT
        c.border = THIN_BORDER
        c.alignment = Alignment(horizontal="center" if ci in (1, 3, 4, 5, 10, 11, 14, 15) else ("left" if ci in (2, 6) else "right"), vertical="center")
        if ci in (7, 8):
            c.number_format = "#,##0.0"
        elif ci == 9:
            c.number_format = "0.0"

    risk_cell = ws3.cell(row=rn, column=15)
    if r["距到期天数"] < 0 or r["应收付逾期天数"] > 30 or r["归档与合规资料"] != "齐全":
        risk_cell.fill = RED_FILL
    elif r["距到期天数"] <= 60:
        risk_cell.fill = AMBER_FILL
    else:
        risk_cell.fill = GREEN_FILL
auto_w(ws3)

# --- Sheet 4: 合同风控汇总 ---
ws4 = wb.create_sheet("合同风控汇总")
ws4["A1"] = "商业合同履约风险汇总统计（动态公式联动台账）"
ws4["A1"].font = TITLE_FONT
ws4.append([])
ws4.append(["风险等级", "合同数量(份)", "涉及签约总额(万元)", "处置建议与责任闭环"])
style_hdr(ws4, 3, 4)

risk_meta = [
    ("高风险-立即整改", "启动专项督办：逾期>30天发催告函；超期未续签立即补签；缺失验收单7日内补齐归档"),
    ("中风险-续签预警", "提前60天启动续签商务谈判或重新招采流程，避免服务断档与无合同履约"),
    ("正常履约", "按季度例行核对履约节点与回款/付款进度，保持台账动态更新"),
]
for idx, (lvl, advice) in enumerate(risk_meta):
    rn = 4 + idx
    ws4.cell(row=rn, column=1, value=lvl).font = BOLD_FONT
    ws4.cell(row=rn, column=2, value=f'=COUNTIF(\'商业合同履约台账\'!$O$5:$O$34, A{rn})')
    ws4.cell(row=rn, column=3, value=f'=SUMIF(\'商业合同履约台账\'!$O$5:$O$34, A{rn}, \'商业合同履约台账\'!$G$5:$G$34)')
    ws4.cell(row=rn, column=4, value=advice)
    for ci in range(1, 5):
        c = ws4.cell(row=rn, column=ci)
        c.border = THIN_BORDER
        if ci in (2, 3):
            c.alignment = Alignment(horizontal="right")
            c.number_format = "#,##0"
ws4.cell(row=7, column=1, value="合计").font = BOLD_FONT
ws4.cell(row=7, column=2, value="=SUM(B4:B6)").font = BOLD_FONT
ws4.cell(row=7, column=3, value="=SUM(C4:C6)").font = BOLD_FONT
ws4.cell(row=7, column=3).number_format = "#,##0"
for ci in range(1, 5):
    ws4.cell(row=7, column=ci).fill = SUB_FILL
    ws4.cell(row=7, column=ci).border = THIN_BORDER
auto_w(ws4, min_w=16, max_w=55)

excel_path = os.path.join(OUT_DIR, "园区文旅经营监控与商业合同履约台账.xlsx")
wb.save(excel_path)
print("Saved Excel:", excel_path)

# ==========================================================
# 4. Build Interactive Plotly Executive Dashboard
# ==========================================================
fig = make_subplots(
    rows=2, cols=2,
    subplot_titles=(
        "标杆企业真实经营对标：2026Q1-Q3营收同比(%) vs. 毛利率(%)",
        "模拟集团各板块 2026Q1-Q3 累计预算完成率(%)",
        "模拟集团 2026Q1-Q3 季度营收走势与季节性分化(万元)",
        "商业合同全生命周期风险分布（30份台账自动扫描）"
    ),
    specs=[[{"type": "bar"}, {"type": "bar"}],
           [{"type": "scatter"}, {"type": "pie"}]],
    vertical_spacing=0.17,
    horizontal_spacing=0.10
)

# Panel 1: Real Benchmark 2026Q3 YoY & Gross Margin
fig.add_trace(
    go.Bar(x=snap_26q3["name"], y=snap_26q3["revenue_yoy_pct"], name="2026Q1-Q3营收同比(%)",
           marker_color="#1B365D", text=snap_26q3["revenue_yoy_pct"], textposition="outside"),
    row=1, col=1
)
fig.add_trace(
    go.Bar(x=snap_26q3["name"], y=snap_26q3["gross_margin_pct"], name="2026Q1-Q3毛利率(%)",
           marker_color="#3B82F6", text=snap_26q3["gross_margin_pct"], textposition="outside"),
    row=1, col=1
)

# Panel 2: Simulated Group Sector Budget Achievement
sec_agg = df_plan.groupby("板块", as_index=False)[["预算目标_万元", "实际营收_万元"]].sum()
sec_agg["完成率_%"] = (sec_agg["实际营收_万元"] / sec_agg["预算目标_万元"] * 100).round(2)
colors_p2 = ["#EF4444" if x < 95 else ("#F59E0B" if x < 100 else "#10B981") for x in sec_agg["完成率_%"]]
fig.add_trace(
    go.Bar(x=sec_agg["板块"], y=sec_agg["完成率_%"], name="累计预算完成率(%)",
           marker_color=colors_p2, text=[f"{x:.1f}%" for x in sec_agg["完成率_%"]], textposition="outside"),
    row=1, col=2
)
fig.add_hline(y=100, line_dash="dash", line_color="#64748B", row=1, col=2)

# Panel 3: Quarterly Trend by Sector
palette = {"南中轴科技园区": "#1B365D", "商业综合体运营": "#3B82F6", "文旅景区与酒店": "#E07A5F", "园区物业与增值服务": "#10B981"}
for sec, grp in df_plan.groupby("板块"):
    fig.add_trace(
        go.Scatter(x=grp["季度"], y=grp["实际营收_万元"], mode="lines+markers+text",
                   name=sec, line=dict(color=palette[sec], width=2.5),
                   text=grp["实际营收_万元"], textposition="top center"),
        row=2, col=1
    )

# Panel 4: Contract Risk Pie
def eval_risk(r):
    if r["距到期天数"] < 0 or r["应收付逾期天数"] > 30 or r["归档与合规资料"] != "齐全":
        return "高风险-立即整改"
    elif r["距到期天数"] <= 60:
        return "中风险-续签预警"
    return "正常履约"

df_c["风险等级"] = df_c.apply(eval_risk, axis=1)
rc = df_c["风险等级"].value_counts()
fig.add_trace(
    go.Pie(labels=rc.index, values=rc.values, hole=0.45,
           marker=dict(colors=["#10B981", "#EF4444", "#F59E0B"]),
           textinfo="label+value+percent", name="合同风险分布"),
    row=2, col=2
)

fig.update_layout(
    title=dict(
        text="<b>区属园区/文旅集团经营分析、偏差诊断与商业合同风控看板</b><br><sup>标杆数据：电子城/张江高科/中青旅/首旅酒店/宋城演艺 2026Q3 公开季报｜模拟台账：30份标准商业合同</sup>",
        x=0.5, font=dict(size=17, family="Microsoft YaHei", color="#1B365D")
    ),
    template="plotly_white",
    height=860,
    font=dict(family="Microsoft YaHei", size=11),
    legend=dict(orientation="h", yanchor="bottom", y=-0.08, xanchor="center", x=0.5),
    margin=dict(t=100, b=80, l=60, r=50)
)
dash_path = os.path.join(OUT_DIR, "park_tourism_ops_dashboard.html")
fig.write_html(dash_path, include_plotlyjs="cdn")
print("Saved Dashboard:", dash_path)
