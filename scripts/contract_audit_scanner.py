"""
商业合同全生命周期履约合规自动扫描脚本 (Contract Audit Scanner)
------------------------------------------------------------
输入：data/commercial_contracts_ledger_30.csv
规则引擎：
  R1 - 超期未续签（距到期天数 < 0） -> 高风险
  R2 - 应收/应付款逾期 > 30 天       -> 高风险
  R3 - 合规归档资料缺失              -> 高风险
  R4 - 60 天内即将到期               -> 中风险（续签预警）
输出：outputs/合同履约合规预警报告.md
"""
import os
import datetime
import pandas as pd

BASE_DIR = r"D:\Projects\国企经济分析\02_园区文旅经营分析与合同台账"
DATA_PATH = os.path.join(BASE_DIR, "data", "commercial_contracts_ledger_30.csv")
OUT_PATH = os.path.join(BASE_DIR, "outputs", "合同履约合规预警报告.md")

def main():
    df = pd.read_csv(DATA_PATH)
    issues = []
    for _, r in df.iterrows():
        flags = []
        level = "正常履约"
        if r["距到期天数"] < 0:
            flags.append(f"已超期 {abs(int(r['距到期天数']))} 天未完成续签")
            level = "高风险"
        elif r["距到期天数"] <= 60:
            flags.append(f"将在 {int(r['距到期天数'])} 天内到期（需启动续签/招采）")
            level = "中风险"

        if r["应收付逾期天数"] > 30:
            flags.append(f"{r['收付方向']}逾期 {int(r['应收付逾期天数'])} 天（进度仅 {r['执行进度_%']}%）")
            level = "高风险"

        if r["归档与合规资料"] != "齐全":
            flags.append(f"归档缺陷：{r['归档与合规资料']}")
            level = "高风险"

        issues.append({
            "合同编号": r["合同编号"],
            "合同名称": r["合同名称"],
            "所属板块": r["所属板块"],
            "相对方名称": r["相对方名称"],
            "签约金额_万元": r["签约金额_万元"],
            "风险等级": level,
            "异常说明": "；".join(flags) if flags else "正常",
        })

    res = pd.DataFrame(issues)
    high = res[res["风险等级"] == "高风险"]
    med = res[res["风险等级"] == "中风险"]
    ok = res[res["风险等级"] == "正常履约"]

    today = datetime.date.today().strftime("%Y-%m-%d")
    lines = [
        f"# 集团商业合同履约合规自动扫描预警报告（{today}）",
        "",
        f"> **扫描基数**：共核查 **{len(res)}** 份在履约商业合同，签约总额 **{res['签约金额_万元'].sum():,.0f} 万元**。",
        f"> **风险概览**：🔴 高风险 **{len(high)}** 份（涉及金额 **{high['签约金额_万元'].sum():,.0f} 万元**）｜🟡 中风险续签预警 **{len(med)}** 份（涉及金额 **{med['签约金额_万元'].sum():,.0f} 万元**）｜🟢 正常履约 **{len(ok)}** 份。",
        "",
        "## 一、红色高风险合同清单（需立即启动专项督办）",
        "",
        "| 合同编号 | 所属板块 | 相对方名称 | 签约额(万元) | 异常诊断与整改要求 |",
        "| :--- | :--- | :--- | ---: | :--- |",
    ]
    for _, r in high.iterrows():
        lines.append(f"| `{r['合同编号']}` | {r['所属板块']} | {r['相对方名称']} | {r['签约金额_万元']:,.0f} | {r['异常说明']} |")

    lines.extend([
        "",
        "## 二、黄色中风险续签预警清单（60 天内到期）",
        "",
        "| 合同编号 | 所属板块 | 相对方名称 | 签约额(万元) | 预警提示 |",
        "| :--- | :--- | :--- | ---: | :--- |",
    ])
    for _, r in med.iterrows():
        lines.append(f"| `{r['合同编号']}` | {r['所属板块']} | {r['相对方名称']} | {r['签约金额_万元']:,.0f} | {r['异常说明']} |")

    lines.extend([
        "",
        "## 三、集团化合规闭环机制建议",
        "1. **严禁“无合同履约”**：对已超期未签补充协议/续签合同的项目端，暂停下一期款项支付审批，要求业务部门 5 个工作日内走完续签与法务会签流程。",
        "2. **应收账款分级催收**：对逾期超过 30 天的租赁/商业联营欠款，由企管部联合财务部签发《履约催告函》，逾期超 60 天启动保证金扣划或法务介入。",
        "3. **归档完整性考核**：将阶段验收单、补充协议归档率纳入下属项目公司季度经营考核（KPI 权重 5%），确保审计可追溯。",
    ])

    with open(OUT_PATH, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    print(f"[AUDIT OK] High={len(high)}, Med={len(med)}, OK={len(ok)} -> {OUT_PATH}")

if __name__ == "__main__":
    main()
