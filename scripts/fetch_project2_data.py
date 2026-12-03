import os
import requests
import pandas as pd

OUT_DIR = r"D:\Projects\国企经济分析\02_园区文旅经营分析与合同台账\data"
os.makedirs(OUT_DIR, exist_ok=True)

BENCHMARKS = [
    {"name": "电子城", "secucode": "600658.SH", "sector": "科技园区运营(北京国资)", "benchmark_for": "南中轴集团"},
    {"name": "张江高科", "secucode": "600895.SH", "sector": "科技园区运营(行业龙头)", "benchmark_for": "南中轴集团"},
    {"name": "中青旅", "secucode": "600138.SH", "sector": "景区与综合文旅(北京国资)", "benchmark_for": "丰台文旅集团"},
    {"name": "首旅酒店", "secucode": "600258.SH", "sector": "酒店与文旅住宿(北京国资)", "benchmark_for": "丰台文旅集团"},
    {"name": "宋城演艺", "secucode": "300144.SZ", "sector": "文旅演艺运营(高毛利标杆)", "benchmark_for": "丰台文旅集团"},
]

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
}

def fetch_quarterly_financials(secucode):
    url = "https://datacenter.eastmoney.com/securities/api/data/get"
    params = {
        "type": "RPT_F10_FINANCE_MAINFINADATA",
        "sty": "SECUCODE,SECURITY_NAME_ABBR,REPORT_DATE,REPORT_TYPE,TOTALOPERATEREVE,TOTALOPERATEREVETZ,PARENTNETPROFIT,PARENTNETPROFITTZ,XSMLL,XSJLL,ROEJQ,ZCFZL,JYXJLYYSR",
        "filter": f'(SECUCODE="{secucode}")',
        "p": "1",
        "ps": "16",
        "sr": "-1",
        "st": "REPORT_DATE",
    }
    r = requests.get(url, params=params, headers=HEADERS, timeout=15)
    rows = (r.json().get("result") or {}).get("data") or []
    out = []
    for row in rows:
        dt = str(row.get("REPORT_DATE", ""))[:10]
        if dt < "2023-01-01":
            continue
        out.append({
            "secucode": secucode,
            "report_date": dt,
            "report_type": row.get("REPORT_TYPE", ""),
            "cum_revenue_yi": round(row["TOTALOPERATEREVE"] / 1e8, 2) if row.get("TOTALOPERATEREVE") is not None else None,
            "revenue_yoy_pct": round(row["TOTALOPERATEREVETZ"], 2) if row.get("TOTALOPERATEREVETZ") is not None else None,
            "cum_net_profit_yi": round(row["PARENTNETPROFIT"] / 1e8, 2) if row.get("PARENTNETPROFIT") is not None else None,
            "net_profit_yoy_pct": round(row["PARENTNETPROFITTZ"], 2) if row.get("PARENTNETPROFITTZ") is not None else None,
            "gross_margin_pct": round(row["XSMLL"], 2) if row.get("XSMLL") is not None else None,
            "net_margin_pct": round(row["XSJLL"], 2) if row.get("XSJLL") is not None else None,
            "roe_pct": round(row["ROEJQ"], 2) if row.get("ROEJQ") is not None else None,
            "debt_ratio_pct": round(row["ZCFZL"], 2) if row.get("ZCFZL") is not None else None,
            "ocf_to_rev_pct": round(row["JYXJLYYSR"] * 100, 2) if row.get("JYXJLYYSR") is not None else None,
        })
    return out

def main():
    all_rows = []
    for b in BENCHMARKS:
        try:
            rows = fetch_quarterly_financials(b["secucode"])
            for r in rows:
                r["name"] = b["name"]
                r["sector"] = b["sector"]
                r["benchmark_for"] = b["benchmark_for"]
            all_rows.extend(rows)
            print(f"[OK] {b['name']}: {len(rows)} periods ({rows[0]['report_date']} .. {rows[-1]['report_date']})")
        except Exception as e:
            print(f"[ERR] {b['name']}: {e}")

    df = pd.DataFrame(all_rows)
    df.to_csv(os.path.join(OUT_DIR, "park_tourism_benchmarks_quarterly.csv"), index=False, encoding="utf-8-sig")
    print("Saved benchmark quarterly data:", len(df))

if __name__ == "__main__":
    main()
