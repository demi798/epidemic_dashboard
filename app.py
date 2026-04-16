# -*- coding: utf-8 -*-
"""
香港各区疫情数据大屏：Flask 提供页面与 JSON接口，前端 ECharts 展示。
数据来自同目录 Excel；接口可定时轮询，模拟实时监控。
"""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
from threading import Lock
from typing import Any

import pandas as pd
from flask import Flask, jsonify, render_template

# Excel 与脚本同目录
EXCEL_PATH = Path(__file__).resolve().parent / "香港各区疫情数据_20250322.xlsx"

_app = Flask(__name__)
_data_lock = Lock()
_df: pd.DataFrame | None = None


def _load_dataframe() -> pd.DataFrame:
    """从 Excel 加载并规范化日期列。"""
    df = pd.read_excel(EXCEL_PATH, engine="openpyxl")
    df["报告日期"] = pd.to_datetime(df["报告日期"])
    return df


def get_dataframe() -> pd.DataFrame:
    """懒加载并缓存全表（线程安全）。"""
    global _df
    with _data_lock:
        if _df is None:
            _df = _load_dataframe()
        return _df


def _int(x: Any) -> int:
    return int(x) if pd.notna(x) else 0


def _float(x: Any) -> float:
    return float(x) if pd.notna(x) else 0.0


def build_dashboard_payload(df: pd.DataFrame) -> dict[str, Any]:
    """组装大屏所需 JSON（最新一日汇总、时序、分区、风险占比）。"""
    latest_date = df["报告日期"].max()
    latest = df[df["报告日期"] == latest_date].copy()

    summary = {
        "报告日期": str(latest_date.date()),
        "新增确诊": _int(latest["新增确诊"].sum()),
        "现存确诊": _int(latest["现存确诊"].sum()),
        "累计确诊": _int(latest["累计确诊"].sum()),
        "新增康复": _int(latest["新增康复"].sum()),
        "累计康复": _int(latest["累计康复"].sum()),
        "新增死亡": _int(latest["新增死亡"].sum()),
        "累计死亡": _int(latest["累计死亡"].sum()),
    }

    # 按日汇总全港（各区相加）
    ts = (
        df.groupby("报告日期", as_index=False)
        .agg(
            新增确诊=("新增确诊", "sum"),
            现存确诊=("现存确诊", "sum"),
            累计确诊=("累计确诊", "sum"),
            累计死亡=("累计死亡", "sum"),
            累计康复=("累计康复", "sum"),
        )
        .sort_values("报告日期")
    )
    timeseries = []
    for _, row in ts.iterrows():
        d = row["报告日期"]
        timeseries.append(
            {
                "日期": str(d.date()) if hasattr(d, "date") else str(d)[:10],
                "新增确诊": _int(row["新增确诊"]),
                "现存确诊": _int(row["现存确诊"]),
                "累计确诊": _int(row["累计确诊"]),
                "累计死亡": _int(row["累计死亡"]),
                "累计康复": _int(row["累计康复"]),
            }
        )

    latest_sorted = latest.sort_values("新增确诊", ascending=False)
    districts = []
    for _, row in latest_sorted.iterrows():
        districts.append(
            {
                "地区名称": str(row["地区名称"]),
                "新增确诊": _int(row["新增确诊"]),
                "现存确诊": _int(row["现存确诊"]),
                "累计确诊": _int(row["累计确诊"]),
                "发病率(每10万人)": round(_float(row["发病率(每10万人)"]), 4),
                "风险等级": str(row["风险等级"]),
            }
        )

    risk_counts = latest["风险等级"].value_counts()
    risk_pie = [{"name": str(k), "value": _int(v)} for k, v in risk_counts.items()]

    # 风险预警看板：仅中、高风险区，等级优先，同等级按现存确诊降序
    risk_order = {"高风险": 0, "中风险": 1}
    risk_alerts: list[dict[str, Any]] = []
    for _, row in latest.iterrows():
        lvl = str(row["风险等级"])
        if lvl in risk_order:
            risk_alerts.append(
                {
                    "地区名称": str(row["地区名称"]),
                    "风险等级": lvl,
                    "新增确诊": _int(row["新增确诊"]),
                    "现存确诊": _int(row["现存确诊"]),
                    "累计确诊": _int(row["累计确诊"]),
                }
            )
    risk_alerts.sort(
        key=lambda x: (risk_order[x["风险等级"]], -x["现存确诊"])
    )

    # 区域分析图：近若干天「累计确诊」前 6 区的现存确诊走势
    unique_dates = sorted(df["报告日期"].unique())
    n_trend = min(24, len(unique_dates))
    recent_dates = unique_dates[-n_trend:]
    date_labels = [str(d.date()) for d in recent_dates]
    top6 = (
        latest.sort_values("累计确诊", ascending=False)
        .head(6)["地区名称"]
        .astype(str)
        .tolist()
    )
    trend_series: list[dict[str, Any]] = []
    for dname in top6:
        sub = df[(df["地区名称"] == dname) & (df["报告日期"].isin(recent_dates))]
        val_by_date = {
            row["报告日期"]: _int(row["现存确诊"]) for _, row in sub.iterrows()
        }
        vals = [val_by_date.get(dd, 0) for dd in recent_dates]
        trend_series.append({"地区名称": dname, "现存确诊": vals})

    district_trend = {"日期": date_labels, "series": trend_series}

    return {
        "meta": {
            "数据文件": EXCEL_PATH.name,
            "最新报告日期": str(latest_date.date()),
            "生成时间": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        },
        "summary": summary,
        "timeseries": timeseries,
        "districts": districts,
        "risk_pie": risk_pie,
        "district_trend": district_trend,
        "risk_alerts": risk_alerts,
    }


@_app.route("/")
def index():
    return render_template("dashboard.html")


@_app.route("/api/dashboard")
def api_dashboard():
    df = get_dataframe()
    payload = build_dashboard_payload(df)
    return jsonify(payload)


if __name__ == "__main__":
    # 开发调试：浏览器访问 http://127.0.0.1:5000
    _app.run(host="127.0.0.1", port=5000, debug=True)
