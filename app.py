import json
import os
import random
import re
import sqlite3
import subprocess
import threading
import time
import traceback
import uuid
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from urllib.error import URLError
from urllib.request import Request, urlopen

import pandas as pd
from flask import Flask, jsonify, redirect, render_template, request
from jinja2 import FileSystemLoader
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from playwright.sync_api import TimeoutError as PlaywrightTimeoutError
from playwright.sync_api import sync_playwright
from werkzeug.utils import secure_filename


app = Flask(__name__)
BASE_DIR = Path(__file__).resolve().parent
app.jinja_loader = FileSystemLoader(str(BASE_DIR / "templates"))
APP_MODE = os.environ.get("APP_MODE", "full").strip().lower()
UPLOAD_DIR = BASE_DIR / "uploads"
UPLOAD_DIR.mkdir(exist_ok=True)
ECHOTIK_OUTPUT_DIR = BASE_DIR / "echotik_outputs"
ECHOTIK_OUTPUT_DIR.mkdir(exist_ok=True)
CODEX_TASK_DIR = BASE_DIR / "codex_tasks"
CODEX_TASK_DIR.mkdir(exist_ok=True)

# =========================
# 需要你按自己的电脑环境修改的配置
# =========================

# Chrome 用户数据根目录。通常是:
# C:\Users\你的用户名\AppData\Local\Google\Chrome\User Data
CHROME_USER_DATA_DIR = r"C:\Users\Mayn\AppData\Local\Google\Chrome\User Data"

# 新的自动化浏览器目录。首次点击“准备登录”会用这个目录打开 Chrome；
# 你手动登录 KYT-first 后关闭该 Chrome，之后“开始自动执行”会复用这里的登录状态。
AUTOMATION_USER_DATA_DIR = str(BASE_DIR / "automation_chrome_profile")

# KYT-first 所在的 Chrome Profile。你之前 Codex 检测到当前选中的是 Profile 7。
# 如果 KYT-first 不是 Profile 7，请改成对应 Profile，例如 "Default"、"Profile 6"。
CHROME_PROFILE_DIRECTORY = "Profile 7"

# Chrome 程序路径。如果你的 Chrome 安装在别的位置，请改这里。
CHROME_EXE_PATH = r"C:\Program Files\Google\Chrome\Application\chrome.exe"

# 默认不走远程调试端口，而是由 Playwright 直接启动真实 KYT-first Profile。
# 注意：启动前必须关闭所有普通 Chrome 进程，否则 Profile 会被占用。
USE_EXISTING_CHROME_CDP = False
CDP_URL = "http://127.0.0.1:9223"

# 当 9223 端口不可用时，自动尝试打开一个带调试端口的 KYT-first Chrome。
# 这里必须使用真实 KYT-first Profile，因为里面缓存了账号密码。
# 如果 KYT-first Profile 已被普通 Chrome 占用，请先关闭对应 Chrome 窗口再启动。
AUTO_START_DEBUG_CHROME = True

AUTOMATION_PROFILE_MESSAGE = (
    "当前使用新的自动化浏览器目录。首次使用请点击“打开自动化浏览器登录”，"
    "在弹出的 Chrome 中登录 KYT-first，登录完成后关闭该 Chrome，再点击“开始自动执行”。"
)

SEARCH_URL = (
    "https://affiliate.tiktokshopglobalselling.com/connection/creator"
    "?shop_region=US&shop_id=7495989516102044395"
)
ECHOTIK_PRODUCTS_URL = "https://echotik.live/products"

DEFAULT_TEST_EXCEL = (
    r"C:\Users\Mayn\Desktop\EchoTik达人数据_20260630"
    r"\EchoTik达人合并去重_剔除跟踪表_删除隐藏sheet后更新版.xlsx"
)

OUTPUT_HEADERS = [
    "采集时间",
    "达人名称",
    "状态",
    "错误信息",
    "达人评价",
    "GMV",
    "成交件数",
    "千次曝光成交金额/GPM",
    "客单价",
    "预计发布率",
    "视频GPM",
    "视频数",
    "平均视频播放量",
    "视频平均互动率",
    "按商品类目查看 GMV",
    "类目1名称",
    "类目1GMV占比",
    "类目2名称",
    "类目2GMV占比",
    "类目3名称",
    "类目3GMV占比",
    "类目4名称",
    "类目4GMV占比",
    "男粉丝比例",
    "女粉丝比例",
    "详情页URL",
]

FIELD_LABELS = {
    "达人评价": ["达人评价", "Creator rating", "Creator score", "Rating", "评价"],
    "GMV": ["GMV", "Gross merchandise value"],
    "成交件数": ["成交件数", "Items sold", "Units sold", "Sold items", "Orders"],
    "千次曝光成交金额/GPM": [
        "千次曝光成交金额",
        "GPM",
        "Gross merchandise per mille",
        "Revenue per mille",
    ],
    "客单价": ["客单价", "AOV", "Average order value"],
    "预计发布率": ["预计发布率", "Estimated post rate", "Post rate"],
    "视频GPM": ["视频GPM", "Video GPM"],
    "视频数": ["视频数", "Videos", "Video count"],
    "平均视频播放量": [
        "平均视频播放量",
        "Average video views",
        "Avg. video views",
    ],
    "视频平均互动率": [
        "视频平均互动率",
        "Average engagement rate",
        "Avg. engagement rate",
        "Engagement rate",
    ],
}



ANALYSIS_UPLOAD_DIR = BASE_DIR / "analysis_uploads"
ANALYSIS_UPLOAD_DIR.mkdir(exist_ok=True)
ANALYSIS_REPORT_DIR = BASE_DIR / "analysis_reports"
ANALYSIS_REPORT_DIR.mkdir(exist_ok=True)
ANALYSIS_REPORT_DB = BASE_DIR / "analysis_reports.sqlite3"
OLLAMA_DEFAULT_URL = "http://127.0.0.1:11434/api/generate"
OLLAMA_DEFAULT_MODEL = "qwen2.5:7b"
ADMIN_TOKEN = os.environ.get("ADMIN_TOKEN", "").strip()
ALLOW_ANALYSIS_WITHOUT_OLLAMA = os.environ.get("ALLOW_ANALYSIS_WITHOUT_OLLAMA", "1").strip().lower() in {"1", "true", "yes", "on"}


@app.before_request
def enforce_app_mode():
    path = request.path or "/"
    if APP_MODE == "analysis":
        allowed = (
            path == "/"
            or path.startswith("/analysis")
            or path.startswith("/api/reports")
            or path.startswith("/static/")
        )
        if path == "/":
            return redirect("/analysis")
        if not allowed:
            return jsonify({"ok": False, "message": "云端分析模式不开放本地采集助手功能。"}), 404
    elif APP_MODE == "collector":
        blocked = (
            path.startswith("/analysis")
            or path.startswith("/api/reports")
        )
        if blocked:
            return jsonify({"ok": False, "message": "本地采集助手模式不开放云端分析面板。"}), 404
    return None


def safe_float(value):
    try:
        if pd.isna(value):
            return None
        return float(value)
    except Exception:
        return None


def coerce_metric_number(value):
    if value is None:
        return None
    if isinstance(value, (int, float)) and not pd.isna(value):
        return float(value)
    text = str(value).strip()
    if not text:
        return None
    compact = (
        text.replace(",", "")
        .replace("，", "")
        .replace("$", "")
        .replace("￥", "")
        .replace("¥", "")
        .replace(" ", "")
    )
    match = re.search(r"-?\d+(?:\.\d+)?", compact)
    if not match:
        return None
    number = float(match.group(0))
    suffix = compact[match.end(): match.end() + 4]
    if re.search(r"亿|B|b", suffix):
        number *= 100000000
    elif re.search(r"百万|M|m", suffix):
        number *= 1000000
    elif re.search(r"万|W|w", suffix):
        number *= 10000
    elif re.search(r"千|K|k", suffix):
        number *= 1000
    return number


def metric_series(series):
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(series, errors="coerce")
    converted = series.map(coerce_metric_number)
    non_empty = series.dropna().astype(str).str.strip().ne("").sum()
    if non_empty == 0:
        return pd.to_numeric(converted, errors="coerce")
    usable = pd.Series(converted).notna().sum()
    if usable / max(non_empty, 1) >= 0.6:
        return pd.to_numeric(converted, errors="coerce")
    return None


def load_analysis_dataframe(path):
    suffix = path.suffix.lower()
    if suffix in {".xlsx", ".xls"}:
        return pd.read_excel(path, engine="openpyxl")
    if suffix == ".csv":
        for encoding in ("utf-8-sig", "utf-8", "gb18030"):
            try:
                return pd.read_csv(path, encoding=encoding)
            except UnicodeDecodeError:
                continue
        return pd.read_csv(path)
    raise ValueError("只支持 Excel 或 CSV 文件。")


def build_histogram(values, bins=8):
    clean = pd.Series(values).dropna()
    if clean.empty:
        return []
    min_value = float(clean.min())
    max_value = float(clean.max())
    if min_value == max_value:
        return [{"label": f"{min_value:g}", "value": int(clean.count())}]
    counts, edges = pd.cut(clean, bins=bins, retbins=True, include_lowest=True)
    grouped = counts.value_counts(sort=False)
    output = []
    for interval, count in grouped.items():
        output.append(
            {
                "label": f"{float(interval.left):g} - {float(interval.right):g}",
                "value": int(count),
            }
        )
    return output


def build_data_profile(df):
    row_count = int(len(df))
    column_count = int(len(df.columns))
    missing_cells = int(df.isna().sum().sum())
    total_cells = max(row_count * column_count, 1)
    duplicate_rows = int(df.duplicated().sum()) if row_count else 0

    columns = []
    numeric_columns = []
    categorical_columns = []
    for column in df.columns:
        series = df[column]
        non_null = int(series.notna().sum())
        missing = int(series.isna().sum())
        unique = int(series.nunique(dropna=True))
        numeric = metric_series(series)
        item = {
            "name": str(column),
            "dtype": str(series.dtype),
            "non_null": non_null,
            "missing": missing,
            "missing_pct": round(missing / max(row_count, 1) * 100, 2),
            "unique": unique,
        }
        if numeric is not None and numeric.notna().sum() > 0:
            clean = numeric.dropna()
            item["kind"] = "numeric"
            item["stats"] = {
                "min": safe_float(clean.min()),
                "max": safe_float(clean.max()),
                "mean": safe_float(clean.mean()),
                "median": safe_float(clean.median()),
                "sum": safe_float(clean.sum()),
            }
            numeric_columns.append((str(column), numeric))
        else:
            item["kind"] = "category"
            top_values = (
                series.dropna()
                .astype(str)
                .str.strip()
                .loc[lambda s: s != ""]
                .value_counts()
                .head(8)
            )
            item["top_values"] = [
                {"label": str(index), "value": int(value)}
                for index, value in top_values.items()
            ]
            categorical_columns.append((str(column), top_values))
        columns.append(item)

    charts = []
    missing_chart = [
        {"label": str(col), "value": int(df[col].isna().sum())}
        for col in df.columns
        if int(df[col].isna().sum()) > 0
    ]
    if missing_chart:
        charts.append(
            {
                "type": "bar",
                "title": "缺失值最多的字段",
                "subtitle": "按空值数量排序",
                "data": sorted(missing_chart, key=lambda x: x["value"], reverse=True)[:10],
            }
        )

    for column, numeric in numeric_columns[:4]:
        charts.append(
            {
                "type": "histogram",
                "title": f"{column} 分布",
                "subtitle": "自动分箱",
                "data": build_histogram(numeric),
            }
        )

    for column, top_values in categorical_columns[:4]:
        if not top_values.empty:
            charts.append(
                {
                    "type": "bar",
                    "title": f"{column} TOP 值",
                    "subtitle": "出现次数最多的取值",
                    "data": [
                        {"label": str(index), "value": int(value)}
                        for index, value in top_values.head(8).items()
                    ],
                }
            )

    preview = (
        df.head(20)
        .where(pd.notna(df.head(20)), "")
        .astype(str)
        .to_dict(orient="records")
    )

    video_dashboard = enhance_reference_dashboard(df, build_video_dashboard(df))
    video_dashboard = enhance_dark_dashboard(df, video_dashboard)

    return {
        "rows": row_count,
        "columns": column_count,
        "missing_cells": missing_cells,
        "missing_pct": round(missing_cells / total_cells * 100, 2),
        "duplicate_rows": duplicate_rows,
        "column_profiles": columns,
        "numeric_column_count": len(numeric_columns),
        "category_column_count": len(categorical_columns),
        "charts": charts,
        "preview": preview,
        "preview_columns": [str(col) for col in df.columns[:20]],
        "video_dashboard": video_dashboard,
    }



def find_column(df, names):
    lowered = {str(col).strip().lower(): col for col in df.columns}
    for name in names:
        key = name.strip().lower()
        if key in lowered:
            return lowered[key]
    for col in df.columns:
        col_text = str(col).strip().lower()
        if any(name.strip().lower() in col_text for name in names):
            return col
    return None


def numeric_col(df, column):
    if column is None or column not in df.columns:
        return pd.Series([0.0] * len(df), index=df.index)
    return pd.to_numeric(df[column].map(coerce_metric_number), errors="coerce").fillna(0.0)


def text_col(df, column):
    if column is None or column not in df.columns:
        return pd.Series([""] * len(df), index=df.index)
    return df[column].fillna("").astype(str)


def safe_ratio(numerator, denominator):
    numerator = float(numerator or 0)
    denominator = float(denominator or 0)
    if denominator == 0:
        return 0.0
    return numerator / denominator


def fmt_compact_number(value):
    value = float(value or 0)
    if abs(value) >= 100000000:
        return f"{value / 100000000:.2f}亿"
    if abs(value) >= 10000:
        return f"{value / 10000:.2f}万"
    if abs(value) >= 1000:
        return f"{value / 1000:.1f}K"
    if value.is_integer():
        return str(int(value))
    return f"{value:.2f}"


def records_from_frame(frame, columns):
    output = []
    for _, row in frame.iterrows():
        item = {}
        for key, column in columns.items():
            value = row.get(column, "")
            if pd.isna(value):
                value = ""
            if isinstance(value, (pd.Timestamp, datetime)):
                value = value.strftime("%Y-%m-%d")
            item[key] = value
        output.append(item)
    return output


def normalize_score(series):
    series = pd.to_numeric(series, errors="coerce").fillna(0.0)
    min_value = series.min()
    max_value = series.max()
    if max_value == min_value:
        return pd.Series([0.0] * len(series), index=series.index)
    return (series - min_value) / (max_value - min_value)


def build_video_dashboard(df):
    video_col = find_column(df, ["视频名称", "video title", "video name"])
    url_col = find_column(df, ["视频链接", "video link", "url"])
    date_col = find_column(df, ["视频发布日期", "发布日期", "publish date", "date"])
    creator_col = find_column(df, ["达人用户名", "达人", "creator", "username"])
    gmv_col = find_column(df, ["GMV"])
    affiliate_gmv_col = find_column(df, ["联盟带货视频 GMV", "带货视频 GMV"])
    order_col = find_column(df, ["联盟订单量", "订单量", "成交件数"])
    sold_col = find_column(df, ["联盟成交件数", "成交件数"])
    exposure_col = find_column(df, ["带货视频曝光次数", "曝光次数", "曝光"])
    ctr_col = find_column(df, ["联盟点击率", "点击率"])
    gpm_col = find_column(df, ["带货视频千次曝光成交金额", "GPM", "千次曝光"])
    avg_order_col = find_column(df, ["带货视频平均订单金额", "平均订单金额", "客单价"])
    commission_col = find_column(df, ["预计佣金", "佣金"])
    fixed_fee_col = find_column(df, ["预计固定费用", "固定费用"])
    refund_count_col = find_column(df, ["已退款的联盟商品数", "退款商品数"])
    refund_gmv_col = find_column(df, ["联盟已退款的 GMV", "退款 GMV"])
    comment_col = find_column(df, ["带货视频评论数", "评论数"])
    like_col = find_column(df, ["带货视频点赞数", "点赞数"])

    required = [date_col, creator_col, video_col]
    commerce = [gmv_col, affiliate_gmv_col, order_col, exposure_col]
    if not all(required) or sum(col is not None for col in commerce) < 2:
        return None

    work = df.copy()
    work["_date"] = pd.to_datetime(work[date_col], errors="coerce")
    work["_creator"] = text_col(work, creator_col)
    work["_video"] = text_col(work, video_col)
    work["_url"] = text_col(work, url_col)
    work["_gmv"] = numeric_col(work, gmv_col)
    work["_affiliate_gmv"] = numeric_col(work, affiliate_gmv_col)
    work["_orders"] = numeric_col(work, order_col)
    if work["_orders"].sum() == 0:
        work["_orders"] = numeric_col(work, sold_col)
    work["_sold"] = numeric_col(work, sold_col)
    work["_exposure"] = numeric_col(work, exposure_col)
    work["_gpm"] = numeric_col(work, gpm_col)
    work["_avg_order"] = numeric_col(work, avg_order_col)
    work["_commission"] = numeric_col(work, commission_col)
    work["_fixed_fee"] = numeric_col(work, fixed_fee_col)
    work["_refund_count"] = numeric_col(work, refund_count_col)
    work["_refund_gmv"] = numeric_col(work, refund_gmv_col)
    work["_comments"] = numeric_col(work, comment_col)
    work["_likes"] = numeric_col(work, like_col)
    work["_engagement"] = (work["_likes"] + work["_comments"]) / work["_exposure"].replace(0, pd.NA)
    work["_engagement"] = work["_engagement"].fillna(0.0)
    work["_conversion"] = work["_orders"] / work["_exposure"].replace(0, pd.NA)
    work["_conversion"] = work["_conversion"].fillna(0.0)
    work["_refund_rate"] = work["_refund_gmv"] / work["_gmv"].replace(0, pd.NA)
    work["_refund_rate"] = work["_refund_rate"].fillna(0.0)
    work["_month"] = work["_date"].dt.to_period("M").astype(str)
    work = work.loc[work["_date"].notna()].copy()
    if work.empty:
        return None

    max_date = work["_date"].max()
    min_date = work["_date"].min()
    current_start = max_date - pd.Timedelta(days=30)
    current = work.loc[work["_date"] >= current_start].copy()
    if current.empty:
        current = work.copy()

    timeline_group = work.groupby("_month", dropna=True)
    timeline = []
    for month, group in timeline_group:
        timeline.append(
            {
                "label": month,
                "value": round(float(group["_gmv"].sum()), 2),
                "secondary": int(len(group)),
                "orders": int(group["_orders"].sum()),
                "exposure": int(group["_exposure"].sum()),
            }
        )

    creator_group = work.groupby("_creator", dropna=True)
    creator = creator_group.agg(
        videos=("_video", "count"),
        gmv=("_gmv", "sum"),
        affiliate_gmv=("_affiliate_gmv", "sum"),
        orders=("_orders", "sum"),
        exposure=("_exposure", "sum"),
        gpm=("_gpm", "mean"),
        likes=("_likes", "sum"),
        comments=("_comments", "sum"),
        refund_gmv=("_refund_gmv", "sum"),
        latest_date=("_date", "max"),
    ).reset_index()
    creator["engagement"] = (creator["likes"] + creator["comments"]) / creator["exposure"].replace(0, pd.NA)
    creator["engagement"] = creator["engagement"].fillna(0.0)
    creator["conversion"] = creator["orders"] / creator["exposure"].replace(0, pd.NA)
    creator["conversion"] = creator["conversion"].fillna(0.0)
    creator["refund_rate"] = creator["refund_gmv"] / creator["gmv"].replace(0, pd.NA)
    creator["refund_rate"] = creator["refund_rate"].fillna(0.0)
    recency_days = (max_date - creator["latest_date"]).dt.days.fillna(999)
    creator["recency_score"] = 1 / (1 + recency_days)
    creator["opportunity_score"] = (
        normalize_score(creator["gmv"]) * 0.32
        + normalize_score(creator["orders"]) * 0.22
        + normalize_score(creator["gpm"]) * 0.18
        + normalize_score(creator["engagement"]) * 0.16
        + normalize_score(creator["recency_score"]) * 0.12
        - normalize_score(creator["refund_rate"]) * 0.18
    )
    creator["opportunity_score"] = (creator["opportunity_score"] * 100).round(1)

    top_creators = creator.sort_values(["gmv", "orders", "exposure"], ascending=False).head(10)
    opportunity = creator.sort_values("opportunity_score", ascending=False).head(12)
    high_exposure_low_conversion = creator.loc[
        (creator["exposure"] >= creator["exposure"].quantile(0.7))
        & (creator["conversion"] <= creator["conversion"].quantile(0.5))
    ].sort_values("exposure", ascending=False).head(8)
    high_engagement_low_gmv = creator.loc[
        (creator["engagement"] >= creator["engagement"].quantile(0.75))
        & (creator["gmv"] <= creator["gmv"].quantile(0.5))
    ].sort_values("engagement", ascending=False).head(8)

    top_videos = work.sort_values(["_gmv", "_orders", "_exposure"], ascending=False).head(10)
    recent_top_videos = current.sort_values(["_gmv", "_orders", "_exposure"], ascending=False).head(10)
    refund_risk = work.loc[(work["_refund_gmv"] > 0) | (work["_refund_count"] > 0)].sort_values(
        ["_refund_gmv", "_refund_count"], ascending=False
    ).head(8)

    total_gmv = float(work["_gmv"].sum())
    total_exposure = float(work["_exposure"].sum())
    total_orders = float(work["_orders"].sum())
    current_gmv = float(current["_gmv"].sum())
    current_orders = float(current["_orders"].sum())
    current_exposure = float(current["_exposure"].sum())
    past_gmv = float(work.loc[work["_date"] < current_start, "_gmv"].sum())

    def kpi(label, value, detail="", tone=""):
        return {"label": label, "value": value, "detail": detail, "tone": tone}

    dashboard = {
        "is_video_dashboard": True,
        "date_range": {
            "start": min_date.strftime("%Y-%m-%d"),
            "end": max_date.strftime("%Y-%m-%d"),
            "current_start": current_start.strftime("%Y-%m-%d"),
        },
        "columns": {
            "video": str(video_col),
            "creator": str(creator_col),
            "date": str(date_col),
        },
        "sections": [
            {
                "key": "past",
                "title": "过去：历史表现沉淀",
                "subtitle": "看哪些达人和视频已经证明过带货能力，以及历史产出集中在哪里。",
                "kpis": [
                    kpi("历史视频数", fmt_compact_number(len(work)), f"{work['_creator'].nunique()} 个达人"),
                    kpi("累计 GMV", fmt_compact_number(total_gmv), f"历史区间 {min_date:%Y-%m-%d} 至 {max_date:%Y-%m-%d}"),
                    kpi("累计订单", fmt_compact_number(total_orders), f"整体转化 {safe_ratio(total_orders, total_exposure) * 100:.2f}%"),
                    kpi("累计曝光", fmt_compact_number(total_exposure), "所有视频曝光合计"),
                ],
                "charts": [
                    {"title": "GMV 月度走势", "subtitle": "柱长为 GMV，右侧数字为视频数", "data": timeline[-12:], "value_label": "GMV"},
                    {
                        "title": "历史 TOP 达人",
                        "subtitle": "按累计 GMV 排序",
                        "data": [
                            {"label": row["_creator"], "value": round(float(row["gmv"]), 2), "secondary": int(row["videos"])}
                            for _, row in top_creators.iterrows()
                        ],
                        "value_label": "GMV",
                    },
                ],
                "tables": [
                    {
                        "title": "历史 TOP 视频",
                        "columns": ["视频", "达人", "发布日期", "GMV", "订单", "曝光", "GPM"],
                        "rows": [
                            [
                                row["_video"],
                                row["_creator"],
                                row["_date"].strftime("%Y-%m-%d"),
                                fmt_compact_number(row["_gmv"]),
                                fmt_compact_number(row["_orders"]),
                                fmt_compact_number(row["_exposure"]),
                                fmt_compact_number(row["_gpm"]),
                            ]
                            for _, row in top_videos.iterrows()
                        ],
                    }
                ],
            },
            {
                "key": "present",
                "title": "现在：当前效率体检",
                "subtitle": "以最近 30 天为当前窗口，检查当下内容质量、转化效率和退款风险。",
                "kpis": [
                    kpi("近 30 天 GMV", fmt_compact_number(current_gmv), f"占总 GMV {safe_ratio(current_gmv, total_gmv) * 100:.1f}%"),
                    kpi("近 30 天视频", fmt_compact_number(len(current)), f"{current['_creator'].nunique()} 个达人活跃"),
                    kpi("近 30 天订单", fmt_compact_number(current_orders), f"转化 {safe_ratio(current_orders, current_exposure) * 100:.2f}%"),
                    kpi("退款 GMV", fmt_compact_number(work["_refund_gmv"].sum()), f"退款率 {safe_ratio(work['_refund_gmv'].sum(), total_gmv) * 100:.2f}%", "warning"),
                ],
                "charts": [
                    {
                        "title": "近 30 天 TOP 视频",
                        "subtitle": "按 GMV 排序",
                        "data": [
                            {"label": row["_video"], "value": round(float(row["_gmv"]), 2), "secondary": row["_creator"]}
                            for _, row in recent_top_videos.iterrows()
                        ],
                        "value_label": "GMV",
                    },
                    {
                        "title": "退款风险视频",
                        "subtitle": "按退款 GMV 排序",
                        "data": [
                            {"label": row["_video"], "value": round(float(row["_refund_gmv"]), 2), "secondary": row["_creator"]}
                            for _, row in refund_risk.iterrows()
                        ],
                        "value_label": "退款 GMV",
                    },
                ],
                "tables": [
                    {
                        "title": "当前窗口 TOP 视频",
                        "columns": ["视频", "达人", "日期", "GMV", "订单", "曝光", "点赞", "评论"],
                        "rows": [
                            [
                                row["_video"],
                                row["_creator"],
                                row["_date"].strftime("%Y-%m-%d"),
                                fmt_compact_number(row["_gmv"]),
                                fmt_compact_number(row["_orders"]),
                                fmt_compact_number(row["_exposure"]),
                                fmt_compact_number(row["_likes"]),
                                fmt_compact_number(row["_comments"]),
                            ]
                            for _, row in recent_top_videos.iterrows()
                        ],
                    }
                ],
            },
            {
                "key": "future",
                "title": "未来：增长机会与跟进优先级",
                "subtitle": "综合 GMV、订单、GPM、互动、活跃时间和退款风险，给出下一步优先跟进方向。",
                "kpis": [
                    kpi("机会达人", fmt_compact_number(len(opportunity)), "按机会分排序"),
                    kpi("高曝光低转化", fmt_compact_number(len(high_exposure_low_conversion)), "适合优化选品/脚本"),
                    kpi("高互动待变现", fmt_compact_number(len(high_engagement_low_gmv)), "适合二次合作测试"),
                    kpi("近 30 天增量", fmt_compact_number(current_gmv - past_gmv), "当前窗口 GMV - 历史窗口 GMV", "accent"),
                ],
                "charts": [
                    {
                        "title": "未来优先跟进达人",
                        "subtitle": "机会分 = GMV、订单、GPM、互动、活跃度综合评分",
                        "data": [
                            {"label": row["_creator"], "value": float(row["opportunity_score"]), "secondary": f"GMV {fmt_compact_number(row['gmv'])}"}
                            for _, row in opportunity.iterrows()
                        ],
                        "value_label": "机会分",
                    },
                    {
                        "title": "高曝光低转化达人",
                        "subtitle": "有流量但成交效率偏低，优先检查商品匹配和转化链路",
                        "data": [
                            {"label": row["_creator"], "value": round(float(row["exposure"]), 2), "secondary": f"转化 {row['conversion'] * 100:.2f}%"}
                            for _, row in high_exposure_low_conversion.iterrows()
                        ],
                        "value_label": "曝光",
                    },
                ],
                "tables": [
                    {
                        "title": "未来优先达人清单",
                        "columns": ["达人", "机会分", "GMV", "订单", "曝光", "GPM", "互动率", "最近发布"],
                        "rows": [
                            [
                                row["_creator"],
                                f"{row['opportunity_score']:.1f}",
                                fmt_compact_number(row["gmv"]),
                                fmt_compact_number(row["orders"]),
                                fmt_compact_number(row["exposure"]),
                                fmt_compact_number(row["gpm"]),
                                f"{row['engagement'] * 100:.2f}%",
                                row["latest_date"].strftime("%Y-%m-%d"),
                            ]
                            for _, row in opportunity.iterrows()
                        ],
                    },
                    {
                        "title": "高互动待变现达人",
                        "columns": ["达人", "互动率", "GMV", "订单", "曝光", "视频数"],
                        "rows": [
                            [
                                row["_creator"],
                                f"{row['engagement'] * 100:.2f}%",
                                fmt_compact_number(row["gmv"]),
                                fmt_compact_number(row["orders"]),
                                fmt_compact_number(row["exposure"]),
                                fmt_compact_number(row["videos"]),
                            ]
                            for _, row in high_engagement_low_gmv.iterrows()
                        ],
                    },
                ],
            },
        ],
    }
    return dashboard



def enhance_reference_dashboard(df, dashboard):
    if not dashboard or not dashboard.get("is_video_dashboard"):
        return dashboard
    video_col = find_column(df, ["视频名称", "video title", "video name"])
    date_col = find_column(df, ["视频发布日期", "发布日期", "publish date", "date"])
    creator_col = find_column(df, ["达人用户名", "达人", "creator", "username"])
    gmv_col = find_column(df, ["GMV"])
    order_col = find_column(df, ["联盟订单量", "订单量", "成交件数"])
    exposure_col = find_column(df, ["带货视频曝光次数", "曝光次数", "播放", "曝光"])
    gpm_col = find_column(df, ["带货视频千次曝光成交金额", "GPM", "千次曝光"])
    avg_order_col = find_column(df, ["带货视频平均订单金额", "平均订单金额", "客单价"])
    refund_gmv_col = find_column(df, ["联盟已退款的 GMV", "退款 GMV"])
    comment_col = find_column(df, ["带货视频评论数", "评论数"])
    like_col = find_column(df, ["带货视频点赞数", "点赞数"])
    if not all([video_col, date_col, creator_col]):
        return dashboard
    work = df.copy()
    work["_date"] = pd.to_datetime(work[date_col], errors="coerce")
    work = work.loc[work["_date"].notna()].copy()
    if work.empty:
        return dashboard
    work["_video"] = text_col(work, video_col).replace("", "未命名视频")
    work["_creator"] = text_col(work, creator_col).replace("", "未知达人")
    work["_gmv"] = numeric_col(work, gmv_col)
    work["_orders"] = numeric_col(work, order_col)
    work["_exposure"] = numeric_col(work, exposure_col)
    work["_gpm"] = numeric_col(work, gpm_col)
    work["_avg_order"] = numeric_col(work, avg_order_col)
    work["_refund_gmv"] = numeric_col(work, refund_gmv_col)
    work["_comments"] = numeric_col(work, comment_col)
    work["_likes"] = numeric_col(work, like_col)
    work["_month"] = work["_date"].dt.to_period("M").astype(str)
    work["_engagement"] = ((work["_likes"] + work["_comments"]) / work["_exposure"].replace(0, pd.NA)).fillna(0.0)
    min_date, max_date = work["_date"].min(), work["_date"].max()
    total_videos = int(len(work)); creators = int(work["_creator"].nunique())
    total_gmv = float(work["_gmv"].sum()); total_orders = float(work["_orders"].sum()); total_exposure = float(work["_exposure"].sum())
    shoppable = work.loc[(work["_orders"] > 0) | (work["_gmv"] > 0)]
    avg_eng = safe_ratio(work["_likes"].sum() + work["_comments"].sum(), total_exposure)
    gpm_pos = work.loc[work["_gpm"] > 0, "_gpm"]
    gpm_threshold = float(gpm_pos.quantile(.75)) if not gpm_pos.empty else 0
    high_gpm_rate = safe_ratio(int((work["_gpm"] >= gpm_threshold).sum()) if gpm_threshold else 0, total_videos)
    refund_rate = safe_ratio(work["_refund_gmv"].sum(), total_gmv)
    def compact(x): return fmt_compact_number(x)
    def pct(x): return f"{float(x or 0)*100:.1f}%"
    def money(x): return f"${compact(x)}"
    def theme(title):
        t = str(title).lower()
        rules = [("家居/家电", "home kitchen clean fan lamp organizer shelf washer vacuum bathroom bed pillow light mop storage bidet"), ("亲子/儿童", "kid kids baby toy child mom mother family toddler"), ("美妆个护", "beauty makeup skin hair perfume nail lash facial serum cream"), ("食品饮品", "food drink coffee tea matcha snack water bottle cup protein slush juice"), ("户外/运动", "outdoor pool patio garden camping fitness sport beach backyard"), ("服饰配件", "fashion clothes dress shoe bag hat jewelry outfit")]
        for name, words in rules:
            if any(w in t for w in words.split()): return name
        return "其他类目"
    work["_theme"] = work["_video"].map(theme)
    themes = work.groupby("_theme").agg(videos=("_video","count"), orders=("_orders","sum"), gmv=("_gmv","sum")).reset_index().sort_values(["orders","gmv","videos"], ascending=False)
    dist = [{"label": r["_theme"], "value": int(r["orders"] if r["orders"] > 0 else r["videos"]), "total": int(r["videos"])} for _, r in themes.iterrows()]
    reps = []
    for th in themes["_theme"].head(6):
        sub = work.loc[work["_theme"] == th].sort_values(["_gmv","_orders","_exposure"], ascending=False).head(3)
        reps.append({"theme": th, "items": [str(v)[:70] for v in sub["_video"].tolist()]})
    weekday = ["周一","周二","周三","周四","周五","周六","周日"]
    wc = work["_date"].dt.weekday.value_counts().sort_index()
    publish = [{"label": weekday[i], "value": int(wc.get(i,0))} for i in range(7)]
    month = work.groupby("_month").agg(videos=("_video","count"), gmv=("_gmv","sum"), exposure=("_exposure","sum"), orders=("_orders","sum")).reset_index().tail(10)
    month["avg_exposure"] = (month["exposure"] / month["videos"].replace(0, pd.NA)).fillna(0)
    trend = [{"label": r["_month"], "gmv": round(float(r["gmv"]),2), "avg_exposure": round(float(r["avg_exposure"]),2), "videos": int(r["videos"])} for _, r in month.iterrows()]
    creators_df = work.groupby("_creator").agg(videos=("_video","count"), gmv=("_gmv","sum"), orders=("_orders","sum"), exposure=("_exposure","sum"), gpm=("_gpm","mean"), likes=("_likes","sum"), comments=("_comments","sum"), latest=("_date","max")).reset_index()
    creators_df["eng"] = ((creators_df["likes"]+creators_df["comments"]) / creators_df["exposure"].replace(0,pd.NA)).fillna(0)
    creators_df["score"] = (normalize_score(creators_df["gmv"])*45 + normalize_score(creators_df["orders"])*25 + normalize_score(creators_df["gpm"])*15 + normalize_score(creators_df["eng"])*15).round(1)
    opp = creators_df.sort_values("score", ascending=False).head(8)
    topv = work.sort_values(["_gmv","_orders","_exposure"], ascending=False).head(8)
    score = round(max(1, min(10, 5.8 + safe_ratio(len(shoppable), total_videos)*2.3 + high_gpm_rate*.9 + avg_eng*10 - refund_rate*1.5)), 1)
    dashboard["reference"] = {
        "title":"TikTok 达人视频带货数据分析总览", "page":"P1 / 1", "account":"多达人视频池", "sample":f"{total_videos}条视频", "period":f"{min_date:%Y-%m-%d} 至 {max_date:%Y-%m-%d}",
        "note":"每行样本代表1条视频；类目基于标题关键词推断，播放、GMV、出单、互动与退款指标来自上传表格。",
        "kpis":[{"i":"DR","l":"达人数","v":compact(creators),"n":"唯一达人"},{"i":"VD","l":"总视频数","v":compact(total_videos),"n":"样本行数"},{"i":"PV","l":"总播放量","v":compact(total_exposure),"n":"曝光汇总"},{"i":"SO","l":"出单视频数","v":compact(len(shoppable)),"n":"GMV或订单>0"},{"i":"%","l":"出单率","v":pct(safe_ratio(len(shoppable), total_videos)),"n":"出单视频/总视频"},{"i":"ER","l":"平均互动率","v":pct(avg_eng),"n":"赞评/曝光"},{"i":"UP","l":"高GPM占比","v":pct(high_gpm_rate),"n":f"GPM≥{compact(gpm_threshold)}"},{"i":"GM","l":"累计GMV","v":money(total_gmv),"n":f"订单{compact(total_orders)}"},{"i":"RF","l":"退款率","v":pct(refund_rate),"n":f"退款GMV {money(work['_refund_gmv'].sum())}"},{"i":"CT","l":"核心类目","v":dist[0]['label'] if dist else '未识别',"n":"标题关键词推断"}],
        "premium":[{"l":"单价 > 50美元","v":f"出单{int((work['_avg_order']>50).sum())}条"},{"l":"单价 > 100美元","v":f"出单{int((work['_avg_order']>100).sum())}条"},{"l":"单价 > 200美元","v":f"出单{int((work['_avg_order']>200).sum())}条"}],
        "category":{"total":int(len(shoppable)),"dist":dist,"reps":reps}, "publish":{"bars":publish,"facts":[f"发布最多：{max(publish, key=lambda x:x['value'])['label']}",f"覆盖周期：{(max_date-min_date).days+1}天",f"平均每周发布：{total_videos/max(((max_date-min_date).days+1)/7,1):.1f}条"],"conclusion":"建议将高GMV视频主题与高频发布时间组合复测，观察GMV与互动的同步变化。"},
        "trend":{"series":trend,"points":[f"累计GMV约 {money(total_gmv)}，订单 {compact(total_orders)}。", f"平均播放约 {compact(safe_ratio(total_exposure,total_videos))}/条。", f"出单率 {pct(safe_ratio(len(shoppable), total_videos))}，可作为合作转化基线。"]},
        "fit":[{"t":"内容风格","b":"以生活场景、产品演示和实用型内容为主。"},{"t":"受众推断","b":"偏家庭消费、功能型产品购买决策人群。"},{"t":"带货适配","b":f"出单率 {pct(safe_ratio(len(shoppable), total_videos))}，适合继续测试强演示产品。"},{"t":"高客单经验","b":f"已出现 {int((work['_avg_order']>100).sum())} 条客单价超过100美元的视频。"},{"t":"信任基础","b":f"退款率 {pct(refund_rate)}，可作为合作风险参考。"}],
        "advice":["优先跟进机会分最高的达人，先投放相近使用场景产品。","对高曝光低转化内容，优先优化商品卖点顺序和评论区承接。","对高互动低GMV达人，用低门槛样品做二次测试。","保留核心类目方向，同时扩展家庭/生活方式场景。"], "score":score,
        "opportunity":[{"c":r["_creator"],"s":float(r["score"]),"g":money(r["gmv"]),"e":compact(r["exposure"])} for _,r in opp.iterrows()],
        "top_videos":[{"v":r["_video"],"c":r["_creator"],"g":money(r["_gmv"]),"e":compact(r["_exposure"])} for _,r in topv.iterrows()], "next":"下一页可继续展示：优质视频、爆款视频与高客单价视频明细。"
    }
    return dashboard


def extract_video_tags(title):
    tags = re.findall(r"#[^\s#，,。；;:：!！?？)）(（\]\[]+", str(title or ""))
    return [tag[:40] for tag in tags if len(tag) > 1]


def money_short(value):
    return f"${fmt_compact_number(value)}"


def pct_short(value):
    return f"{float(value or 0) * 100:.2f}%"


def enhance_dark_dashboard(df, dashboard):
    if not dashboard or not dashboard.get("is_video_dashboard"):
        return dashboard

    video_col = find_column(df, ["视频名称", "video title", "video name"])
    date_col = find_column(df, ["视频发布日期", "发布日期", "publish date", "date"])
    creator_col = find_column(df, ["达人用户名", "达人", "creator", "username"])
    gmv_col = find_column(df, ["GMV"])
    order_col = find_column(df, ["联盟订单量", "订单量", "成交件数", "orders"])
    sold_col = find_column(df, ["联盟成交件数", "成交件数", "sold"])
    exposure_col = find_column(df, ["带货视频曝光次数", "曝光次数", "曝光", "views"])
    ctr_col = find_column(df, ["联盟点击率", "点击率", "ctr"])
    commission_col = find_column(df, ["预计佣金", "佣金"])
    refund_gmv_col = find_column(df, ["联盟已退款的 GMV", "已退款 GMV", "退款 GMV"])

    if not all([video_col, date_col, creator_col]):
        return dashboard

    work = df.copy()
    work["_date"] = pd.to_datetime(work[date_col], errors="coerce")
    work = work.loc[work["_date"].notna()].copy()
    if work.empty:
        return dashboard

    work["_video"] = text_col(work, video_col).replace("", "未命名视频")
    work["_creator"] = text_col(work, creator_col).replace("", "未知达人")
    work["_gmv"] = numeric_col(work, gmv_col)
    work["_orders"] = numeric_col(work, order_col)
    if work["_orders"].sum() == 0:
        work["_orders"] = numeric_col(work, sold_col)
    work["_exposure"] = numeric_col(work, exposure_col)
    ctr_raw = numeric_col(work, ctr_col)
    work["_ctr"] = ctr_raw.where(ctr_raw <= 1, ctr_raw / 100).clip(lower=0, upper=1)
    work["_clicks"] = work["_exposure"] * work["_ctr"]
    if work["_clicks"].sum() == 0 and work["_orders"].sum() > 0:
        work["_clicks"] = work["_orders"] / 0.006
        work["_ctr"] = (work["_clicks"] / work["_exposure"].replace(0, pd.NA)).fillna(0).clip(0, 1)
    work["_commission"] = numeric_col(work, commission_col)
    work["_refund_gmv"] = numeric_col(work, refund_gmv_col)

    total_videos = int(len(work))
    total_creators = int(work["_creator"].nunique())
    min_date = work["_date"].min()
    max_date = work["_date"].max()
    total_gmv = float(work["_gmv"].sum())
    total_orders = float(work["_orders"].sum())
    total_exposure = float(work["_exposure"].sum())
    total_clicks = float(work["_clicks"].sum())
    total_commission = float(work["_commission"].sum())
    total_refund_gmv = float(work["_refund_gmv"].sum())
    ctr = safe_ratio(total_clicks, total_exposure)
    click_to_order = safe_ratio(total_orders, total_clicks)
    aov = safe_ratio(total_gmv, total_orders)
    exposure_gmv = safe_ratio(total_gmv * 1000, total_exposure)
    refund_rate = safe_ratio(total_refund_gmv, total_gmv)

    current_start = max_date - pd.Timedelta(days=6)
    previous_start = current_start - pd.Timedelta(days=7)
    current_week = work.loc[(work["_date"] >= current_start) & (work["_date"] <= max_date)]
    previous_week = work.loc[(work["_date"] >= previous_start) & (work["_date"] < current_start)]

    def window_metrics(frame):
        exposure = float(frame["_exposure"].sum())
        clicks = float(frame["_clicks"].sum())
        return {
            "gmv": float(frame["_gmv"].sum()),
            "orders": float(frame["_orders"].sum()),
            "exposure": exposure,
            "commission": float(frame["_commission"].sum()),
            "ctr": safe_ratio(clicks, exposure),
            "refund_gmv": float(frame["_refund_gmv"].sum()),
        }

    current_metrics = window_metrics(current_week)
    previous_metrics = window_metrics(previous_week)

    def delta_for(metric_key):
        current_value = float(current_metrics.get(metric_key, 0) or 0)
        previous_value = float(previous_metrics.get(metric_key, 0) or 0)
        if previous_value == 0:
            change = 0.0 if current_value == 0 else 1.0
        else:
            change = (current_value - previous_value) / abs(previous_value)
        if change > 0.001:
            tone = "up"
        elif change < -0.001:
            tone = "down"
        else:
            tone = "flat"
        return {"label": f"{change * 100:+.1f}%", "tone": tone}

    compare_label = f"较上周（{previous_start:%m-%d} 至 {(current_start - pd.Timedelta(days=1)):%m-%d}）"

    top_videos_df = work.sort_values(["_gmv", "_orders", "_exposure"], ascending=False).head(10)
    top_videos = [
        {
            "name": str(row["_video"])[:88],
            "creator": str(row["_creator"]),
            "gmv": round(float(row["_gmv"]), 2),
            "gmv_label": money_short(row["_gmv"]),
            "orders": int(row["_orders"]),
            "exposure": int(row["_exposure"]),
            "exposure_label": fmt_compact_number(row["_exposure"]),
            "ctr": pct_short(row["_ctr"]),
        }
        for _, row in top_videos_df.iterrows()
    ]

    creators_df = work.groupby("_creator").agg(
        videos=("_video", "count"),
        gmv=("_gmv", "sum"),
        orders=("_orders", "sum"),
        exposure=("_exposure", "sum"),
        clicks=("_clicks", "sum"),
    ).reset_index()
    top_creators_df = creators_df.sort_values(["gmv", "orders", "exposure"], ascending=False).head(10)
    top_creators = [
        {
            "creator": str(row["_creator"]),
            "gmv": round(float(row["gmv"]), 2),
            "gmv_label": money_short(row["gmv"]),
            "share": pct_short(safe_ratio(row["gmv"], total_gmv)),
        }
        for _, row in top_creators_df.iterrows()
    ]

    tag_counts = {}
    for title in work["_video"]:
        for tag in extract_video_tags(title):
            tag_counts[tag] = tag_counts.get(tag, 0) + 1
    if not tag_counts:
        for item in (dashboard.get("reference") or {}).get("category", {}).get("dist", []):
            tag_counts[item.get("label", "未识别标签")] = int(item.get("total", item.get("value", 0)) or 0)
    tags = [
        {"tag": tag, "count": int(count)}
        for tag, count in sorted(tag_counts.items(), key=lambda item: item[1], reverse=True)[:10]
    ]

    detail_rows = [
        {
            "rank": index + 1,
            "creator": item["creator"],
            "gmv": item["gmv_label"],
            "orders": item["orders"],
            "exposure": item["exposure_label"],
            "ctr": item["ctr"],
            "title": item["name"],
        }
        for index, item in enumerate(top_videos[:8])
    ]

    top1_share = safe_ratio(top_creators_df["gmv"].head(1).sum(), total_gmv)
    top3_share = safe_ratio(top_creators_df["gmv"].head(3).sum(), total_gmv)
    top_tag_text = "、".join([tag["tag"] for tag in tags[:3]]) or "暂无明显标签"
    insights = [
        f"GMV 集中度高：TOP1 达人贡献约 {top1_share * 100:.1f}% GMV，TOP3 达人贡献约 {top3_share * 100:.1f}%。",
        f"标签集中明显：{top_tag_text} 是当前样本中出现最频繁的内容标签。",
        f"转化漏斗显示：曝光 {fmt_compact_number(total_exposure)} → 点击 {fmt_compact_number(total_clicks)} → 订单 {fmt_compact_number(total_orders)}，点击到下单转化率约 {click_to_order * 100:.2f}%。",
        "优化方向：优先复盘高 GMV 视频的前 3 秒卖点、封面标题与评论区 CTA。"
    ]

    history_name = f"{min_date:%Y-%m-%d} 至 {max_date:%Y-%m-%d} 视频数据报告"
    dark_report = {
        "history_name": history_name,
        "compare_label": compare_label,
        "title": "达人视频数据可视化报告",
        "subtitle": f"数据行数 {total_videos} 条｜达人 {total_creators} 位｜视频发布时间 {min_date:%Y-%m-%d} 至 {max_date:%Y-%m-%d}",
        "pill": "TikTok Shop 达人带货",
        "kpis": [
            {"label": "总 GMV", "value": money_short(total_gmv), "note": "核心成交规模", "delta": delta_for("gmv"), "compare": compare_label},
            {"label": "联盟订单量", "value": fmt_compact_number(total_orders), "note": f"客单价 {money_short(aov)}", "delta": delta_for("orders"), "compare": compare_label},
            {"label": "曝光次数", "value": fmt_compact_number(total_exposure), "note": f"千次曝光 GMV {money_short(exposure_gmv)}", "delta": delta_for("exposure"), "compare": compare_label},
            {"label": "预计佣金", "value": money_short(total_commission), "note": f"佣金占 GMV {safe_ratio(total_commission, total_gmv) * 100:.1f}%", "delta": delta_for("commission"), "compare": compare_label},
            {"label": "加权点击率", "value": pct_short(ctr), "note": "按曝光加权", "delta": delta_for("ctr"), "compare": compare_label},
            {"label": "退款 GMV", "value": money_short(total_refund_gmv), "note": f"退款率 {refund_rate * 100:.1f}%", "delta": delta_for("refund_gmv"), "compare": compare_label},
        ],
        "insights": insights,
        "top_videos": top_videos,
        "top_creators": top_creators,
        "funnel": {
            "exposure": int(total_exposure),
            "exposure_label": fmt_compact_number(total_exposure),
            "clicks": int(total_clicks),
            "clicks_label": fmt_compact_number(total_clicks),
            "orders": int(total_orders),
            "orders_label": fmt_compact_number(total_orders),
            "gmv": round(total_gmv, 2),
            "gmv_label": money_short(total_gmv),
            "ctr": pct_short(ctr),
            "click_to_order": pct_short(click_to_order),
            "aov": money_short(aov),
        },
        "tags": tags,
        "detail_rows": detail_rows,
        "advice": "运营建议：优先复盘 TOP 视频脚本结构与前 3 秒钩子；对高曝光低成交视频做商品卖点、封面标题、评论区 CTA 的 AB 测试；优先测试高频标签组合，并加大头部达人复投，同时拓展相似人群达人。",
    }
    dashboard["dark_report"] = dark_report
    return dashboard


def compact_profile_for_llm(profile):
    columns = []
    for item in profile["column_profiles"][:30]:
        brief = {
            "name": item["name"],
            "kind": item["kind"],
            "missing_pct": item["missing_pct"],
            "unique": item["unique"],
        }
        if item["kind"] == "numeric":
            brief["stats"] = item.get("stats", {})
        else:
            brief["top_values"] = item.get("top_values", [])[:5]
        columns.append(brief)
    return {
        "rows": profile["rows"],
        "columns": profile["columns"],
        "missing_pct": profile["missing_pct"],
        "duplicate_rows": profile["duplicate_rows"],
        "numeric_column_count": profile["numeric_column_count"],
        "category_column_count": profile["category_column_count"],
        "video_dashboard": profile.get("video_dashboard"),
        "columns_detail": columns,
    }



def normalize_analysis_response(value):
    if not isinstance(value, dict):
        value = {}
    defaults = {
        "dashboard_title": "达人视频过去、现在、未来分析",
        "summary": "已完成数据读取、结构化统计和本地模型分析。",
        "key_findings": [],
        "data_quality": [],
        "recommended_actions": [],
        "chart_notes": [],
    }
    normalized = {}
    for key, default in defaults.items():
        item = value.get(key)
        if key == "dashboard_title" and not item:
            item = default
        elif key == "summary" and not item:
            item = default
        elif isinstance(default, list):
            item = item if isinstance(item, list) else []
        normalized[key] = item
    return normalized


def call_ollama_analysis(profile, model, endpoint, focus):
    prompt = f"""你是一个数据分析助手。请基于下面的数据概况做初步分析，输出严格 JSON，不要 Markdown。

输出格式：
{{
  "dashboard_title": "简短标题，不能为空，必须是字符串",
  "summary": "3-5句话概括数据情况",
  "key_findings": ["发现1", "发现2", "发现3"],
  "data_quality": ["质量问题1", "质量问题2"],
  "recommended_actions": ["建议1", "建议2", "建议3"],
  "chart_notes": ["图表解读1", "图表解读2"]
}}

用户关注点：{focus or "请重点从过去、现在、未来三个维度分析达人视频表现，给出优先跟进达人、内容优化方向和风险提醒。"}
数据概况：
{json.dumps(compact_profile_for_llm(profile), ensure_ascii=False)}
"""
    payload = {
        "model": model or OLLAMA_DEFAULT_MODEL,
        "prompt": prompt,
        "stream": False,
        "format": "json",
        "options": {"temperature": 0.2},
    }
    request_data = json.dumps(payload).encode("utf-8")
    req = Request(
        endpoint or OLLAMA_DEFAULT_URL,
        data=request_data,
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    with urlopen(req, timeout=180) as response:
        raw = response.read().decode("utf-8", errors="replace")
    data = json.loads(raw)
    text = data.get("response", "").strip()
    try:
        return normalize_analysis_response(json.loads(text))
    except Exception:
        return normalize_analysis_response({
            "dashboard_title": "数据初步分析",
            "summary": text or "本地模型没有返回可解析内容。",
            "key_findings": [],
            "data_quality": [],
            "recommended_actions": [],
            "chart_notes": [],
        })


jobs = {}
jobs_lock = threading.Lock()


def default_output_path():
    desktop = Path.home() / "Desktop"
    name = f"TikTok达人数据采集结果_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    return str(desktop / name)


def default_echotik_output_dir():
    desktop = Path.home() / "Desktop"
    return str(desktop / f"EchoTik达人数据_{datetime.now().strftime('%Y%m%d_%H%M%S')}")


def create_job():
    job_id = uuid.uuid4().hex
    with jobs_lock:
        jobs[job_id] = {
            "logs": [],
            "status": "running",
            "output_path": None,
            "created_at": datetime.now().isoformat(timespec="seconds"),
        }
    return job_id


def log(job_id, message):
    line = f"[{datetime.now().strftime('%H:%M:%S')}] {message}"
    print(line, flush=True)
    with jobs_lock:
        if job_id in jobs:
            jobs[job_id]["logs"].append(line)


def set_job_status(job_id, status, output_path=None):
    with jobs_lock:
        if job_id in jobs:
            jobs[job_id]["status"] = status
            if output_path:
                jobs[job_id]["output_path"] = output_path


def normalize_output_path(raw_path):
    if raw_path and raw_path.strip():
        output_path = Path(raw_path.strip().strip('"'))
        if output_path.suffix.lower() != ".xlsx":
            output_path = output_path / f"TikTok达人数据采集结果_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    else:
        output_path = Path(default_output_path())
    output_path.parent.mkdir(parents=True, exist_ok=True)
    return output_path


def read_creator_names(excel_path):
    df = pd.read_excel(excel_path, engine="openpyxl")
    candidate_columns = [
        "达人名称",
        "达人ID",
        "达人名",
        "达人",
        "unique_id",
        "creator_id",
        "creator_name",
        "Creator Name",
        "name",
    ]

    selected_column = None
    for column in candidate_columns:
        if column in df.columns:
            selected_column = column
            break

    if selected_column is None:
        selected_column = df.columns[0]

    names = (
        df[selected_column]
        .dropna()
        .astype(str)
        .map(lambda x: x.strip())
        .loc[lambda s: s != ""]
        .drop_duplicates()
        .tolist()
    )
    return names, selected_column


def ensure_output_workbook(path):
    if path.exists():
        wb = load_workbook(path)
        ws = wb.active
        existing_headers = [cell.value for cell in ws[1]]
        if existing_headers != OUTPUT_HEADERS:
            ws.append([])
            ws.append(["以下为新采集任务字段"])
            ws.append(OUTPUT_HEADERS)
        wb.save(path)
        return

    wb = Workbook()
    ws = wb.active
    ws.title = "达人数据"
    ws.append(OUTPUT_HEADERS)
    wb.save(path)


def append_result(path, data):
    ensure_output_workbook(path)
    wb = load_workbook(path)
    ws = wb.active
    ws.append([data.get(header, "") for header in OUTPUT_HEADERS])
    wb.save(path)




FILTER_RULE_SPECS = [
    {"form": "min_creator_rating", "label": "达人评价", "column": "达人评价", "mode": "min"},
    {"form": "min_gmv", "label": "GMV", "column": "GMV", "mode": "min"},
    {"form": "min_sold_items", "label": "成交件数", "column": "成交件数", "mode": "min"},
    {"form": "min_gpm", "label": "GPM", "column": "千次曝光成交金额/GPM", "mode": "min"},
    {"form": "min_aov", "label": "客单价", "column": "客单价", "mode": "min"},
    {"form": "min_post_rate", "label": "预计发布率", "column": "预计发布率", "mode": "min"},
    {"form": "min_video_gpm", "label": "视频GPM", "column": "视频GPM", "mode": "min"},
    {"form": "min_video_count", "label": "视频数", "column": "视频数", "mode": "min"},
    {"form": "max_video_count", "label": "视频数", "column": "视频数", "mode": "max"},
    {"form": "min_avg_video_views", "label": "平均视频播放量", "column": "平均视频播放量", "mode": "min"},
    {"form": "min_engagement_rate", "label": "视频平均互动率", "column": "视频平均互动率", "mode": "min"},
    {"form": "min_male_ratio", "label": "男粉丝比例", "column": "男粉丝比例", "mode": "min"},
    {"form": "max_male_ratio", "label": "男粉丝比例", "column": "男粉丝比例", "mode": "max"},
    {"form": "min_female_ratio", "label": "女粉丝比例", "column": "女粉丝比例", "mode": "min"},
    {"form": "max_female_ratio", "label": "女粉丝比例", "column": "女粉丝比例", "mode": "max"},
]


def parse_metric_number(value):
    if value is None:
        return None
    text = clean_value(value)
    if not text:
        return None
    compact = (
        text.replace(",", "")
        .replace("，", "")
        .replace("$", "")
        .replace("￥", "")
        .replace("¥", "")
        .replace(" ", "")
    )
    match = re.search(r"-?\d+(?:\.\d+)?", compact)
    if not match:
        return None
    number = float(match.group(0))
    tail = compact[match.end(): match.end() + 3]
    if re.search(r"亿|B|b", tail):
        number *= 100000000
    elif re.search(r"百万|M|m", tail):
        number *= 1000000
    elif re.search(r"万|W|w", tail):
        number *= 10000
    elif re.search(r"千|K|k", tail):
        number *= 1000
    return number


def format_metric_number(value):
    if value is None:
        return ""
    if float(value).is_integer():
        return str(int(value))
    return f"{value:g}"


def parse_filter_rules(form):
    if form.get("enable_filters") != "on":
        return []

    rules = []
    for spec in FILTER_RULE_SPECS:
        raw_value = form.get(spec["form"], "").strip()
        if not raw_value:
            continue
        threshold = parse_metric_number(raw_value)
        if threshold is None:
            raise ValueError(f"筛查指标无法识别：{spec['label']} = {raw_value}")
        rule = dict(spec)
        rule["threshold"] = threshold
        rule["raw"] = raw_value
        rules.append(rule)
    return rules


def describe_filter_rules(rules):
    if not rules:
        return "未填写具体门槛"
    labels = []
    for rule in rules:
        op = ">=" if rule["mode"] == "min" else "<="
        labels.append(f"{rule['label']} {op} {rule['raw']}")
    return "；".join(labels)


def creator_passes_filters(data, rules):
    if not rules:
        return True, ""

    reasons = []
    for rule in rules:
        raw_value = data.get(rule["column"], "")
        actual = parse_metric_number(raw_value)
        if actual is None:
            reasons.append(f"{rule['label']}为空或无法识别")
            continue
        threshold = rule["threshold"]
        if rule["mode"] == "min" and actual < threshold:
            reasons.append(
                f"{rule['label']} {format_metric_number(actual)} < {format_metric_number(threshold)}"
            )
        elif rule["mode"] == "max" and actual > threshold:
            reasons.append(
                f"{rule['label']} {format_metric_number(actual)} > {format_metric_number(threshold)}"
            )

    return not reasons, "；".join(reasons)


def clean_creator_handle(value):
    if value is None:
        return ""
    text = str(value).strip()
    if not text:
        return ""
    if "tiktok.com" in text.lower():
        match = re.search(r"tiktok\.com/@([^/?\s]+)", text, re.I)
        if match:
            text = match.group(1)
    text = text.strip().strip("@").strip()
    text = re.sub(r"\?.*$", "", text)
    return text.lower()


def normalize_numeric_id(value):
    text = clean_value(value)
    if not text:
        return ""
    text = text.replace(",", "").replace("，", "").strip()
    if re.fullmatch(r"\d+\.0+", text):
        text = text.split(".", 1)[0]
    if re.fullmatch(r"\d+(?:\.\d+)?[eE][+-]?\d+", text):
        try:
            text = format(Decimal(text), "f").split(".", 1)[0]
        except (InvalidOperation, ValueError):
            pass
    return text if re.fullmatch(r"\d{8,30}", text) else ""


def possible_creator_tokens(value):
    if value is None:
        return []
    text = str(value)
    tokens = []
    for match in re.finditer(r"tiktok\.com/@([^/?\s]+)", text, re.I):
        token = clean_creator_handle(match.group(1))
        if token:
            tokens.append(token)
    for match in re.finditer(r"(^|\s)@([A-Za-z0-9._]{2,40})(?=$|\s|/|\?)", text):
        token = clean_creator_handle(match.group(2))
        if token:
            tokens.append(token)
    for part in re.split(r"[\s,，;；|/\\]+", text):
        token = clean_creator_handle(part)
        if not token:
            continue
        if not re.fullmatch(r"[a-z0-9._]{2,40}", token):
            continue
        if re.fullmatch(r"\d+(\.\d+)?", token):
            continue
        if token in {"profile", "email", "facebook", "ins", "wa", "whatsapp", "shop_region"}:
            continue
        tokens.append(token)
    return tokens


def extract_identity_tokens(value):
    text = clean_value(value)
    handles = set(possible_creator_tokens(text))
    direct_handle = clean_creator_handle(text)
    if (
        direct_handle
        and re.fullmatch(r"[a-z0-9._]{2,40}", direct_handle)
        and not re.fullmatch(r"\d+(\.\d+)?", direct_handle)
    ):
        handles.add(direct_handle)

    numeric_ids = set()
    numeric = normalize_numeric_id(text)
    if numeric:
        numeric_ids.add(numeric)
    for match in re.finditer(r"\b\d{8,30}(?:\.0+)?\b", text.replace(",", "").replace("，", "")):
        numeric = normalize_numeric_id(match.group(0))
        if numeric:
            numeric_ids.add(numeric)
    return handles, numeric_ids


def copy_visible_sheets(src, dst):
    wb = load_workbook(src)
    hidden = [ws.title for ws in wb.worksheets if ws.sheet_state != "visible"]
    for title in hidden:
        del wb[title]
    dst.parent.mkdir(parents=True, exist_ok=True)
    wb.save(dst)
    return hidden


TRACKER_ID_HEADER_PATTERNS = [
    "达人id",
    "达人 id",
    "达人账号",
    "达人名称",
    "达人昵称",
    "达人链接",
    "账号",
    "昵称",
    "unique_id",
    "unique id",
    "uid",
    "creator_id",
    "creator id",
    "creator_name",
    "creator name",
    "creator",
    "username",
    "handle",
    "profile",
    "主页",
    "tiktok",
    "url",
    "link",
    "influencer_id",
    "influencer id",
    "numeric",
    "numeric id",
    "数字id",
    "用户id",
]


def looks_like_tracker_id_header(value):
    text = clean_value(value).lower()
    return any(pattern in text for pattern in TRACKER_ID_HEADER_PATTERNS)


def normalize_tracker_search_text(value):
    text = clean_value(value).lower()
    return text.replace("＠", "@")


def extract_tracker_lookup(clean_tracker):
    wb = load_workbook(clean_tracker, read_only=True, data_only=True)
    ids = set()
    numeric_ids = set()
    search_texts = set()
    for ws in wb.worksheets:
        if ws.sheet_state != "visible":
            continue
        try:
            ws.reset_dimensions()
        except Exception:
            pass
        for row in ws.iter_rows(values_only=True):
            for cell in row:
                if cell is None:
                    continue
                text = normalize_tracker_search_text(cell)
                if not text:
                    continue
                search_texts.add(text)
                handles, numbers = extract_identity_tokens(cell)
                ids.update(handles)
                numeric_ids.update(numbers)
    return {"ids": ids, "numeric_ids": numeric_ids, "search_texts": search_texts}


def extract_tracker_ids(clean_tracker):
    lookup = extract_tracker_lookup(clean_tracker)
    return lookup["ids"], lookup["numeric_ids"]


def candidate_exists_in_tracker(handle, numeric, tracker_lookup):
    handle = clean_creator_handle(handle)
    numeric = normalize_numeric_id(numeric)
    if handle and handle in tracker_lookup["ids"]:
        return True
    if numeric and numeric in tracker_lookup["numeric_ids"]:
        return True

    search_texts = tracker_lookup["search_texts"]
    if handle:
        handle_variants = {handle, f"@{handle}", f"tiktok.com/@{handle}"}
        for text in search_texts:
            if any(variant in text for variant in handle_variants):
                return True

    if numeric:
        for text in search_texts:
            compact = text.replace(",", "").replace("，", "").replace(" ", "")
            if numeric in compact:
                return True
    return False


def flatten_payload_strings(value, limit=260):
    strings = []
    stack = [value]
    while stack and len(strings) < limit:
        item = stack.pop()
        if isinstance(item, dict):
            for key, child in item.items():
                if re.search(r"category|cate|title|name|product|类目|品类", str(key), re.I):
                    if isinstance(child, (str, int, float)):
                        strings.append(str(child))
                if isinstance(child, (dict, list)):
                    stack.append(child)
        elif isinstance(item, list):
            stack.extend(item[:80])
        elif isinstance(item, (str, int, float)):
            text = str(item).strip()
            if text:
                strings.append(text)
    return " ".join(strings)


def find_influencer_rows(payload):
    rows = []
    seen_row_objects = set()

    def add_rows(candidates):
        for row in candidates:
            marker = id(row)
            if marker in seen_row_objects:
                continue
            seen_row_objects.add(marker)
            rows.append(row)

    def walk(value):
        if isinstance(value, dict):
            for key in ("rows", "list", "items", "data"):
                child = value.get(key)
                if isinstance(child, list):
                    maybe = [
                        row
                        for row in child
                        if isinstance(row, dict)
                        and (
                            row.get("unique_id")
                            or row.get("influencer_id")
                            or row.get("creator_id")
                            or row.get("handle")
                        )
                    ]
                    if maybe:
                        add_rows(maybe)
            for child in value.values():
                if isinstance(child, (dict, list)):
                    walk(child)
        elif isinstance(value, list):
            maybe = [
                row
                for row in value
                if isinstance(row, dict)
                and (
                    row.get("unique_id")
                    or row.get("influencer_id")
                    or row.get("creator_id")
                    or row.get("handle")
                )
            ]
            if maybe:
                add_rows(maybe)
            else:
                for child in value:
                    if isinstance(child, (dict, list)):
                        walk(child)

    walk(payload)
    return rows


def selected_echotik_payloads(data_dir, product_category, product_count):
    data_path = Path(data_dir)
    if not data_path.exists():
        raise RuntimeError(f"EchoTik JSON 文件夹不存在：{data_path}")
    if not data_path.is_dir():
        raise RuntimeError(f"EchoTik 数据路径必须是文件夹：{data_path}")

    category = clean_value(product_category).lower()
    limit = int(product_count or 0)
    payloads = []
    for json_path in sorted(data_path.glob("*.json")):
        if json_path.name in {"处理报告.json", "report.json"}:
            continue
        try:
            payload = json.loads(json_path.read_text(encoding="utf-8"))
        except UnicodeDecodeError:
            payload = json.loads(json_path.read_text(encoding="utf-8-sig"))
        except Exception:
            continue
        haystack = f"{json_path.stem} {flatten_payload_strings(payload)}".lower()
        if category and category not in haystack:
            continue
        rows = find_influencer_rows(payload)
        if not rows:
            continue
        payloads.append({"path": json_path, "payload": payload, "rows": rows})
        if limit > 0 and len(payloads) >= limit:
            break
    return payloads


def write_creator_id_workbook(path, ids):
    wb = Workbook()
    ws = wb.active
    ws.title = "达人ID"
    ws.append(["达人ID"])
    for handle in ids:
        ws.append([handle])
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    ws.column_dimensions["A"].width = 28
    header = ws["A1"]
    header.fill = PatternFill("solid", fgColor="1F4E78")
    header.font = Font(color="FFFFFF", bold=True)
    header.alignment = Alignment(horizontal="center")
    wb.save(path)


def build_echotik_creator_excel(data_dir, tracker_path, out_dir, product_category="", product_count=10):
    out_path = Path(out_dir) if out_dir else Path(default_echotik_output_dir())
    out_path.mkdir(parents=True, exist_ok=True)

    clean_tracker = out_path / "达人跟踪表单_已删除隐藏sheet.xlsx"
    hidden_sheets = copy_visible_sheets(Path(tracker_path), clean_tracker)
    tracker_lookup = extract_tracker_lookup(clean_tracker)
    tracker_ids = tracker_lookup["ids"]
    tracker_numeric = tracker_lookup["numeric_ids"]
    payloads = selected_echotik_payloads(data_dir, product_category, product_count)

    seen = set()
    final_ids = []
    duplicate_removed = 0
    tracker_removed = 0
    input_rows = 0
    product_summary = []

    for payload in payloads:
        rows = payload["rows"]
        product_summary.append({"file": payload["path"].name, "rows": len(rows)})
        for row in rows:
            input_rows += 1
            handle = clean_creator_handle(
                row.get("unique_id") or row.get("handle") or row.get("creator_id") or row.get("nick_name")
            )
            numeric = normalize_numeric_id(row.get("influencer_id") or row.get("creator_numeric_id") or "")
            if not handle:
                continue
            if handle in seen:
                duplicate_removed += 1
                continue
            seen.add(handle)
            if candidate_exists_in_tracker(handle, numeric, tracker_lookup):
                tracker_removed += 1
                continue
            final_ids.append(handle)

    xlsx = out_path / "EchoTik达人ID最终名单_删除隐藏sheet后剔除.xlsx"
    write_creator_id_workbook(xlsx, final_ids)

    report = {
        "selected_product_files": len(payloads),
        "product_category": product_category,
        "product_count": product_count,
        "input_rows": input_rows,
        "input_rows_unique_id_seen": len(seen),
        "final_id_rows": len(final_ids),
        "duplicate_id_removed": duplicate_removed,
        "tracker_removed": tracker_removed,
        "tracker_ids_found": len(tracker_ids),
        "tracker_numeric_ids_found": len(tracker_numeric),
        "tracker_search_cells_found": len(tracker_lookup["search_texts"]),
        "hidden_sheets_removed": hidden_sheets,
        "product_summary": product_summary,
        "xlsx": str(xlsx),
        "clean_tracker": str(clean_tracker),
    }
    (out_path / "处理报告.json").write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    return report


CREATOR_ID_HEADER_PATTERNS = [
    "达人id",
    "达人 id",
    "达人账号",
    "账号",
    "unique_id",
    "unique id",
    "creator_id",
    "creator id",
    "creator username",
    "username",
    "handle",
    "profile",
    "主页",
    "tiktok",
]

NUMERIC_ID_HEADER_PATTERNS = [
    "influencer_id",
    "influencer id",
    "creator_numeric_id",
    "numeric id",
    "用户id",
]


def looks_like_creator_column(header):
    text = clean_value(header).lower()
    return any(pattern in text for pattern in CREATOR_ID_HEADER_PATTERNS + NUMERIC_ID_HEADER_PATTERNS)


def looks_like_numeric_id_column(header):
    text = clean_value(header).lower()
    return any(pattern in text for pattern in NUMERIC_ID_HEADER_PATTERNS)


def split_uploaded_filename(filename):
    return re.split(r"[\\/]+", filename or "")[-1]


def save_uploaded_product_excel_folder(files):
    folder = UPLOAD_DIR / f"pef_{uuid.uuid4().hex[:12]}"
    folder.mkdir(parents=True, exist_ok=True)
    saved = []
    manifest_lines = []
    for file in files:
        if not file or not file.filename:
            continue
        original_name = split_uploaded_filename(file.filename)
        suffix = Path(original_name).suffix.lower()
        if suffix not in {".xlsx", ".xlsm", ".xls", ".csv"}:
            continue
        target = folder / f"{len(saved) + 1:04d}{suffix}"
        file.save(target)
        saved.append(target)
        manifest_lines.append(f"{target.name}\t{original_name}")
    if not saved:
        raise RuntimeError("上传的文件夹里没有可识别的 Excel/CSV 文件。")
    (folder / "_uploaded_files_manifest.txt").write_text("\n".join(manifest_lines), encoding="utf-8")
    return folder


def list_product_excel_files(folder_path, product_category="", product_count=0):
    folder = Path(folder_path)
    if not folder.exists():
        raise RuntimeError(f"商品达人 Excel 文件夹不存在：{folder}")
    if not folder.is_dir():
        raise RuntimeError(f"商品达人 Excel 路径必须是文件夹：{folder}")

    all_files = [
        path
        for path in sorted(folder.rglob("*"))
        if path.is_file()
        and path.suffix.lower() in {".xlsx", ".xlsm", ".xls", ".csv"}
        and not path.name.startswith("~$")
    ]
    category = clean_value(product_category).lower()
    selected = all_files
    if category:
        matched = [path for path in all_files if category in path.name.lower() or category in str(path.parent).lower()]
        if matched:
            selected = matched
    limit = int(product_count or 0)
    if limit > 0:
        selected = selected[:limit]
    if not selected:
        raise RuntimeError("商品达人 Excel 文件夹里没有可分析的 Excel/CSV 文件。")
    return selected


def extract_creator_records_from_rows(rows, source_file):
    records = []
    if not rows:
        return records

    header_index = None
    candidate_columns = []
    for index, row in enumerate(rows[:25]):
        cells = [clean_value(cell) for cell in row]
        matches = [pos for pos, cell in enumerate(cells) if looks_like_creator_column(cell)]
        if matches:
            header_index = index
            candidate_columns = matches
            break

    if header_index is not None:
        headers = [clean_value(cell) for cell in rows[header_index]]
        for row in rows[header_index + 1 :]:
            row_tokens = []
            row_numeric_ids = []
            for col_index in candidate_columns:
                if col_index >= len(row):
                    continue
                cell = row[col_index]
                header = headers[col_index] if col_index < len(headers) else ""
                numeric = normalize_numeric_id(cell)
                if looks_like_numeric_id_column(header) and numeric:
                    row_numeric_ids.append(numeric)
                    continue
                tokens = possible_creator_tokens(cell)
                if not tokens:
                    handle = clean_creator_handle(cell)
                    if handle and not re.fullmatch(r"\d+(\.\d+)?", handle):
                        tokens = [handle]
                row_tokens.extend(tokens)
            numeric = row_numeric_ids[0] if row_numeric_ids else ""
            row_tokens = list(dict.fromkeys(row_tokens))
            for token in row_tokens:
                records.append({"handle": token, "numeric": numeric, "source_file": source_file})
            if not row_tokens and numeric:
                records.append({"handle": numeric, "numeric": numeric, "source_file": source_file})
        return records

    for row in rows:
        for cell in row:
            text = clean_value(cell)
            if "tiktok.com/@" not in text.lower() and not re.search(r"(^|\s)@[A-Za-z0-9._]{2,40}", text):
                continue
            for token in possible_creator_tokens(text):
                records.append({"handle": token, "numeric": "", "source_file": source_file})
    return records


def extract_creator_records_from_excel_file(path):
    path = Path(path)
    suffix = path.suffix.lower()
    all_records = []
    row_count = 0
    sheet_count = 0

    if suffix == ".csv":
        df = pd.read_csv(path, dtype=str, encoding="utf-8-sig")
        rows = [list(df.columns)] + df.fillna("").astype(str).values.tolist()
        row_count = max(len(rows) - 1, 0)
        sheet_count = 1
        all_records.extend(extract_creator_records_from_rows(rows, path.name))
        return all_records, {"file": path.name, "sheets": sheet_count, "rows": row_count, "creator_candidates": len(all_records)}

    if suffix == ".xls":
        df = pd.read_excel(path, dtype=str)
        rows = [list(df.columns)] + df.fillna("").astype(str).values.tolist()
        row_count = max(len(rows) - 1, 0)
        sheet_count = 1
        all_records.extend(extract_creator_records_from_rows(rows, path.name))
        return all_records, {"file": path.name, "sheets": sheet_count, "rows": row_count, "creator_candidates": len(all_records)}

    wb = load_workbook(path, read_only=True, data_only=True)
    for ws in wb.worksheets:
        if ws.sheet_state != "visible":
            continue
        sheet_count += 1
        rows = [list(row) for row in ws.iter_rows(values_only=True)]
        row_count += max(len(rows) - 1, 0)
        all_records.extend(extract_creator_records_from_rows(rows, f"{path.name}/{ws.title}"))
    return all_records, {"file": path.name, "sheets": sheet_count, "rows": row_count, "creator_candidates": len(all_records)}


def write_combined_creator_records(path, records):
    wb = Workbook()
    ws = wb.active
    ws.title = "合并明细"
    headers = ["来源文件", "达人ID", "数字ID"]
    ws.append(headers)
    for record in records:
        ws.append([record.get("source_file", ""), record.get("handle", ""), record.get("numeric", "")])
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    ws.column_dimensions["A"].width = 42
    ws.column_dimensions["B"].width = 28
    ws.column_dimensions["C"].width = 24
    for cell in ws[1]:
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center")
    wb.save(path)


def build_creator_excel_from_product_excel_folder(folder_path, tracker_path, out_dir, product_category="", product_count=0):
    out_path = Path(out_dir) if out_dir else Path(default_echotik_output_dir())
    out_path.mkdir(parents=True, exist_ok=True)

    clean_tracker = out_path / "达人跟踪表单_已删除隐藏sheet.xlsx"
    hidden_sheets = copy_visible_sheets(Path(tracker_path), clean_tracker)
    tracker_lookup = extract_tracker_lookup(clean_tracker)
    tracker_ids = tracker_lookup["ids"]
    tracker_numeric = tracker_lookup["numeric_ids"]
    files = list_product_excel_files(folder_path, product_category, product_count)

    all_records = []
    file_summary = []
    for file_path in files:
        try:
            records, summary = extract_creator_records_from_excel_file(file_path)
        except Exception as exc:
            summary = {"file": Path(file_path).name, "error": clean_value(exc), "creator_candidates": 0}
            records = []
        file_summary.append(summary)
        all_records.extend(records)

    seen = set()
    final_ids = []
    duplicate_removed = 0
    tracker_removed = 0
    for record in all_records:
        handle = clean_creator_handle(record.get("handle", ""))
        numeric = normalize_numeric_id(record.get("numeric", ""))
        if not handle:
            continue
        if handle in seen:
            duplicate_removed += 1
            continue
        seen.add(handle)
        if candidate_exists_in_tracker(handle, numeric, tracker_lookup):
            tracker_removed += 1
            continue
        final_ids.append(handle)

    combined_path = out_path / "商品达人Excel合并明细_清洗前.xlsx"
    xlsx = out_path / "EchoTik达人ID最终名单_删除隐藏sheet后剔除.xlsx"
    write_combined_creator_records(combined_path, all_records)
    write_creator_id_workbook(xlsx, final_ids)

    report = {
        "source_folder": str(folder_path),
        "selected_product_files": len(files),
        "product_category": product_category,
        "product_count": product_count,
        "input_rows_unique_id_seen": len(seen),
        "raw_creator_candidates": len(all_records),
        "final_id_rows": len(final_ids),
        "duplicate_id_removed": duplicate_removed,
        "tracker_removed": tracker_removed,
        "tracker_ids_found": len(tracker_ids),
        "tracker_numeric_ids_found": len(tracker_numeric),
        "tracker_search_cells_found": len(tracker_lookup["search_texts"]),
        "hidden_sheets_removed": hidden_sheets,
        "file_summary": file_summary,
        "combined_detail_xlsx": str(combined_path),
        "xlsx": str(xlsx),
        "clean_tracker": str(clean_tracker),
    }
    (out_path / "处理报告.json").write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    return report


def run_product_excel_folder_analysis(job_id, folder_path, tracker_path, out_dir, product_category="", product_count=0):
    set_job_status(job_id, "running", out_dir)
    try:
        log(job_id, "开始分析商品达人 Excel 文件夹")
        files = list_product_excel_files(folder_path, product_category, product_count)
        log(job_id, f"识别到 {len(files)} 个可分析表格")
        report = build_creator_excel_from_product_excel_folder(
            folder_path=folder_path,
            tracker_path=tracker_path,
            out_dir=out_dir,
            product_category=product_category,
            product_count=product_count,
        )
        log(job_id, f"跟踪表账号：{report.get('tracker_ids_found', 0)}")
        log(job_id, f"跟踪表数字ID：{report.get('tracker_numeric_ids_found', 0)}")
        log(job_id, f"跟踪表搜索单元格：{report.get('tracker_search_cells_found', 0)}")
        log(job_id, f"候选达人：{report.get('raw_creator_candidates', 0)}")
        log(job_id, f"剔除重复：{report.get('duplicate_id_removed', 0)}")
        log(job_id, f"剔除已跟踪：{report.get('tracker_removed', 0)}")
        log(job_id, f"最终达人：{report.get('final_id_rows', 0)}")
        log(job_id, f"最终名单：{report['xlsx']}")
        set_job_status(job_id, "done", report["xlsx"])
    except Exception as error:
        log(job_id, "商品达人文件夹分析失败：" + clean_value(error))
        log(job_id, traceback.format_exc())
        set_job_status(job_id, "failed", out_dir)


def safe_filename_part(value, default="item"):
    text = re.sub(r"[^\w\u4e00-\u9fff.-]+", "_", str(value or "").strip(), flags=re.U).strip("._")
    return text[:80] or default


def write_rows_workbook(path, rows):
    wb = Workbook()
    ws = wb.active
    ws.title = "达人列表"
    keys = []
    for row in rows:
        if isinstance(row, dict):
            for key in row.keys():
                if key not in keys:
                    keys.append(key)
        if len(keys) >= 80:
            break
    if not keys:
        keys = ["unique_id", "influencer_id"]
    ws.append(keys)
    for row in rows:
        ws.append([row.get(key, "") if isinstance(row, dict) else "" for key in keys])
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for idx, key in enumerate(keys, start=1):
        ws.column_dimensions[chr(64 + idx) if idx <= 26 else "A"].width = min(36, max(14, len(str(key)) + 4))
    for cell in ws[1]:
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center")
    wb.save(path)


def ensure_echotik_ready(page):
    try:
        url = (page.url or "").lower()
        body_text = page.locator("body").inner_text(timeout=3000).lower()
    except Exception:
        return
    if "login" in url or "sign in" in body_text or "登录" in body_text:
        raise RuntimeError("EchoTik 需要登录。请先点击“打开 EchoTik 登录浏览器”，登录完成后关闭该 Chrome，再重新采集。")


def apply_echotik_category_filter(page, product_category, job_id):
    category = clean_value(product_category)
    if not category:
        return
    log(job_id, f"尝试在 EchoTik 页面筛选品类/关键词：{category}")
    try:
        target = page.evaluate(
            """
            (category) => {
              const visible = (el) => {
                const rect = el.getBoundingClientRect();
                const style = getComputedStyle(el);
                return rect.width > 80 && rect.height > 20 && style.display !== 'none' && style.visibility !== 'hidden';
              };
              const inputs = Array.from(document.querySelectorAll('input, textarea'))
                .filter(visible)
                .map((el) => {
                  const rect = el.getBoundingClientRect();
                  const placeholder = (el.getAttribute('placeholder') || '').toLowerCase();
                  let score = 0;
                  if (/search|keyword|product|category|类目|品类|搜索|关键词/.test(placeholder)) score += 1000;
                  if (rect.top < 420) score += 200;
                  if (rect.width > 180) score += 100;
                  return { el, score };
                })
                .sort((a, b) => b.score - a.score);
              const best = inputs[0];
              if (!best) return false;
              best.el.setAttribute('data-codex-echotik-search', '1');
              return true;
            }
            """,
            category,
        )
        if target:
            loc = page.locator('[data-codex-echotik-search="1"]').first
            human_fill_search_input(loc, category)
            loc.press("Enter")
            wait_random(1.5, 3.0)
            return
    except Exception as exc:
        log(job_id, f"EchoTik 页面筛选输入失败，继续读取当前榜单：{clean_value(exc)}")


def extract_echotik_products(page, product_category, product_count):
    return page.evaluate(
        """
        ({ category, count }) => {
          const wanted = String(category || '').trim().toLowerCase();
          const limit = Math.max(1, Number(count || 10));
          const normalize = (s) => (s || '').replace(/\\s+/g, ' ').trim();
          const visible = (el) => {
            const rect = el.getBoundingClientRect();
            const style = getComputedStyle(el);
            return rect.width > 8 && rect.height > 8 && style.display !== 'none' && style.visibility !== 'hidden';
          };
          const productIdFrom = (href) => {
            const text = String(href || '');
            const patterns = [
              /\\/products?\\/(\\d{4,})/i,
              /product_id[=/](\\d{4,})/i,
              /[?&]id=(\\d{4,})/i
            ];
            for (const pattern of patterns) {
              const match = text.match(pattern);
              if (match) return match[1];
            }
            return '';
          };
          const anchors = Array.from(document.querySelectorAll('a[href]')).filter(visible);
          const candidates = [];
          for (const a of anchors) {
            const href = a.href || a.getAttribute('href') || '';
            const id = productIdFrom(href);
            if (!id) continue;
            let box = a;
            for (let i = 0; i < 5 && box.parentElement; i++) {
              const text = normalize(box.innerText || box.textContent || '');
              if (text.length > 80 && text.length < 1600) break;
              box = box.parentElement;
            }
            const text = normalize(box.innerText || a.innerText || a.textContent || '');
            if (!text || text.length < 8) continue;
            if (wanted && !text.toLowerCase().includes(wanted)) continue;
            const rect = box.getBoundingClientRect();
            candidates.push({
              product_id: id,
              url: href,
              text,
              name: text.split(/\\s{2,}|\\n|\\|/)[0].slice(0, 120),
              top: rect.top + window.scrollY
            });
          }
          const seen = new Set();
          return candidates
            .sort((a, b) => a.top - b.top)
            .filter((item) => {
              if (seen.has(item.product_id)) return false;
              seen.add(item.product_id);
              return true;
            })
            .slice(0, limit);
        }
        """,
        {"category": product_category, "count": product_count},
    )


def fetch_echotik_influencers_for_product(page, product_id, max_pages=20):
    return page.evaluate(
        """
        async ({ productId, maxPages }) => {
          const allRows = [];
          const pages = [];
          for (let pageNo = 1; pageNo <= maxPages; pageNo++) {
            const url = `/api/v1/data/products/${productId}/influencers?page=${pageNo}&per_page=50&sort=desc&order=sales&inlfuencer_type=`;
            const response = await fetch(url, {
              method: 'GET',
              credentials: 'include',
              headers: {
                'accept': 'application/json, text/plain, */*',
                'x-requested-with': 'XMLHttpRequest'
              }
            });
            const text = await response.text();
            let payload;
            try {
              payload = JSON.parse(text);
            } catch (error) {
              payload = { parse_error: String(error), raw_text: text.slice(0, 1000) };
            }
            pages.push({ page: pageNo, status: response.status, payload });
            const collectRows = (value, out = []) => {
              if (Array.isArray(value)) {
                const maybe = value.filter((row) => row && typeof row === 'object' && (row.unique_id || row.influencer_id || row.creator_id || row.handle));
                if (maybe.length) out.push(...maybe);
                else value.forEach((child) => collectRows(child, out));
              } else if (value && typeof value === 'object') {
                Object.values(value).forEach((child) => {
                  if (Array.isArray(child) || (child && typeof child === 'object')) collectRows(child, out);
                });
              }
              return out;
            };
            const rows = collectRows(payload, []);
            rows.forEach((row) => allRows.push(row));
            if (!response.ok || rows.length < 50) break;
          }
          return { rows: allRows, pages };
        }
        """,
        {"productId": str(product_id), "maxPages": max_pages},
    )


def collect_echotik_raw_data(job_id, product_category, product_count, out_dir):
    out_path = Path(out_dir) if out_dir else Path(default_echotik_output_dir())
    raw_dir = out_path / "EchoTik原始达人JSON"
    table_dir = out_path / "EchoTik产品达人表"
    raw_dir.mkdir(parents=True, exist_ok=True)
    table_dir.mkdir(parents=True, exist_ok=True)

    if is_automation_chrome_running():
        raise RuntimeError("检测到自动化浏览器仍在运行。请先关闭该 Chrome，再启动 EchoTik 采集。")

    product_count = max(1, min(int(product_count or 10), 100))
    with sync_playwright() as p:
        Path(AUTOMATION_USER_DATA_DIR).mkdir(parents=True, exist_ok=True)
        log(job_id, "启动自动化 Chrome 并打开 EchoTik 产品页")
        context = p.chromium.launch_persistent_context(
            AUTOMATION_USER_DATA_DIR,
            channel="chrome",
            headless=False,
            args=[
                "--disable-blink-features=AutomationControlled",
                "--start-maximized",
            ],
            viewport=None,
            slow_mo=random.randint(5, 20),
        )
        try:
            page = context.pages[0] if context.pages else context.new_page()
            page.set_default_timeout(15000)
            page.goto(ECHOTIK_PRODUCTS_URL, wait_until="domcontentloaded", timeout=60000)
            page.wait_for_load_state("domcontentloaded", timeout=30000)
            wait_random(2.0, 4.0)
            ensure_echotik_ready(page)
            apply_echotik_category_filter(page, product_category, job_id)
            human_scroll_page(page, min_delta=320, max_delta=780, steps=random.randint(2, 4))

            products = extract_echotik_products(page, product_category, product_count)
            if len(products) < product_count and product_category:
                log(job_id, "当前品类筛选结果不足，尝试从当前销量榜单补足产品")
                products = extract_echotik_products(page, "", product_count)
            if not products:
                raise RuntimeError("没有在 EchoTik 产品页识别到产品链接。请确认已登录，并且产品榜单已加载。")

            products = products[:product_count]
            log(job_id, f"识别到 {len(products)} 个 EchoTik 产品，开始抓取达人列表")
            product_summary = []
            for index, product in enumerate(products, start=1):
                product_id = product.get("product_id")
                product_name = clean_value(product.get("name")) or product_id
                log(job_id, f"({index}/{len(products)}) 抓取产品达人：{product_name}")
                wait_random(1.0, 2.5)
                result = fetch_echotik_influencers_for_product(page, product_id, max_pages=20)
                rows = result.get("rows", [])
                payload = {
                    "product": product,
                    "rows": rows,
                    "api_pages": result.get("pages", []),
                }
                name_part = safe_filename_part(f"{index:02d}_{product_id}_{product_name}")
                json_path = raw_dir / f"{name_part}.json"
                xlsx_path = table_dir / f"{name_part}.xlsx"
                json_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
                write_rows_workbook(xlsx_path, rows)
                product_summary.append(
                    {
                        "product_id": product_id,
                        "name": product_name,
                        "rows": len(rows),
                        "json": str(json_path),
                        "xlsx": str(xlsx_path),
                    }
                )
                log(job_id, f"已保存产品达人表：{len(rows)} 行")
                if index < len(products):
                    wait_random(2.0, 5.0)

            return {
                "out_dir": str(out_path),
                "raw_dir": str(raw_dir),
                "table_dir": str(table_dir),
                "products": product_summary,
            }
        finally:
            context.close()


def run_echotik_collect_and_clean(job_id, product_category, product_count, tracker_path, out_dir):
    set_job_status(job_id, "running", out_dir)
    try:
        if not tracker_path or not Path(tracker_path).exists():
            raise RuntimeError(f"达人跟踪表不存在：{tracker_path}")
        collection = collect_echotik_raw_data(job_id, product_category, product_count, out_dir)
        log(job_id, "EchoTik 原始数据抓取完成，开始清洗达人名单")
        report = build_echotik_creator_excel(
            data_dir=collection["raw_dir"],
            tracker_path=tracker_path,
            out_dir=collection["out_dir"],
            product_category="",
            product_count=0,
        )
        report["raw_data"] = collection
        report_path = Path(collection["out_dir"]) / "一键采集清洗报告.json"
        report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
        log(job_id, f"清洗完成，最终达人名单：{report['xlsx']}")
        set_job_status(job_id, "done", report["xlsx"])
    except Exception as error:
        log(job_id, "EchoTik 一键采集清洗失败：" + clean_value(error))
        log(job_id, traceback.format_exc())
        set_job_status(job_id, "failed", out_dir)


def build_codex_echotik_prompt(product_category, product_count, tracker_path, out_dir):
    category_text = clean_value(product_category) or "当前 EchoTik 最近销量榜单，不额外限定品类"
    count_text = clean_value(product_count) or "10"
    tracker_text = clean_value(tracker_path)
    out_text = clean_value(out_dir)
    return f"""请使用 $echotik-yingdao-rpa 完成 EchoTik 达人数据获取与清洗，但不要执行影刀/ShadowBot/RPA 部分。

任务参数：
- EchoTik 产品品类/关键词：{category_text}
- 需要获取的销量较好产品数量：{count_text}
- 达人跟踪表路径：{tracker_text}
- 所有输出都保存到这个文件夹：{out_text}

具体要求：
1. 使用 Chrome 打开 https://echotik.live/products 或 EchoTik 热销榜页面；如果需要登录，请让我手动完成登录；不要绕过验证码。
2. 在 EchoTik 中按“最近销量较好/热销榜”的产品列表执行。
3. 获取前 {count_text} 个销量较好产品。
4. 对每个产品获取达人列表，尽量下载、导出或抓取前 1000 条达人数据；如果可用，优先在产品详情页的“达人列表”右侧导出处选择 1000 条批量导出。
5. 将每个产品的原始达人数据分别保存到输出文件夹中，同时保存 JSON 和 XLSX。
6. 下载/抓取完成后，删除达人跟踪表的隐藏 sheet 副本，再扫描所有可见 sheet 中能识别到的达人 ID。
7. 合并所有产品达人，按达人 unique_id/达人ID 去重。
8. 剔除所有已经出现在达人跟踪表中的达人 ID。
9. 最终输出一个 Excel：EchoTik达人ID最终名单_删除隐藏sheet后剔除.xlsx，只保留一个 sheet，只保留一列：达人ID。
10. 同时写一个 处理报告.json，包含产品数量、原始达人行数、去重数量、剔除已跟踪数量、最终达人数量、最终 Excel 路径。
11. 完成后不要打开影刀，不要修改影刀流程，不要启动任何 RPA。

请直接执行，不要只给方案。完成后告诉我最终 Excel 的完整路径。"""


def create_codex_task_package(product_category, product_count, tracker_path, out_dir):
    out_path = Path(out_dir) if out_dir else Path(default_echotik_output_dir())
    out_path.mkdir(parents=True, exist_ok=True)
    task_dir = CODEX_TASK_DIR / datetime.now().strftime("%Y%m%d_%H%M%S")
    task_dir.mkdir(parents=True, exist_ok=True)

    prompt = build_codex_echotik_prompt(product_category, product_count, tracker_path, str(out_path))
    prompt_path = task_dir / "codex_echotik任务提示词.txt"
    params_path = task_dir / "codex_echotik任务参数.json"
    prompt_path.write_text(prompt, encoding="utf-8")
    params = {
        "product_category": product_category,
        "product_count": product_count,
        "tracker_path": tracker_path,
        "out_dir": str(out_path),
        "prompt_path": str(prompt_path),
        "created_at": datetime.now().isoformat(timespec="seconds"),
    }
    params_path.write_text(json.dumps(params, ensure_ascii=False, indent=2), encoding="utf-8")
    return {
        "prompt": prompt,
        "prompt_path": str(prompt_path),
        "params_path": str(params_path),
        "out_dir": str(out_path),
    }


def wait_random(min_seconds=1.0, max_seconds=3.0):
    time.sleep(random.uniform(min_seconds, max_seconds))


def human_pause(min_seconds=0.25, max_seconds=0.9):
    time.sleep(random.uniform(min_seconds, max_seconds))


def human_scroll_page(page, min_delta=240, max_delta=720, steps=None):
    if steps is None:
        steps = random.randint(1, 3)
    for _ in range(steps):
        page.mouse.wheel(0, random.randint(min_delta, max_delta))
        human_pause(0.25, 0.8)


def human_click_locator(page, locator, timeout=10000):
    locator.scroll_into_view_if_needed(timeout=timeout)
    human_pause(0.2, 0.7)
    try:
        box = locator.bounding_box(timeout=timeout)
        if box:
            x = max(4, min(box["width"] - 4, random.uniform(box["width"] * 0.25, box["width"] * 0.65)))
            y = max(4, min(box["height"] - 4, random.uniform(box["height"] * 0.35, box["height"] * 0.65)))
            page.mouse.move(box["x"] + x, box["y"] + y, steps=random.randint(4, 10))
            human_pause(0.08, 0.25)
            locator.click(position={"x": x, "y": y}, timeout=timeout)
            return
    except Exception:
        pass
    locator.click(timeout=timeout)


def warm_up_detail_page(page):
    human_pause(0.6, 1.4)
    try:
        human_scroll_page(page, min_delta=360, max_delta=780, steps=random.randint(1, 2))
        if random.random() < 0.55:
            page.mouse.wheel(0, -random.randint(120, 360))
            human_pause(0.25, 0.7)
    except Exception:
        pass


def is_cdp_available():
    try:
        with urlopen(f"{CDP_URL}/json/version", timeout=1.5) as response:
            return response.status == 200
    except (OSError, URLError):
        return False


def is_chrome_running():
    try:
        result = subprocess.run(
            ["tasklist", "/FI", "IMAGENAME eq chrome.exe"],
            capture_output=True,
            timeout=5,
            creationflags=subprocess.CREATE_NO_WINDOW,
        )
        return b"chrome.exe" in result.stdout.lower()
    except Exception:
        return False


def is_automation_chrome_running():
    target = str(Path(AUTOMATION_USER_DATA_DIR)).lower()
    try:
        rows = subprocess.run(
            [
                "powershell",
                "-NoProfile",
                "-Command",
                "(Get-CimInstance Win32_Process -Filter \"Name = 'chrome.exe'\" | "
                "Select-Object -ExpandProperty CommandLine) -join \"`n\"",
            ],
            capture_output=True,
            text=True,
            timeout=8,
            creationflags=subprocess.CREATE_NO_WINDOW,
        )
        return target in (rows.stdout or "").lower()
    except Exception:
        return False


def automation_profile_exists():
    path = Path(AUTOMATION_USER_DATA_DIR)
    return path.exists() and any(path.iterdir())


def open_automation_login_browser(target_url=SEARCH_URL):
    if is_automation_chrome_running():
        return
    Path(AUTOMATION_USER_DATA_DIR).mkdir(parents=True, exist_ok=True)
    subprocess.Popen(
        [
            CHROME_EXE_PATH,
            f"--user-data-dir={AUTOMATION_USER_DATA_DIR}",
            "--new-window",
            target_url,
        ],
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        creationflags=subprocess.CREATE_NO_WINDOW,
    )


def start_debug_chrome(job_id):
    if is_cdp_available():
        return

    if not Path(CHROME_EXE_PATH).exists():
        raise RuntimeError(f"Chrome 程序不存在，请检查 CHROME_EXE_PATH：{CHROME_EXE_PATH}")

    if is_chrome_running():
        raise RuntimeError(
            "检测到 Chrome 已经在运行，但 KYT-first 调试端口 9223 不可用。"
            "这说明当前 Chrome 不是用调试端口打开的，工具无法接管。"
            "请先关闭所有 Chrome 窗口，再点击“打开/准备 KYT-first 浏览器”。"
        )

    log(job_id, "未检测到可接管的 KYT-first Chrome，尝试用调试端口打开 KYT-first Profile")
    command = [
        CHROME_EXE_PATH,
        "--remote-debugging-port=9223",
        f"--user-data-dir={CHROME_USER_DATA_DIR}",
        f"--profile-directory={CHROME_PROFILE_DIRECTORY}",
        "--new-window",
        SEARCH_URL,
    ]
    subprocess.Popen(
        command,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        creationflags=subprocess.CREATE_NO_WINDOW,
    )

    deadline = time.time() + 12
    while time.time() < deadline:
        if is_cdp_available():
            log(job_id, "Chrome 调试端口已就绪")
            return
        time.sleep(0.5)

    raise RuntimeError(
        "无法连接 KYT-first Chrome 调试端口 9223。通常是因为 KYT-first Profile 已经被普通 Chrome 占用。"
        "请关闭当前 KYT-first 的 Chrome 窗口，然后在本页面点击“打开/准备 KYT-first 浏览器”。"
    )


def human_type(locator, text):
    locator.click()
    try:
        locator.press("Control+A")
        locator.press("Backspace")
    except Exception:
        locator.fill("")
    locator.type(text, delay=random.randint(12, 28))


def human_fill_search_input(locator, text):
    """搜索框输入使用分段打字，速度比逐字慢打快，但节奏不固定。"""
    locator.click()
    human_pause(0.12, 0.35)
    try:
        locator.press("Control+A")
        locator.press("Backspace")
    except Exception:
        locator.fill("")
    human_pause(0.12, 0.35)

    text = str(text)
    if len(text) <= 4:
        locator.type(text, delay=random.randint(35, 90))
        return

    split_at = random.randint(max(1, len(text) // 3), max(2, len(text) - 2))
    locator.type(text[:split_at], delay=random.randint(18, 55))
    human_pause(0.12, 0.45)
    locator.type(text[split_at:], delay=random.randint(14, 45))


def first_existing_locator(page, selectors, timeout_ms=1200):
    for selector in selectors:
        try:
            loc = page.locator(selector).first
            loc.wait_for(state="visible", timeout=timeout_ms)
            return loc
        except Exception:
            continue
    return None


def find_search_input(page):
    smart_selector = page.evaluate(
        """
        () => {
          const visible = (el) => {
            const rect = el.getBoundingClientRect();
            const style = getComputedStyle(el);
            return rect.width > 120 && rect.height > 20 && style.display !== 'none' && style.visibility !== 'hidden';
          };
          const inputs = Array.from(document.querySelectorAll('input')).filter(visible);
          const ranked = inputs
            .map((el, index) => {
              const rect = el.getBoundingClientRect();
              const placeholder = (el.getAttribute('placeholder') || '').toLowerCase();
              let score = 0;
              if (/search|creator|达人/.test(placeholder)) score += 1000;
              if (rect.width > 350) score += 300;
              if (rect.top < 420) score += 200;
              score += Math.max(0, 800 - rect.top);
              score += rect.width / 10;
              return { index, score };
            })
            .sort((a, b) => b.score - a.score);
          document.querySelectorAll('input[data-codex-search-input]').forEach(el => el.removeAttribute('data-codex-search-input'));
          if (!ranked.length) return null;
          inputs[ranked[0].index].setAttribute('data-codex-search-input', '1');
          return 'input[data-codex-search-input="1"]';
        }
        """
    )
    if smart_selector:
        try:
            loc = page.locator(smart_selector)
            loc.wait_for(state="visible", timeout=1200)
            return loc
        except Exception:
            pass

    selectors = [
        "input[placeholder*='Search']",
        "input[placeholder*='search']",
        "input[placeholder*='Creator']",
        "input[placeholder*='creator']",
        "input[placeholder*='达人']",
        "input[type='search']",
        "input",
    ]
    loc = first_existing_locator(page, selectors)
    if loc is None:
        raise RuntimeError("未找到搜索框，请检查页面语言或搜索框选择器。")
    return loc


def get_search_input_for_creator_page(page):
    """优先使用平台搜索框的 core-input XPath，失败时回到智能搜索框定位。"""
    xpath_input = page.locator("xpath=//input[contains(@class, 'core-input')]").first
    try:
        xpath_input.wait_for(state="visible", timeout=2500)
        return xpath_input
    except Exception:
        return find_search_input(page)


def xpath_literal(value):
    value = str(value)
    if "'" not in value:
        return f"'{value}'"
    if '"' not in value:
        return f'"{value}"'
    parts = value.split("'")
    return "concat(" + ', "\'", '.join(f"'{part}'" for part in parts) + ")"


def click_locator_and_capture_detail_page(page, context, locator, job_id, description):
    """点击搜索结果，并兼容新标签页或当前页跳转两种情况。"""
    before_url = page.url
    pages_before = list(context.pages)
    try:
        with context.expect_page(timeout=9000) as new_page_info:
            human_click_locator(page, locator, timeout=10000)
        detail_page = new_page_info.value
        detail_page.wait_for_load_state("domcontentloaded", timeout=30000)
        if detail_page.url and not detail_page.url.startswith("about:blank"):
            log(job_id, f"已通过{description}打开详情页：{detail_page.url}")
            return detail_page
        detail_page.close()
    except PlaywrightTimeoutError:
        pass
    except Exception as exc:
        log(job_id, f"{description}点击未直接打开新标签页：{clean_value(exc)}")

    wait_random(0.4, 0.9)
    for candidate in context.pages:
        if candidate not in pages_before:
            try:
                candidate.wait_for_load_state("domcontentloaded", timeout=15000)
                if candidate.url and not candidate.url.startswith("about:blank"):
                    log(job_id, f"检测到详情页新标签：{candidate.url}")
                    return candidate
                candidate.close()
            except Exception:
                pass

    if page.url != before_url and not (page.url or "").startswith("about:blank"):
        log(job_id, f"当前标签已进入详情页：{page.url}")
        return page

    return None


def find_first_search_result_locator(page, creator_name):
    name = str(creator_name).strip().lower()
    name_literal = xpath_literal(name)
    selectors = [
        "(//div[contains(@class, 'list')]//span[contains(@class, 'text-neutral-text1')])[1]",
        f"(//tr[contains(translate(normalize-space(.), 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', 'abcdefghijklmnopqrstuvwxyz'), {name_literal})])[1]",
        f"(//*[@role='row' and contains(translate(normalize-space(.), 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', 'abcdefghijklmnopqrstuvwxyz'), {name_literal})])[1]",
        f"(//*[contains(@class, 'creator') and contains(translate(normalize-space(.), 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', 'abcdefghijklmnopqrstuvwxyz'), {name_literal})])[1]",
    ]
    for xpath in selectors:
        try:
            locator = page.locator(f"xpath={xpath}").first
            locator.wait_for(state="visible", timeout=3500)
            return locator
        except Exception:
            continue
    return None


def click_point_and_capture_detail_page(page, context, x, y, job_id, description):
    before_url = page.url
    pages_before = list(context.pages)
    try:
        with context.expect_page(timeout=9000) as new_page_info:
            page.mouse.move(x + random.uniform(-18, 18), y + random.uniform(-10, 10), steps=random.randint(4, 10))
            human_pause(0.08, 0.3)
            page.mouse.click(x, y)
        detail_page = new_page_info.value
        detail_page.wait_for_load_state("domcontentloaded", timeout=30000)
        if detail_page.url and not detail_page.url.startswith("about:blank"):
            log(job_id, f"已通过{description}打开详情页：{detail_page.url}")
            return detail_page
        detail_page.close()
    except PlaywrightTimeoutError:
        pass
    except Exception as exc:
        log(job_id, f"{description}坐标点击失败：{clean_value(exc)}")

    wait_random(0.4, 0.9)
    for candidate in context.pages:
        if candidate not in pages_before:
            try:
                candidate.wait_for_load_state("domcontentloaded", timeout=15000)
                if candidate.url and not candidate.url.startswith("about:blank"):
                    log(job_id, f"检测到详情页新标签：{candidate.url}")
                    return candidate
                candidate.close()
            except Exception:
                pass

    if page.url != before_url and not (page.url or "").startswith("about:blank"):
        log(job_id, f"当前标签已进入详情页：{page.url}")
        return page

    return None


def search_and_open_detail(page, context, creator_name, job_id):
    """
    在常驻搜索页中搜索达人，并点击下方搜索结果打开详情页。
    这个流程参考用户提供的节点：填入名称 -> 回车 -> 点击结果 -> 接收新标签页。
    """
    open_search_page(page, job_id)
    try:
        page.bring_to_front()
    except Exception:
        pass

    search_input = get_search_input_for_creator_page(page)
    log(job_id, f"搜索达人：{creator_name}")
    human_fill_search_input(search_input, creator_name)
    human_pause(0.25, 0.75)
    search_input.press("Enter")
    wait_random(1.4, 2.8)

    try:
        if random.random() < 0.45:
            human_scroll_page(page, min_delta=120, max_delta=420, steps=1)
    except Exception:
        pass

    first_creator = find_first_search_result_locator(page, creator_name)
    try:
        if first_creator is None:
            raise RuntimeError("未找到稳定结构的第一条结果")
        log(job_id, "已找到下方搜索结果，准备点击第一条")
        detail_page = click_locator_and_capture_detail_page(
            page, context, first_creator, job_id, "XPath结果"
        )
        if detail_page:
            return detail_page, True
    except Exception as exc:
        log(job_id, f"XPath搜索结果未命中，改用位置点击：{clean_value(exc)}")

    try:
        scroll_to_search_results(page, creator_name, job_id)
        point = get_first_result_relative_point(page, creator_name)
        if point and point.get("ok"):
            log(job_id, f"按相对位置点击下方搜索结果：{point.get('text', '')}")
            detail_page = click_point_and_capture_detail_page(
                page, context, point["x"], point["y"], job_id, "相对位置"
            )
            if detail_page:
                return detail_page, True
    except Exception as exc:
        log(job_id, f"相对位置打开详情页失败：{clean_value(exc)}")

    log(job_id, f"未找到达人：{creator_name} 的可点击搜索结果")
    return None, False


def is_login_or_auth_page(page):
    try:
        url = (page.url or "").lower()
        title = (page.title() or "").lower()
        body_text = page.locator("body").inner_text(timeout=3000).lower()
    except Exception:
        return False

    auth_markers = [
        "account/login",
        "login",
        "log in",
        "sign in",
        "登录",
        "手机号",
        "使用邮箱登录",
        "password",
    ]
    combined = f"{url} {title} {body_text}"
    return any(marker in combined for marker in auth_markers)


def ensure_not_login_page(page):
    if is_login_or_auth_page(page):
        raise RuntimeError(
            "当前自动化 Chrome 停在 TikTok Shop 登录页。"
            "请在工具自动打开的 Chrome 窗口里登录 KYT-first，登录完成后回到本页面重新点击“开始自动执行”。"
        )


def open_search_page(page, job_id):
    current_url = page.url
    if "affiliate.tiktokshopglobalselling.com/connection/creator" not in current_url:
        log(job_id, "打开达人搜索页面")
        page.goto(SEARCH_URL, wait_until="domcontentloaded", timeout=60000)
    last_error = None
    for attempt in range(4):
        try:
            page.wait_for_load_state("domcontentloaded", timeout=30000)
            human_pause(0.35, 0.9)
            ensure_not_login_page(page)
            find_search_input(page)
            return
        except Exception as exc:
            last_error = exc
            text = clean_value(exc)
            if "Execution context was destroyed" in text or "navigation" in text or attempt < 2:
                human_pause(0.8, 1.6)
                continue
            break
    raise last_error


def search_creator(page, creator_name, job_id):
    search_input = find_search_input(page)
    log(job_id, f"搜索达人：{creator_name}")
    search_input.click()
    human_type(search_input, creator_name)
    wait_random(0.12, 0.35)
    search_input.press("Enter")
    wait_random(0.8, 1.6)


def click_autocomplete_suggestion(page, creator_name, job_id):
    before_url = page.url
    clicked = page.evaluate(
        """
        (creatorName) => {
          const needle = String(creatorName || '').trim().toLowerCase();
          const textOf = (el) => (el.innerText || el.textContent || '').replace(/\\s+/g, ' ').trim();
          const visible = (el) => {
            const rect = el.getBoundingClientRect();
            const style = window.getComputedStyle(el);
            return rect.width > 8 && rect.height > 8 && style.display !== 'none' && style.visibility !== 'hidden';
          };
          const input = Array.from(document.querySelectorAll('input')).find(el => visible(el) && String(el.value || '').toLowerCase().includes(needle));
          const inputRect = input ? input.getBoundingClientRect() : { left: 0, right: innerWidth, bottom: 0 };
          const candidates = Array.from(document.querySelectorAll('body *'))
            .filter(visible)
            .map(el => ({ el, text: textOf(el), rect: el.getBoundingClientRect() }))
            .filter(x => x.text && x.text.toLowerCase().includes(needle))
            .filter(x => x.rect.top >= inputRect.bottom - 8 && x.rect.top < inputRect.bottom + 260)
            .filter(x => x.rect.left >= inputRect.left - 80 && x.rect.left < inputRect.right + 260)
            .sort((a, b) => {
              const aExact = a.text.toLowerCase() === needle ? 0 : 1;
              const bExact = b.text.toLowerCase() === needle ? 0 : 1;
              return aExact - bExact || a.rect.top - b.rect.top || a.text.length - b.text.length;
            });
          const best = candidates[0];
          if (!best) return { ok: false, reason: 'no autocomplete candidate' };
          let target = best.el;
          for (let i = 0; i < 4 && target.parentElement; i++) {
            const parent = target.parentElement;
            const pText = textOf(parent);
            const pRect = parent.getBoundingClientRect();
            if (pText.toLowerCase().includes(needle) && pRect.height <= 130 && pRect.width <= 760) {
              target = parent;
            }
          }
          target.scrollIntoView({ block: 'center', inline: 'center' });
          target.click();
          return { ok: true, text: best.text.slice(0, 160) };
        }
        """,
        creator_name,
    )
    if clicked and clicked.get("ok"):
        log(job_id, f"已点击搜索下拉结果：{clicked.get('text', '')}")
        try:
            page.wait_for_function("url => location.href !== url", before_url, timeout=10000)
            wait_random(0.8, 1.3)
            if (page.url or "").startswith("about:blank"):
                log(job_id, "点击下拉结果后进入空白页，已返回搜索页并改用列表兜底")
                try:
                    page.go_back(wait_until="domcontentloaded", timeout=15000)
                except Exception:
                    page.goto(SEARCH_URL, wait_until="domcontentloaded", timeout=60000)
                return False
            return True
        except Exception:
            wait_random(0.4, 0.8)
            return False
    return False


def search_creator(page, creator_name, job_id):
    search_input = find_search_input(page)
    log(job_id, f"搜索达人：{creator_name}")
    search_input.click()
    human_type(search_input, creator_name)
    try:
        debug_state = page.evaluate(
            """
            () => {
              const marked = document.querySelector('input[data-codex-search-input="1"]');
              const rect = marked ? marked.getBoundingClientRect() : null;
              const menuItems = Array.from(document.querySelectorAll('[role="menuitem"], .core-dropdown-menu-item'))
                .map(el => (el.innerText || el.textContent || '').replace(/\\s+/g, ' ').trim())
                .filter(Boolean)
                .slice(0, 8);
              return {
                inputValue: marked ? marked.value : null,
                placeholder: marked ? marked.getAttribute('placeholder') : null,
                rect: rect ? { x: Math.round(rect.left), y: Math.round(rect.top), w: Math.round(rect.width), h: Math.round(rect.height) } : null,
                menuItems
              };
            }
            """
        )
        log(job_id, f"搜索框状态：{debug_state}")
    except Exception:
        pass
    wait_random(1.2, 1.8)
    if click_autocomplete_suggestion(page, creator_name, job_id):
        return True
    if not wait_for_search_results(page, creator_name, timeout_ms=7000):
        log(job_id, "下方结果未刷新，重新选择一次搜索下拉达人")
        try:
            search_input.click()
            wait_random(0.4, 0.8)
            click_autocomplete_suggestion(page, creator_name, job_id)
        except Exception as exc:
            log(job_id, f"重新选择下拉达人失败：{clean_value(exc)}")
    scroll_to_search_results(page, creator_name, job_id)
    wait_random(1.2, 2.0)
    log(job_id, "已选择下拉达人，准备点击下方搜索结果")
    try:
        if not wait_for_search_results(page, creator_name, timeout_ms=9000):
            search_input.press("Enter")
    except Exception:
        pass
    wait_random(0.8, 1.5)
    return False


def scroll_to_search_results(page, creator_name, job_id):
    if (page.url or "").startswith("about:blank"):
        log(job_id, "页面跳到空白页，正在返回达人搜索页")
        try:
            page.go_back(wait_until="domcontentloaded", timeout=15000)
        except Exception:
            page.goto(SEARCH_URL, wait_until="domcontentloaded", timeout=60000)
        return

    try:
        page.evaluate(
            """
            () => {
              const table = document.querySelector('.core-table, table');
              if (table) {
                table.scrollIntoView({ block: 'center', inline: 'nearest' });
                return;
              }
              window.scrollBy({ top: 620, left: 0, behavior: 'instant' });
            }
            """
        )
        page.mouse.wheel(0, random.randint(420, 760))
        log(job_id, "已下滑到搜索结果区域")
    except Exception as exc:
        log(job_id, f"下滑到搜索结果区域失败：{clean_value(exc)}")
    wait_random(1.0, 1.8)


def click_find_creators_button(page, job_id):
    target = page.evaluate(
        """
        () => {
          const textOf = (el) => (el.innerText || el.textContent || '').replace(/\\s+/g, ' ').trim();
          const visible = (el) => {
            const rect = el.getBoundingClientRect();
            const style = window.getComputedStyle(el);
            return rect.width > 12 && rect.height > 12 && style.visibility !== 'hidden' && style.display !== 'none';
          };
          const candidates = Array.from(document.querySelectorAll('button, [role="button"], a'))
            .filter(visible)
            .map(el => ({ el, text: textOf(el), rect: el.getBoundingClientRect() }))
            .filter(x => /find creators|search creators|查找达人|寻找达人|搜索达人/i.test(x.text))
            .sort((a, b) => a.rect.top - b.rect.top || a.rect.left - b.rect.left);
          const best = candidates[0];
          if (!best) return { ok: false };
          return {
            ok: true,
            x: best.rect.left + best.rect.width / 2,
            y: best.rect.top + best.rect.height / 2,
            text: best.text.slice(0, 80)
          };
        }
        """
    )
    if not target or not target.get("ok"):
        return False
    log(job_id, f"点击刷新达人列表按钮：{target.get('text', 'Find creators')}")
    page.mouse.click(target["x"], target["y"])
    return True


def click_first_result(page):
    # 这里使用多组兜底选择器。平台页面更新时，优先微调这一段。
    result_selectors = [
        "[data-e2e*='creator'] a",
        "[data-testid*='creator'] a",
        "a[href*='creator']",
        "tr a",
        ".creator-card a",
        ".card a",
    ]
    for selector in result_selectors:
        try:
            loc = page.locator(selector).first
            loc.wait_for(state="visible", timeout=5000)
            loc.click(timeout=10000)
            page.wait_for_load_state("domcontentloaded", timeout=30000)
            wait_random(1.0, 2.0)
            return
        except Exception:
            continue
    raise RuntimeError("未找到搜索结果第一项，可能无结果或页面选择器已变化。")


def wait_for_search_results(page, creator_name, timeout_ms=12000):
    try:
        page.wait_for_function(
            """
            (name) => {
              const needle = String(name || '').toLowerCase();
              const text = (el) => (el.innerText || el.textContent || '').toLowerCase();
              return Array.from(document.querySelectorAll('.core-table tbody tr, table tbody tr, [role="row"]'))
                .some(el => {
                  const rowText = text(el);
                  return rowText.includes(needle) && !/^creator\\s+/i.test(rowText);
                });
            }
            """,
            creator_name,
            timeout=timeout_ms,
        )
        return True
    except Exception:
        return False


def click_first_result(page, creator_name, job_id):
    wait_for_search_results(page, creator_name)
    before_url = page.url
    clicked = page.evaluate(
        """
        (creatorName) => {
          const name = String(creatorName || '').trim().toLowerCase();
          const deny = /(invite|message|contact|sample|add|select|checkbox|邀请|联系|样品|添加|选择)/i;
          const textOf = (el) => (el.innerText || el.textContent || '').replace(/\\s+/g, ' ').trim();
          const isVisible = (el) => {
            const rect = el.getBoundingClientRect();
            const style = window.getComputedStyle(el);
            return rect.width > 4 && rect.height > 4 && style.visibility !== 'hidden' && style.display !== 'none';
          };
          const attrText = (el) => {
            try {
              return [...el.attributes].map(a => a.name + '=' + a.value).join(' ');
            } catch (_) {
              return '';
            }
          };
          const score = (el) => {
            const text = textOf(el);
            const tag = el.tagName.toLowerCase();
            let s = 0;
            if (name && text.toLowerCase().includes(name)) s += 100;
            if (tag === 'a') s += 25;
            if (tag === 'tr') s += 22;
            if (/creator|达人/i.test((el.getAttribute('href') || '') + ' ' + el.className + ' ' + attrText(el))) s += 22;
            if (deny.test(text)) s -= 90;
            if (text.length > 320) s -= 20;
            s -= Math.max(0, el.getBoundingClientRect().top) / 1000;
            return s;
          };
          const selectors = [
            'a[href*="creator"]',
            '[data-e2e*="creator"] a',
            '[data-testid*="creator"] a',
            '[data-e2e*="creator"]',
            '[data-testid*="creator"]',
            'table tbody tr',
            '[role="row"]',
            '.creator-card',
            '.card'
          ];
          const seen = new Set();
          const candidates = [];
          for (const selector of selectors) {
            for (const el of document.querySelectorAll(selector)) {
              if (seen.has(el) || !isVisible(el)) continue;
              seen.add(el);
              const text = textOf(el);
              if (!text || deny.test(text)) continue;
              candidates.push({ el, score: score(el), text });
            }
          }
          candidates.sort((a, b) => b.score - a.score);
          const best = candidates.find(x => x.score > 0) || candidates[0];
          if (!best) return { ok: false, reason: 'no candidate' };
          const target = best.el.matches('a') ? best.el : (best.el.querySelector('a[href*="creator"], a') || best.el);
          target.scrollIntoView({ block: 'center', inline: 'center' });
          target.click();
          return { ok: true, text: best.text.slice(0, 160), score: best.score };
        }
        """,
        creator_name,
    )

    if not clicked or not clicked.get("ok"):
        raise RuntimeError(f"未找到可点击的达人搜索结果：{clicked}")

    log(job_id, f"已点击搜索结果：{clicked.get('text', '')}")
    try:
        page.wait_for_load_state("domcontentloaded", timeout=20000)
    except Exception:
        pass
    wait_random(0.8, 1.4)

    if page.url == before_url:
        try:
            page.wait_for_function("url => location.href !== url", before_url, timeout=8000)
        except Exception:
            pass

    if page.url == before_url:
        raise RuntimeError("已点击第一条结果，但页面没有进入达人详情页，请检查搜索结果区域选择器。")


def mouse_click_and_wait(page, x, y, before_url, job_id):
    try:
        with page.context.expect_page(timeout=8000) as page_info:
            page.mouse.click(x, y)
        new_page = page_info.value
        try:
            new_page.wait_for_load_state("domcontentloaded", timeout=15000)
            target_url = new_page.url
            if target_url and not target_url.startswith("about:blank"):
                log(job_id, f"检测到新标签页：{target_url}")
                page.goto(target_url, wait_until="domcontentloaded", timeout=30000)
                new_page.close()
                return True
            new_page.close()
        except Exception as exc:
            log(job_id, f"处理新标签页失败：{clean_value(exc)}")
    except PlaywrightTimeoutError:
        pass
    except Exception as exc:
        log(job_id, f"等待新标签页时出现异常：{clean_value(exc)}")

    wait_random(0.25, 0.55)

    try:
        page.wait_for_function("url => location.href !== url", before_url, timeout=9000)
    except Exception:
        pass
    wait_random(0.45, 0.9)
    return page.url != before_url and not (page.url or "").startswith("about:blank")


def locator_click_and_wait(page, locator, before_url, job_id, position=None):
    clicked = False
    try:
        with page.context.expect_page(timeout=7000) as page_info:
            locator.click(position=position, timeout=10000)
            clicked = True
        new_page = page_info.value
        try:
            new_page.wait_for_load_state("domcontentloaded", timeout=15000)
            target_url = new_page.url
            if target_url and not target_url.startswith("about:blank"):
                log(job_id, f"检测到新标签页：{target_url}")
                page.goto(target_url, wait_until="domcontentloaded", timeout=30000)
                new_page.close()
                return True
            new_page.close()
        except Exception as exc:
            log(job_id, f"处理新标签页失败：{clean_value(exc)}")
    except PlaywrightTimeoutError:
        pass
    except Exception as exc:
        if not clicked:
            log(job_id, f"点击元素失败：{clean_value(exc)}")
            return False

    try:
        page.wait_for_function("url => location.href !== url", before_url, timeout=7000)
    except Exception:
        pass
    wait_random(0.45, 0.9)
    return page.url != before_url and not (page.url or "").startswith("about:blank")


def click_autocomplete_suggestion(page, creator_name, job_id):
    before_url = page.url
    try:
        page.wait_for_function(
            """
            (creatorName) => {
              const needle = String(creatorName || '').trim().toLowerCase();
              const visible = (el) => {
                const rect = el.getBoundingClientRect();
                const style = getComputedStyle(el);
                return rect.width > 8 && rect.height > 8 && style.display !== 'none' && style.visibility !== 'hidden';
              };
              return Array.from(document.querySelectorAll('[role="menuitem"], .core-dropdown-menu-item'))
                .some(el => visible(el) && (el.innerText || el.textContent || '').toLowerCase().includes(needle));
            }
            """,
            creator_name,
            timeout=8000,
        )
    except Exception:
        pass
    target = page.evaluate(
        """
        (creatorName) => {
          const needle = String(creatorName || '').trim().toLowerCase();
          const textOf = (el) => (el.innerText || el.textContent || '').replace(/\\s+/g, ' ').trim();
          const visible = (el) => {
            const rect = el.getBoundingClientRect();
            const style = window.getComputedStyle(el);
            return rect.width > 8 && rect.height > 8 && style.display !== 'none' && style.visibility !== 'hidden';
          };
          const input = Array.from(document.querySelectorAll('input')).find(el => visible(el) && String(el.value || '').toLowerCase().includes(needle));
          const inputRect = input ? input.getBoundingClientRect() : { left: 0, right: innerWidth, bottom: 0 };
          const menuItems = Array.from(document.querySelectorAll('[role="menuitem"], .core-dropdown-menu-item'));
          const source = menuItems.length ? menuItems : Array.from(document.querySelectorAll('body *'));
          const candidates = source
            .filter(visible)
            .map(el => ({ el, text: textOf(el), rect: el.getBoundingClientRect() }))
            .filter(x => x.text && x.text.toLowerCase().includes(needle))
            .filter(x => x.rect.top >= inputRect.bottom - 8 && x.rect.top < inputRect.bottom + 280)
            .filter(x => x.rect.left >= inputRect.left - 90 && x.rect.left < inputRect.right + 300)
            .sort((a, b) => {
              const aFirst = a.text.toLowerCase().split(/\\s+/)[0] === needle ? 0 : 1;
              const bFirst = b.text.toLowerCase().split(/\\s+/)[0] === needle ? 0 : 1;
              const aExact = a.text.toLowerCase() === needle ? 0 : 1;
              const bExact = b.text.toLowerCase() === needle ? 0 : 1;
              return aFirst - bFirst || aExact - bExact || a.rect.top - b.rect.top || a.text.length - b.text.length;
            });
          const best = candidates[0];
          if (!best) return { ok: false, reason: 'no autocomplete candidate' };
          let row = best.el;
          for (let i = 0; i < 5 && row.parentElement; i++) {
            const parent = row.parentElement;
            const pText = textOf(parent);
            const pRect = parent.getBoundingClientRect();
            if (pText.toLowerCase().includes(needle) && pRect.height <= 140 && pRect.width <= 820) {
              row = parent;
            }
          }
          const rect = row.getBoundingClientRect();
          return {
            ok: true,
            x: rect.left + 60,
            y: rect.top + rect.height / 2,
            text: textOf(row).slice(0, 180)
          };
        }
        """,
        creator_name,
    )
    if not target or not target.get("ok"):
        return False

    log(job_id, f"准备点击搜索下拉结果：{target.get('text', '')}")
    pages_before = list(page.context.pages)
    try:
        search_box = find_search_input(page).bounding_box()
        if search_box:
            # Relative click: first creator item in the dropdown, near the avatar/text area.
            page.mouse.click(search_box["x"] + 58, search_box["y"] + search_box["height"] + 72)
        else:
            page.mouse.click(target["x"], target["y"])
    except Exception:
        page.mouse.click(target["x"], target["y"])
    wait_random(1.0, 1.8)
    pages_after = list(page.context.pages)
    new_pages = [p for p in pages_after if p not in pages_before]
    if new_pages:
        new_page = new_pages[-1]
        try:
            new_page.wait_for_load_state("domcontentloaded", timeout=15000)
            target_url = new_page.url
            if target_url and not target_url.startswith("about:blank"):
                log(job_id, f"检测到新标签页：{target_url}")
                page.goto(target_url, wait_until="domcontentloaded", timeout=30000)
                new_page.close()
                log(job_id, "已进入达人详情页")
                return True
            new_page.close()
        except Exception as exc:
            log(job_id, f"处理新标签页失败：{clean_value(exc)}")

    if page.url != before_url and not (page.url or "").startswith("about:blank"):
        log(job_id, "已进入达人详情页")
        return True

    if (page.url or "").startswith("about:blank"):
        log(job_id, "点击下拉结果后进入空白页，正在返回搜索页")
        try:
            page.go_back(wait_until="domcontentloaded", timeout=15000)
        except Exception:
            page.goto(SEARCH_URL, wait_until="domcontentloaded", timeout=60000)
    return False


def click_first_result(page, creator_name, job_id):
    wait_for_search_results(page, creator_name)
    before_url = page.url
    try:
        point = get_first_result_relative_point(page, creator_name)
        if point and point.get("ok"):
            log(job_id, f"按相对位置点击下方搜索结果：{point.get('text', '')}")
            if mouse_click_and_wait(page, point["x"], point["y"], before_url, job_id):
                return
    except Exception as exc:
        log(job_id, f"相对位置点击下方结果失败，改用坐标兜底：{clean_value(exc)}")

    target = page.evaluate(
        """
        (creatorName) => {
          const name = String(creatorName || '').trim().toLowerCase();
          const textOf = (el) => (el.innerText || el.textContent || '').replace(/\\s+/g, ' ').trim();
          const visible = (el) => {
            const rect = el.getBoundingClientRect();
            const style = window.getComputedStyle(el);
            return rect.width > 4 && rect.height > 4 && style.visibility !== 'hidden' && style.display !== 'none';
          };
          const rows = Array.from(document.querySelectorAll('.core-table tbody tr, table tbody tr, [role="row"]'))
            .filter(visible)
            .map(row => ({ row, text: textOf(row), rect: row.getBoundingClientRect() }))
            .filter(x => x.text && x.text.toLowerCase().includes(name))
            .sort((a, b) => {
              const aFirst = a.text.toLowerCase().split(/\\s+/)[0] === name ? 0 : 1;
              const bFirst = b.text.toLowerCase().split(/\\s+/)[0] === name ? 0 : 1;
              return aFirst - bFirst || a.rect.top - b.rect.top;
            });
          let best = rows[0];
          if (!best) {
            const noisy = /(filter by|product category|avg\\. commission|content type|creator agency|sort by|batch invite|batch add)/i;
            const fallback = Array.from(document.querySelectorAll('body *'))
              .filter(visible)
              .map(el => ({ row: el, text: textOf(el), rect: el.getBoundingClientRect(), cursor: getComputedStyle(el).cursor }))
              .filter(x => {
                const t = x.text.toLowerCase();
                return t.includes(name) &&
                  x.rect.top > 430 &&
                  x.rect.height >= 36 &&
                  x.rect.width >= 140 &&
                  !noisy.test(x.text) &&
                  (/pps:|invite|\\$|gmv|items sold|female|male/i.test(x.text) || x.cursor === 'pointer');
              })
              .sort((a, b) => {
                const aFirst = a.text.toLowerCase().split(/\\s+/)[0] === name ? 0 : 1;
                const bFirst = b.text.toLowerCase().split(/\\s+/)[0] === name ? 0 : 1;
                return aFirst - bFirst || a.rect.top - b.rect.top || b.rect.width * b.rect.height - a.rect.width * a.rect.height;
              });
            best = fallback[0];
          }
          if (!best) return { ok: false, reason: 'no matching table row' };
          best.row.scrollIntoView({ block: 'center', inline: 'center' });
          const rect = best.row.getBoundingClientRect();
          return {
            ok: true,
            x: rect.left + Math.min(180, Math.max(60, rect.width * 0.28)),
            y: rect.top + Math.min(rect.height / 2, 74),
            text: best.text.slice(0, 180),
            score: 1000
          };
        }
        """,
        creator_name,
    )

    if not target or not target.get("ok"):
        raise RuntimeError(f"未找到可点击的达人搜索结果：{target}")

    log(job_id, f"准备点击下方搜索结果：{target.get('text', '')}")
    if not mouse_click_and_wait(page, target["x"], target["y"], before_url, job_id):
        raise RuntimeError("已点击第一条结果，但页面没有进入达人详情页，请检查搜索结果区域选择器。")


def get_first_result_relative_point(page, creator_name):
    return page.evaluate(
        """
        (creatorName) => {
          const name = String(creatorName || '').trim().toLowerCase();
          const textOf = (el) => (el.innerText || el.textContent || '').replace(/\\s+/g, ' ').trim();
          const visible = (el) => {
            const rect = el.getBoundingClientRect();
            const style = window.getComputedStyle(el);
            return rect.width > 6 && rect.height > 6 && style.visibility !== 'hidden' && style.display !== 'none';
          };
          const rows = Array.from(document.querySelectorAll('.core-table tbody tr, table tbody tr, [role="row"], body *'))
            .filter(visible)
            .map(el => ({ el, text: textOf(el), rect: el.getBoundingClientRect() }))
            .filter(x => {
              const t = x.text.toLowerCase();
              return t.includes(name) &&
                x.rect.top > 360 &&
                x.rect.height >= 36 &&
                x.rect.width >= 120 &&
                !/filter by|product category|avg\\. commission|content type|creator agency|sort by|batch invite/i.test(x.text);
            })
            .sort((a, b) => {
              const aRow = /\\btr\\b/i.test(a.el.tagName) || String(a.el.className || '').includes('wrapper-row') ? 0 : 1;
              const bRow = /\\btr\\b/i.test(b.el.tagName) || String(b.el.className || '').includes('wrapper-row') ? 0 : 1;
              const aFirst = a.text.toLowerCase().split(/\\s+/)[0] === name ? 0 : 1;
              const bFirst = b.text.toLowerCase().split(/\\s+/)[0] === name ? 0 : 1;
              return aFirst - bFirst || aRow - bRow || a.rect.top - b.rect.top || b.rect.width - a.rect.width;
            });
          const best = rows[0];
          if (best) {
            best.el.scrollIntoView({ block: 'center', inline: 'nearest' });
            const r = best.el.getBoundingClientRect();
            return {
              ok: true,
              x: r.left + Math.min(190, Math.max(80, r.width * 0.22)),
              y: r.top + Math.min(70, Math.max(24, r.height * 0.45)),
              text: best.text.slice(0, 180)
            };
          }

          const table = document.querySelector('.core-table, table');
          if (table) {
            const r = table.getBoundingClientRect();
            return {
              ok: true,
              x: r.left + 180,
              y: Math.min(window.innerHeight - 80, Math.max(120, r.top + 115)),
              text: 'table-relative-fallback'
            };
          }
          return {
            ok: true,
            x: Math.min(window.innerWidth - 120, 420),
            y: Math.min(window.innerHeight - 100, 620),
            text: 'viewport-relative-fallback'
          };
        }
        """,
        creator_name,
    )


def clean_value(value):
    if value is None:
        return ""
    value = re.sub(r"\s+", " ", str(value)).strip()
    value = value.replace("\u200b", "").replace("\xa0", " ")
    return value


CREATOR_DETAIL_XPATHS = {
    "达人评价": [
        "//span[contains(@class, 'flex')][contains(@class, 'items-center')][contains(@class, 'text-neutral-text1')]/span[1]",
    ],
    "GMV": [
        "//div[contains(@class, 'pr-24')]//div[1]/div[contains(@class, 'creator_video_data_card_trigger_is_display')]//span[@data-e2e='0bc7b49d-b8b3-02d5'][contains(@class, 'text-head-l')]",
    ],
    "成交件数": [
        "(//div[contains(@class, 'creator_video_data_card_trigger_is_display')]//span[@data-e2e='0bc7b49d-b8b3-02d5'][contains(@class, 'text-head-l')])[2]",
        "//div[contains(@class, 'creator_video_data_card_trigger_is_display')]//span[@data-e2e='0bc7b49d-b8b3-02d5'][substring(normalize-space(.), string-length(normalize-space(.)) - string-length('万') + 1) = '万'][contains(@class, 'text-head-l')]",
    ],
    "千次曝光成交金额/GPM": [
        "//div[3]/div[contains(@class, 'creator_video_data_card_trigger_is_display')]//span[@data-e2e='0bc7b49d-b8b3-02d5'][starts-with(normalize-space(.), '$')][contains(@class, 'text-head-l')]",
    ],
    "客单价": [
        "//div[4]/div[contains(@class, 'creator_video_data_card_trigger_is_display')]//span[@data-e2e='0bc7b49d-b8b3-02d5'][starts-with(normalize-space(.), '$')][contains(@class, 'text-head-l')]",
    ],
    "预计发布率": [
        "//div[1]/div[contains(@class, 'creator_video_data_card_trigger_is_display')]//span[@data-e2e='0bc7b49d-b8b3-02d5'][contains(., '%')][contains(@class, 'text-head-l')]",
    ],
    "视频GPM": [
        "//div[@data-e2e='e4af3b5a-a87c-dfbd']//div[contains(@class, 'creator_video_data_card_trigger_is_display')]//span[@data-e2e='0095ec1d-a3b3-401a'][contains(@class, 'text-head-l')]",
    ],
    "视频数": [
        "//div[13][@data-e2e='e4af3b5a-a87c-dfbd']//div[2]/div[contains(@class, 'creator_video_data_card_trigger_is_display')]//span[@data-e2e='0bc7b49d-b8b3-02d5']",
    ],
    "平均视频播放量": [
        "//div[13][@data-e2e='e4af3b5a-a87c-dfbd']//div[3]/div[contains(@class, 'creator_video_data_card_trigger_is_display')]//span[@data-e2e='0bc7b49d-b8b3-02d5']",
    ],
    "视频平均互动率": [
        "//div[@data-e2e='e4af3b5a-a87c-dfbd']//div[4]/div[contains(@class, 'creator_video_data_card_trigger_is_display')]//span[@data-e2e='0bc7b49d-b8b3-02d5'][contains(., '%')]",
    ],
}

CATEGORY_NAME_XPATHS = [
    "//div[contains(@class, 'ecom-data-overflow-text-content')][normalize-space(.)='Beauty & Personal Care']",
    "(//div[@data-e2e='01d39cce-708e-bf0e']//div[contains(@class, 'pcm-pc-legend-name')]//div[contains(@class, 'ecom-data-overflow-text-content')])[1]",
    "(//div[@data-e2e='01d39cce-708e-bf0e']//div[contains(@class, 'ecom-data-overflow-text-content')])[1]",
]

CATEGORY_VALUE_XPATHS = [
    "//div[@data-e2e='01d39cce-708e-bf0e']//div[1]/div/div[contains(@class, 'pcm-pc-legend-value')]//div[@class='ecom-data-overflow-text-content']",
    "(//div[@data-e2e='01d39cce-708e-bf0e']//div[contains(@class, 'pcm-pc-legend-value')]//div[contains(@class, 'ecom-data-overflow-text-content')])[1]",
]

GENDER_XPATHS = {
    "男粉丝比例": [
        "//div[@data-e2e='cf2d5c63-63ea-cf11']//div[1]/div/div[contains(@class, 'pcm-pc-legend-value')]//div[@class='ecom-data-overflow-text-content']",
    ],
    "女粉丝比例": [
        "//div[@data-e2e='cf2d5c63-63ea-cf11']//div[2]/div/div[contains(@class, 'pcm-pc-legend-value')]//div[@class='ecom-data-overflow-text-content']",
    ],
}


def extract_first_xpath_text(page, xpaths, timeout_ms=1200):
    for xpath in xpaths:
        try:
            loc = page.locator(f"xpath={xpath}").first
            loc.wait_for(state="visible", timeout=timeout_ms)
            value = clean_value(loc.inner_text(timeout=timeout_ms))
            if value:
                return value
        except Exception:
            continue
    return ""


def extract_category_gmv_items(page, max_items=4):
    script = """
    (maxItems) => {
      const normalize = (s) => (s || '').replace(/\\s+/g, ' ').trim();
      const textOf = (el) => {
        const title = normalize(el.getAttribute && (el.getAttribute('title') || el.getAttribute('aria-label')));
        const text = normalize(el.innerText || el.textContent || '');
        return title && (text.includes('...') || title.length > text.length) ? title : text;
      };
      const visible = (el) => {
        const rect = el.getBoundingClientRect();
        const style = window.getComputedStyle(el);
        return rect.width > 2 && rect.height > 2 && style.visibility !== 'hidden' && style.display !== 'none';
      };
      const percentRe = /^-?\\d+(?:\\.\\d+)?%$/;
      const badNameRe = /GMV by product category|按商品类目查看\\s*GMV|Product category|商品类目|help|tooltip/i;

      const countPercents = (el) => {
        const matches = normalize(el.innerText || el.textContent || '').match(/-?\\d+(?:\\.\\d+)?%/g);
        return matches ? matches.length : 0;
      };

      const containers = [];
      const known = document.querySelector("[data-e2e='01d39cce-708e-bf0e']");
      if (known) containers.push(known);

      const allVisible = Array.from(document.querySelectorAll('body *')).filter(visible);
      const heading = allVisible.find((el) => /GMV by product category|按商品类目查看\\s*GMV|Product category.*GMV|商品类目.*GMV/i.test(textOf(el)));
      if (heading) {
        let node = heading;
        for (let i = 0; i < 7 && node; i++) {
          if (countPercents(node) >= 2) {
            containers.push(node);
            break;
          }
          node = node.parentElement;
        }
      }

      allVisible
        .filter((el) => countPercents(el) >= 2 && countPercents(el) <= 8)
        .sort((a, b) => {
          const ar = a.getBoundingClientRect();
          const br = b.getBoundingClientRect();
          return (ar.width * ar.height) - (br.width * br.height);
        })
        .slice(0, 8)
        .forEach((el) => containers.push(el));

      const seenContainers = new Set();
      const uniqueContainers = containers.filter((el) => {
        if (!el || seenContainers.has(el)) return false;
        seenContainers.add(el);
        return true;
      });

      const buildFromContainer = (container) => {
        const nodes = Array.from(container.querySelectorAll('*'))
          .filter(visible)
          .map((el) => ({ el, text: textOf(el), rect: el.getBoundingClientRect() }))
          .filter((x) => x.text && x.text.length <= 120);

        const percentNodes = nodes
          .filter((x) => percentRe.test(x.text))
          .sort((a, b) => a.rect.top - b.rect.top || a.rect.left - b.rect.left);

        const pairs = [];
        for (const percentNode of percentNodes) {
          const sameRow = nodes
            .filter((x) => x.el !== percentNode.el)
            .filter((x) => !percentRe.test(x.text) && !/%/.test(x.text) && !badNameRe.test(x.text))
            .filter((x) => Math.abs((x.rect.top + x.rect.height / 2) - (percentNode.rect.top + percentNode.rect.height / 2)) < 18)
            .filter((x) => x.rect.left < percentNode.rect.left)
            .sort((a, b) => b.rect.left - a.rect.left || a.text.length - b.text.length);

          let name = sameRow[0] ? sameRow[0].text : '';
          if (!name) {
            let row = percentNode.el.parentElement;
            for (let i = 0; i < 5 && row; i++) {
              const rowText = textOf(row);
              const percentCount = (rowText.match(/-?\\d+(?:\\.\\d+)?%/g) || []).length;
              if (rowText.includes(percentNode.text) && rowText.length <= 180 && percentCount <= 1) {
                name = normalize(rowText.replace(percentNode.text, ''));
                break;
              }
              row = row.parentElement;
            }
          }

          name = normalize(name.replace(/^[-•●\\s]+/, '').replace(/\\s+$/, ''));
          if (name && !/%/.test(name) && !badNameRe.test(name)) {
            pairs.push({ name, value: percentNode.text });
          }
        }

        const unique = [];
        const seen = new Set();
        for (const pair of pairs) {
          const key = `${pair.name}|${pair.value}`.toLowerCase();
          if (seen.has(key)) continue;
          seen.add(key);
          unique.push(pair);
          if (unique.length >= maxItems) break;
        }
        return unique;
      };

      for (const container of uniqueContainers) {
        const items = buildFromContainer(container);
        if (items.length >= 2) return items.slice(0, maxItems);
      }
      return [];
    }
    """
    try:
        result = page.evaluate(script, max_items)
        return [
            {"name": clean_value(item.get("name", "")), "value": clean_value(item.get("value", ""))}
            for item in (result or [])
            if clean_value(item.get("name", "")) and clean_value(item.get("value", ""))
        ][:max_items]
    except Exception:
        return []


def format_category_gmv_items(items):
    return " | ".join(f"{item['name']}: {item['value']}" for item in items if item.get("name") and item.get("value"))


def extract_category_gmv_by_xpath(page):
    items = extract_category_gmv_items(page)
    if items:
        return format_category_gmv_items(items)
    name = extract_first_xpath_text(page, CATEGORY_NAME_XPATHS)
    value = extract_first_xpath_text(page, CATEGORY_VALUE_XPATHS)
    if name and value:
        return f"{name}: {value}"
    return ""


def extract_nearby_value(page, labels):
    script = """
    (labels) => {
      const isVisible = (el) => {
        const rect = el.getBoundingClientRect();
        const style = window.getComputedStyle(el);
        return rect.width > 0 && rect.height > 0 &&
               style.visibility !== 'hidden' && style.display !== 'none';
      };
      const textOf = (el) => (el.innerText || el.textContent || '').replace(/\\s+/g, ' ').trim();
      const nodes = Array.from(document.querySelectorAll('body *'))
        .filter(isVisible)
        .map((el) => ({ el, text: textOf(el), rect: el.getBoundingClientRect() }))
        .filter((x) => x.text && x.text.length <= 160);

      const looksLikeValue = (text) => {
        if (!text) return false;
        if (labels.some((label) => text === label || text.includes(label))) return false;
        return /[0-9$%.,KMB万千亿+-]|unknown|未知|--|N\\/A/i.test(text);
      };

      for (const label of labels) {
        const labelNode = nodes.find((x) => x.text === label || x.text.includes(label));
        if (!labelNode) continue;

        const sameRow = nodes
          .filter((x) => x.el !== labelNode.el)
          .filter((x) => Math.abs((x.rect.top + x.rect.height / 2) - (labelNode.rect.top + labelNode.rect.height / 2)) < 28)
          .filter((x) => x.rect.left > labelNode.rect.left)
          .sort((a, b) => a.rect.left - b.rect.left);

        const below = nodes
          .filter((x) => x.el !== labelNode.el)
          .filter((x) => x.rect.top > labelNode.rect.bottom && x.rect.top - labelNode.rect.bottom < 140)
          .filter((x) => Math.abs(x.rect.left - labelNode.rect.left) < 260)
          .sort((a, b) => (a.rect.top - b.rect.top) || (a.rect.left - b.rect.left));

        const candidate = sameRow.concat(below).find((x) => looksLikeValue(x.text));
        if (candidate) return candidate.text;

        const parentText = textOf(labelNode.el.parentElement || labelNode.el);
        if (parentText && parentText !== labelNode.text) {
          return parentText.replace(labelNode.text, '').trim();
        }
      }
      return '';
    }
    """
    try:
        return clean_value(page.evaluate(script, labels))
    except Exception:
        return ""


def extract_category_gmv(page):
    script = """
    () => {
      const normalize = (s) => (s || '').replace(/\\s+/g, ' ').trim();
      const tables = Array.from(document.querySelectorAll('table'));
      for (const table of tables) {
        const tableText = normalize(table.innerText);
        const nearText = normalize((table.parentElement && table.parentElement.innerText) || '');
        if (/类目|Category|GMV/i.test(nearText + ' ' + tableText)) {
          const rows = Array.from(table.querySelectorAll('tr')).map((tr) =>
            Array.from(tr.querySelectorAll('th,td')).map((td) => normalize(td.innerText)).filter(Boolean).join(': ')
          ).filter(Boolean);
          if (rows.length) return rows.join(' | ');
        }
      }

      const all = Array.from(document.querySelectorAll('body *'));
      const label = all.find((el) => /按商品类目查看\\s*GMV|Category.*GMV|GMV.*Category/i.test(normalize(el.innerText)));
      if (!label) return '';
      const box = label.closest('section,div,article') || label.parentElement;
      const lines = normalize(box ? box.innerText : label.innerText)
        .split(/(?=\\$|[A-Za-z\\u4e00-\\u9fa5].*?[0-9])/)
        .map(normalize)
        .filter(Boolean)
        .slice(0, 20);
      return lines.join(' | ');
    }
    """
    try:
        return clean_value(page.evaluate(script))
    except Exception:
        return ""


def extract_gender_ratio(page):
    script = """
    () => {
      const text = (document.body.innerText || '').replace(/\\s+/g, ' ');
      const malePatterns = [
        /男(?:性)?[^0-9%]{0,20}([0-9.]+%)/i,
        /Male[^0-9%]{0,20}([0-9.]+%)/i
      ];
      const femalePatterns = [
        /女(?:性)?[^0-9%]{0,20}([0-9.]+%)/i,
        /Female[^0-9%]{0,20}([0-9.]+%)/i
      ];
      const pick = (patterns) => {
        for (const pattern of patterns) {
          const match = text.match(pattern);
          if (match) return match[1];
        }
        return '';
      };
      return { male: pick(malePatterns), female: pick(femalePatterns) };
    }
    """
    try:
        result = page.evaluate(script)
        return clean_value(result.get("male", "")), clean_value(result.get("female", ""))
    except Exception:
        return "", ""


def extract_creator_data(page, creator_name):
    data = {
        "采集时间": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "达人名称": creator_name,
        "状态": "成功",
        "错误信息": "",
        "详情页URL": page.url,
    }

    warm_up_detail_page(page)

    try:
        page.locator(
            "xpath=//div[contains(@class, 'creator_video_data_card_trigger_is_display')]"
        ).first.wait_for(state="visible", timeout=15000)
    except Exception:
        pass

    for output_field, xpaths in CREATOR_DETAIL_XPATHS.items():
        data[output_field] = extract_first_xpath_text(page, xpaths)

    for output_field, labels in FIELD_LABELS.items():
        if not data.get(output_field):
            data[output_field] = extract_nearby_value(page, labels)

    category_items = extract_category_gmv_items(page, max_items=4)
    data["按商品类目查看 GMV"] = format_category_gmv_items(category_items) or extract_category_gmv_by_xpath(page) or extract_category_gmv(page)
    for index in range(1, 5):
        item = category_items[index - 1] if len(category_items) >= index else {}
        data[f"类目{index}名称"] = item.get("name", "")
        data[f"类目{index}GMV占比"] = item.get("value", "")

    data["男粉丝比例"] = extract_first_xpath_text(page, GENDER_XPATHS["男粉丝比例"])
    data["女粉丝比例"] = extract_first_xpath_text(page, GENDER_XPATHS["女粉丝比例"])
    if not data["男粉丝比例"] or not data["女粉丝比例"]:
        male, female = extract_gender_ratio(page)
        data["男粉丝比例"] = data["男粉丝比例"] or male
        data["女粉丝比例"] = data["女粉丝比例"] or female
    return data


def recover_to_search_page(page, job_id):
    try:
        page.go_back(wait_until="domcontentloaded", timeout=20000)
        wait_random(0.8, 1.5)
        find_search_input(page)
        return
    except Exception:
        pass

    log(job_id, "返回搜索页恢复流程")
    page.goto(SEARCH_URL, wait_until="domcontentloaded", timeout=60000)
    wait_random(1.0, 2.0)


def run_scraper(job_id, excel_path, output_path, filter_rules=None):
    set_job_status(job_id, "running", str(output_path))
    ensure_output_workbook(output_path)
    browser = None
    context = None
    filter_rules = filter_rules or []
    kept_count = 0
    filtered_count = 0

    try:
        names, column = read_creator_names(excel_path)
        log(job_id, f"读取 Excel 成功，使用列：{column}，共 {len(names)} 个达人")
        if filter_rules:
            log(job_id, "已启用初步筛查：" + describe_filter_rules(filter_rules))
        if not names:
            raise RuntimeError("Excel 中没有可用的达人名称。")

        with sync_playwright() as p:
            if USE_EXISTING_CHROME_CDP:
                if AUTO_START_DEBUG_CHROME:
                    start_debug_chrome(job_id)
                elif not is_cdp_available():
                    raise RuntimeError(
                        "KYT-first Chrome 调试端口 9223 不可用。请用 remote-debugging-port=9223 启动 KYT-first Chrome 后重试。"
                    )

                log(job_id, f"通过 CDP 接管 Chrome：{CDP_URL}")
                browser = p.chromium.connect_over_cdp(CDP_URL)
                context = browser.contexts[0] if browser.contexts else browser.new_context()
                page = context.pages[0] if context.pages else context.new_page()
            else:
                if is_automation_chrome_running():
                    raise RuntimeError(
                        "检测到自动化浏览器仍在运行。请先在该 Chrome 中完成 KYT-first 登录，"
                        "然后关闭它，再点击“开始自动执行”。"
                    )
                Path(AUTOMATION_USER_DATA_DIR).mkdir(parents=True, exist_ok=True)
                log(job_id, "启动自动化 Chrome 环境并复用已登录状态")
                context = p.chromium.launch_persistent_context(
                    AUTOMATION_USER_DATA_DIR,
                    channel="chrome",
                    headless=False,
                    args=[
                        "--disable-blink-features=AutomationControlled",
                        "--start-maximized",
                    ],
                    viewport=None,
                    slow_mo=random.randint(5, 20),
                )
                page = context.pages[0] if context.pages else context.new_page()

            page.set_default_timeout(15000)
            open_search_page(page, job_id)
            search_page = page
            next_long_break_at = random.randint(6, 10)

            for index, creator_name in enumerate(names, start=1):
                log(job_id, f"({index}/{len(names)}) 开始处理：{creator_name}")
                detail_page = None
                try:
                    open_search_page(search_page, job_id)
                    detail_page, is_found = search_and_open_detail(
                        search_page, context, creator_name, job_id
                    )
                    if not is_found or detail_page is None:
                        raise RuntimeError("未找到可点击的达人搜索结果")

                    log(job_id, "进入详情页，开始提取数据")
                    detail_page.wait_for_load_state("domcontentloaded", timeout=30000)
                    wait_random(1.0, 2.0)
                    result = extract_creator_data(detail_page, creator_name)
                    passed, filter_reason = creator_passes_filters(result, filter_rules)
                    if passed:
                        append_result(output_path, result)
                        kept_count += 1
                        log(job_id, f"已写入：{creator_name}")
                    else:
                        filtered_count += 1
                        log(job_id, f"已筛掉：{creator_name}（{filter_reason}）")

                    if detail_page != search_page:
                        detail_page.close()
                        detail_page = None
                        search_page.bring_to_front()
                    else:
                        recover_to_search_page(search_page, job_id)
                    wait_random(1.0, 3.0)
                    if index < len(names) and index == next_long_break_at:
                        break_seconds = random.uniform(7.0, 15.0)
                        log(job_id, f"短暂休息 {break_seconds:.1f} 秒后继续")
                        time.sleep(break_seconds)
                        next_long_break_at += random.randint(6, 10)

                except Exception as item_error:
                    error_text = clean_value(str(item_error))[:500]
                    log(job_id, f"{creator_name} 失败：{error_text}")
                    failed_row = {
                        "采集时间": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                        "达人名称": creator_name,
                        "状态": "失败",
                        "错误信息": error_text,
                        "详情页URL": detail_page.url if detail_page else (search_page.url if search_page else ""),
                    }
                    append_result(output_path, failed_row)
                    try:
                        if detail_page and detail_page != search_page:
                            detail_page.close()
                    except Exception:
                        pass
                    try:
                        recover_to_search_page(search_page, job_id)
                    except Exception as recover_error:
                        log(job_id, f"恢复搜索页失败，重新打开首页：{clean_value(recover_error)}")
                        search_page.goto(SEARCH_URL, wait_until="domcontentloaded", timeout=60000)
                    wait_random(2.0, 4.0)
                    if index < len(names) and index == next_long_break_at:
                        break_seconds = random.uniform(7.0, 15.0)
                        log(job_id, f"短暂休息 {break_seconds:.1f} 秒后继续")
                        time.sleep(break_seconds)
                        next_long_break_at += random.randint(6, 10)

            if filter_rules:
                log(job_id, f"筛查汇总：保留 {kept_count} 个，筛掉 {filtered_count} 个。")
            log(job_id, f"全部完成，结果文件：{output_path}")
            set_job_status(job_id, "done", str(output_path))

            if USE_EXISTING_CHROME_CDP:
                browser.close()
            else:
                context.close()

    except Exception as fatal:
        log(job_id, "任务终止：" + clean_value(fatal))
        log(job_id, traceback.format_exc())
        try:
            if context:
                context.close()
        except Exception:
            pass
        try:
            if browser:
                browser.close()
        except Exception:
            pass
        set_job_status(job_id, "failed", str(output_path))


@app.route("/")
def index():
    return render_template(
        "index.html",
        default_excel=DEFAULT_TEST_EXCEL,
        default_output=default_output_path(),
        default_echotik_output=default_echotik_output_dir(),
        chrome_user_data_dir=CHROME_USER_DATA_DIR,
        automation_user_data_dir=AUTOMATION_USER_DATA_DIR,
        chrome_profile=CHROME_PROFILE_DIRECTORY,
    )




def require_admin_token():
    if not ADMIN_TOKEN:
        return True
    provided = request.headers.get("X-Admin-Token", "").strip()
    if not provided:
        auth = request.headers.get("Authorization", "")
        if auth.lower().startswith("bearer "):
            provided = auth.split(" ", 1)[1].strip()
    return provided == ADMIN_TOKEN


def json_ready(value):
    if isinstance(value, dict):
        return {str(key): json_ready(item) for key, item in value.items()}
    if isinstance(value, (list, tuple)):
        return [json_ready(item) for item in value]
    if isinstance(value, (datetime, pd.Timestamp)):
        return value.isoformat()
    if isinstance(value, Decimal):
        return float(value)
    if isinstance(value, Path):
        return str(value)
    if hasattr(value, "item"):
        try:
            return json_ready(value.item())
        except Exception:
            pass
    try:
        if pd.isna(value):
            return None
    except Exception:
        pass
    return value


def init_analysis_reports_db():
    with sqlite3.connect(ANALYSIS_REPORT_DB) as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS analysis_reports (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                filename TEXT NOT NULL,
                created_at TEXT NOT NULL,
                json_path TEXT NOT NULL
            )
            """
        )
        conn.commit()


def save_analysis_report(filename, payload):
    init_analysis_reports_db()
    created_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    stored_payload = json_ready(dict(payload))
    dark_report = (
        stored_payload.get("profile", {})
        .get("video_dashboard", {})
        .get("dark_report", {})
    )
    report_name = dark_report.get("history_name") or filename
    safe_name = re.sub(r"[^0-9A-Za-z_\-.]+", "_", report_name).strip("._") or secure_filename(filename) or "analysis_report"
    json_path = ANALYSIS_REPORT_DIR / f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_{uuid.uuid4().hex}_{safe_name}.json"
    with sqlite3.connect(ANALYSIS_REPORT_DB) as conn:
        cursor = conn.execute(
            "INSERT INTO analysis_reports (filename, created_at, json_path) VALUES (?, ?, ?)",
            (report_name, created_at, str(json_path)),
        )
        report_id = int(cursor.lastrowid)
        conn.commit()
    report_meta = {
        "id": report_id,
        "filename": report_name,
        "original_filename": filename,
        "created_at": created_at,
        "json_path": str(json_path),
    }
    stored_payload["report"] = report_meta
    json_path.write_text(json.dumps(stored_payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return report_meta, stored_payload

def fetch_analysis_reports():
    init_analysis_reports_db()
    with sqlite3.connect(ANALYSIS_REPORT_DB) as conn:
        conn.row_factory = sqlite3.Row
        rows = conn.execute(
            "SELECT id, filename, created_at, json_path FROM analysis_reports ORDER BY id DESC"
        ).fetchall()
    reports = []
    for row in rows:
        item = dict(row)
        item["display_name"] = item.get("filename")
        try:
            data = json.loads(Path(item["json_path"]).read_text(encoding="utf-8"))
            video_dashboard = data.get("profile", {}).get("video_dashboard", {})
            history_name = video_dashboard.get("dark_report", {}).get("history_name")
            if not history_name:
                date_range = video_dashboard.get("date_range", {})
                start_date = date_range.get("start")
                end_date = date_range.get("end")
                if start_date and end_date:
                    history_name = f"{start_date} 至 {end_date} 视频数据报告"
            if history_name:
                item["display_name"] = history_name
        except Exception:
            pass
        reports.append(item)
    return reports

def delete_analysis_report(report_id):
    init_analysis_reports_db()
    with sqlite3.connect(ANALYSIS_REPORT_DB) as conn:
        conn.row_factory = sqlite3.Row
        row = conn.execute(
            "SELECT id, filename, created_at, json_path FROM analysis_reports WHERE id = ?",
            (report_id,),
        ).fetchone()
        if row is None:
            return None
        report = dict(row)
        conn.execute("DELETE FROM analysis_reports WHERE id = ?", (report_id,))
        conn.commit()
    try:
        json_path = Path(report.get("json_path", ""))
        if json_path.exists() and json_path.is_file():
            json_path.unlink()
    except Exception:
        pass
    return report


def fetch_analysis_report(report_id):
    init_analysis_reports_db()
    with sqlite3.connect(ANALYSIS_REPORT_DB) as conn:
        conn.row_factory = sqlite3.Row
        row = conn.execute(
            "SELECT id, filename, created_at, json_path FROM analysis_reports WHERE id = ?",
            (report_id,),
        ).fetchone()
    if row is None:
        return None, None
    report = dict(row)
    json_path = Path(report["json_path"])
    if not json_path.exists():
        return report, None
    return report, json.loads(json_path.read_text(encoding="utf-8"))


@app.route("/analysis")
def analysis_page():
    return render_template(
        "analysis.html",
        default_model=OLLAMA_DEFAULT_MODEL,
        default_ollama_url=OLLAMA_DEFAULT_URL,
    )


@app.route("/analysis/run", methods=["POST"])
def analysis_run():
    uploaded_file = request.files.get("data_file")
    if not uploaded_file or not uploaded_file.filename:
        return jsonify({"ok": False, "message": "请先上传 Excel 或 CSV 文件。"}), 400

    suffix = Path(uploaded_file.filename).suffix.lower()
    if suffix not in {".xlsx", ".xls", ".csv"}:
        return jsonify({"ok": False, "message": "只支持 .xlsx、.xls、.csv 文件。"}), 400

    filename = secure_filename(uploaded_file.filename)
    saved_path = ANALYSIS_UPLOAD_DIR / f"{uuid.uuid4().hex}_{filename}"
    uploaded_file.save(saved_path)

    try:
        df = load_analysis_dataframe(saved_path)
        if df.empty:
            return jsonify({"ok": False, "message": "文件中没有可分析的数据。"}), 400
        if len(df) > 50000:
            df = df.head(50000)
        profile = build_data_profile(df)
        try:
            analysis = call_ollama_analysis(
                profile=profile,
                model=request.form.get("model", "").strip() or OLLAMA_DEFAULT_MODEL,
                endpoint=request.form.get("ollama_url", "").strip() or OLLAMA_DEFAULT_URL,
                focus=request.form.get("focus", "").strip(),
            )
        except URLError:
            if not ALLOW_ANALYSIS_WITHOUT_OLLAMA:
                raise
            analysis = normalize_analysis_response({
                "dashboard_title": "??????",
                "summary": "???????????????????? Ollama??????????????????",
                "key_findings": [],
                "data_quality": [],
                "recommended_actions": [],
                "chart_notes": [],
            })
        payload = {
            "ok": True,
            "filename": uploaded_file.filename,
            "profile": profile,
            "analysis": analysis,
        }
        report_meta, stored_payload = save_analysis_report(uploaded_file.filename, payload)
        stored_payload["report"] = report_meta
        return jsonify(stored_payload)
    except URLError as error:
        return jsonify({"ok": False, "message": f"无法连接 Ollama：{error}"}), 502
    except Exception as error:
        return jsonify({"ok": False, "message": f"分析失败：{clean_value(error)}"}), 500


@app.route("/api/reports")
def api_reports():
    return jsonify({"ok": True, "reports": fetch_analysis_reports()})


@app.route("/api/reports/<int:report_id>")
def api_report_detail(report_id):
    report, data = fetch_analysis_report(report_id)
    if report is None:
        return jsonify({"ok": False, "message": "历史报告不存在"}), 404
    if data is None:
        return jsonify({"ok": False, "message": "历史报告 JSON 文件不存在", "report": report}), 404
    return jsonify({"ok": True, "report": report, "data": data})


@app.route("/api/reports/<int:report_id>", methods=["DELETE"])
def api_report_delete(report_id):
    if not require_admin_token():
        return jsonify({"ok": False, "message": "????????"}), 403
    report = delete_analysis_report(report_id)
    if report is None:
        return jsonify({"ok": False, "message": "???????"}), 404
    return jsonify({"ok": True, "report": report})


@app.route("/preflight")
def preflight():
    chrome_running = is_chrome_running()
    automation_running = is_automation_chrome_running()
    profile_exists = automation_profile_exists()
    if automation_running:
        message = (
            "自动化 Chrome 正在运行。请先在其中完成 KYT-first 登录，"
            "登录完成后关闭该 Chrome，再点击“开始自动执行”。"
        )
    elif profile_exists:
        message = "自动化浏览器目录已存在。若已经登录 KYT-first，可以点击“开始自动执行”。"
    else:
        message = AUTOMATION_PROFILE_MESSAGE

    return jsonify(
        {
            "ok": True,
            "cdp_ready": False,
            "cdp_url": CDP_URL,
            "chrome_running": chrome_running,
            "automation_running": automation_running,
            "automation_profile_exists": profile_exists,
            "auto_start_debug_chrome": AUTO_START_DEBUG_CHROME,
            "chrome_user_data_dir": CHROME_USER_DATA_DIR,
            "automation_user_data_dir": AUTOMATION_USER_DATA_DIR,
            "chrome_profile": CHROME_PROFILE_DIRECTORY,
            "default_profile_blocked": False,
            "message": message,
        }
    )


@app.route("/prepare-browser", methods=["POST"])
def prepare_browser():
    try:
        open_automation_login_browser()
        return jsonify(
            {
                "ok": True,
                "message": (
                    "已打开自动化 Chrome。请在该窗口登录 KYT-first；"
                    "登录完成后关闭这个 Chrome，再回到本页点击“开始自动执行”。"
                ),
            }
        )
    except Exception as error:
        return jsonify({"ok": False, "message": clean_value(error)}), 500


@app.route("/echotik/prepare-browser", methods=["POST"])
def echotik_prepare_browser():
    try:
        open_automation_login_browser(ECHOTIK_PRODUCTS_URL)
        return jsonify(
            {
                "ok": True,
                "message": (
                    "已打开 EchoTik 自动化 Chrome。请在该窗口登录 EchoTik；"
                    "登录完成后关闭这个 Chrome，再回到本页点击“一键采集并清洗”。"
                ),
            }
        )
    except Exception as error:
        return jsonify({"ok": False, "message": clean_value(error)}), 500


@app.route("/echotik/build-creator-list", methods=["POST"])
def echotik_build_creator_list():
    try:
        data_dir = request.form.get("echotik_data_dir", "").strip().strip('"')
        tracker_path = request.form.get("tracker_path", "").strip().strip('"')
        product_category = request.form.get("product_category", "").strip()
        product_count_raw = request.form.get("product_count", "10").strip()
        out_dir = request.form.get("echotik_out_dir", "").strip().strip('"') or default_echotik_output_dir()
        tracker_file = request.files.get("tracker_file")

        if tracker_file and tracker_file.filename:
            filename = secure_filename(tracker_file.filename)
            saved_tracker = UPLOAD_DIR / f"{uuid.uuid4().hex}_{filename}"
            tracker_file.save(saved_tracker)
            tracker_path = str(saved_tracker)

        if not data_dir:
            return jsonify({"ok": False, "message": "请填写 EchoTik JSON 文件夹路径。"}), 400
        if not tracker_path:
            return jsonify({"ok": False, "message": "请上传或填写达人跟踪表 Excel 路径。"}), 400
        if not Path(tracker_path).exists():
            return jsonify({"ok": False, "message": f"达人跟踪表不存在：{tracker_path}"}), 400

        try:
            product_count = int(product_count_raw or 10)
        except ValueError:
            product_count = 10
        product_count = max(0, min(product_count, 100))

        report = build_echotik_creator_excel(
            data_dir=data_dir,
            tracker_path=tracker_path,
            out_dir=out_dir,
            product_category=product_category,
            product_count=product_count,
        )
        return jsonify({"ok": True, "report": report, "creator_excel_path": report["xlsx"]})
    except Exception as error:
        return jsonify({"ok": False, "message": clean_value(error)}), 500


@app.route("/echotik/collect-and-clean", methods=["POST"])
def echotik_collect_and_clean():
    try:
        product_category = request.form.get("product_category", "").strip()
        product_count_raw = request.form.get("product_count", "10").strip()
        tracker_path = request.form.get("tracker_path", "").strip().strip('"')
        out_dir = request.form.get("echotik_out_dir", "").strip().strip('"') or default_echotik_output_dir()
        tracker_file = request.files.get("tracker_file")

        if tracker_file and tracker_file.filename:
            filename = secure_filename(tracker_file.filename)
            saved_tracker = UPLOAD_DIR / f"{uuid.uuid4().hex}_{filename}"
            tracker_file.save(saved_tracker)
            tracker_path = str(saved_tracker)

        if not tracker_path:
            return jsonify({"ok": False, "message": "请上传或填写达人跟踪表 Excel 路径。"}), 400
        if not Path(tracker_path).exists():
            return jsonify({"ok": False, "message": f"达人跟踪表不存在：{tracker_path}"}), 400

        try:
            product_count = int(product_count_raw or 10)
        except ValueError:
            product_count = 10
        product_count = max(1, min(product_count, 100))

        job_id = create_job()
        set_job_status(job_id, "running", out_dir)
        worker = threading.Thread(
            target=run_echotik_collect_and_clean,
            args=(job_id, product_category, product_count, tracker_path, out_dir),
            daemon=True,
        )
        worker.start()
        return jsonify({"ok": True, "job_id": job_id, "output_path": out_dir})
    except Exception as error:
        return jsonify({"ok": False, "message": clean_value(error)}), 500


@app.route("/echotik/codex-task", methods=["POST"])
def echotik_codex_task():
    try:
        product_category = request.form.get("product_category", "").strip()
        product_count_raw = request.form.get("product_count", "10").strip()
        tracker_path = request.form.get("tracker_path", "").strip().strip('"')
        out_dir = request.form.get("echotik_out_dir", "").strip().strip('"') or default_echotik_output_dir()
        tracker_file = request.files.get("tracker_file")

        if tracker_file and tracker_file.filename:
            filename = secure_filename(tracker_file.filename)
            saved_tracker = UPLOAD_DIR / f"{uuid.uuid4().hex}_{filename}"
            tracker_file.save(saved_tracker)
            tracker_path = str(saved_tracker)

        if not tracker_path:
            return jsonify({"ok": False, "message": "请上传或填写达人跟踪表 Excel 路径。"}), 400
        if not Path(tracker_path).exists():
            return jsonify({"ok": False, "message": f"达人跟踪表不存在：{tracker_path}"}), 400

        try:
            product_count = int(product_count_raw or 10)
        except ValueError:
            product_count = 10
        product_count = max(1, min(product_count, 100))

        task = create_codex_task_package(product_category, product_count, tracker_path, out_dir)
        return jsonify({"ok": True, **task})
    except Exception as error:
        return jsonify({"ok": False, "message": clean_value(error)}), 500


@app.route("/echotik/analyze-excel-folder", methods=["POST"])
def echotik_analyze_excel_folder():
    try:
        product_excel_dir = request.form.get("product_excel_dir", "").strip().strip('"')
        product_category = request.form.get("product_category", "").strip()
        product_count_raw = request.form.get("product_count", "0").strip()
        tracker_path = request.form.get("tracker_path", "").strip().strip('"')
        out_dir = request.form.get("echotik_out_dir", "").strip().strip('"') or default_echotik_output_dir()
        tracker_file = request.files.get("tracker_file")
        product_files = request.files.getlist("product_excel_files")

        if tracker_file and tracker_file.filename:
            filename = secure_filename(tracker_file.filename)
            saved_tracker = UPLOAD_DIR / f"{uuid.uuid4().hex}_{filename}"
            tracker_file.save(saved_tracker)
            tracker_path = str(saved_tracker)

        if product_files and any(file.filename for file in product_files):
            product_excel_dir = str(save_uploaded_product_excel_folder(product_files))

        if not product_excel_dir:
            return jsonify({"ok": False, "message": "请上传商品达人 Excel 文件夹，或填写本地文件夹路径。"}), 400
        if not tracker_path:
            return jsonify({"ok": False, "message": "请上传或填写达人跟踪表 Excel 路径。"}), 400
        if not Path(tracker_path).exists():
            return jsonify({"ok": False, "message": f"达人跟踪表不存在：{tracker_path}"}), 400

        try:
            product_count = int(product_count_raw or 0)
        except ValueError:
            product_count = 0
        product_count = max(0, min(product_count, 10000))

        report = build_creator_excel_from_product_excel_folder(
            folder_path=product_excel_dir,
            tracker_path=tracker_path,
            out_dir=out_dir,
            product_category=product_category,
            product_count=product_count,
        )
        return jsonify({"ok": True, "report": report, "creator_excel_path": report["xlsx"]})
    except Exception as error:
        return jsonify({"ok": False, "message": clean_value(error)}), 500


@app.route("/echotik/start-analyze-excel-folder", methods=["POST"])
def echotik_start_analyze_excel_folder():
    try:
        product_excel_dir = request.form.get("product_excel_dir", "").strip().strip('"')
        product_category = request.form.get("product_category", "").strip()
        product_count_raw = request.form.get("product_count", "0").strip()
        tracker_path = request.form.get("tracker_path", "").strip().strip('"')
        out_dir = request.form.get("echotik_out_dir", "").strip().strip('"') or default_echotik_output_dir()
        tracker_file = request.files.get("tracker_file")
        product_files = request.files.getlist("product_excel_files")

        if tracker_file and tracker_file.filename:
            filename = secure_filename(tracker_file.filename)
            saved_tracker = UPLOAD_DIR / f"{uuid.uuid4().hex}_{filename}"
            tracker_file.save(saved_tracker)
            tracker_path = str(saved_tracker)

        if product_files and any(file.filename for file in product_files):
            product_excel_dir = str(save_uploaded_product_excel_folder(product_files))

        if not product_excel_dir:
            return jsonify({"ok": False, "message": "请上传商品达人 Excel 文件夹，或填写本地文件夹路径。"}), 400
        if not tracker_path:
            return jsonify({"ok": False, "message": "请上传或填写达人跟踪表 Excel 路径。"}), 400
        if not Path(tracker_path).exists():
            return jsonify({"ok": False, "message": f"达人跟踪表不存在：{tracker_path}"}), 400

        try:
            product_count = int(product_count_raw or 0)
        except ValueError:
            product_count = 0
        product_count = max(0, min(product_count, 10000))

        job_id = create_job()
        worker = threading.Thread(
            target=run_product_excel_folder_analysis,
            args=(job_id, product_excel_dir, tracker_path, out_dir, product_category, product_count),
            daemon=True,
        )
        worker.start()
        return jsonify({"ok": True, "job_id": job_id, "output_path": out_dir})
    except Exception as error:
        return jsonify({"ok": False, "message": clean_value(error)}), 500


@app.route("/start", methods=["POST"])
def start():
    uploaded_file = request.files.get("excel_file")
    local_excel_path = request.form.get("local_excel_path", "").strip().strip('"')
    output_path = normalize_output_path(request.form.get("output_path", ""))
    try:
        filter_rules = parse_filter_rules(request.form)
    except ValueError as error:
        return jsonify({"ok": False, "message": str(error)}), 400

    if uploaded_file and uploaded_file.filename:
        filename = secure_filename(uploaded_file.filename)
        excel_path = UPLOAD_DIR / f"{uuid.uuid4().hex}_{filename}"
        uploaded_file.save(excel_path)
    elif local_excel_path:
        excel_path = Path(local_excel_path)
        if not excel_path.exists():
            return jsonify({"ok": False, "message": f"本地 Excel 不存在：{excel_path}"}), 400
    else:
        return jsonify({"ok": False, "message": "请上传 Excel，或填写本地 Excel 路径。"}), 400

    job_id = create_job()
    worker = threading.Thread(
        target=run_scraper,
        args=(job_id, str(excel_path), output_path, filter_rules),
        daemon=True,
    )
    worker.start()
    return jsonify({"ok": True, "job_id": job_id, "output_path": str(output_path)})


@app.route("/logs/<job_id>")
def get_logs(job_id):
    since = int(request.args.get("since", 0))
    with jobs_lock:
        job = jobs.get(job_id)
        if not job:
            return jsonify({"ok": False, "message": "任务不存在"}), 404
        logs = job["logs"][since:]
        return jsonify(
            {
                "ok": True,
                "logs": logs,
                "next": since + len(logs),
                "status": job["status"],
                "output_path": job.get("output_path"),
            }
        )


if __name__ == "__main__":
    port = int(os.environ.get("PORT", "5000"))
    app.run(host="0.0.0.0", port=port, debug=False, threaded=True)
