#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
阿里月度报告邮件自动化同步工具 - Web版本
Flask 后端服务
"""

from __future__ import annotations

import json
import os
import re
import shutil
import smtplib
import subprocess
import sys
import traceback
import uuid
from datetime import datetime
from email import encoders
from email.mime.base import MIMEBase
from email.mime.image import MIMEImage
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from io import BytesIO
from pathlib import Path
from threading import Lock
from typing import Any, Callable

import pandas as pd
import requests
from flask import Flask, jsonify, render_template, request


BUNDLE_DIR = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
RUNTIME_DIR = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
CONFIG_FILE = RUNTIME_DIR / "config.json"
TEMP_DIR = RUNTIME_DIR / "temp"
DOWNLOAD_DIR = RUNTIME_DIR / "downloads"
APP_HOST = "127.0.0.1"
APP_PORT = 5011
ALLOWED_UPLOAD_EXTENSIONS = {".xlsx", ".xls"}
MASKED_VALUE = "***"
DEFAULT_TARGET_CHAT_IDS = ["oc_9961bb057de8bd715447559c5e63c4f2"]
DEFAULT_RECIPIENT = "ma.jinyu@vnet.com"
MONTHLY_REPORT_TRIGGER_KEYWORD = "月报生成"
AUTO_DOWNLOAD_TABLE_NAME = "高功率TOP5报表"

TEMP_DIR.mkdir(parents=True, exist_ok=True)
DOWNLOAD_DIR.mkdir(parents=True, exist_ok=True)

app = Flask(
    __name__,
    template_folder=str(BUNDLE_DIR / "templates"),
    static_folder=str(BUNDLE_DIR / "static"),
)

BITABLE_CONFIGS = [
    {
        "name": "高功率TOP5报表",
        "table_id": "tblkh6YCMYtS8nHa",
        "view_id": "vewrHJHl3v",
    },
    {
        "name": "告警分析报告",
        "table_id": "tblAGQeQ7tpV8tWt",
        "view_id": "vewrHJHl3v",
    },
]

SHEET_CONFIGS = [
    {
        "sheet_name": "机列超215功率统计",
        "key_col": "序号",
        "label": "机列超215KW",
        "image_id": "img_jilie",
        "image_title": "EA118机列超功率告警统计表",
    },
    {
        "sheet_name": "列头柜超107.5功率统计",
        "key_col": "序号",
        "label": "列头柜超107.5KW",
        "image_id": "img_liegui",
        "image_title": "EA118列头柜超功率告警统计表",
    },
    {
        "sheet_name": "机柜超18KW统计",
        "key_col": "机柜号",
        "label": "机柜超18KW",
        "image_id": "img_jigui",
        "image_title": "EA118机柜超功率告警统计表",
        "rename_columns": {"Unnamed: 1": "数据时间"},
    },
    {
        "sheet_name": "单支路超6.25KW功率",
        "key_col": "序号",
        "label": "单支路超6.25KW",
        "image_id": "img_zhilu",
        "image_title": "EA118单支路超功率告警统计表",
    },
]

DEFAULT_CONFIG = {
    "qq_email": os.getenv("QQ_EMAIL_ACCOUNT", "").strip(),
    "auth_code": os.getenv("QQ_EMAIL_AUTH_CODE", "").strip(),
    "recipient": os.getenv("DEFAULT_RECIPIENT", DEFAULT_RECIPIENT).strip(),
    "download_folder": os.getenv("DOWNLOAD_FOLDER", str(DOWNLOAD_DIR)).strip(),
    "feishu_app_id": os.getenv("FEISHU_APP_ID", "").strip(),
    "feishu_app_secret": os.getenv("FEISHU_APP_SECRET", "").strip(),
    "feishu_app_token": os.getenv("FEISHU_APP_TOKEN", "").strip(),
    "feishu_verification_token": os.getenv("FEISHU_VERIFICATION_TOKEN", "").strip(),
    "feishu_encrypt_key": os.getenv("FEISHU_ENCRYPT_KEY", "").strip(),
    "listener_target_chat_ids": [
        item
        for item in (
            value.strip() for value in os.getenv("LISTENER_TARGET_CHAT_IDS", ",".join(DEFAULT_TARGET_CHAT_IDS)).split(",")
        )
        if item
    ],
}

log_cache: list[dict[str, str]] = []
auto_report_lock = Lock()
auto_report_running_keys: set[str] = set()
CONFIG_LABELS = {
    "qq_email": "QQ邮箱",
    "auth_code": "QQ邮箱授权码",
    "recipient": "默认收件人",
    "download_folder": "下载目录",
    "feishu_app_id": "飞书 App ID",
    "feishu_app_secret": "飞书 App Secret",
    "feishu_app_token": "飞书 App Token",
    "feishu_verification_token": "飞书 Verification Token",
    "feishu_encrypt_key": "飞书 Encrypt Key",
}


def load_config() -> dict[str, Any]:
    """加载本地配置，并使用环境变量默认值兜底。"""
    config = DEFAULT_CONFIG.copy()
    config["listener_target_chat_ids"] = list(DEFAULT_CONFIG["listener_target_chat_ids"])

    if CONFIG_FILE.exists():
        try:
            saved = json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
            if isinstance(saved, dict):
                config.update(saved)
        except (OSError, json.JSONDecodeError):
            pass

    config["download_folder"] = str(Path(config.get("download_folder") or DOWNLOAD_DIR).expanduser())
    if not str(config.get("recipient", "")).strip():
        config["recipient"] = DEFAULT_CONFIG["recipient"]
    config["listener_target_chat_ids"] = normalize_chat_ids(config.get("listener_target_chat_ids"))
    return config


def save_config(config: dict[str, Any]) -> None:
    """保存配置到本地文件。"""
    payload = {
        "qq_email": str(config.get("qq_email", "")).strip(),
        "auth_code": str(config.get("auth_code", "")).strip(),
        "recipient": str(config.get("recipient", "")).strip(),
        "download_folder": str(config.get("download_folder", "")).strip(),
        "feishu_app_id": str(config.get("feishu_app_id", "")).strip(),
        "feishu_app_secret": str(config.get("feishu_app_secret", "")).strip(),
        "feishu_app_token": str(config.get("feishu_app_token", "")).strip(),
        "feishu_verification_token": str(config.get("feishu_verification_token", "")).strip(),
        "feishu_encrypt_key": str(config.get("feishu_encrypt_key", "")).strip(),
        "listener_target_chat_ids": normalize_chat_ids(config.get("listener_target_chat_ids")),
    }
    CONFIG_FILE.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def normalize_chat_ids(value: Any) -> list[str]:
    """标准化飞书会话 ID 列表。"""
    if isinstance(value, str):
        raw_items = value.split(",")
    elif isinstance(value, list):
        raw_items = value
    else:
        raw_items = []

    chat_ids: list[str] = []
    for item in raw_items:
        text = str(item).strip()
        if text and text not in chat_ids:
            chat_ids.append(text)

    return chat_ids or list(DEFAULT_TARGET_CHAT_IDS)


def add_log(message: str, level: str = "info") -> None:
    """添加一条日志到内存缓存。"""
    timestamp = datetime.now().strftime("%H:%M:%S")
    log_cache.append({"time": timestamp, "message": message, "level": level})
    if len(log_cache) > 200:
        log_cache.pop(0)


def emit_log(message: str, level: str = "info", external_log: Callable[[str, str], None] | None = None) -> None:
    """同时写入页面日志和外部日志。"""
    add_log(message, level)
    if external_log is not None:
        external_log(message, level)


def mask_secret(value: str) -> str:
    """掩码敏感字段。"""
    return MASKED_VALUE if str(value or "").strip() else ""


def require_config_values(config: dict[str, Any], keys: list[str]) -> None:
    """校验关键配置是否已填写。"""
    missing = [key for key in keys if not str(config.get(key, "")).strip()]
    if missing:
        labels = [CONFIG_LABELS.get(key, key) for key in missing]
        raise ValueError(f"请先在“配置”中填写：{', '.join(labels)}")


def get_missing_config_labels(config: dict[str, Any], keys: list[str]) -> list[str]:
    """返回缺失配置的中文标签。"""
    return [CONFIG_LABELS.get(key, key) for key in keys if not str(config.get(key, "")).strip()]


def parse_recipients(value: str) -> list[str]:
    """解析并校验多个收件人邮箱。"""
    normalized = re.sub(r"[；，]", ",", value or "")
    normalized = normalized.replace(";", ",").replace("\r", "\n")
    candidates = [item.strip().strip("<>").strip() for item in re.split(r"[\n,]+", normalized) if item.strip()]

    recipients: list[str] = []
    invalid: list[str] = []
    for email in candidates:
        if not re.fullmatch(r"[A-Za-z0-9.!#$%&'*+/=?^_`{|}~-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)+", email):
            invalid.append(email)
            continue
        if email not in recipients:
            recipients.append(email)

    if invalid:
        raise ValueError(f"以下邮箱格式无效: {', '.join(invalid)}")
    if not recipients:
        raise ValueError("请填写至少一个有效的收件人邮箱")
    return recipients


def parse_year_month(data: dict[str, Any]) -> tuple[str, int, str]:
    """解析请求中的年份和月份。"""
    year = str(data.get("year", "")).strip()
    month = str(data.get("month", "")).strip()
    subject = str(data.get("subject", "")).strip()

    if (not year or not month) and subject:
        match = re.search(r"(20\d{2})年(\d{1,2})月", subject)
        if match:
            year = year or match.group(1)
            month = month or match.group(2)

    if not re.fullmatch(r"20\d{2}", year):
        raise ValueError("请选择正确的年份")

    month_match = re.search(r"(\d{1,2})", month)
    if not month_match:
        raise ValueError("请选择正确的月份")

    month_number = int(month_match.group(1))
    if month_number < 1 or month_number > 12:
        raise ValueError("月份必须在 1-12 之间")

    return year, month_number, f"{month_number}月"


def build_email_subject(year: str, month_number: int) -> str:
    """构造默认邮件主题。"""
    return f"机柜容量及列头柜容量超电风险【{year}年{month_number}月】"


def get_previous_year_month(reference_time: datetime | None = None) -> tuple[str, int, str]:
    """基于触发时间计算上个月。"""
    current = reference_time or datetime.now().astimezone()
    year = current.year
    month = current.month - 1
    if month == 0:
        month = 12
        year -= 1
    return str(year), month, f"{month}月"


def build_month_filter(year: str, month_number: int) -> str:
    """构造 Excel 里的月份过滤片段。"""
    return f"{year}/{month_number}"


def is_path_within(path: Path, directory: Path) -> bool:
    """判断路径是否位于指定目录内。"""
    try:
        path.resolve().relative_to(directory.resolve())
        success_message = f"自动报表任务成功：{year}年{month_number}月邮件已发送至 {recipient_text}。"
        try_send_feishu_feedback(source_chat_id, success_message, config=config, external_log=external_log)
        success_message = f"自动报表任务成功：{year}年{month_number}月邮件已发送至 {recipient_text}。"
        try_send_feishu_feedback(source_chat_id, success_message, config=config, external_log=external_log)
        return True
    except ValueError:
        return False


def is_path_within_safe(path: Path, directory: Path) -> bool:
    """判断路径是否位于指定目录内。"""
    try:
        path.resolve().relative_to(directory.resolve())
        return True
    except ValueError:
        return False


def ensure_temp_file(file_path: str) -> Path:
    """只允许操作 temp 目录中的文件。"""
    path = Path(file_path).expanduser().resolve()
    if not path.exists():
        raise FileNotFoundError(f"文件不存在：{file_path}")
    if not is_path_within_safe(path, TEMP_DIR):
        raise ValueError("文件路径无效，请重新上传文件")
    return path


def sanitize_uploaded_filename(filename: str) -> str:
    """清理上传文件名并生成服务器端安全文件名。"""
    raw_name = Path(filename).name.strip()
    if not raw_name:
        raise ValueError("文件名不能为空")

    safe_name = "".join("_" if ord(char) < 32 or char in '<>:"/\\|?*' else char for char in raw_name).strip(" .")
    if not safe_name:
        raise ValueError("文件名无效")

    suffix = Path(safe_name).suffix.lower()
    if suffix not in ALLOWED_UPLOAD_EXTENSIONS:
        raise ValueError("仅支持上传 Excel 文件（.xlsx/.xls）")

    stem = Path(safe_name).stem or "report"
    token = uuid.uuid4().hex[:8]
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    return f"{stem}_{timestamp}_{token}{suffix}"


def sanitize_download_filename(filename: str, fallback_name: str) -> str:
    """清理下载附件文件名。"""
    raw_name = Path(filename).name.strip() or fallback_name
    safe_name = "".join("_" if ord(char) < 32 or char in '<>:"/\\|?*' else char for char in raw_name).strip(" .")
    return safe_name or fallback_name


def make_unique_path(directory: Path, filename: str) -> Path:
    """为文件生成不会冲突的落盘路径。"""
    candidate = directory / filename
    if not candidate.exists():
        return candidate

    stem = candidate.stem
    suffix = candidate.suffix
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    return directory / f"{stem}_{timestamp}{suffix}"


def import_file_to_temp(source_path: Path) -> Path:
    """把本地选中的 Excel 文件复制到 temp 目录。"""
    safe_filename = sanitize_uploaded_filename(source_path.name)
    target_path = (TEMP_DIR / safe_filename).resolve()
    if not is_path_within_safe(target_path, TEMP_DIR):
        raise ValueError("文件路径无效")

    shutil.copy2(source_path, target_path)
    return target_path


def clean_dataframe(dataframe: pd.DataFrame) -> pd.DataFrame:
    """移除无意义列，并处理重复列名。"""
    df = dataframe.loc[:, ~dataframe.columns.astype(str).str.contains("Unnamed", case=False, na=False)].copy()
    columns: list[str] = []
    seen: dict[str, int] = {}

    for column in df.columns:
        name = str(column).strip()
        if name in seen:
            seen[name] += 1
            columns.append(f"{name}_{seen[name]}")
        else:
            seen[name] = 0
            columns.append(name)

    df.columns = columns
    return df


def load_sheet_dataframe(file_path: Path, sheet_config: dict[str, Any], month_filter: str) -> pd.DataFrame:
    """读取单个工作表，并按月份过滤。"""
    df = pd.read_excel(file_path, sheet_name=sheet_config["sheet_name"], skiprows=1)
    rename_columns = sheet_config.get("rename_columns") or {}
    if rename_columns:
        df = df.rename(columns=rename_columns)

    df = clean_dataframe(df)

    key_col = sheet_config["key_col"]
    if key_col in df.columns:
        df = df.dropna(subset=[key_col])

    if "数据时间" in df.columns:
        df = df[df["数据时间"].astype(str).str.contains(month_filter, na=False, regex=False)]

    df["序号"] = range(1, len(df) + 1)
    return df


def load_alarm_data(file_path: Path, year: str, month_number: int) -> dict[str, pd.DataFrame]:
    """读取全部告警表。"""
    month_filter = build_month_filter(year, month_number)
    dataframes: dict[str, pd.DataFrame] = {}
    for sheet_config in SHEET_CONFIGS:
        dataframe = load_sheet_dataframe(file_path, sheet_config, month_filter)
        dataframes[sheet_config["image_id"]] = dataframe
    return dataframes


def preview_alarm_data(file_path: Path, year: str, month_number: int) -> dict[str, Any]:
    """预览全部工作表的统计结果。"""
    month_filter = build_month_filter(year, month_number)
    stats: dict[str, Any] = {}

    for sheet_config in SHEET_CONFIGS:
        label = sheet_config["label"]
        try:
            dataframe = load_sheet_dataframe(file_path, sheet_config, month_filter)
            stats[label] = len(dataframe)
            add_log(f"{label}: {len(dataframe)} 条", "success")
        except Exception as exc:
            stats[label] = f"读取失败: {exc}"
            add_log(f"读取 {sheet_config['sheet_name']} 失败: {exc}", "error")

    return stats


def compute_max_power(dataframe: pd.DataFrame) -> int:
    """计算最大功率值。"""
    if dataframe.empty or "功率" not in dataframe.columns:
        return 224

    try:
        values = (
            dataframe["功率"]
            .astype(str)
            .str.replace("KW", "", regex=False)
            .str.replace("kw", "", regex=False)
            .str.replace(",", "", regex=False)
            .str.extract(r"([0-9]+(?:\.[0-9]+)?)")[0]
            .dropna()
            .astype(float)
        )
        if values.empty:
            return 224
        return int(values.max())
    except Exception:
        return 224


def stringify_table_value(value: Any) -> str:
    """Convert table values to display-safe strings."""
    if pd.isna(value):
        return ""

    text = str(value).strip()
    if text.lower() == "nan":
        return ""
    return text


def get_display_text_width(text: str) -> int:
    """Estimate text width with wide CJK characters counted more heavily."""
    import unicodedata

    width = 0
    for character in str(text):
        if character == "\n":
            continue
        width += 2 if unicodedata.east_asian_width(character) in {"W", "F"} else 1
    return max(width, 1)


def wrap_text_to_cell(text: str, max_width: int) -> str:
    """Wrap text to fit inside a table cell without truncating."""
    normalized = str(text or "").replace("\r\n", "\n").replace("\r", "\n").strip()
    if not normalized:
        return ""

    wrapped_lines: list[str] = []
    for raw_line in normalized.split("\n"):
        line = raw_line.strip()
        if not line:
            wrapped_lines.append("")
            continue

        current = ""
        current_width = 0
        for character in line:
            character_width = get_display_text_width(character)
            if current and current_width + character_width > max_width:
                wrapped_lines.append(current.rstrip())
                current = character
                current_width = character_width
            else:
                current += character
                current_width += character_width

        if current:
            wrapped_lines.append(current.rstrip())

    return "\n".join(wrapped_lines)


def get_column_char_limit(column_name: str, values: list[str]) -> int:
    """Choose a character budget per column to balance readability and wrapping."""
    raw_width = max([get_display_text_width(column_name)] + [get_display_text_width(value) for value in values], default=8)

    if "序号" in column_name:
        return 6
    if "数据时间" in column_name or ("时间" in column_name and "时长" not in column_name):
        return min(max(raw_width, 18), 24)
    if "备注" in column_name or "说明" in column_name:
        return min(max(raw_width, 14), 18)
    if "对侧" in column_name or "PDU编号" in column_name or "支路号" in column_name:
        return min(max(raw_width, 12), 18)
    if "房间" in column_name or "机柜" in column_name:
        return min(max(raw_width, 10), 14)
    if "功率" in column_name:
        return min(max(raw_width, 10), 12)
    if "时长" in column_name:
        return min(max(raw_width, 8), 10)
    return min(max(raw_width, 8), 14)


def dataframe_to_image(dataframe: pd.DataFrame, title: str) -> bytes:
    """将 DataFrame 渲染为 PNG 图片。"""
    import matplotlib

    matplotlib.use("Agg")
    import matplotlib.pyplot as plt

    matplotlib.rcParams["font.sans-serif"] = ["SimHei", "Microsoft YaHei", "Arial Unicode MS"]
    matplotlib.rcParams["axes.unicode_minus"] = False

    display_df = dataframe.copy()
    for column in display_df.columns:
        display_df[column] = display_df[column].apply(stringify_table_value)

    column_limits = {
        column: get_column_char_limit(column, display_df[column].astype(str).tolist())
        for column in display_df.columns
    }
    wrapped_headers = [wrap_text_to_cell(column, column_limits[column]) for column in display_df.columns]
    wrapped_rows = [
        [wrap_text_to_cell(display_df.iloc[row_index, column_index], column_limits[display_df.columns[column_index]]) for column_index in range(len(display_df.columns))]
        for row_index in range(len(display_df))
    ]

    header_line_count = max((header.count("\n") + 1 for header in wrapped_headers), default=1)
    row_line_counts = [
        max((cell.count("\n") + 1 for cell in row), default=1)
        for row in wrapped_rows
    ]

    total_column_units = sum(column_limits.values()) or 1
    column_widths = [limit / total_column_units for limit in column_limits.values()]

    fig_width = min(max(total_column_units * 0.22, 18), 28)
    total_row_units = header_line_count * 1.25 + sum(max(line_count, 1) for line_count in row_line_counts)
    fig_height = min(max(2.4 + total_row_units * 0.55, 3.8), 24)

    fig = plt.figure(figsize=(fig_width, fig_height))
    grid = fig.add_gridspec(2, 1, height_ratios=[1.0, max(total_row_units, 1.0)], hspace=0.02)
    ax_title = fig.add_subplot(grid[0])
    ax_table = fig.add_subplot(grid[1])
    ax_title.axis("off")
    ax_table.axis("off")

    title_box = plt.Rectangle((0.01, 0.18), 0.98, 0.64, facecolor="#FFFF00", edgecolor="black", linewidth=2)
    ax_title.add_patch(title_box)

    title_font_size = 16 if len(title) <= 12 else 14 if len(title) <= 18 else 12
    ax_title.text(
        0.5,
        0.5,
        title,
        ha="center",
        va="center",
        fontsize=title_font_size,
        weight="bold",
        transform=ax_title.transAxes,
    )

    table = ax_table.table(
        cellText=wrapped_rows,
        colLabels=wrapped_headers,
        cellLoc="center",
        loc="upper center",
        colWidths=column_widths,
        bbox=[0.0, 0.0, 1.0, 1.0],
        colColours=["#FF8C00"] * len(display_df.columns),
    )

    body_font_size = 10 if len(display_df.columns) <= 10 else 9
    header_font_size = body_font_size + 1
    table.auto_set_font_size(False)
    table.set_fontsize(body_font_size)

    for (row_index, column_index), cell in table.get_celld().items():
        cell.PAD = 0.03
        cell.set_edgecolor("black")
        cell.set_linewidth(1.0 if row_index else 1.5)
        text = cell.get_text()
        text.set_wrap(True)
        text.set_ha("center")
        text.set_va("center")

        if row_index == 0:
            cell.set_facecolor("#FF8C00")
            text.set_color("black")
            text.set_weight("bold")
            text.set_fontsize(header_font_size)
        else:
            cell.set_facecolor("white")
            text.set_color("black")
            text.set_fontsize(body_font_size)

    header_height_units = max(header_line_count, 1) * 1.35
    body_height_units = [max(line_count, 1) * 1.0 for line_count in row_line_counts]
    total_height_units = header_height_units + sum(body_height_units) or 1.0

    header_height = header_height_units / total_height_units
    for column_index in range(len(display_df.columns)):
        table[(0, column_index)].set_height(header_height)

    for row_index, row_height_unit in enumerate(body_height_units, start=1):
        row_height = row_height_unit / total_height_units
        for column_index in range(len(display_df.columns)):
            table[(row_index, column_index)].set_height(row_height)

    fig.subplots_adjust(left=0.015, right=0.985, top=0.98, bottom=0.02)

    image_buffer = BytesIO()
    plt.savefig(
        image_buffer,
        format="png",
        dpi=200,
        bbox_inches="tight",
        facecolor="white",
        edgecolor="none",
        pad_inches=0.08,
    )
    plt.close(fig)
    image_buffer.seek(0)
    return image_buffer.getvalue()


def build_email_body(month_display: str, max_power: int, counts: dict[str, int]) -> str:
    """构造 HTML 邮件正文。"""
    return f"""<html>
<body style="font-family: Microsoft YaHei, SimHei, sans-serif; font-size: 11pt; line-height: 1.6;">
<div style="font-family: Microsoft YaHei, SimHei, sans-serif;">
<p style="margin: 0 0 10px 0;">相尧总、刹捺总&远卓总，三位好！</p>

<p style="margin: 0 0 10px 0; text-indent: 2em;">经统计{month_display}超功率情况如下：其中列头柜总功率超过215KW有<span style="color: red; font-weight: bold;">{counts['机列超215KW']}</span>个，最高功率达到<span style="color: red; font-weight: bold;">{max_power}KW</span>，超过列头柜柜设计功率，存在极高运行风险；</p>

<p style="margin: 0 0 6px 22px;">• 列头柜总功率超过215KW机柜<span style="color: red; font-weight: bold;">{counts['机列超215KW']}</span>个；</p>
<p style="margin: 0 0 6px 22px;">• 列头柜功率超过107.5KW的机柜<span style="color: red; font-weight: bold;">{counts['列头柜超107.5KW']}</span>个；</p>
<p style="margin: 0 0 6px 22px;">• 机柜功率超过18KW的机柜<span style="color: red; font-weight: bold;">{counts['机柜超18KW']}</span>个；</p>
<p style="margin: 0 0 10px 22px;">• 机柜单支路PDU功率超过6.25KW的支路<span style="color: red; font-weight: bold;">{counts['单支路超6.25KW']}</span>个；</p>

<p style="margin: 0 0 14px 0;"><b>此状态长期运行存在风险，请知悉并协调阿里业务侧尽快进行业务调整，谢谢！</b></p>

<br><p><b>1、机列超功率情况：</b></p>
<p>EA118机列超功率告警统计表</p>
</div>
<div style="text-align: center; margin: 10px 0;">
<img src="cid:img_jilie" style="max-width: 100%; height: auto; border: 1px solid #ddd;">
</div>

<div style="font-family: Microsoft YaHei, SimHei, sans-serif;">
<br><p><b>2、列头柜超功率情况：</b></p>
<p>EA118列头柜超功率告警统计表</p>
</div>
<div style="text-align: center; margin: 10px 0;">
<img src="cid:img_liegui" style="max-width: 100%; height: auto; border: 1px solid #ddd;">
</div>

<div style="font-family: Microsoft YaHei, SimHei, sans-serif;">
<br><p><b>3、机柜超功率情况：</b></p>
<p>EA118机柜超功率告警统计表</p>
</div>
<div style="text-align: center; margin: 10px 0;">
<img src="cid:img_jigui" style="max-width: 100%; height: auto; border: 1px solid #ddd;">
</div>

<div style="font-family: Microsoft YaHei, SimHei, sans-serif;">
<br><p><b>4、单支路超功率情况：</b></p>
<p>EA118单支路超功率告警统计表</p>
</div>
<div style="text-align: center; margin: 10px 0;">
<img src="cid:img_zhilu" style="max-width: 100%; height: auto; border: 1px solid #ddd;">
</div>

<br><br>
<div style="font-family: Arial, sans-serif; margin-bottom: 15px;">
<span style="color: #0066CC; font-size: 18pt; font-weight: bold;">世纪互联</span>
<span style="color: #FF6600; font-size: 14pt; font-weight: bold; margin-left: 8px;">VNET</span>
</div>
<p style="font-family: Microsoft YaHei, SimHei, sans-serif; font-size: 10pt; color: #666; line-height: 1.5;">
马进宇 共享业务中台 | DC运维事业部 | 华东1部<br>
Tel: +86 18115823710<br>
Add: 南通市经济开发区中央路108号阿里巴巴南通保税A区数据中心<br>
PRC: 226000
</p>
</body>
</html>"""


def get_table_config(table_name: str) -> dict[str, str]:
    """按名称获取多维表配置。"""
    selected_config = next((item for item in BITABLE_CONFIGS if item["name"] == table_name), None)
    if not selected_config:
        raise ValueError("未找到表格配置")
    return selected_config


def request_feishu_tenant_token(config: dict[str, Any], external_log: Callable[[str, str], None] | None = None) -> str:
    """获取飞书 tenant_access_token。"""
    emit_log("获取飞书访问令牌...", "info", external_log)
    response = requests.post(
        "https://open.feishu.cn/open-apis/auth/v3/tenant_access_token/internal",
        headers={"Content-Type": "application/json"},
        json={"app_id": config["feishu_app_id"], "app_secret": config["feishu_app_secret"]},
        timeout=30,
    )
    response.raise_for_status()
    result = response.json()
    if result.get("code") != 0:
        raise ValueError(f"获取 token 失败: {result.get('msg')}")

    emit_log("令牌获取成功", "success", external_log)
    return result["tenant_access_token"]


def send_feishu_chat_text(
    chat_id: str,
    text: str,
    config: dict[str, Any] | None = None,
    external_log: Callable[[str, str], None] | None = None,
) -> str:
    """向指定飞书群发送文本反馈。"""
    normalized_chat_id = str(chat_id or "").strip()
    message_text = str(text or "").strip()
    if not normalized_chat_id:
        raise ValueError("缺少飞书群 chat_id，无法发送反馈")
    if not message_text:
        raise ValueError("反馈内容不能为空")

    current_config = config or load_config()
    require_config_values(current_config, ["feishu_app_id", "feishu_app_secret"])
    token = request_feishu_tenant_token(current_config, external_log)

    response = requests.post(
        "https://open.feishu.cn/open-apis/im/v1/messages",
        params={"receive_id_type": "chat_id"},
        headers={"Authorization": f"Bearer {token}", "Content-Type": "application/json"},
        json={
            "receive_id": normalized_chat_id,
            "msg_type": "text",
            "content": json.dumps({"text": message_text}, ensure_ascii=False),
        },
        timeout=30,
    )
    response.raise_for_status()
    result = response.json()
    if result.get("code") != 0:
        raise ValueError(f"发送飞书反馈失败: {result.get('msg')}")

    message_id = str(result.get("data", {}).get("message_id", "")).strip()
    emit_log(f"已向飞书群发送反馈: {normalized_chat_id}", "success", external_log)
    return message_id


def try_send_feishu_feedback(
    chat_id: str | None,
    text: str,
    config: dict[str, Any] | None = None,
    external_log: Callable[[str, str], None] | None = None,
) -> None:
    """尽力发送飞书反馈，失败时仅记录日志。"""
    if not str(chat_id or "").strip():
        return

    try:
        send_feishu_chat_text(str(chat_id), text, config=config, external_log=external_log)
    except Exception as exc:
        emit_log(f"发送飞书群反馈失败: {exc}", "error", external_log)


def fetch_bitable_records(
    config: dict[str, Any],
    table_config: dict[str, str],
    token: str,
    external_log: Callable[[str, str], None] | None = None,
) -> list[dict[str, Any]]:
    """拉取指定多维表视图下的全部记录。"""
    records_url = (
        f"https://open.feishu.cn/open-apis/bitable/v1/apps/{config['feishu_app_token']}"
        f"/tables/{table_config['table_id']}/records"
    )
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    params = {"view_id": table_config["view_id"], "page_size": 500}

    all_records: list[dict[str, Any]] = []
    has_more = True
    page_token = None

    emit_log("读取表格记录...", "info", external_log)
    while has_more:
        if page_token:
            params["page_token"] = page_token
        response = requests.get(records_url, headers=headers, params=params, timeout=30)
        response.raise_for_status()
        result = response.json()
        if result.get("code") != 0:
            raise ValueError(f"获取记录失败: {result.get('msg')}")

        data_page = result.get("data", {})
        all_records.extend(data_page.get("items", []))
        has_more = data_page.get("has_more", False)
        page_token = data_page.get("page_token")

    emit_log(f"共获取 {len(all_records)} 条记录", "success", external_log)
    return all_records


def filter_records_by_year_month(records: list[dict[str, Any]], year: str, month_number: int) -> list[dict[str, Any]]:
    """按年月筛选多维表记录。"""
    month_num = f"{month_number:02d}"
    filtered_records: list[dict[str, Any]] = []

    for record in records:
        fields = record.get("fields", {})
        record_month = str(fields.get("月份", ""))
        record_year = str(fields.get("年度", ""))
        month_matches = record_month in {month_num, str(month_number)}
        year_matches = year in record_year or record_year in {"", "None"}
        if month_matches and year_matches:
            filtered_records.append(record)

    return filtered_records


def download_record_attachments(
    records: list[dict[str, Any]],
    token: str,
    download_folder: Path,
    external_log: Callable[[str, str], None] | None = None,
) -> tuple[list[dict[str, str]], list[str], list[Path]]:
    """下载记录中的全部附件。"""
    downloaded: list[dict[str, str]] = []
    errors: list[str] = []
    downloaded_paths: list[Path] = []

    for record_index, record in enumerate(records, start=1):
        fields = record.get("fields", {})
        for field_value in fields.values():
            if not isinstance(field_value, list) or not field_value:
                continue
            if not isinstance(field_value[0], dict) or "file_token" not in field_value[0]:
                continue

            for attachment in field_value:
                file_name = sanitize_download_filename(
                    attachment.get("name", ""),
                    fallback_name=f"attachment_{record_index}",
                )
                file_url = attachment.get("url")
                if not file_url:
                    errors.append(f"{file_name}: 无下载 URL")
                    emit_log(f"[ERROR] {file_name} 无下载 URL", "error", external_log)
                    continue

                save_path = make_unique_path(download_folder, file_name)
                try:
                    emit_log(f"下载: {save_path.name}", "info", external_log)
                    response = requests.get(
                        file_url,
                        headers={"Authorization": f"Bearer {token}"},
                        stream=True,
                        timeout=30,
                    )
                    if response.status_code != 200:
                        error_message = f"HTTP {response.status_code}"
                        try:
                            detail = response.json().get("msg", "")
                            if detail:
                                error_message += f" - {detail}"
                        except Exception:
                            pass
                        raise ValueError(error_message)

                    with save_path.open("wb") as handle:
                        for chunk in response.iter_content(chunk_size=8192):
                            if chunk:
                                handle.write(chunk)

                    size_kb = save_path.stat().st_size / 1024
                    emit_log(f"已保存: {save_path.name} ({size_kb:.1f}KB)", "success", external_log)
                    downloaded.append({"name": save_path.name, "size": f"{size_kb:.1f}KB"})
                    downloaded_paths.append(save_path)
                except Exception as exc:
                    errors.append(f"{save_path.name}: {exc}")
                    emit_log(f"[ERROR] {save_path.name}: {exc}", "error", external_log)

    return downloaded, errors, downloaded_paths


def select_report_file(file_paths: list[Path], external_log: Callable[[str, str], None] | None = None) -> Path:
    """从下载结果中选择用于发信的 Excel 报表。"""
    excel_files = [path for path in file_paths if path.suffix.lower() in ALLOWED_UPLOAD_EXTENSIONS]
    if not excel_files:
        raise ValueError("未下载到可发送的 Excel 报表文件")

    if len(excel_files) > 1:
        excel_files.sort(key=lambda item: item.stat().st_mtime, reverse=True)
        emit_log(f"下载到多个 Excel 报表，自动使用最新文件: {excel_files[0].name}", "info", external_log)

    return excel_files[0]


def get_excel_sheet_names(file_path: Path) -> list[str]:
    """读取 Excel 工作表名称列表。"""
    import openpyxl

    workbook = openpyxl.load_workbook(file_path, read_only=True)
    try:
        return list(workbook.sheetnames)
    finally:
        workbook.close()


def select_alarm_report_file(file_paths: list[Path], external_log: Callable[[str, str], None] | None = None) -> Path:
    """优先选择包含告警统计工作表的 Excel 文件。"""
    excel_files = [path for path in file_paths if path.suffix.lower() in ALLOWED_UPLOAD_EXTENSIONS]
    if not excel_files:
        raise ValueError("未下载到可发送的 Excel 报表文件")

    expected_names = [str(config["sheet_name"]) for config in SHEET_CONFIGS]
    ranked_files: list[tuple[int, float, Path, list[str], list[str]]] = []
    unreadable_errors: list[str] = []

    for excel_file in excel_files:
        try:
            sheet_names = get_excel_sheet_names(excel_file)
            matched_names = [sheet_name for sheet_name in expected_names if sheet_name in sheet_names]
            ranked_files.append((len(matched_names), excel_file.stat().st_mtime, excel_file, matched_names, sheet_names))
        except Exception as exc:
            unreadable_errors.append(f"{excel_file.name}: {exc}")

    if not ranked_files:
        raise ValueError(f"无法读取下载的 Excel 文件: {'; '.join(unreadable_errors)}")

    ranked_files.sort(key=lambda item: (item[0], item[1]), reverse=True)
    best_score, _mtime, best_file, matched_names, sheet_names = ranked_files[0]
    expected_count = len(expected_names)

    if len(excel_files) > 1:
        emit_log(
            f"下载到多个 Excel 报表，优先选择最匹配告警统计模板的文件: {best_file.name} "
            f"(匹配 {best_score}/{expected_count} 个工作表)",
            "info",
            external_log,
        )

    if best_score == 0:
        workbook_summaries = [f"{item[2].name}: {', '.join(item[4])}" for item in ranked_files]
        raise ValueError(f"未找到包含告警统计工作表的 Excel 文件。已检查: {' | '.join(workbook_summaries)}")

    if best_score < expected_count:
        emit_log(
            f"{best_file.name} 仅匹配到部分工作表: {', '.join(matched_names)}；实际工作表: {', '.join(sheet_names)}",
            "warning",
            external_log,
        )
    else:
        emit_log(f"已选中告警统计报表: {best_file.name}", "success", external_log)

    return best_file


def send_report_email(
    file_path: Path,
    subject: str,
    recipient: str,
    year: str,
    month_number: int,
    config: dict[str, Any] | None = None,
    external_log: Callable[[str, str], None] | None = None,
) -> str:
    """读取报表并发送邮件，返回最终收件人文本。"""
    month_label = f"{month_number}月"
    month_display = f"{year}年{month_number}月"
    recipients = parse_recipients(recipient)

    current_config = config or load_config()
    require_config_values(current_config, ["qq_email", "auth_code"])
    sender_email = current_config["qq_email"]
    auth_code = current_config["auth_code"]

    emit_log("开始发送邮件...", "info", external_log)
    emit_log(f"按 {year}年{month_label} 读取 Excel 数据", "info", external_log)

    dataframes = load_alarm_data(file_path, year, month_number)
    counts = {
        "机列超215KW": len(dataframes["img_jilie"]),
        "列头柜超107.5KW": len(dataframes["img_liegui"]),
        "机柜超18KW": len(dataframes["img_jigui"]),
        "单支路超6.25KW": len(dataframes["img_zhilu"]),
    }
    max_power = compute_max_power(dataframes["img_jilie"])
    emit_log(
        "数据统计: "
        f"机列{counts['机列超215KW']}, "
        f"列头柜{counts['列头柜超107.5KW']}, "
        f"机柜{counts['机柜超18KW']}, "
        f"支路{counts['单支路超6.25KW']}",
        "success",
        external_log,
    )

    emit_log("生成表格图片...", "info", external_log)
    images: dict[str, bytes] = {}
    for sheet_config in SHEET_CONFIGS:
        image_id = sheet_config["image_id"]
        images[image_id] = dataframe_to_image(dataframes[image_id], sheet_config["image_title"])

    html_body = build_email_body(month_display, max_power, counts)

    emit_log("正在发送邮件...", "info", external_log)
    message = MIMEMultipart("related")
    message["From"] = sender_email
    message["To"] = ", ".join(recipients)
    message["Subject"] = subject
    message.attach(MIMEText(html_body, "html", "utf-8"))

    for image_id, image_data in images.items():
        image = MIMEImage(image_data)
        image.add_header("Content-ID", f"<{image_id}>")
        message.attach(image)

    with file_path.open("rb") as handle:
        attachment = MIMEBase("application", "vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        attachment.set_payload(handle.read())
        encoders.encode_base64(attachment)
        attachment.add_header("Content-Disposition", "attachment", filename=file_path.name)
        attachment.add_header(
            "Content-Type",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
        message.attach(attachment)

    with smtplib.SMTP_SSL("smtp.qq.com", 465) as server:
        server.login(sender_email, auth_code)
        server.send_message(message, to_addrs=recipients)

    recipient_text = ", ".join(recipients)
    emit_log(f"邮件发送成功 -> {recipient_text}", "success", external_log)
    return recipient_text


def download_report_attachments(
    table_name: str,
    year: str,
    month_number: int,
    config: dict[str, Any] | None = None,
    external_log: Callable[[str, str], None] | None = None,
) -> dict[str, Any]:
    """下载指定年月的飞书月报附件。"""
    month_label = f"{month_number}月"
    current_config = config or load_config()
    require_config_values(current_config, ["feishu_app_id", "feishu_app_secret", "feishu_app_token"])

    table_config = get_table_config(table_name)
    emit_log(f"从【{table_name}】下载 {year}年{month_label} 的附件...", "info", external_log)
    token = request_feishu_tenant_token(current_config, external_log)
    all_records = fetch_bitable_records(current_config, table_config, token, external_log)
    filtered_records = filter_records_by_year_month(all_records, year, month_number)

    emit_log(f"筛选出 {len(filtered_records)} 条 {year}年{month_label} 的记录", "success", external_log)
    if not filtered_records:
        raise ValueError(f"没有找到 {year}年{month_label} 的记录")

    download_folder = Path(current_config["download_folder"]).expanduser()
    download_folder.mkdir(parents=True, exist_ok=True)
    downloaded, errors, downloaded_paths = download_record_attachments(
        filtered_records,
        token,
        download_folder,
        external_log,
    )

    emit_log(f"下载完成！成功 {len(downloaded)} 个, 失败 {len(errors)} 个", "success", external_log)
    return {
        "downloaded": downloaded,
        "errors": errors,
        "folder": str(download_folder),
        "file_paths": downloaded_paths,
    }


def handle_monthly_report_trigger(
    text_content: str,
    reference_time: datetime | None = None,
    source_chat_id: str | None = None,
    external_log: Callable[[str, str], None] | None = None,
) -> bool:
    """监听到月报生成后，自动下载上个月报表并发送到默认邮箱。"""
    normalized_text = str(text_content or "").strip()
    trigger_matched = MONTHLY_REPORT_TRIGGER_KEYWORD in normalized_text or (
        "\u6708\u62a5" in normalized_text and "\u751f\u6210" in normalized_text
    )
    if not trigger_matched:
        return False

    config = load_config()
    year, month_number, month_label = get_previous_year_month(reference_time)
    workflow_key = f"{AUTO_DOWNLOAD_TABLE_NAME}:{year}-{month_number:02d}"

    with auto_report_lock:
        if workflow_key in auto_report_running_keys:
            emit_log(f"自动流程已在处理中，跳过重复触发：{workflow_key}", "info", external_log)
            return False
        auto_report_running_keys.add(workflow_key)

    try:
        require_config_values(
            config,
            ["recipient", "feishu_app_id", "feishu_app_secret", "feishu_app_token", "qq_email", "auth_code"],
        )
        emit_log(
            f"检测到“{MONTHLY_REPORT_TRIGGER_KEYWORD}”消息，开始自动处理 {year}年{month_label}{AUTO_DOWNLOAD_TABLE_NAME}",
            "info",
            external_log,
        )
        download_result = download_report_attachments(
            AUTO_DOWNLOAD_TABLE_NAME,
            year,
            month_number,
            config=config,
            external_log=external_log,
        )
        report_file = select_alarm_report_file(download_result["file_paths"], external_log)
        temp_file = import_file_to_temp(report_file)
        subject = build_email_subject(year, month_number)
        recipient_text = send_report_email(
            temp_file,
            subject,
            str(config.get("recipient", "")).strip(),
            year,
            month_number,
            config=config,
            external_log=external_log,
        )
        emit_log(f"自动流程完成：{subject} 已发送到 {recipient_text}", "success", external_log)
        return True
    except Exception as exc:
        failure_message = f"自动报表任务失败：{year}年{month_number}月处理失败，原因：{exc}"
        emit_log(failure_message, "error", external_log)
        try_send_feishu_feedback(source_chat_id, failure_message, config=config, external_log=external_log)
        raise
    finally:
        with auto_report_lock:
            auto_report_running_keys.discard(workflow_key)


@app.route("/")
def index() -> str:
    return render_template("index.html")


@app.route("/api/config", methods=["GET"])
def get_config():
    """返回前端所需配置，并掩码敏感字段。"""
    config = load_config()
    missing_feishu = get_missing_config_labels(config, ["feishu_app_id", "feishu_app_secret", "feishu_app_token"])
    missing_email = get_missing_config_labels(config, ["qq_email", "auth_code"])
    return jsonify(
        {
            "qq_email": config.get("qq_email", ""),
            "auth_code": mask_secret(config.get("auth_code", "")),
            "recipient": config.get("recipient", ""),
            "download_folder": config.get("download_folder", ""),
            "listener_target_chat_ids": config.get("listener_target_chat_ids", []),
            "feishu_app_id": config.get("feishu_app_id", ""),
            "feishu_app_secret": mask_secret(config.get("feishu_app_secret", "")),
            "feishu_app_token": mask_secret(config.get("feishu_app_token", "")),
            "feishu_verification_token": mask_secret(config.get("feishu_verification_token", "")),
            "feishu_encrypt_key": mask_secret(config.get("feishu_encrypt_key", "")),
            "tables": BITABLE_CONFIGS,
            "missing_feishu_config": missing_feishu,
            "missing_email_config": missing_email,
        }
    )


@app.route("/api/config", methods=["POST"])
def update_config():
    """更新本地配置。"""
    try:
        data = request.get_json(silent=True) or {}
        config = load_config()
        updatable_keys = [
            "qq_email",
            "auth_code",
            "recipient",
            "download_folder",
            "feishu_app_id",
            "feishu_app_secret",
            "feishu_app_token",
            "feishu_verification_token",
            "feishu_encrypt_key",
        ]
        if "listener_target_chat_ids" in data:
            config["listener_target_chat_ids"] = normalize_chat_ids(data.get("listener_target_chat_ids"))
        for key in updatable_keys:
            if key not in data:
                continue
            value = str(data.get(key, "")).strip()
            if value and value != MASKED_VALUE:
                config[key] = value
            elif value == "":
                config[key] = ""

        save_config(config)
        add_log("配置已更新", "success")
        return jsonify({"status": "ok", "message": "配置已保存"})
    except Exception as exc:
        add_log(f"保存配置失败: {exc}", "error")
        return jsonify({"status": "error", "message": str(exc)})


@app.route("/api/logs")
def get_logs():
    """返回最近日志。"""
    return jsonify(log_cache[-50:])


@app.route("/api/upload", methods=["POST"])
def upload_file():
    """上传 Excel 文件到 temp 目录。"""
    try:
        if "file" not in request.files:
            return jsonify({"status": "error", "message": "没有文件"})

        uploaded_file = request.files["file"]
        if not uploaded_file.filename:
            return jsonify({"status": "error", "message": "没有选择文件"})

        safe_filename = sanitize_uploaded_filename(uploaded_file.filename)
        save_path = (TEMP_DIR / safe_filename).resolve()
        if not is_path_within_safe(save_path, TEMP_DIR):
            raise ValueError("文件路径无效")

        uploaded_file.save(save_path)
        add_log(f"文件已上传: {uploaded_file.filename}", "success")
        return jsonify({"status": "ok", "file_path": str(save_path)})
    except Exception as exc:
        add_log(f"上传失败: {exc}", "error")
        return jsonify({"status": "error", "message": str(exc)})


@app.route("/api/browse_file", methods=["POST"])
def browse_file():
    """打开本机文件选择对话框，默认定位到下载目录。"""
    try:
        import tkinter as tk
        from tkinter import filedialog

        config = load_config()
        initial_dir = Path(config["download_folder"]).expanduser().resolve()
        initial_dir.mkdir(parents=True, exist_ok=True)

        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        selected_file = filedialog.askopenfilename(
            title="选择 Excel 文件",
            initialdir=str(initial_dir),
            filetypes=[
                ("Excel 文件", "*.xlsx *.xls"),
                ("所有文件", "*.*"),
            ],
        )
        root.destroy()

        if not selected_file:
            return jsonify({"status": "cancelled", "message": "未选择文件"})

        source_path = Path(selected_file).expanduser().resolve()
        if source_path.suffix.lower() not in ALLOWED_UPLOAD_EXTENSIONS:
            raise ValueError("仅支持选择 Excel 文件（.xlsx/.xls）")

        temp_file = import_file_to_temp(source_path)
        add_log(f"已从下载目录选择文件: {source_path.name}", "success")
        return jsonify(
            {
                "status": "ok",
                "file_path": str(temp_file),
                "file_name": source_path.name,
                "source_folder": str(source_path.parent),
            }
        )
    except Exception as exc:
        add_log(f"浏览文件失败: {exc}", "error")
        return jsonify({"status": "error", "message": str(exc)})


@app.route("/api/preview", methods=["POST"])
def preview_data():
    """预览 Excel 统计结果。"""
    try:
        data = request.get_json(silent=True) or {}
        file_path = ensure_temp_file(str(data.get("file_path", "")))
        year, month_number, month_label = parse_year_month(data)
        add_log(f"读取文件: {file_path.name}", "info")
        add_log(f"按 {year}年{month_label} 预览数据", "info")
        stats = preview_alarm_data(file_path, year, month_number)
        add_log("数据预览完成", "success")
        return jsonify({"status": "ok", "stats": stats})
    except Exception as exc:
        add_log(f"预览失败: {exc}", "error")
        return jsonify({"status": "error", "message": str(exc)})


@app.route("/api/send_email", methods=["POST"])
def send_email():
    """生成图片并发送邮件。"""
    try:
        data = request.get_json(silent=True) or {}
        file_path = ensure_temp_file(str(data.get("file_path", "")))
        subject = str(data.get("subject", "")).strip()
        recipient = str(data.get("recipient", "")).strip()
        year, month_number, _month_label = parse_year_month(data)
        subject = subject or build_email_subject(year, month_number)
        config = load_config()
        recipient_text = send_report_email(
            file_path,
            subject,
            recipient,
            year,
            month_number,
            config=config,
        )
        return jsonify({"status": "ok", "message": f"邮件已成功发送到：{recipient_text}"})
        year, month_number, month_label = parse_year_month(data)
        month_display = f"{year}年{month_number}月"
        recipients = parse_recipients(recipient)

        config = load_config()
        require_config_values(config, ["qq_email", "auth_code"])
        sender_email = config["qq_email"]
        auth_code = config["auth_code"]

        add_log("开始发送邮件...", "info")
        add_log(f"按 {year}年{month_label} 读取 Excel 数据", "info")

        dataframes = load_alarm_data(file_path, year, month_number)
        counts = {
            "机列超215KW": len(dataframes["img_jilie"]),
            "列头柜超107.5KW": len(dataframes["img_liegui"]),
            "机柜超18KW": len(dataframes["img_jigui"]),
            "单支路超6.25KW": len(dataframes["img_zhilu"]),
        }
        max_power = compute_max_power(dataframes["img_jilie"])
        add_log(
            "数据统计: "
            f"机列{counts['机列超215KW']}, "
            f"列头柜{counts['列头柜超107.5KW']}, "
            f"机柜{counts['机柜超18KW']}, "
            f"支路{counts['单支路超6.25KW']}",
            "success",
        )

        add_log("生成表格图片...", "info")
        images: dict[str, bytes] = {}
        for sheet_config in SHEET_CONFIGS:
            image_id = sheet_config["image_id"]
            images[image_id] = dataframe_to_image(dataframes[image_id], sheet_config["image_title"])

        html_body = build_email_body(month_display, max_power, counts)

        add_log("正在发送邮件...", "info")
        message = MIMEMultipart("related")
        message["From"] = sender_email
        message["To"] = ", ".join(recipients)
        message["Subject"] = subject
        message.attach(MIMEText(html_body, "html", "utf-8"))

        for image_id, image_data in images.items():
            image = MIMEImage(image_data)
            image.add_header("Content-ID", f"<{image_id}>")
            message.attach(image)

        with file_path.open("rb") as handle:
            attachment = MIMEBase("application", "vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            attachment.set_payload(handle.read())
            encoders.encode_base64(attachment)
            attachment.add_header("Content-Disposition", "attachment", filename=file_path.name)
            attachment.add_header(
                "Content-Type",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
            message.attach(attachment)

        with smtplib.SMTP_SSL("smtp.qq.com", 465) as server:
            server.login(sender_email, auth_code)
            server.send_message(message, to_addrs=recipients)

        recipient_text = ", ".join(recipients)
        add_log(f"邮件发送成功 -> {recipient_text}", "success")
        return jsonify({"status": "ok", "message": f"邮件已成功发送到：{recipient_text}"})
    except Exception as exc:
        add_log(f"发送失败: {exc}", "error")
        add_log(traceback.format_exc(), "error")
        return jsonify({"status": "error", "message": str(exc)})


@app.route("/api/feishu/download", methods=["POST"])
def feishu_download():
    """从飞书多维表格下载指定月份附件。"""
    try:
        data = request.get_json(silent=True) or {}
        table_name = str(data.get("table_name", "")).strip()
        year, month_number, _month_label = parse_year_month(data)
        config = load_config()
        result = download_report_attachments(
            table_name,
            year,
            month_number,
            config=config,
        )
        return jsonify(
            {
                "status": "ok",
                "downloaded": result["downloaded"],
                "errors": result["errors"],
                "folder": result["folder"],
            }
        )
        year, month_number, month_label = parse_year_month(data)
        config = load_config()
        require_config_values(config, ["feishu_app_id", "feishu_app_secret", "feishu_app_token"])

        selected_config = next((item for item in BITABLE_CONFIGS if item["name"] == table_name), None)
        if not selected_config:
            return jsonify({"status": "error", "message": "未找到表格配置"})

        add_log(f"从【{table_name}】下载 {year}年{month_label} 的附件...", "info")
        add_log("获取飞书访问令牌...", "info")

        token_response = requests.post(
            "https://open.feishu.cn/open-apis/auth/v3/tenant_access_token/internal",
            headers={"Content-Type": "application/json"},
            json={"app_id": config["feishu_app_id"], "app_secret": config["feishu_app_secret"]},
            timeout=30,
        )
        token_response.raise_for_status()
        token_result = token_response.json()
        if token_result.get("code") != 0:
            raise ValueError(f"获取 token 失败: {token_result.get('msg')}")

        token = token_result["tenant_access_token"]
        add_log("令牌获取成功", "success")

        records_url = (
            f"https://open.feishu.cn/open-apis/bitable/v1/apps/{config['feishu_app_token']}"
            f"/tables/{selected_config['table_id']}/records"
        )
        headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
        params = {"view_id": selected_config["view_id"], "page_size": 500}

        all_records: list[dict[str, Any]] = []
        has_more = True
        page_token = None

        add_log("读取表格记录...", "info")
        while has_more:
            if page_token:
                params["page_token"] = page_token
            response = requests.get(records_url, headers=headers, params=params, timeout=30)
            response.raise_for_status()
            result = response.json()
            if result.get("code") != 0:
                raise ValueError(f"获取记录失败: {result.get('msg')}")

            data_page = result.get("data", {})
            all_records.extend(data_page.get("items", []))
            has_more = data_page.get("has_more", False)
            page_token = data_page.get("page_token")

        add_log(f"共获取 {len(all_records)} 条记录", "success")

        month_num = f"{month_number:02d}"
        filtered_records = []
        for record in all_records:
            fields = record.get("fields", {})
            record_month = str(fields.get("月份", ""))
            record_year = str(fields.get("年度", ""))
            month_matches = record_month in {month_num, str(month_number)}
            year_matches = year in record_year or record_year in {"", "None"}
            if month_matches and year_matches:
                filtered_records.append(record)

        add_log(f"筛选出 {len(filtered_records)} 条 {year}年{month_label} 的记录", "success")
        if not filtered_records:
            return jsonify({"status": "error", "message": f"没有找到 {year}年{month_label} 的记录"})

        download_folder = Path(config["download_folder"]).expanduser()
        download_folder.mkdir(parents=True, exist_ok=True)

        downloaded: list[dict[str, str]] = []
        errors: list[str] = []

        for record_index, record in enumerate(filtered_records, start=1):
            fields = record.get("fields", {})
            for field_value in fields.values():
                if not isinstance(field_value, list) or not field_value:
                    continue
                if not isinstance(field_value[0], dict) or "file_token" not in field_value[0]:
                    continue

                for attachment in field_value:
                    file_name = sanitize_download_filename(
                        attachment.get("name", ""),
                        fallback_name=f"attachment_{record_index}",
                    )
                    file_url = attachment.get("url")
                    if not file_url:
                        errors.append(f"{file_name}: 无下载 URL")
                        add_log(f"[ERROR] {file_name} 无下载 URL", "error")
                        continue

                    save_path = make_unique_path(download_folder, file_name)
                    try:
                        add_log(f"下载: {save_path.name}", "info")
                        response = requests.get(
                            file_url,
                            headers={"Authorization": f"Bearer {token}"},
                            stream=True,
                            timeout=30,
                        )
                        if response.status_code != 200:
                            error_message = f"HTTP {response.status_code}"
                            try:
                                detail = response.json().get("msg", "")
                                if detail:
                                    error_message += f" - {detail}"
                            except Exception:
                                pass
                            raise ValueError(error_message)

                        with save_path.open("wb") as handle:
                            for chunk in response.iter_content(chunk_size=8192):
                                if chunk:
                                    handle.write(chunk)

                        size_kb = save_path.stat().st_size / 1024
                        add_log(f"已保存: {save_path.name} ({size_kb:.1f}KB)", "success")
                        downloaded.append({"name": save_path.name, "size": f"{size_kb:.1f}KB"})
                    except Exception as exc:
                        errors.append(f"{save_path.name}: {exc}")
                        add_log(f"[ERROR] {save_path.name}: {exc}", "error")

        add_log(f"下载完成！成功 {len(downloaded)} 个, 失败 {len(errors)} 个", "success")
        return jsonify(
            {
                "status": "ok",
                "downloaded": downloaded,
                "errors": errors,
                "folder": str(download_folder),
            }
        )
    except Exception as exc:
        add_log(f"下载失败: {exc}", "error")
        add_log(traceback.format_exc(), "error")
        return jsonify({"status": "error", "message": str(exc)})


@app.route("/api/open_folder")
def open_folder():
    """打开下载目录。"""
    try:
        config = load_config()
        folder = Path(config["download_folder"]).expanduser().resolve()
        folder.mkdir(parents=True, exist_ok=True)

        try:
            subprocess.Popen(["explorer", str(folder)])
        except Exception:
            os.startfile(str(folder))  # type: ignore[attr-defined]

        add_log(f"已打开下载目录: {folder}", "success")
        return jsonify({"status": "ok", "folder": str(folder)})
    except Exception as exc:
        return jsonify({"status": "error", "message": str(exc)})


if __name__ == "__main__":
    print("=" * 50)
    print("  阿里月度报告邮件自动化同步 - Web版本")
    print(f"  访问地址: http://{APP_HOST}:{APP_PORT}")
    print("=" * 50)
    app.run(host=APP_HOST, port=APP_PORT, debug=False)
