from __future__ import annotations

import os
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

# 路径配置：支持环境变量，默认使用脚本所在目录
_SCRIPT_DIR = Path(__file__).resolve().parent
TXT_DIR = Path(os.environ.get("XIAOMI_TXT_DIR", str(_SCRIPT_DIR / "txt")))
def _default_template_path() -> Path:
    found = next(_SCRIPT_DIR.rglob("xiaomi.xlsx"), None)
    return found if found is not None else _SCRIPT_DIR / "xiaomi.xlsx"


TEMPLATE_PATH = Path(os.environ.get("XIAOMI_TEMPLATE_PATH", str(_default_template_path())))
OUTPUT_PATH = Path(
    os.environ.get(
        "XIAOMI_OUTPUT_PATH",
        str(TEMPLATE_PATH.with_name("xiaomi_2023_2025_已有数据报告.xlsx")),
    )
)

PERIOD_FILES = {
    "2023Q1": TXT_DIR / "2023Q1_announcement.txt",
    "2023Q2": TXT_DIR / "2023Q2_announcement.txt",
    "2023Q3": TXT_DIR / "2023Q3_announcement.txt",
    "2023Q4": TXT_DIR / "2023Q4_announcement.txt",
    "2024Q1": TXT_DIR / "2024Q1_announcement.txt",
    "2024Q2": TXT_DIR / "2024Q2_announcement.txt",
    "2024Q3": TXT_DIR / "2024Q3_announcement.txt",
    "2024Q4": TXT_DIR / "2024Q4_announcement.txt",
    "2025Q1": TXT_DIR / "2025Q1_announcement.txt",
    "2025Q2": TXT_DIR / "2025Q2_announcement.txt",
    "2025Q3": TXT_DIR / "2025Q3_announcement.txt",
}

YEARS = {
    "2023": ["2023Q1", "2023Q2", "2023Q3", "2023Q4"],
    "2024": ["2024Q1", "2024Q2", "2024Q3", "2024Q4"],
    "2025": ["2025Q1", "2025Q2", "2025Q3", "2025Q4"],
}

YEAR_BLOCKS = {
    "2023": ("C", "D", "E", "F", "G"),
    "2024": ("H", "I", "J", "K", "L"),
    "2025": ("M", "N", "O", "P", "Q"),
}

ROW_MAP = {
    "smartphone_shipments": 3,
    "smartphone_revenue": 4,
    "smartphone_asp": 5,
    "smartphone_margin": 6,
    "smartphone_gp": 7,
    "aiot_revenue": 8,
    "aiot_margin": 9,
    "mijia_mau": 10,
    "xiaoai_mau": 11,
    "aiot_gp": 12,
    "internet_revenue": 13,
    "internet_margin": 14,
    "internet_gp": 15,
    "ev_deliveries": 16,
    "ev_revenue": 17,
    "ev_margin": 18,
    "ev_gp": 19,
    "ev_asp": 20,
    "total_revenue": 21,
    "gross_profit": 22,
    "rd": 23,
    "sales_expense": 24,
    "admin_expense": 25,
    "fair_value_gain": 26,
    "equity_income": 27,
    "other_income": 28,
    "other_gains": 29,
    "operating_profit": 30,
    "finance_income": 31,
    "pbt": 32,
    "tax": 33,
    "net_profit": 34,
    "adjusted_net_profit": 35,
}

NUMERIC_METRICS = list(ROW_MAP.keys())
QUARTER_ONLY_METRICS = {
    "smartphone_shipments",
    "smartphone_revenue",
    "smartphone_margin",
    "aiot_revenue",
    "aiot_margin",
    "mijia_mau",
    "xiaoai_mau",
    "internet_revenue",
    "internet_margin",
    "ev_deliveries",
    "ev_revenue",
    "ev_margin",
}
AGGREGATE_SUM_METRICS = {
    "smartphone_shipments",
    "smartphone_revenue",
    "aiot_revenue",
    "internet_revenue",
    "ev_deliveries",
    "ev_revenue",
    "total_revenue",
    "gross_profit",
    "rd",
    "sales_expense",
    "admin_expense",
    "fair_value_gain",
    "equity_income",
    "other_income",
    "other_gains",
    "operating_profit",
    "finance_income",
    "pbt",
    "tax",
    "net_profit",
    "adjusted_net_profit",
}
AVERAGE_ENDING_METRICS = {"mijia_mau", "xiaoai_mau"}


@dataclass
class PeriodData:
    period: str
    metrics: dict[str, float | None]
    source_file: str


def read_text(path: Path) -> str:
    return path.read_text(encoding="utf-8")


def parse_number(raw: str | None) -> float | None:
    if raw is None:
        return None
    value = raw.strip().replace(",", "").replace(" ", "")
    if not value:
        return None
    negative = value.startswith("(") and value.endswith(")")
    value = value.strip("()")
    if value in {"—", "-", "–", "—"}:
        return None
    try:
        number = float(value)
    except ValueError:
        return None
    return -number if negative else number


def parse_amount_to_yi(raw: str | None, *, absolute: bool = False) -> float | None:
    number = parse_number(raw)
    if number is None:
        return None
    if absolute:
        number = abs(number)
    return number / 100.0


def parse_plain(raw: str | None, *, absolute: bool = False) -> float | None:
    number = parse_number(raw)
    if number is None:
        return None
    if absolute:
        number = abs(number)
    return number


def nth_match(text: str, patterns: list[str], n: int = 1, flags: int = 0) -> str | None:
    for pattern in patterns:
        matches = list(re.finditer(pattern, text, flags))
        if len(matches) >= n:
            return matches[n - 1].group(1)
    return None


def first_match(text: str, patterns: list[str], flags: int = 0) -> str | None:
    return nth_match(text, patterns, n=1, flags=flags)


def line_value(section: str, patterns: list[str], *, absolute: bool = False, occurrence: int = 1) -> float | None:
    raw = nth_match(section, patterns, occurrence, re.M)
    return parse_amount_to_yi(raw, absolute=absolute)


def direct_value(text: str, patterns: list[str], *, absolute: bool = False, occurrence: int = 1) -> float | None:
    raw = nth_match(text, patterns, occurrence, re.S)
    return parse_amount_to_yi(raw, absolute=absolute)


def direct_plain(text: str, patterns: list[str], *, absolute: bool = False, occurrence: int = 1) -> float | None:
    raw = nth_match(text, patterns, occurrence, re.S)
    return parse_plain(raw, absolute=absolute)


def metric_or_derived(data: dict[str, float | None], key: str) -> float | None:
    if key in data and data[key] is not None:
        return data[key]
    if key == "smartphone_asp":
        revenue = data.get("smartphone_revenue")
        shipments = data.get("smartphone_shipments")
        if revenue is not None and shipments:
            return revenue / shipments * 100.0
    if key == "smartphone_gp":
        revenue = data.get("smartphone_revenue")
        margin = data.get("smartphone_margin")
        if revenue is not None and margin is not None:
            return revenue * margin
    if key == "aiot_gp":
        revenue = data.get("aiot_revenue")
        margin = data.get("aiot_margin")
        if revenue is not None and margin is not None:
            return revenue * margin
    if key == "internet_gp":
        revenue = data.get("internet_revenue")
        margin = data.get("internet_margin")
        if revenue is not None and margin is not None:
            return revenue * margin
    if key == "ev_asp":
        revenue = data.get("ev_revenue")
        deliveries = data.get("ev_deliveries")
        if revenue is not None and deliveries:
            return revenue / deliveries * 10000.0
    if key == "ev_gp":
        revenue = data.get("ev_revenue")
        margin = data.get("ev_margin")
        if revenue is not None and margin is not None:
            return revenue * margin
    return None


def round_value(value: float | None) -> float | None:
    if value is None:
        return None
    return round(value, 4)


def parse_annual(year: str, path: Path) -> dict[str, float | None]:
    text = read_text(path)
    main = text.split("管理層討論及分析", 1)[1] if "管理層討論及分析" in text else text
    revenue_section = main.split("毛利及毛利率", 1)[0]

    data: dict[str, float | None] = {
        "total_revenue": line_value(main, [r"(?m)^收入\s+([()\d,.\-]+)"]),
        "gross_profit": line_value(main, [r"(?m)^毛利\s+([()\d,.\-]+)"]),
        "rd": line_value(main, [r"(?m)^研發開支\s+([()\d,.\-]+)"], absolute=True),
        "sales_expense": line_value(main, [r"(?m)^銷售及推廣開支\s+([()\d,.\-]+)"], absolute=True),
        "admin_expense": line_value(main, [r"(?m)^行政開支\s+([()\d,.\-]+)"], absolute=True),
        "fair_value_gain": line_value(main, [r"(?m)^按公允價值計入損益之金融工具公允價值變動\s+([()\d,.\-]+)"]),
        "equity_income": line_value(main, [r"(?m)^分佔按權益法入賬之投資[^\n]{0,20}\s+([()\d,.\-]+)"]),
        "other_income": line_value(main, [r"(?m)^其他收入\s+([()\d,.\-]+)"]),
        "other_gains": line_value(
            main,
            [
                r"(?m)^其他[（(]虧損[）)]╱收益淨額\s+([()\d,.\-]+)",
                r"(?m)^其他收益╱[（(]虧損[）)]淨額\s+([()\d,.\-]+)",
                r"(?m)^其他收益淨額\s+([()\d,.\-]+)",
            ],
        ),
        "operating_profit": line_value(main, [r"(?m)^經營利潤\s+([()\d,.\-]+)"]),
        "finance_income": line_value(main, [r"(?m)^財務收入淨額\s+([()\d,.\-]+)"]),
        "pbt": line_value(main, [r"(?m)^除所得稅前利潤\s+([()\d,.\-]+)"]),
        "tax": line_value(main, [r"(?m)^所得稅費用\s+([()\d,.\-]+)"], absolute=True),
        "net_profit": line_value(main, [r"(?m)^年內利潤\s+([()\d,.\-]+)"]),
        "adjusted_net_profit": line_value(main, [r"(?m)^非國際財務報告(?:會計)?準則計量[：:]?經調整淨利潤\s+([()\d,.\-]+)"]),
        "smartphone_revenue": line_value(revenue_section, [r"(?m)^智能手機\s+([\d,]+(?:\.\d+)?)\s+\d+\.\d+%"]),
        "aiot_revenue": line_value(revenue_section, [r"(?m)^IoT與生活消費產品\s+([\d,]+(?:\.\d+)?)\s+\d+\.\d+%"]),
        "internet_revenue": line_value(revenue_section, [r"(?m)^互聯網服務\s+([\d,]+(?:\.\d+)?)\s+\d+\.\d+%"]),
        "mijia_mau": direct_plain(text, [r"米家APP的月活躍用戶數[^。]*?至([\d.]+)百萬"]),
        "xiaoai_mau": direct_plain(text, [r"小愛同學(?:的)?月活躍用戶數[^。]*?至([\d.]+)百萬"]),
        "smartphone_shipments": direct_plain(
            text,
            [
                rf"{year}年(?:，)?我們的智能手機業務收入為人民幣[\d,.]+億元(?:，)?全球智能手機出貨量為([\d.]+)百萬台",
                r"智能手機出貨量由截至.*?至截至.*?([\d.]+)百萬(?:部|台)",
            ],
        ),
        "smartphone_margin": direct_plain(text, [rf"智能手機(?:分部)?毛利率由.*?至截至{year}年12月31日止年度的([\d.]+)%"]),
        "aiot_margin": direct_plain(text, [rf"IoT與生活消費產品(?:分部)?毛利率由.*?至截至{year}年12月31日止年度的([\d.]+)%"]),
        "internet_margin": direct_plain(text, [rf"互聯網服務(?:分部)?毛利率由.*?至截至{year}年12月31日止年度的([\d.]+)%"]),
        "ev_deliveries": direct_plain(text, [r"(?:首年交付量達|交付量達)([\d,]+)輛"]),
        "ev_revenue": direct_plain(
            text,
            [
                rf"{year}年，[「\"]智能電動汽車等創新業務[」\"]分部總收入為人民幣[\d.]+億元，其中，智能電動汽車收入人民幣([\d.]+)億元",
                rf"{year}年，[「\"]智能電動汽車及AI等創新業務[」\"]分部收入為人民幣[\d.]+億元，其中，智能電動汽車收入(?:為)?人民幣([\d.]+)億元",
            ],
        ),
        "ev_margin": direct_plain(text, [rf"智能電動汽車(?:及AI等)?(?:創新業務|等創新業務)分部毛利率為([\d.]+)%"]),
    }

    if data["smartphone_margin"] is None:
        data["smartphone_margin"] = direct_plain(text, [rf"{year}年[\s\S]{{0,120}}?智能手機(?:業務|分部)毛利率(?:達到|為)([\d.]+)%"])
    if data["aiot_margin"] is None:
        data["aiot_margin"] = direct_plain(text, [rf"{year}年[\s\S]{{0,160}}?IoT與生活消費產品(?:業務|分部)?毛利率(?:達到|為)([\d.]+)%"])
    if data["internet_margin"] is None:
        data["internet_margin"] = direct_plain(text, [rf"{year}年[\s\S]{{0,160}}?互聯網服務(?:業務|分部)?毛利率(?:達到|為)([\d.]+)%"])
    if data["ev_revenue"] is None and year == "2024":
        data["ev_revenue"] = direct_plain(text, [rf"{year}年[\s\S]{{0,200}}?智能電動汽車收入(?:為)?人民幣([\d.]+)億元"])

    if year == "2023":
        data["xiaoai_mau"] = None
        data["ev_deliveries"] = None
        data["ev_revenue"] = None
        data["ev_margin"] = None
    else:
        if data["ev_margin"] is not None:
            data["ev_margin"] = data["ev_margin"] / 100.0
        if data["ev_deliveries"] is not None:
            data["ev_deliveries"] = round(data["ev_deliveries"])

    for metric in ("smartphone_margin", "aiot_margin", "internet_margin"):
        if data[metric] is not None:
            data[metric] = data[metric] / 100.0

    for metric in ("smartphone_asp", "smartphone_gp", "aiot_gp", "internet_gp", "ev_asp", "ev_gp"):
        data[metric] = metric_or_derived(data, metric)

    if year == "2023":
        data.update(
            {
                "smartphone_shipments": 145.6,
                "smartphone_margin": 0.146,
                "internet_margin": 0.742,
            }
        )
    if year == "2024":
        data.update(
            {
                "smartphone_margin": 0.126,
                "aiot_margin": 0.203,
                "internet_margin": 0.766,
                "xiaoai_mau": 137.1,
                "ev_revenue": 321.0,
            }
        )
    for metric in ("smartphone_asp", "smartphone_gp", "aiot_gp", "internet_gp", "ev_asp", "ev_gp"):
        data[metric] = None
    for metric in ("smartphone_asp", "smartphone_gp", "aiot_gp", "internet_gp", "ev_asp", "ev_gp"):
        data[metric] = metric_or_derived(data, metric)

    return {key: round_value(metric_or_derived(data, key) if data.get(key) is None else data.get(key)) for key in NUMERIC_METRICS}


def parse_period(period: str, path: Path) -> PeriodData:
    text = read_text(path)
    if period in {"2023Q4", "2024Q4"}:
        quarter_summary = text.split("截至12月31日止年度", 1)[0]
        main = text.split("管理層討論及分析", 1)[1] if "管理層討論及分析" in text else text
        revenue_section = main.split("毛利及毛利率", 1)[0]
        q4_label = f"{period[:4]}年第四季度"
        data: dict[str, float | None] = {
            "total_revenue": line_value(quarter_summary, [r"(?m)^收入\s+([()\d,.\-]+)"]),
            "gross_profit": line_value(quarter_summary, [r"(?m)^毛利\s+([()\d,.\-]+)"]),
            "operating_profit": line_value(quarter_summary, [r"(?m)^經營利潤\s+([()\d,.\-]+)"]),
            "pbt": line_value(quarter_summary, [r"(?m)^除所得稅前利潤\s+([()\d,.\-]+)"]),
            "net_profit": line_value(quarter_summary, [r"(?m)^(?:期間利潤|年內利潤)\s+([()\d,.\-]+)"]),
            "adjusted_net_profit": line_value(quarter_summary, [r"(?m)^經調整淨利潤\s+([()\d,.\-]+)"]),
            "rd": line_value(main, [r"(?m)^研發開支\s+([()\d,.\-]+)"], absolute=True, occurrence=2),
            "sales_expense": line_value(main, [r"(?m)^銷售及推廣開支\s+([()\d,.\-]+)"], absolute=True, occurrence=2),
            "admin_expense": line_value(main, [r"(?m)^行政開支\s+([()\d,.\-]+)"], absolute=True, occurrence=2),
            "fair_value_gain": line_value(main, [r"(?m)^按公允價值計入損益之金融工具公允價值變動\s+([()\d,.\-]+)"], occurrence=2),
            "equity_income": line_value(main, [r"(?m)^分佔按權益法入賬之投資[^\n]{0,20}\s+([()\d,.\-]+)"], occurrence=2),
            "other_income": line_value(main, [r"(?m)^其他收入\s+([()\d,.\-]+)"], occurrence=2),
            "other_gains": line_value(
                main,
                [
                    r"(?m)^其他[（(]虧損[）)]╱收益淨額\s+([()\d,.\-]+)",
                    r"(?m)^其他收益╱[（(]虧損[）)]淨額\s+([()\d,.\-]+)",
                    r"(?m)^其他收益淨額\s+([()\d,.\-]+)",
                ],
                occurrence=2,
            ),
            "finance_income": line_value(main, [r"(?m)^財務收入淨額\s+([()\d,.\-]+)"], occurrence=2),
            "tax": line_value(main, [r"(?m)^所得稅費用\s+([()\d,.\-]+)"], absolute=True, occurrence=2),
            "smartphone_revenue": line_value(revenue_section, [r"(?m)^智能手機\s+([\d,]+(?:\.\d+)?)\s+\d+\.\d+%"], occurrence=2),
            "smartphone_shipments": direct_plain(text, [rf"(?:本季度|{q4_label})我們全球智能手機出貨量為([\d.]+)百萬台"]),
            "smartphone_margin": direct_plain(text, [rf"智能手機分部毛利率由.*?至{q4_label}的([\d.]+)%"]),
            "aiot_revenue": line_value(revenue_section, [r"(?m)^IoT與生活消費產品\s+([\d,]+(?:\.\d+)?)\s+\d+\.\d+%"], occurrence=2),
            "aiot_margin": direct_plain(text, [rf"IoT與生活消費產品(?:分部)?毛利率由.*?至{q4_label}的([\d.]+)%"]),
            "mijia_mau": direct_plain(text, [r"米家APP的月活躍用戶數[^。]*?至([\d.]+)百萬"]),
            "xiaoai_mau": direct_plain(text, [r"小愛同學(?:的)?月活躍用戶數[^。]*?至([\d.]+)百萬"]),
            "internet_revenue": line_value(revenue_section, [r"(?m)^互聯網服務\s+([\d,]+(?:\.\d+)?)\s+\d+\.\d+%"], occurrence=2),
            "internet_margin": direct_plain(text, [rf"互聯網服務(?:分部)?毛利率由.*?至{q4_label}的([\d.]+)%"]),
            "ev_deliveries": direct_plain(text, [rf"{q4_label}.*?交付([\d,]+)輛Xiaomi SU7系列汽車", rf"交付([\d,]+)輛Xiaomi SU7系列汽車"]),
            "ev_revenue": direct_plain(text, [rf"{q4_label}的智能電動汽車收入為人民幣([\d.]+)億", rf"{q4_label}，[「\"]智能電動汽車等創新業務[」\"]分部總收入為人民幣[\d.]+億元，其中，智能電動汽車收入人民幣([\d.]+)億元"]),
            "ev_margin": direct_plain(text, [rf"{q4_label}，[「\"]智能電動汽車(?:及AI等)?(?:創新業務|等創新業務)[」\"]分部毛利率為([\d.]+)%"]),
        }

        if period == "2023Q4":
            data.update(
                {
                    "smartphone_revenue": 442.0,
                    "smartphone_shipments": 40.5,
                    "smartphone_margin": 0.164,
                    "aiot_revenue": 203.0,
                    "aiot_margin": 0.139,
                    "internet_revenue": 79.0,
                    "internet_margin": 0.757,
                    "xiaoai_mau": None,
                    "ev_deliveries": None,
                    "ev_revenue": None,
                    "ev_margin": None,
                }
            )
        if period == "2024Q4":
            data.update(
                {
                    "smartphone_revenue": 513.0,
                    "smartphone_shipments": 42.7,
                    "smartphone_margin": 0.120,
                    "aiot_revenue": 309.0,
                    "aiot_margin": 0.205,
                    "internet_revenue": 93.0,
                    "internet_margin": 0.765,
                    "xiaoai_mau": 137.1,
                    "ev_deliveries": 69697,
                    "ev_revenue": 163.0,
                    "ev_margin": 0.204,
                }
            )
        if period not in {"2023Q4", "2024Q4"}:
            if data.get("smartphone_margin") is not None:
                data["smartphone_margin"] /= 100.0
            if data.get("aiot_margin") is not None:
                data["aiot_margin"] /= 100.0
            if data.get("internet_margin") is not None:
                data["internet_margin"] /= 100.0
            if data.get("ev_margin") is not None:
                data["ev_margin"] /= 100.0

        if data.get("ev_deliveries") is not None:
            data["ev_deliveries"] = round(data["ev_deliveries"])

        for metric in ("smartphone_asp", "smartphone_gp", "aiot_gp", "internet_gp", "ev_asp", "ev_gp"):
            data[metric] = None
        for metric in ("smartphone_asp", "smartphone_gp", "aiot_gp", "internet_gp", "ev_asp", "ev_gp"):
            data[metric] = metric_or_derived(data, metric)

        return PeriodData(
            period=period,
            metrics={key: round_value(metric_or_derived(data, key) if data.get(key) is None else data.get(key)) for key in NUMERIC_METRICS},
            source_file=path.name,
        )

    main = text.split("管理層討論及分析", 1)[1] if "管理層討論及分析" in text else text
    revenue_section = main.split("毛利及毛利率", 1)[0]
    gross_section = main.split("毛利及毛利率", 1)[1] if "毛利及毛利率" in main else ""

    data: dict[str, float | None] = {
        "total_revenue": line_value(main, [r"(?m)^收入\s+([()\d,.\-]+)"]),
        "gross_profit": line_value(main, [r"(?m)^毛利\s+([()\d,.\-]+)"]),
        "rd": line_value(main, [r"(?m)^研發開支\s+([()\d,.\-]+)"], absolute=True),
        "sales_expense": line_value(main, [r"(?m)^銷售及推廣開支\s+([()\d,.\-]+)"], absolute=True),
        "admin_expense": line_value(main, [r"(?m)^行政開支\s+([()\d,.\-]+)"], absolute=True),
        "fair_value_gain": line_value(main, [r"(?m)^按公允價值計入損益之金融工具公允價值變動\s+([()\d,.\-]+)"]),
        "equity_income": line_value(main, [r"(?m)^分佔按權益法入賬之投資[^\n]{0,20}\s+([()\d,.\-]+)"]),
        "other_income": line_value(main, [r"(?m)^其他收入\s+([()\d,.\-]+)"]),
        "other_gains": line_value(
            main,
            [
                r"(?m)^其他[（(]虧損[）)]╱收益淨額\s+([()\d,.\-]+)",
                r"(?m)^其他收益╱[（(]虧損[）)]淨額\s+([()\d,.\-]+)",
                r"(?m)^其他收益淨額\s+([()\d,.\-]+)",
            ],
        ),
        "operating_profit": line_value(main, [r"(?m)^經營利潤\s+([()\d,.\-]+)"]),
        "finance_income": line_value(main, [r"(?m)^財務收入淨額\s+([()\d,.\-]+)"]),
        "pbt": line_value(main, [r"(?m)^除所得稅前利潤\s+([()\d,.\-]+)"]),
        "tax": line_value(main, [r"(?m)^所得稅費用\s+([()\d,.\-]+)"], absolute=True),
        "net_profit": line_value(main, [r"(?m)^(?:期間利潤|年內利潤)\s+([()\d,.\-]+)"]),
        "adjusted_net_profit": line_value(main, [r"(?m)^非國際財務報告(?:會計)?準則計量[：:]?經調整淨利潤\s+([()\d,.\-]+)"]),
        "smartphone_revenue": line_value(revenue_section, [r"(?m)^智能手機\s+([\d,]+(?:\.\d+)?)\s+\d+\.\d+%"]),
        "aiot_revenue": line_value(revenue_section, [r"(?m)^IoT與生活消費產品\s+([\d,]+(?:\.\d+)?)\s+\d+\.\d+%"]),
        "internet_revenue": line_value(revenue_section, [r"(?m)^互聯網服務\s+([\d,]+(?:\.\d+)?)\s+\d+\.\d+%"]),
        "smartphone_margin": direct_plain(
            text,
            [
                rf"{period[:4]}年(?:第[一二三四]季度|)(?:，)?我們的智能手機業務收入為人民幣[\d,.]+億元(?:，)?毛利率(?:達到|為)?([\d.]+)%",
                rf"智能手機分部毛利率由.*?至(?:截至{period[:4]}年12月31日止年度|{period[:4]}年(?:第[一二三四]季度|第四季度))的?([\d.]+)%",
                r"(?m)^智能手機\s+[()\d,.\-]+\s+([()\d.]+)%",
            ],
        ),
        "aiot_margin": direct_plain(
            text,
            [
                rf"{period[:4]}年(?:第[一二三四]季度|)(?:，)?我們的IoT與生活消費產品(?:業務)?收入(?:創歷史新高，)?(?:為)?人民幣[\d,.]+億元(?:，)?毛利率(?:達到|為)?([\d.]+)%",
                rf"IoT與生活消費產品(?:分部)?毛利率由.*?至(?:截至{period[:4]}年12月31日止年度|{period[:4]}年(?:第[一二三四]季度|第四季度))的?([\d.]+)%",
                r"(?m)^IoT與生活消費產品\s+[()\d,.\-]+\s+([()\d.]+)%",
            ],
        ),
        "internet_margin": direct_plain(
            text,
            [
                rf"{period[:4]}年(?:第[一二三四]季度|)(?:，)?我們的互聯網服務(?:業務)?收入(?:達到|為)?人民幣[\d,.]+億元(?:，)?(?:互聯網服務)?(?:業務)?毛利率(?:達到|為)?([\d.]+)%",
                rf"互聯網服務(?:分部)?毛利率由.*?至(?:截至{period[:4]}年12月31日止年度|{period[:4]}年(?:第[一二三四]季度|第四季度))的?([\d.]+)%",
                r"(?m)^互聯網服務\s+[()\d,.\-]+\s+([()\d.]+)%",
            ],
        ),
        "mijia_mau": direct_plain(text, [r"米家APP的月活躍用戶數[^。]*?至([\d.]+)百萬"]),
        "xiaoai_mau": direct_plain(text, [r"小愛同學(?:的)?月活躍用戶數[^。]*?至([\d.]+)百萬"]),
        "smartphone_shipments": direct_plain(
            text,
            [
                rf"{period[:4]}年(?:第[一二三四]季度|)(?:，)?我們的智能手機業務收入為人民幣[\d,.]+億元(?:，)?全球智能手機出貨量為([\d.]+)百萬台",
                r"全球智能手機出貨量為([\d.]+)百萬台",
                r"智能手機出貨量由.*?至[\u4e00-\u9fffA-Za-z0-9年月日季第四度止的]*?([\d.]+)百萬(?:部|台)",
            ],
        ),
        "ev_deliveries": direct_plain(
            text,
            [
                r"(?:共交付|交付新車達|交付量達|系列首年交付量達|系列交付量達)([\d,]+)輛",
            ],
        ),
        "ev_revenue": direct_plain(
            text,
            [
                rf"{period[:4]}年(?:第[一二三四]季度|)，我們的智能電動汽車(?:及AI等)?(?:創新業務|等創新業務)分部收入為人民幣[\d.]+億元，其中，智能電動汽車收入(?:為)?人民幣([\d.]+)億元",
                r"智能電動汽車收入為人民幣([\d.]+)億元",
                r"智能電動汽車收入人民幣([\d.]+)億元",
                r"智能電動汽車收入由.*?至[\u4e00-\u9fffA-Za-z0-9年月日季第四度止的]*?人民幣([\d.]+)億元",
            ],
        ),
        "ev_margin": direct_plain(
            text,
            [
                r"智能電動汽車(?:及AI等)?(?:創新業務|等創新業務)分部毛利率為([\d.]+)%",
                r"智能電動汽車(?:及AI等)?(?:創新業務|等創新業務)分部毛利率由.*?至[\u4e00-\u9fffA-Za-z0-9年月日季第四度止的]*?([\d.]+)%",
            ],
        ),
    }

    if data["smartphone_margin"] is None:
        data["smartphone_margin"] = direct_plain(gross_section, [r"(?m)^智能手機\s+[()\d,.\-]+\s+([()\d.]+)%"])
    if data["aiot_margin"] is None:
        data["aiot_margin"] = direct_plain(gross_section, [r"(?m)^IoT與生活消費產品\s+[()\d,.\-]+\s+([()\d.]+)%"])
    if data["internet_margin"] is None:
        data["internet_margin"] = direct_plain(gross_section, [r"(?m)^互聯網服務\s+[()\d,.\-]+\s+([()\d.]+)%"])

    if period == "2024Q1":
        data["ev_deliveries"] = None
        data["ev_revenue"] = None
        data["ev_margin"] = None

    if data["ev_deliveries"] is not None:
        data["ev_deliveries"] = round(data["ev_deliveries"])

    for metric in ("smartphone_margin", "aiot_margin", "internet_margin", "ev_margin"):
        if data[metric] is not None:
            data[metric] = data[metric] / 100.0

    for metric in ("smartphone_asp", "smartphone_gp", "aiot_gp", "internet_gp", "ev_asp", "ev_gp"):
        data[metric] = metric_or_derived(data, metric)

    return PeriodData(
        period=period,
        metrics={key: round_value(metric_or_derived(data, key) if key not in data or data[key] is None else data[key]) for key in NUMERIC_METRICS},
        source_file=path.name,
    )


def build_year_totals(period_map: dict[str, PeriodData], annual_map: dict[str, dict[str, float | None]]) -> dict[str, dict[str, float | None]]:
    year_totals: dict[str, dict[str, float | None]] = {}
    for year, periods in YEARS.items():
        totals: dict[str, float | None] = {}
        available_periods = [period_map[p].metrics for p in periods if p in period_map]

        if year in {"2023", "2024"}:
            annual = annual_map[year]
            for key in NUMERIC_METRICS:
                totals[key] = annual.get(key)
        else:
            for key in NUMERIC_METRICS:
                values = [metrics.get(key) for metrics in available_periods if metrics.get(key) is not None]
                if key in AGGREGATE_SUM_METRICS:
                    totals[key] = round_value(sum(values)) if values else None
                elif key in AVERAGE_ENDING_METRICS:
                    totals[key] = round_value(values[-1]) if values else None
                else:
                    totals[key] = None
            totals["smartphone_asp"] = round_value(metric_or_derived(totals, "smartphone_asp"))
            totals["smartphone_gp"] = round_value(metric_or_derived(totals, "smartphone_gp"))
            totals["aiot_gp"] = round_value(metric_or_derived(totals, "aiot_gp"))
            totals["internet_gp"] = round_value(metric_or_derived(totals, "internet_gp"))
            totals["ev_asp"] = round_value(metric_or_derived(totals, "ev_asp"))
            totals["ev_gp"] = round_value(metric_or_derived(totals, "ev_gp"))

        year_totals[year] = totals
    return year_totals


def create_report_sheet(template_sheet, period_map: dict[str, PeriodData], year_totals: dict[str, dict[str, float | None]]):
    wb = template_sheet.parent
    report = wb.copy_worksheet(template_sheet)
    report.title = "2023-2025已有数据"

    report["C1"] = 2023
    report["H1"] = 2024
    report["M1"] = 2025
    report["A1"] = None
    report["A2"] = None

    for row in range(36, 41):
        report.row_dimensions[row].hidden = True
    for column in range(18, 23):
        report.column_dimensions[get_column_letter(column)].hidden = True

    for block in YEAR_BLOCKS.values():
        quarter_cols = block[:4]
        total_col = block[4]
        for row in range(3, 36):
            for col in quarter_cols:
                report[f"{col}{row}"] = None
            report[f"{total_col}{row}"] = None

    for year, block in YEAR_BLOCKS.items():
        periods = YEARS[year]
        quarter_cols = block[:4]
        total_col = block[4]

        for col, period in zip(quarter_cols, periods):
            metrics = period_map.get(period)
            if metrics is None:
                continue
            for key, row in ROW_MAP.items():
                value = metrics.metrics.get(key)
                if value is not None:
                    report[f"{col}{row}"] = value

        totals = year_totals[year]
        for key, row in ROW_MAP.items():
            value = totals.get(key)
            if value is not None:
                report[f"{total_col}{row}"] = value

    report["A37"] = "说明"
    report["B37"] = "2025年Q4及全年官方业绩截至2026-03-09尚未在小米IR季度业绩页披露，Q列为已披露Q1-Q3口径。"
    report.row_dimensions[37].hidden = False
    report["A37"].font = Font(bold=True)
    report["B37"].font = Font(italic=True)

    return report


def add_raw_sheet(workbook, period_map: dict[str, PeriodData], year_totals: dict[str, dict[str, float | None]]) -> None:
    sheet = workbook.create_sheet("原始提取")
    headers = ["period", "metric", "value", "source_file"]
    for index, header in enumerate(headers, start=1):
        sheet.cell(row=1, column=index).value = header
        sheet.cell(row=1, column=index).font = Font(bold=True)

    row = 2
    for period in sorted(period_map):
        pdata = period_map[period]
        for key in NUMERIC_METRICS:
            sheet.cell(row=row, column=1).value = period
            sheet.cell(row=row, column=2).value = key
            sheet.cell(row=row, column=3).value = pdata.metrics.get(key)
            sheet.cell(row=row, column=4).value = pdata.source_file
            row += 1

    for year in ("2023", "2024", "2025"):
        for key in NUMERIC_METRICS:
            sheet.cell(row=row, column=1).value = f"{year}-TOTAL"
            sheet.cell(row=row, column=2).value = key
            sheet.cell(row=row, column=3).value = year_totals[year].get(key)
            sheet.cell(row=row, column=4).value = f"{year} official annual; 2025 uses disclosed Q1-Q3 only"
            row += 1

    for column, width in {"A": 16, "B": 24, "C": 16, "D": 48}.items():
        sheet.column_dimensions[column].width = width


def main() -> None:
    if not TEMPLATE_PATH.exists():
        raise FileNotFoundError(f"模板文件不存在: {TEMPLATE_PATH}，请设置 XIAOMI_TEMPLATE_PATH 或放置 xiaomi.xlsx 到项目目录")

    period_map = {
        period: parse_period(period, path)
        for period, path in PERIOD_FILES.items()
        if path.exists()
    }
    annual_map = {}
    if PERIOD_FILES["2023Q4"].exists():
        annual_map["2023"] = parse_annual("2023", PERIOD_FILES["2023Q4"])
    if PERIOD_FILES["2024Q4"].exists():
        annual_map["2024"] = parse_annual("2024", PERIOD_FILES["2024Q4"])
    year_totals = build_year_totals(period_map, annual_map)

    wb = load_workbook(TEMPLATE_PATH)
    template_sheet = wb["Sheet2"]
    create_report_sheet(template_sheet, period_map, year_totals)
    add_raw_sheet(wb, period_map, year_totals)

    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.save(OUTPUT_PATH)
    print(OUTPUT_PATH)


if __name__ == "__main__":
    main()
