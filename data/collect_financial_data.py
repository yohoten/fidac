#!/usr/bin/env python3
"""
财务大数据智能决策竞赛 — 统一数据采集脚本
==========================================
采购清单口径（默认）:
  - 16 家样本公司/案例，覆盖 A 股、港股、美股
  - 半年度报告期：2017H1—2025H2；奇瑞案例：2021H1—2026H1
  - 17 项财务原始字段 + 12 项衍生指标
  - 金额保留原币种；H1 为上半年累计，H2 为全年累计
  - 输出 long 表、单公司宽表、衍生指标表和数据质量报告

兼容口径:
  - --mode quarterly：保留原 8 家 A 股车企季度/年度三表采集
  - --mode all：同时执行采购清单口径和原季度口径
  - --with-sales：追加中国汽车行业多维销量数据

输出路径: FIDAC/data/
"""

from __future__ import annotations

import argparse
import hashlib
import json
import logging
import os
import re
import sys
import time
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any, Callable, Iterable, Optional

import numpy as np
import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

try:
    import akshare as ak
except ImportError:  # 允许在未安装 akshare 的环境中做语法检查和指标单测
    ak = None

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger(__name__)

# ======================== 路径 & 参数 ========================

BASE_DIR = Path(__file__).resolve().parents[1]
DATA_DIR = BASE_DIR / "data"
CACHE_DIR = DATA_DIR / ".cache"
DATA_DIR.mkdir(parents=True, exist_ok=True)
CACHE_DIR.mkdir(parents=True, exist_ok=True)

TIME_START, TIME_END = 2016, 2025
TIME_END_EXTENDED = 2026
PROCUREMENT_START_YEAR = 2017
PROCUREMENT_END_YEAR = 2025
PROCUREMENT_END_DATE = pd.Timestamp("2025-12-31")
FEATURE_START, FEATURE_END = "2018H1", "2024H2"
LABEL_START, LABEL_END = "2019H1", "2025H2"


# ======================== 样本公司配置 ========================

@dataclass(frozen=True)
class CompanySpec:
    name: str
    code: str
    market: str
    accounting: str
    start_period: str
    currency: str
    api_code: str = ""
    sina_code: str = ""
    note: str = ""
    manual: bool = False
    fallback_market: str = ""
    fallback_code: str = ""
    end_period: str = "2025H2"
    extra: dict[str, Any] = field(default_factory=dict, compare=False)


COMPANIES: list[CompanySpec] = [
    CompanySpec("比亚迪", "002594.SZ", "A股", "CAS", "2017H1", "CNY", api_code="002594", sina_code="sz002594", note="新能源乘用车"),
    CompanySpec("上汽集团", "600104.SH", "A股", "CAS", "2017H1", "CNY", api_code="600104", sina_code="sh600104", note="乘用车龙头"),
    CompanySpec("长安汽车", "000625.SZ", "A股", "CAS", "2017H1", "CNY", api_code="000625", sina_code="sz000625", note="主研究对象"),
    CompanySpec("长城汽车", "601633.SH", "A股", "CAS", "2017H1", "CNY", api_code="601633", sina_code="sh601633", note="乘用车龙头"),
    CompanySpec("广汽集团", "601238.SH", "A股", "CAS", "2017H1", "CNY", api_code="601238", sina_code="sh601238", note="乘用车龙头"),
    CompanySpec("赛力斯", "601127.SH", "A股", "CAS", "2017H1", "CNY", api_code="601127", sina_code="sh601127", note="主研究对象"),
    CompanySpec("北汽蓝谷", "600733.SH", "A股", "CAS", "2019H1", "CNY", api_code="600733", sina_code="sh600733", note="新能源乘用车"),
    CompanySpec("吉利汽车", "00175.HK", "港股", "IFRS", "2017H1", "HKD", api_code="00175", note="港股"),
    CompanySpec("蔚来", "NIO / 09866.HK", "美股", "US GAAP", "2019H1", "USD", api_code="NIO", fallback_market="港股", fallback_code="09866", note="美股主口径；港股兜底"),
    CompanySpec("小鹏", "XPEV / 09868.HK", "美股", "US GAAP", "2021H1", "USD", api_code="XPEV", fallback_market="港股", fallback_code="09868", note="美股主口径；港股兜底"),
    CompanySpec("理想", "LI / 02015.HK", "美股", "US GAAP", "2021H1", "USD", api_code="LI", fallback_market="港股", fallback_code="02015", note="美股主口径；港股兜底"),
    CompanySpec("零跑", "09863.HK", "港股", "IFRS", "2023H1", "HKD", api_code="09863", note="港股"),
    CompanySpec("江淮汽车", "600418.SH", "A股", "CAS", "2017H1", "CNY", api_code="600418", sina_code="sh600418", note="乘用车/商用车"),
    CompanySpec("海马汽车", "000572.SZ", "A股", "CAS", "2017H1", "CNY", api_code="000572", sina_code="sz000572", note="乘用车"),
    CompanySpec("众泰汽车", "000980.SZ", "A股", "CAS", "2017H1", "CNY", api_code="000980", sina_code="sz000980", note="乘用车"),
    CompanySpec("奇瑞汽车（案例）", "—", "港股", "IFRS", "2021H1", "HKD", manual=True, end_period="2026H1", note="清单未给证券代码，需人工确认上市主体或补充代码"),
]

# 原季度口径公司，保持兼容
LEGACY_COMPANIES = [
    ("601127", "赛力斯", "★主研究·AITO问界"),
    ("000625", "长安汽车", "★主研究·深蓝/阿维塔"),
    ("002594", "比亚迪", "纯电+插混龙头"),
    ("600104", "上汽集团", "智己/荣威/MG"),
    ("601633", "长城汽车", "哈弗/坦克/魏牌"),
    ("601238", "广汽集团", "广汽埃安/传祺"),
    ("600418", "江淮汽车", "蔚来代工·尊界合作"),
    ("600733", "北汽蓝谷", "极狐"),
]


# ======================== 采购清单字段 ========================

@dataclass(frozen=True)
class FieldSpec:
    key: str
    name: str
    statement: str
    aliases: tuple[str, ...]


RAW_FIELDS: list[FieldSpec] = [
    FieldSpec("total_assets", "资产总额", "资产负债表", ("资产总额", "资产总计", "资产合计", "资产总值", "总资产", "Total assets", "Total asset")),
    FieldSpec("total_liabilities", "负债总额", "资产负债表", ("负债总额", "负债总计", "负债合计", "负债总值", "总负债", "Total liabilities", "Total liability")),
    FieldSpec("current_assets", "流动资产", "资产负债表", ("流动资产", "流动资产合计", "流动资产总额", "Current assets")),
    FieldSpec("current_liabilities", "流动负债", "资产负债表", ("流动负债", "流动负债合计", "流动负债总额", "Current liabilities")),
    FieldSpec("accounts_receivable", "应收账款", "资产负债表", ("应收账款", "应收帐款", "应收账款净额", "贸易应收款项", "Accounts receivable", "Receivables")),
    FieldSpec("notes_receivable", "应收票据", "资产负债表", ("应收票据", "应收票据净额", "Notes receivable", "Bills receivable")),
    FieldSpec("inventories", "存货", "资产负债表", ("存货", "存货净额", "Inventories", "Inventory")),
    FieldSpec("fixed_assets_net", "固定资产净额", "资产负债表", ("固定资产净额", "固定资产", "物业厂房及设备", "物业、厂房及设备", "Property plant and equipment net", "Property and equipment net")),
    FieldSpec("accounts_payable", "应付账款", "资产负债表", ("应付账款", "应付帐款", "应付账款净额", "贸易应付款项", "Accounts payable", "Payables")),
    FieldSpec("contract_liabilities", "预收款项 / 合同负债", "资产负债表", ("合同负债", "合约负债", "预收款项", "递延收入", "Contract liabilities", "Contract liability", "Deferred revenue")),
    FieldSpec("revenue", "营业收入", "利润表", ("营业收入", "营业总收入", "收益", "营业额", "Total revenue", "Revenue", "Net sales")),
    FieldSpec("operating_cost", "营业成本", "利润表", ("营业成本", "销售成本", "Cost of revenue", "Cost of sales", "Cost of goods sold")),
    FieldSpec("net_profit", "净利润（合并，非归母）", "利润表", ("净利润", "除税后溢利", "期内溢利", "Net income", "Profit loss", "Net profit")),
    FieldSpec("selling_expenses", "销售费用", "利润表", ("销售费用", "销售及分销费用", "营销费用", "Selling and marketing", "Selling expenses", "Marketing expense")),
    FieldSpec("admin_expenses", "管理费用", "利润表", ("管理费用", "行政开支", "一般及行政费用", "General and administrative", "Administrative expenses")),
    FieldSpec("rd_expenses", "研发费用", "利润表、附注", ("研发费用", "研究及开发费用", "研究开发费用", "Research and development", "Research development")),
    FieldSpec("operating_cash_flow", "经营活动现金流量净额", "现金流量表", ("经营活动产生的现金流量净额", "经营业务现金净额", "经营活动现金净流量", "Net cash provided by operating activities", "Net cash generated from operating activities", "Cash flows from operating activities")),
]

FIELD_BY_KEY = {f.key: f for f in RAW_FIELDS}
STATEMENTS = ("资产负债表", "利润表", "现金流量表")


@dataclass(frozen=True)
class MetricSpec:
    key: str
    name: str
    unit: str
    formula: str


METRIC_SPECS: list[MetricSpec] = [
    MetricSpec("asset_liability_ratio", "资产负债率", "%", "负债总额 / 资产总额 × 100"),
    MetricSpec("current_ratio", "流动比率", "倍", "流动资产 / 流动负债"),
    MetricSpec("ocf_current_liability_ratio", "现金流动负债比", "%", "经营活动现金流量净额 / 流动负债 × 100"),
    MetricSpec("gross_margin", "销售毛利率", "%", "(营业收入 - 营业成本) / 营业收入 × 100"),
    MetricSpec("roa", "总资产净利率（ROA）", "%", "净利润 / 平均资产总额 × 100"),
    MetricSpec("inventory_days", "存货周转天数", "天", "平均存货 / 营业成本 × 期间天数（H1=180，H2=365）"),
    MetricSpec("ar_days", "应收账款周转天数", "天", "平均应收账款 / 营业收入 × 期间天数（H1=180，H2=365）"),
    MetricSpec("revenue_yoy", "营业收入同比增长率", "%", "(本期营业收入 - 上年同期营业收入) / |上年同期营业收入| × 100"),
    MetricSpec("fixed_asset_turnover", "固定资产周转率", "次", "营业收入 / 平均固定资产净额"),
    MetricSpec("rd_ratio", "研发费用率", "%", "研发费用 / 营业收入 × 100"),
    MetricSpec("trade_credit_financing", "商业信用融资水平", "%", "应付账款 / 营业收入 × 100"),
    MetricSpec("trade_credit_supply", "商业信用供给水平", "%", "(应收账款 + 应收票据) / 营业收入 × 100"),
]


# ======================== 通用工具 ========================

def to_yuan(val: Any) -> Optional[float]:
    if val is None or val is False:
        return None
    try:
        if pd.isna(val):
            return None
    except Exception:
        pass
    s = str(val).strip()
    if s.lower() in ("false", "none", "nan", "n/a", "na", "--", "null", ""):
        return None
    try:
        s = s.replace(",", "").replace("−", "-").replace(" ", "")
        if "亿" in s:
            return float(s.replace("亿", "")) * 1e8
        if "万" in s:
            return float(s.replace("万", "")) * 1e4
        if "%" in s:
            return float(s.replace("%", ""))
        return float(s)
    except Exception:
        return None


def clean_name(n: Any) -> str:
    return str(n).strip().lstrip("*")


def period_label(d: Any) -> Optional[str]:
    try:
        dt = pd.to_datetime(d, errors="coerce")
        if pd.isna(dt):
            return None
        if dt.month == 6:
            return f"{dt.year}H1"
        if dt.month == 12:
            return f"{dt.year}H2"
        if dt.month == 3:
            return f"{dt.year}Q1"
        if dt.month == 9:
            return f"{dt.year}Q3"
        return f"{dt.year}M{dt.month:02d}"
    except Exception:
        return None


def legacy_period_label(d: Any) -> Optional[str]:
    """原季度/年度口径：12月为 An，其他报告期保留 Q1/Q2/Q3。"""
    try:
        dt = pd.to_datetime(d, errors="coerce")
        if pd.isna(dt):
            return None
        if dt.month == 12:
            return f"{dt.year}An"
        if dt.month == 9:
            return f"{dt.year}Q3"
        if dt.month == 6:
            return f"{dt.year}Q2"
        if dt.month == 3:
            return f"{dt.year}Q1"
        return f"{dt.year}M{dt.month:02d}"
    except Exception:
        return None


def period_display(label: Optional[str]) -> str:
    if not label:
        return ""
    return label.replace("H1", "上半年").replace("H2", "下半年").replace("An", "年报")


def period_sort_key(label: str) -> tuple[int, int]:
    m = re.match(r"(\d{4})(H1|H2|Q[1-4]|M\d{2}|An)", str(label))
    if not m:
        return (9999, 99)
    year, suffix = int(m.group(1)), m.group(2)
    order = {"H1": 1, "Q1": 1, "M01": 1, "M03": 1, "Q2": 2, "M06": 2, "H2": 3, "Q3": 3, "M09": 3, "Q4": 4, "M12": 4, "An": 4}
    return year, order.get(suffix, 99)


def period_date(label: str) -> pd.Timestamp:
    year = int(label[:4])
    return pd.Timestamp(year, 6, 30) if label.endswith("H1") else pd.Timestamp(year, 12, 31)


def expected_periods(spec: CompanySpec) -> list[str]:
    start_year = max(PROCUREMENT_START_YEAR, int(spec.start_period[:4]))
    end_year = int(spec.end_period[:4])
    periods = [f"{y}H{h}" for y in range(start_year, end_year + 1) for h in (1, 2)]
    if spec.end_period.endswith("H1"):
        periods = [p for p in periods if period_sort_key(p) <= period_sort_key(spec.end_period)]
    return [p for p in periods if period_sort_key(p) >= period_sort_key(spec.start_period)]


def previous_same_period(label: str) -> Optional[str]:
    year = int(label[:4])
    suffix = label[4:]
    prev = f"{year - 1}{suffix}"
    return prev if year > PROCUREMENT_START_YEAR else None


def is_feature_period(label: str) -> bool:
    return period_sort_key(FEATURE_START) <= period_sort_key(label) <= period_sort_key(FEATURE_END)


def is_label_period(label: str) -> bool:
    return period_sort_key(LABEL_START) <= period_sort_key(label) <= period_sort_key(LABEL_END)


def safe_div(a: Optional[float], b: Optional[float]) -> Optional[float]:
    if a is None or b is None or b == 0:
        return None
    return a / b


def _cache_key(func_name: str, **kw: Any) -> str:
    payload = f"{func_name}_{json.dumps(kw, sort_keys=True, ensure_ascii=False, default=str)}"
    return hashlib.md5(payload.encode("utf-8")).hexdigest()[:16]


def _load_cache(key: str) -> Optional[pd.DataFrame]:
    path = CACHE_DIR / f"{key}.pkl"
    try:
        return pd.read_pickle(path) if path.exists() else None
    except Exception:
        return None


def _save_cache(key: str, df: pd.DataFrame) -> None:
    if df is None or df.empty:
        return
    try:
        df.to_pickle(CACHE_DIR / f"{key}.pkl")
    except Exception:
        pass


def akshare_r(
    func: Callable[..., pd.DataFrame],
    max_retries: int = 3,
    delay: float = 1.0,
    cache_namespace: str = "legacy",
    **kw: Any,
) -> Optional[pd.DataFrame]:
    if ak is None:
        raise RuntimeError("未安装 akshare，请先执行 pip install -r requirements.txt")
    key = _cache_key(f"{cache_namespace}:{func.__name__}", **kw)
    cached = _load_cache(key)
    if cached is not None:
        return cached
    for attempt in range(max_retries):
        try:
            result = func(**kw)
            if result is not None and not result.empty:
                _save_cache(key, result)
            return result
        except Exception as exc:
            if attempt < max_retries - 1:
                time.sleep(delay * (attempt + 1))
            else:
                logger.error("  FAIL(%s): %s", func.__name__, exc)
                return None
    return None


# ======================== 字段匹配 ========================

def _norm_name(name: Any) -> str:
    text = str(name).lower().replace("帐", "账")
    text = text.replace("（", "(").replace("）", ")")
    return re.sub(r"[\s\-_./\\:：,，()（）\[\]【】%]+", "", text)


def _has_scope_conflict(alias: str, candidate: str) -> bool:
    """避免“资产总额”误匹配“流动资产合计”等带有范围限定词的科目。"""
    modifiers = (
        "非流动", "流动", "长期", "短期", "一年内", "递延", "归属", "少数",
        "应收", "应付", "预收", "合同", "合约", "投资", "筹资", "经营",
        "current", "noncurrent", "longterm", "shortterm", "deferred", "attributable",
        "minority", "investing", "financing", "operating",
    )
    for modifier in modifiers:
        if modifier in candidate and modifier not in alias:
            return True
    return False


def _find_column(columns: Iterable[Any], aliases: tuple[str, ...]) -> Optional[Any]:
    cols = list(columns)
    norm_map = {_norm_name(c): c for c in cols}
    for alias in aliases:
        key = _norm_name(alias)
        if key in norm_map:
            return norm_map[key]
    best: tuple[int, Optional[Any]] = (0, None)
    for alias in aliases:
        key = _norm_name(alias)
        if len(key) < 4:
            continue
        for col in cols:
            ckey = _norm_name(col)
            if key not in ckey or _has_scope_conflict(key, ckey):
                continue
            score = len(key)
            if score > best[0]:
                best = (score, col)
    return best[1]


def _currency_from_df(df: pd.DataFrame, default: str) -> str:
    for col in ("CURRENCY", "CURRENCY_NAME", "币种", "单位"):
        if col in df.columns:
            values = df[col].dropna().astype(str)
            if not values.empty:
                value = values.iloc[0].strip()
                mapping = {"人民币": "CNY", "元": "CNY", "人民币元": "CNY", "美元": "USD", "港元": "HKD", "港币": "HKD"}
                return mapping.get(value, value)
    return default


# ======================== 采购清单采集 ========================

def _empty_frame(columns: Optional[list[str]] = None) -> pd.DataFrame:
    return pd.DataFrame(columns=columns or [])


def _filter_semiannual(df: pd.DataFrame, date_col: str, spec: CompanySpec) -> pd.DataFrame:
    if df is None or df.empty or date_col not in df.columns:
        return _empty_frame(list(df.columns) if df is not None else [date_col])
    out = df.copy()
    out["_report_date"] = pd.to_datetime(out[date_col], errors="coerce")
    out = out[out["_report_date"].notna()]
    out = out[out["_report_date"].dt.month.isin([6, 12])]
    start_date = period_date(spec.start_period)
    end_date = period_date(spec.end_period)
    out = out[(out["_report_date"] >= start_date) & (out["_report_date"] <= end_date)]
    return out.sort_values("_report_date")


def _records_from_wide(
    df: pd.DataFrame,
    spec: CompanySpec,
    statement: str,
    source: str,
    date_col: str = "报表日期",
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    records: list[dict[str, Any]] = []
    mappings: list[dict[str, Any]] = []
    if df is None or df.empty:
        return records, mappings
    currency = _currency_from_df(df, spec.currency)
    for field_spec in [f for f in RAW_FIELDS if f.statement == statement or (f.statement == "利润表、附注" and statement == "利润表")]:
        col = _find_column(df.columns, field_spec.aliases)
        mappings.append({
            "公司": spec.name,
            "报表": statement,
            "标准字段": field_spec.name,
            "来源字段": str(col) if col is not None else "未匹配",
            "数据源": source,
        })
        if col is None:
            continue
        for _, row in df.iterrows():
            label = period_label(row.get(date_col))
            value = to_yuan(row.get(col))
            if label is None:
                continue
            records.append({
                "公司": spec.name,
                "证券代码": spec.code,
                "市场": spec.market,
                "会计准则": spec.accounting,
                "币种": currency,
                "期间": label,
                "报告期": pd.to_datetime(row.get(date_col)).strftime("%Y-%m-%d"),
                "累计口径": "上半年累计" if label.endswith("H1") else "全年累计",
                "是否特征期": "是" if is_feature_period(label) else "否",
                "是否标签期": "是" if is_label_period(label) else "否",
                "字段编号": RAW_FIELDS.index(field_spec) + 1,
                "原始字段": field_spec.name,
                "报表": statement,
                "数值": value,
                "数值单位": "原币",
                "数据源": source,
                "来源字段": str(col),
                "采集时间": datetime.now().isoformat(timespec="seconds"),
            })
    return records, mappings


def _records_from_long(
    df: pd.DataFrame,
    spec: CompanySpec,
    statement: str,
    source: str,
    date_col: str,
    item_col: str,
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    records: list[dict[str, Any]] = []
    mappings: list[dict[str, Any]] = []
    if df is None or df.empty:
        return records, mappings
    currency = _currency_from_df(df, spec.currency)
    work = df.copy()
    work["_report_date"] = pd.to_datetime(work[date_col], errors="coerce")
    work = work[work["_report_date"].notna()]
    work = work[work["_report_date"].dt.month.isin([6, 12])]
    work = work[(work["_report_date"] >= period_date(spec.start_period)) & (work["_report_date"] <= period_date(spec.end_period))]
    if work.empty:
        return records, mappings

    item_names = list(work[item_col].dropna().unique())
    for field_spec in [f for f in RAW_FIELDS if f.statement == statement or (f.statement == "利润表、附注" and statement == "利润表")]:
        matched_name = None
        matched_rows: Optional[pd.DataFrame] = None
        exact_alias = next((a for a in field_spec.aliases if _norm_name(a) in {_norm_name(n) for n in item_names}), None)
        if exact_alias is not None:
            matched_name = next(n for n in item_names if _norm_name(n) == _norm_name(exact_alias))
        else:
            matched_name = _find_column(item_names, field_spec.aliases)
        if matched_name is not None:
            matched_rows = work[work[item_col] == matched_name]
        mappings.append({
            "公司": spec.name,
            "报表": statement,
            "标准字段": field_spec.name,
            "来源字段": matched_name or "未匹配",
            "数据源": source,
        })
        if matched_rows is None:
            continue
        for _, row in matched_rows.iterrows():
            label = period_label(row["_report_date"])
            if label is None:
                continue
            records.append({
                "公司": spec.name,
                "证券代码": spec.code,
                "市场": spec.market,
                "会计准则": spec.accounting,
                "币种": currency,
                "期间": label,
                "报告期": row["_report_date"].strftime("%Y-%m-%d"),
                "累计口径": "上半年累计" if label.endswith("H1") else "全年累计",
                "是否特征期": "是" if is_feature_period(label) else "否",
                "是否标签期": "是" if is_label_period(label) else "否",
                "字段编号": RAW_FIELDS.index(field_spec) + 1,
                "原始字段": field_spec.name,
                "报表": statement,
                "数值": to_yuan(row.get("金额") if "金额" in matched_rows.columns else row.get("AMOUNT")),
                "数值单位": "原币",
                "数据源": source,
                "来源字段": matched_name,
                "采集时间": datetime.now().isoformat(timespec="seconds"),
            })
    return records, mappings


def _fetch_a_share(spec: CompanySpec) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    records: list[dict[str, Any]] = []
    mappings: list[dict[str, Any]] = []
    for statement in STATEMENTS:
        df = akshare_r(
            ak.stock_financial_report_sina,
            symbol=spec.sina_code or spec.api_code,
            indicator=statement,
            cache_namespace="procurement_a_sina",
        )
        if df is None or df.empty:
            continue
        date_col = "报告日" if "报告日" in df.columns else "报表日期"
        df = _filter_semiannual(df, date_col, spec)
        recs, maps = _records_from_wide(df, spec, statement, "AKShare/新浪财经", date_col=date_col)
        records.extend(recs)
        mappings.extend(maps)
    return records, mappings


def _fetch_hk(spec: CompanySpec, code: Optional[str] = None) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    records: list[dict[str, Any]] = []
    mappings: list[dict[str, Any]] = []
    for statement in STATEMENTS:
        df = akshare_r(
            ak.stock_financial_hk_report_em,
            symbol=code or spec.api_code,
            indicator=statement,
            period="报告期",
            cache_namespace="procurement_hk_em",
        )
        if df is None or df.empty:
            continue
        date_col = "报告期" if "报告期" in df.columns else "REPORT_DATE"
        item_col = "项目名称" if "项目名称" in df.columns else "STD_ITEM_NAME"
        df = _filter_semiannual(df, date_col, spec)
        recs, maps = _records_from_long(df, spec, statement, "AKShare/东方财富-港股", date_col, item_col)
        records.extend(recs)
        mappings.extend(maps)
    return records, mappings


def _fetch_us(spec: CompanySpec) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    records: list[dict[str, Any]] = []
    mappings: list[dict[str, Any]] = []
    for statement in STATEMENTS:
        for indicator in ("累计季报", "年报"):
            us_statement = "综合损益表" if statement == "利润表" else statement
            df = akshare_r(
                ak.stock_financial_us_report_em,
                symbol=spec.api_code,
                indicator=us_statement,
                period=indicator,
                cache_namespace="procurement_us_em",
            )
            if df is None or df.empty:
                continue
            date_col = "报告期" if "报告期" in df.columns else "REPORT_DATE"
            item_col = "项目名称" if "项目名称" in df.columns else "ITEM_NAME"
            df = _filter_semiannual(df, date_col, spec)
            # 累计季报主要提供 H1；年报提供 H2。按报告期去重，避免重复期间。
            subset = [c for c in [date_col, "项目代码", "STD_ITEM_CODE", item_col] if c in df.columns]
            df = df.drop_duplicates(subset=subset, keep="last")
            recs, maps = _records_from_long(df, spec, statement, f"AKShare/东方财富-美股-{indicator}", date_col, item_col)
            records.extend(recs)
            mappings.extend(maps)
    return records, mappings


def fetch_company_raw(spec: CompanySpec) -> tuple[pd.DataFrame, pd.DataFrame, list[str]]:
    issues: list[str] = []
    if spec.manual:
        return _empty_frame([]), _empty_frame([]), ["清单未提供证券代码，需人工确认上市主体或补充证券代码"]
    try:
        if spec.market == "A股":
            records, mappings = _fetch_a_share(spec)
        elif spec.market == "港股":
            records, mappings = _fetch_hk(spec)
        elif spec.market == "美股":
            records, mappings = _fetch_us(spec)
            if not records and spec.fallback_code:
                logger.warning("  %s 美股接口无数据，尝试港股兜底 %s", spec.name, spec.fallback_code)
                records, mappings = _fetch_hk(spec, code=spec.fallback_code)
                issues.append("美股接口无数据，已使用港股接口兜底；会计准则与币种以实际返回为准")
        else:
            raise ValueError(f"不支持的市场: {spec.market}")
    except Exception as exc:
        logger.error("  %s 采集失败: %s", spec.name, exc)
        return _empty_frame([]), _empty_frame([]), [f"采集异常: {exc}"]

    if not records:
        issues.append("未采集到任何半年度财务数据")
    raw_df = pd.DataFrame(records)
    map_df = pd.DataFrame(mappings)
    if not raw_df.empty:
        raw_df = raw_df.drop_duplicates(subset=["公司", "期间", "原始字段"], keep="last")
        raw_df = raw_df.sort_values(["公司", "期间", "字段编号"], key=lambda s: s.map(period_sort_key) if s.name == "期间" else s)
    if not map_df.empty:
        map_df = map_df.drop_duplicates(subset=["公司", "报表", "标准字段"], keep="last")
    return raw_df, map_df, issues


# ======================== 衍生指标 ========================

def raw_records_to_wide(raw_df: pd.DataFrame) -> pd.DataFrame:
    if raw_df.empty:
        return _empty_frame()
    wide = raw_df.pivot_table(index="原始字段", columns="期间", values="数值", aggfunc="last")
    cols = sorted(wide.columns, key=period_sort_key)
    return wide.reindex(index=[f.name for f in RAW_FIELDS], columns=cols)


def calc_procurement_metrics(wide: pd.DataFrame) -> pd.DataFrame:
    if wide.empty:
        return _empty_frame()
    periods = list(wide.columns)
    result: dict[str, dict[str, Optional[float]]] = {m.name: {} for m in METRIC_SPECS}

    def val(field_name: str, period: Optional[str]) -> Optional[float]:
        if period is None or period not in wide.columns or field_name not in wide.index:
            return None
        value = wide.loc[field_name, period]
        return float(value) if pd.notna(value) else None

    for period in periods:
        assets = val("资产总额", period)
        liabilities = val("负债总额", period)
        current_assets = val("流动资产", period)
        current_liabilities = val("流动负债", period)
        ar = val("应收账款", period)
        notes_ar = val("应收票据", period)
        inventory = val("存货", period)
        fixed_assets = val("固定资产净额", period)
        ap = val("应付账款", period)
        revenue = val("营业收入", period)
        cost = val("营业成本", period)
        net_profit = val("净利润（合并，非归母）", period)
        rd = val("研发费用", period)
        ocf = val("经营活动现金流量净额", period)

        prev = previous_same_period(period)
        prev_assets = val("资产总额", prev)
        prev_ar = val("应收账款", prev)
        prev_inventory = val("存货", prev)
        prev_fixed_assets = val("固定资产净额", prev)
        prev_revenue = val("营业收入", prev)

        avg_assets = (assets + prev_assets) / 2 if assets is not None and prev_assets is not None else assets
        avg_ar = (ar + prev_ar) / 2 if ar is not None and prev_ar is not None else ar
        avg_inventory = (inventory + prev_inventory) / 2 if inventory is not None and prev_inventory is not None else inventory
        avg_fixed_assets = (fixed_assets + prev_fixed_assets) / 2 if fixed_assets is not None and prev_fixed_assets is not None else fixed_assets
        days = 180 if period.endswith("H1") else 365

        result["资产负债率"][period] = safe_div(liabilities, assets) * 100 if safe_div(liabilities, assets) is not None else None
        result["流动比率"][period] = safe_div(current_assets, current_liabilities)
        result["现金流动负债比"][period] = safe_div(ocf, current_liabilities) * 100 if safe_div(ocf, current_liabilities) is not None else None
        gross_profit = revenue - cost if revenue is not None and cost is not None else None
        result["销售毛利率"][period] = safe_div(gross_profit, revenue) * 100 if safe_div(gross_profit, revenue) is not None else None
        result["总资产净利率（ROA）"][period] = safe_div(net_profit, avg_assets) * 100 if safe_div(net_profit, avg_assets) is not None else None
        result["存货周转天数"][period] = safe_div(avg_inventory, cost) * days if safe_div(avg_inventory, cost) is not None else None
        result["应收账款周转天数"][period] = safe_div(avg_ar, revenue) * days if safe_div(avg_ar, revenue) is not None else None
        result["营业收入同比增长率"][period] = (revenue - prev_revenue) / abs(prev_revenue) * 100 if revenue is not None and prev_revenue not in (None, 0) else None
        result["固定资产周转率"][period] = safe_div(revenue, avg_fixed_assets)
        result["研发费用率"][period] = safe_div(rd, revenue) * 100 if safe_div(rd, revenue) is not None else None
        result["商业信用融资水平"][period] = safe_div(ap, revenue) * 100 if safe_div(ap, revenue) is not None else None
        trade_supply = ar + notes_ar if ar is not None and notes_ar is not None else (ar if ar is not None else notes_ar)
        result["商业信用供给水平"][period] = safe_div(trade_supply, revenue) * 100 if safe_div(trade_supply, revenue) is not None else None

    return pd.DataFrame(result).T.reindex(columns=periods)


def metrics_to_long(metrics: pd.DataFrame, spec: CompanySpec) -> pd.DataFrame:
    rows: list[dict[str, Any]] = []
    for metric in METRIC_SPECS:
        for period in metrics.columns:
            value = metrics.loc[metric.name, period] if metric.name in metrics.index else np.nan
            rows.append({
                "公司": spec.name,
                "证券代码": spec.code,
                "市场": spec.market,
                "会计准则": spec.accounting,
                "期间": period,
                "是否特征期": "是" if is_feature_period(period) else "否",
                "是否标签期": "是" if is_label_period(period) else "否",
                "指标": metric.name,
                "数值": value if pd.notna(value) else np.nan,
                "单位": metric.unit,
                "计算口径": metric.formula,
            })
    return pd.DataFrame(rows)


def build_quality_rows(
    spec: CompanySpec,
    raw_df: pd.DataFrame,
    metrics: pd.DataFrame,
    issues: list[str],
) -> pd.DataFrame:
    rows: list[dict[str, Any]] = []
    for issue in issues:
        rows.append({"公司": spec.name, "期间": "全部", "问题类型": "采集问题", "字段或指标": "", "说明": issue})
    if raw_df.empty:
        return pd.DataFrame(rows, columns=["公司", "期间", "问题类型", "字段或指标", "说明"])

    for period in expected_periods(spec):
        period_df = raw_df[raw_df["期间"] == period]
        present = set(period_df["原始字段"].dropna())
        missing = [f.name for f in RAW_FIELDS if f.name not in present]
        if missing:
            rows.append({"公司": spec.name, "期间": period, "问题类型": "原始字段缺失", "字段或指标": "、".join(missing), "说明": "接口未返回或字段映射未命中"})
        if not metrics.empty and period in metrics.columns:
            missing_metrics = [m for m in metrics.index if pd.isna(metrics.loc[m, period])]
            if missing_metrics:
                rows.append({"公司": spec.name, "期间": period, "问题类型": "衍生指标缺失", "字段或指标": "、".join(missing_metrics), "说明": "原始字段缺失、分母为零或缺少上年同期"})
    return pd.DataFrame(rows, columns=["公司", "期间", "问题类型", "字段或指标", "说明"])


# ======================== Excel 输出 ========================

def _safe_excel_value(value: Any) -> Any:
    if value is None:
        return None
    if isinstance(value, (pd.Timestamp, datetime)):
        return value.to_pydatetime() if isinstance(value, pd.Timestamp) else value
    try:
        if pd.isna(value):
            return None
    except Exception:
        pass
    if isinstance(value, np.generic):
        return value.item()
    return value


def write_dataframe_sheet(
    df: pd.DataFrame,
    sheet_name: str,
    writer: pd.ExcelWriter,
    freeze: str = "A2",
    percent_point_columns: Optional[set[str]] = None,
) -> None:
    if df is None or df.empty:
        df = _empty_frame(["提示"]).assign(提示=["无数据"])
    df.to_excel(writer, sheet_name=sheet_name[:31], index=False)
    ws = writer.sheets[sheet_name[:31]]
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(bold=True, size=10, color="FFFFFF")
    thin = Side(style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.border = border
            cell.alignment = Alignment(vertical="center")
            if isinstance(cell.value, (int, float)):
                header = str(ws.cell(row=1, column=cell.column).value or "")
                if percent_point_columns and header in percent_point_columns:
                    cell.number_format = '0.00"%"'
                elif "天数" in header:
                    cell.number_format = "0.00"
                elif abs(cell.value) >= 1000:
                    cell.number_format = "#,##0.00"
                else:
                    cell.number_format = "0.0000"
    ws.freeze_panes = freeze
    ws.auto_filter.ref = ws.dimensions
    for idx, column in enumerate(df.columns, start=1):
        max_len = max([len(str(column))] + [len(str(v)) for v in df.iloc[:200, idx - 1].tolist()])
        ws.column_dimensions[get_column_letter(idx)].width = min(max(max_len + 2, 12), 42)


def write_matrix_sheet(df: pd.DataFrame, sheet_name: str, writer: pd.ExcelWriter, metric_units: Optional[dict[str, str]] = None) -> None:
    if df is None or df.empty:
        return
    df.to_excel(writer, sheet_name=sheet_name[:31])
    ws = writer.sheets[sheet_name[:31]]
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(bold=True, size=10, color="FFFFFF")
    thin = Side(style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for cell in ws[1]:
        cell.fill, cell.font, cell.border = header_fill, header_font, border
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for row in range(2, ws.max_row + 1):
        label = str(ws.cell(row=row, column=1).value or "")
        unit = (metric_units or {}).get(label, "原币")
        for col in range(1, ws.max_column + 1):
            cell = ws.cell(row=row, column=col)
            cell.border = border
            if col == 1:
                cell.alignment = Alignment(horizontal="left", vertical="center")
                cell.font = Font(size=9, bold=label in ["资产总额", "营业收入", "净利润（合并，非归母）"])
            else:
                cell.alignment = Alignment(horizontal="right", vertical="center")
                if isinstance(cell.value, (int, float)):
                    if unit == "%":
                        cell.number_format = '0.00"%"'
                    elif unit in ("倍", "次", "天"):
                        cell.number_format = "0.00"
                    else:
                        cell.number_format = "#,##0.00"
    ws.column_dimensions["A"].width = 34
    for col in range(2, ws.max_column + 1):
        ws.column_dimensions[get_column_letter(col)].width = 15
    ws.freeze_panes = "B2"


def write_company_workbook(
    spec: CompanySpec,
    raw_df: pd.DataFrame,
    metrics: pd.DataFrame,
    quality_df: pd.DataFrame,
    map_df: pd.DataFrame,
    path: Path,
) -> None:
    wide = raw_records_to_wide(raw_df)
    metric_units = {m.name: m.unit for m in METRIC_SPECS}
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        write_matrix_sheet(wide, "财务原始数据", writer)
        write_matrix_sheet(metrics, "衍生指标", writer, metric_units)
        write_dataframe_sheet(quality_df, "数据质量校验", writer)
        write_dataframe_sheet(map_df, "字段映射", writer)
        info = pd.DataFrame({
            "项目": ["公司", "证券代码", "市场", "会计准则", "币种", "采购起始期", "采购结束期", "H1口径", "H2口径", "金额处理", "数据来源"],
            "说明": [
                spec.name, spec.code, spec.market, spec.accounting, spec.currency,
                spec.start_period, spec.end_period,
                "上半年累计；利润表和现金流量表为1—6月累计",
                "全年累计；利润表和现金流量表为1—12月累计",
                "保留原币种，不做汇率换算；比率为百分数或倍数/天数",
                "AKShare 公开接口；具体字段来源见“字段映射”",
            ],
        })
        write_dataframe_sheet(info, "采集信息", writer)


def run_procurement_collection(selected_names: Optional[list[str]] = None) -> list[CompanySpec]:
    logger.info("%s", "=" * 80)
    logger.info("采购清单口径：16家公司/案例，半年度财务数据")
    logger.info("输出目录: %s", DATA_DIR)
    logger.info("%s", "=" * 80)

    specs = [s for s in COMPANIES if not selected_names or s.name in selected_names]
    if selected_names:
        unknown = set(selected_names) - {s.name for s in COMPANIES}
        if unknown:
            raise ValueError(f"未知公司: {sorted(unknown)}")

    all_raw: list[pd.DataFrame] = []
    all_metrics: list[pd.DataFrame] = []
    all_quality: list[pd.DataFrame] = []
    all_maps: list[pd.DataFrame] = []
    success: list[CompanySpec] = []

    for spec in specs:
        logger.info("[%d/%d] %s %s", specs.index(spec) + 1, len(specs), spec.name, spec.code)
        raw_df, map_df, issues = fetch_company_raw(spec)
        quality_df = build_quality_rows(spec, raw_df, pd.DataFrame(), issues)
        if raw_df.empty:
            all_quality.append(quality_df)
            logger.warning("  无数据: %s", "；".join(issues))
            continue

        wide = raw_records_to_wide(raw_df)
        metrics = calc_procurement_metrics(wide)
        metrics_long = metrics_to_long(metrics, spec)
        quality_df = build_quality_rows(spec, raw_df, metrics, issues)
        output_path = DATA_DIR / f"{spec.code.replace('/', '_').replace(' ', '')}_{spec.name}_财务预警采购数据.xlsx"
        write_company_workbook(spec, raw_df, metrics, quality_df, map_df, output_path)

        all_raw.append(raw_df)
        all_metrics.append(metrics_long)
        all_quality.append(quality_df)
        all_maps.append(map_df)
        success.append(spec)
        logger.info("  完成: %d 个期间，%d 条原始记录，%d 个质量问题", raw_df["期间"].nunique(), len(raw_df), len(quality_df))

    raw_combined = pd.concat(all_raw, ignore_index=True) if all_raw else _empty_frame()
    metrics_combined = pd.concat(all_metrics, ignore_index=True) if all_metrics else _empty_frame()
    quality_combined = pd.concat(all_quality, ignore_index=True) if all_quality else _empty_frame()
    maps_combined = pd.concat(all_maps, ignore_index=True) if all_maps else _empty_frame()

    if not raw_combined.empty:
        raw_combined = raw_combined.sort_values(["公司", "期间", "字段编号"], key=lambda s: s.map(period_sort_key) if s.name == "期间" else s)
        raw_path = DATA_DIR / "财务预警采购清单_原始数据_long.xlsx"
        with pd.ExcelWriter(raw_path, engine="openpyxl") as writer:
            write_dataframe_sheet(raw_combined, "原始数据", writer)
            write_dataframe_sheet(pd.DataFrame([s.__dict__ for s in specs]), "样本公司", writer)
        logger.info("汇总原始数据: %s", raw_path)

    if not metrics_combined.empty:
        metrics_path = DATA_DIR / "财务预警采购清单_衍生指标_long.xlsx"
        with pd.ExcelWriter(metrics_path, engine="openpyxl") as writer:
            write_dataframe_sheet(metrics_combined, "衍生指标", writer)
            write_dataframe_sheet(pd.DataFrame([m.__dict__ for m in METRIC_SPECS]), "指标口径", writer)
        logger.info("汇总衍生指标: %s", metrics_path)

    quality_path = DATA_DIR / "财务预警采购清单_数据质量报告.xlsx"
    with pd.ExcelWriter(quality_path, engine="openpyxl") as writer:
        write_dataframe_sheet(quality_combined, "数据质量", writer)
        if not maps_combined.empty:
            write_dataframe_sheet(maps_combined, "字段映射", writer)
        timeline = pd.DataFrame({
            "环节": ["财务原始数据", "特征期", "标签期", "奇瑞汽车数据"],
            "区间": ["2017H1—2025H2", FEATURE_START + "—" + FEATURE_END, LABEL_START + "—" + LABEL_END, "2021H1—2026H1"],
            "期数": [18, 14, 14, 11],
        })
        write_dataframe_sheet(timeline, "时间节点", writer)
    logger.info("数据质量报告: %s", quality_path)
    logger.info("采购口径完成：成功 %d/%d 家", len(success), len(specs))
    return success


# ======================== 原季度口径：三大报表 ========================

ITEM_NAME_MAP = {
    "operating_income_total": "一、营业总收入", "operating_income": "营业收入",
    "operating_costs": "营业成本", "operating_costs_total": "营业成本", "taxes_and_surcharges": "税金及附加", "sales_fee": "销售费用",
    "manage_fee": "管理费用", "benefit_finance_fee": "财务费用",
    "financial_interest_expenses": "其中：利息费用", "financial_interest_income": "其中：利息收入",
    "research_and_development_expenses": "研发费用", "operating_profit": "营业利润",
    "other_income": "其他收益", "invest_income": "投资收益",
    "associate_invest_income": "其中：对联营企业和合营企业的投资收益",
    "fair_changes_income": "公允价值变动收益", "asset_disposal_income": "资产处置收益",
    "assets_impairment_loss": "资产减值损失", "benefit_credit_impairment_loss": "信用减值损失",
    "common_profit_total": "利润总额", "profit_total": "利润总额",
    "income_tax_expense": "所得税费用", "net_profit": "净利润",
    "continuing_net_profit": "持续经营净利润", "discontinued_operating_net_profit": "终止经营净利润",
    "parent_common_profit_total": "归属于母公司所有者的净利润",
    "parent_holder_net_profit": "归属于母公司所有者的净利润",
    "minority_holder_income_loss": "少数股东损益",
    "basic_eps": "基本每股收益", "diluted_eps": "稀释每股收益",
    "non_operating_income": "营业外收入", "non_operating_expenses": "营业外支出",
    "other_common_profit": "其他综合收益",
}

EXCLUDE_FROM_YUAN = {"基本每股收益", "稀释每股收益"}


def _pivot_items(df: pd.DataFrame, date_col: str, exclude_cols: set[str]) -> dict[str, dict[str, float]]:
    items: dict[str, dict[str, float]] = {}
    if df is None or df.empty:
        return items
    df = df.copy()
    df["_date"] = pd.to_datetime(df[date_col], errors="coerce")
    df = df[df["_date"].notna()].sort_values("_date")
    df = df[(df["_date"].dt.year >= TIME_START) & (df["_date"].dt.year <= TIME_END)]
    for col in [c for c in df.columns if c not in exclude_cols and c != "_date"]:
        vals: dict[str, float] = {}
        for _, row in df.iterrows():
            value = to_yuan(row.get(col))
            label = legacy_period_label(row["_date"])
            if value is not None and label:
                vals[label] = value
        if vals:
            items[clean_name(col)] = vals
    return items


def fetch_and_pivot(symbol: str, name: str) -> tuple[dict[str, Any], dict[str, Any], dict[str, Any]]:
    logger.info("  %s (%s)", name, symbol)
    sina_symbol = f"sh{symbol}" if symbol.startswith("6") else f"sz{symbol}"
    frames: dict[str, pd.DataFrame] = {}
    for key, statement in [("cf", "现金流量表"), ("bs", "资产负债表"), ("is", "利润表")]:
        df = akshare_r(
            ak.stock_financial_report_sina,
            symbol=sina_symbol,
            indicator=statement,
            cache_namespace="legacy_a_sina",
        )
        frames[key] = df if df is not None else _empty_frame()
    pivoted: dict[str, dict[str, dict[str, float]]] = {}
    for key, statement in [("cf", "现金流量表"), ("bs", "资产负债表"), ("is", "利润表")]:
        df = frames[key]
        date_col = "报告日" if "报告日" in df.columns else "报表日期"
        pivoted[key] = _pivot_items(df, date_col, {date_col}) if not df.empty else {}
    return pivoted["cf"], pivoted["bs"], pivoted["is"]


def items_to_df(items_dict: dict[str, dict[str, float]], row_order: Optional[list[str]] = None) -> pd.DataFrame:
    if not items_dict:
        return pd.DataFrame()
    labels = sorted({label for values in items_dict.values() for label in values}, key=period_sort_key)
    names = list(items_dict)
    if row_order:
        names = [n for n in row_order if n in items_dict] + [n for n in items_dict if n not in row_order]
    data = {label: [items_dict.get(name, {}).get(label) for name in names] for label in labels}
    df = pd.DataFrame(data, index=names)
    df.columns = [period_display(c) for c in df.columns]
    return df


def get_val(df: pd.DataFrame, item: str, col: str) -> Optional[float]:
    if item in df.index and col in df.columns:
        value = df.loc[item, col]
        if pd.notna(value) and value is not None:
            return float(value)
    return None


CF_ORDER = [
    "一、经营活动产生的现金流量", "销售商品、提供劳务收到的现金", "收到的税费与返还", "收到其他与经营活动有关的现金", "经营活动现金流入小计",
    "购买商品、接受劳务支付的现金", "支付给职工以及为职工支付的现金", "支付的各项税费", "支付其他与经营活动有关的现金", "经营活动现金流出小计", "经营活动产生的现金流量净额",
    "二、投资活动产生的现金流量", "收回投资收到的现金", "取得投资收益收到的现金", "处置固定资产、无形资产和其他长期资产收回的现金净额", "收到其他与投资活动有关的现金", "投资活动现金流入小计",
    "购建固定资产、无形资产和其他长期资产支付的现金", "投资支付的现金", "投资活动现金流出小计", "投资活动产生的现金流量净额",
    "三、筹资活动产生的现金流量", "吸收投资收到的现金", "取得借款收到的现金", "筹资活动现金流入小计", "偿还债务支付的现金", "分配股利、利润或偿付利息支付的现金", "筹资活动现金流出小计", "筹资活动产生的现金流量净额",
    "现金及现金等价物净增加额", "加：期初现金及现金等价物余额", "期末现金及现金等价物余额",
]

BS_ORDER = [
    "一、流动资产", "货币资金", "交易性金融资产", "应收票据", "应收账款", "应收票据及应收账款", "预付款项", "其他应收款", "存货", "其他流动资产", "流动资产合计",
    "二、非流动资产", "固定资产", "在建工程", "无形资产", "长期股权投资", "商誉", "递延所得税资产", "其他非流动资产", "非流动资产合计", "三、资产合计",
    "四、流动负债", "短期借款", "应付票据", "应付账款", "预收款项", "合同负债", "应付职工薪酬", "应交税费", "其他应付款", "一年内到期的非流动负债", "其他流动负债", "流动负债合计",
    "五、非流动负债", "长期借款", "应付债券", "递延所得税负债", "其他非流动负债", "非流动负债合计", "六、负债合计",
    "七、所有者权益", "股本", "资本公积", "盈余公积", "未分配利润", "归属于母公司所有者权益合计", "少数股东权益", "所有者权益（或股东权益）合计",
]

IS_ORDER = [
    "一、营业总收入", "营业收入", "减：营业成本", "税金及附加", "销售费用", "管理费用", "研发费用", "财务费用", "其中：利息费用", "其中：利息收入",
    "加：其他收益", "投资收益", "其中：对联营企业和合营企业的投资收益", "公允价值变动收益", "资产处置收益", "资产减值损失", "信用减值损失", "营业利润", "加：营业外收入", "减：营业外支出",
    "利润总额", "减：所得税费用", "净利润", "持续经营净利润", "终止经营净利润", "归属于母公司所有者的净利润", "少数股东损益", "基本每股收益", "稀释每股收益",
]


def calc_derived_metrics(df_bs: pd.DataFrame, df_is: pd.DataFrame, df_cf: pd.DataFrame) -> pd.DataFrame:
    annual_cols = [c for c in df_is.columns if "年报" in str(c)]
    if not annual_cols:
        return pd.DataFrame()
    result: dict[str, dict[str, Any]] = {}

    def set_value(name: str, col: str, value: Any) -> None:
        result.setdefault(name, {})[col] = value

    for idx, col in enumerate(annual_cols):
        rev = get_val(df_is, "营业收入", col)
        cost = get_val(df_is, "营业成本", col)
        net_profit = get_val(df_is, "净利润", col)
        profit_total = get_val(df_is, "利润总额", col)
        operating_profit = get_val(df_is, "营业利润", col)
        rd = get_val(df_is, "研发费用", col)
        sales = get_val(df_is, "销售费用", col)
        admin = get_val(df_is, "管理费用", col)
        finance = get_val(df_is, "财务费用", col)
        assets = get_val(df_bs, "资产合计", col) or get_val(df_bs, "*资产合计", col)
        liabilities = get_val(df_bs, "负债合计", col) or get_val(df_bs, "*负债合计", col)
        equity = get_val(df_bs, "所有者权益（或股东权益）合计", col) or get_val(df_bs, "*所有者权益（或股东权益）合计", col)
        current_assets = get_val(df_bs, "流动资产合计", col)
        current_liabilities = get_val(df_bs, "流动负债合计", col)
        receivables = get_val(df_bs, "应收票据及应收账款", col) or get_val(df_bs, "应收账款", col)
        inventory = get_val(df_bs, "存货", col)
        fixed_assets = get_val(df_bs, "固定资产", col)
        prev_col = annual_cols[idx - 1] if idx > 0 else None
        prev_rev = get_val(df_is, "营业收入", prev_col) if prev_col else None
        prev_assets = (get_val(df_bs, "资产合计", prev_col) or get_val(df_bs, "*资产合计", prev_col)) if prev_col else None
        prev_equity = (get_val(df_bs, "所有者权益（或股东权益）合计", prev_col) or get_val(df_bs, "*所有者权益（或股东权益）合计", prev_col)) if prev_col else None
        prev_receivables = (get_val(df_bs, "应收票据及应收账款", prev_col) or get_val(df_bs, "应收账款", prev_col)) if prev_col else None
        prev_inventory = get_val(df_bs, "存货", prev_col) if prev_col else None
        prev_current_assets = get_val(df_bs, "流动资产合计", prev_col) if prev_col else None
        prev_net_profit = get_val(df_is, "净利润", prev_col) if prev_col else None
        ocf = get_val(df_cf, "经营活动产生的现金流量净额", col)
        invest_cf = get_val(df_cf, "投资活动产生的现金流量净额", col)
        finance_cf = get_val(df_cf, "筹资活动产生的现金流量净额", col)
        capex = get_val(df_cf, "购建固定资产、无形资产和其他长期资产支付的现金", col)
        cash_sales = get_val(df_cf, "销售商品、提供劳务收到的现金", col)
        gross_profit = rev - cost if rev is not None and cost is not None else None
        avg_equity = (equity + prev_equity) / 2 if equity is not None and prev_equity is not None else equity
        avg_assets = (assets + prev_assets) / 2 if assets is not None and prev_assets is not None else assets
        avg_receivables = (receivables + prev_receivables) / 2 if receivables is not None and prev_receivables is not None else receivables
        avg_inventory = (inventory + prev_inventory) / 2 if inventory is not None and prev_inventory is not None else inventory
        avg_current_assets = (current_assets + prev_current_assets) / 2 if current_assets is not None and prev_current_assets is not None else current_assets

        for name, numerator, denominator in [
            ("毛利率(%)", gross_profit, rev), ("净利率(%)", net_profit, rev), ("营业利润率(%)", operating_profit, rev),
            ("ROE(%)", net_profit, avg_equity), ("ROA(%)", net_profit, avg_assets), ("销售费用率(%)", sales, rev),
            ("管理费用率(%)", admin, rev), ("研发费用率(%)", rd, rev), ("资产负债率(%)", liabilities, assets),
            ("产权比率(%)", liabilities, equity), ("应收账款周转率(次)", rev, avg_receivables),
            ("存货周转率(次)", cost, avg_inventory), ("总资产周转率(次)", rev, avg_assets),
            ("流动资产周转率(次)", rev, avg_current_assets), ("固定资产周转率(次)", rev, fixed_assets),
        ]:
            ratio = safe_div(numerator, denominator)
            set_value(name, col, ratio * 100 if ratio is not None and "(%)" in name else ratio)
        set_value("流动比率", col, safe_div(current_assets, current_liabilities))
        quick_ratio = safe_div(current_assets - inventory, current_liabilities) if current_assets is not None and inventory is not None else None
        set_value("速动比率", col, quick_ratio)
        set_value("营收同比(%)", col, (rev - prev_rev) / abs(prev_rev) * 100 if rev is not None and prev_rev not in (None, 0) else None)
        set_value("净利润同比(%)", col, (net_profit - prev_net_profit) / abs(prev_net_profit) * 100 if net_profit is not None and prev_net_profit not in (None, 0) else None)
        set_value("总资产增长率(%)", col, (assets - prev_assets) / abs(prev_assets) * 100 if assets is not None and prev_assets not in (None, 0) else None)
        set_value("经营现金流/净利润", col, safe_div(ocf, net_profit))
        set_value("自由现金流(元)", col, ocf - capex if ocf is not None and capex is not None else None)
        set_value("现金收入比", col, safe_div(cash_sales, rev))
        combo = "/".join(("+" if v > 0 else "−") if v is not None else "?" for v in [ocf, invest_cf, finance_cf])
        set_value("现金流组合", col, combo)
        x1 = safe_div(current_assets - current_liabilities, assets) if current_assets is not None and current_liabilities is not None else None
        surplus = get_val(df_bs, "盈余公积", col) or 0
        retained = get_val(df_bs, "未分配利润", col) or 0
        x2 = safe_div(surplus + retained, assets)
        interest = get_val(df_is, "其中：利息费用", col) or finance or 0
        x3 = safe_div(profit_total + abs(interest), assets) if profit_total is not None else None
        x4 = safe_div(equity, liabilities)
        x5 = safe_div(rev, assets)
        if all(v is not None for v in [x1, x2, x3, x4, x5]):
            zscore = 1.2 * x1 + 1.4 * x2 + 3.3 * x3 + 0.6 * x4 + 1.0 * x5
            set_value("Altman Z-score", col, zscore)
            set_value("Z-score判定", col, "安全区" if zscore > 2.99 else ("灰色区" if zscore >= 1.81 else "危险区"))
    return pd.DataFrame(result)


# ======================== 销量数据 ========================

def collect_sales_data() -> Optional[Path]:
    logger.info("模块: 中国汽车行业多维销量数据")
    sheets: dict[str, pd.DataFrame] = {}
    calls: list[tuple[str, Callable[..., pd.DataFrame], dict[str, Any]]] = []
    for indicator, sheet_name in [("销量", "整体市场_销量"), ("产量", "整体市场_产量")]:
        calls.append((sheet_name, ak.car_market_total_cpca, {"symbol": "狭义乘用车", "indicator": indicator}))
    for symbol in ["整体市场", "轿车", "SUV", "MPV"]:
        calls.append((f"燃料类型_{symbol}", ak.car_market_fuel_cpca, {"symbol": symbol}))
    for symbol in ["轿车", "SUV", "MPV"]:
        calls.append((f"细分市场_{symbol}", ak.car_market_segment_cpca, {"symbol": symbol}))
    calls.extend([
        ("厂商月度排行", ak.car_market_man_rank_cpca, {}),
        ("国别品牌销量", ak.car_market_country_cpca, {}),
        ("盖世品牌排行", ak.car_sale_rank_gasgoo, {}),
    ])
    for sheet_name, func, kwargs in calls:
        try:
            df = akshare_r(func, cache_namespace="sales", **kwargs)
            if df is not None and not df.empty:
                if sheet_name == "国别品牌销量" and "自主" in df.columns:
                    total_cols = [c for c in df.columns if c != "月份"]
                    df = df.copy()
                    df["自主占比(%)"] = df.apply(lambda row: round(row["自主"] / sum(row[c] for c in total_cols) * 100, 1), axis=1)
                sheets[sheet_name] = df
        except Exception as exc:
            logger.warning("销量接口失败 %s: %s", sheet_name, exc)
    if not sheets:
        return None
    path = DATA_DIR / "中国汽车行业多维销量数据库.xlsx"
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        for name, df in sheets.items():
            write_dataframe_sheet(df, name, writer)
    logger.info("销量数据: %s（%d Sheets）", path, len(sheets))
    return path


# ======================== 原季度口径输出 ========================

def write_statement_sheet(df: pd.DataFrame, sheet_name: str, writer: pd.ExcelWriter) -> None:
    if df is None or df.empty:
        return
    df.to_excel(writer, sheet_name=sheet_name[:31])
    ws = writer.sheets[sheet_name[:31]]
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(bold=True, size=10, color="FFFFFF")
    section_fill = PatternFill(start_color="D9E2F3", end_color="D9E2F3", fill_type="solid")
    thin = Side(style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for cell in ws[1]:
        cell.fill, cell.font, cell.border = header_fill, header_font, border
    for row in range(2, ws.max_row + 1):
        label = str(ws.cell(row=row, column=1).value or "")
        for col in range(1, ws.max_column + 1):
            cell = ws.cell(row=row, column=col)
            cell.border = border
            if col == 1:
                cell.alignment = Alignment(horizontal="left")
                if label.startswith(("一、", "二、", "三、", "四、", "五、", "六、", "七、")):
                    cell.fill, cell.font = section_fill, Font(bold=True, size=9, color="1F3864")
                else:
                    cell.font = Font(size=9)
            elif isinstance(cell.value, (int, float)):
                if label in EXCLUDE_FROM_YUAN:
                    cell.number_format = "0.0000"
                elif "(%)" in label:
                    cell.number_format = '0.00"%"'
                elif any(k in label for k in ["比率", "周转率", "现金流/"]):
                    cell.number_format = "0.00"
                elif abs(cell.value) >= 1:
                    cell.number_format = "#,##0"
                else:
                    cell.number_format = "0.0000"
    ws.column_dimensions["A"].width = 50
    for col in range(2, ws.max_column + 1):
        ws.column_dimensions[get_column_letter(col)].width = 16
    ws.freeze_panes = "B2"


def process_company(symbol: str, name: str) -> Optional[tuple[Path, list[str]]]:
    cf_items, bs_items, is_items = fetch_and_pivot(symbol, name)
    if not cf_items and not bs_items and not is_items:
        logger.warning("  %s 无数据", name)
        return None
    df_cf = items_to_df(cf_items, CF_ORDER)
    df_bs = items_to_df(bs_items, BS_ORDER)
    df_is = items_to_df(is_items, IS_ORDER)
    df_derived = calc_derived_metrics(df_bs, df_is, df_cf)
    issues: list[str] = []
    for col in [c for c in df_bs.columns if "年报" in str(c)]:
        assets = get_val(df_bs, "资产合计", col) or get_val(df_bs, "*资产合计", col)
        liabilities = get_val(df_bs, "负债合计", col) or get_val(df_bs, "*负债合计", col)
        equity = get_val(df_bs, "所有者权益（或股东权益）合计", col) or get_val(df_bs, "*所有者权益（或股东权益）合计", col)
        if assets and liabilities is not None and equity is not None and abs(assets - liabilities - equity) / assets > 0.01:
            issues.append(f"[{col}] 资产-负债-权益差={abs(assets - liabilities - equity) / 1e8:.1f}亿")
    output_path = DATA_DIR / f"{symbol}_{name}_财务数据.xlsx"
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        write_statement_sheet(df_bs, "资产负债表", writer)
        write_statement_sheet(df_is, "利润表", writer)
        write_statement_sheet(df_cf, "现金流量表", writer)
        write_statement_sheet(df_derived, "财务分析指标", writer)
        quality = pd.DataFrame({"校验问题": issues}) if issues else pd.DataFrame({"校验结果": ["通过"]})
        write_dataframe_sheet(quality, "数据质量校验", writer)
    return output_path, issues


def generate_comparison(results: list[tuple[str, str, str, Path]]) -> None:
    rows: list[dict[str, Any]] = []
    for symbol, name, note, path in results:
        with pd.ExcelFile(path) as xl:
            if "利润表" not in xl.sheet_names:
                continue
            df_is = pd.read_excel(xl, "利润表", index_col=0)
            annual_cols = [c for c in df_is.columns if "年报" in str(c)]
            if not annual_cols:
                continue
            latest = annual_cols[-1]
            row: dict[str, Any] = {"代码": symbol, "公司": name, "分类": note, "最新年报": latest}
            for item in ["营业收入", "净利润", "归属于母公司所有者的净利润", "营业利润", "利润总额", "基本每股收益", "稀释每股收益", "营业成本", "销售费用", "管理费用", "研发费用", "财务费用"]:
                if item in df_is.index and pd.notna(df_is.loc[item, latest]):
                    row[item] = df_is.loc[item, latest]
            if "财务分析指标" in xl.sheet_names:
                df_metrics = pd.read_excel(xl, "财务分析指标", index_col=0)
                for metric in ["毛利率(%)", "净利率(%)", "ROE(%)", "资产负债率(%)", "经营现金流/净利润", "Altman Z-score"]:
                    if metric in df_metrics.index and latest in df_metrics.columns and pd.notna(df_metrics.loc[metric, latest]):
                        row[metric] = df_metrics.loc[metric, latest]
            rows.append(row)
    if rows:
        df = pd.DataFrame(rows)
        if "营业收入" in df.columns:
            df = df.sort_values("营业收入", ascending=False)
        path = DATA_DIR / "8家车企综合对比.xlsx"
        with pd.ExcelWriter(path, engine="openpyxl") as writer:
            write_dataframe_sheet(df, "综合对比", writer)
        logger.info("原季度口径综合对比: %s", path)


def run_legacy_collection() -> None:
    logger.info("原季度口径：8家A股车企三大报表")
    results: list[tuple[str, str, str, Path]] = []
    all_issues: dict[str, list[str]] = {}
    for symbol, name, note in LEGACY_COMPANIES:
        result = process_company(symbol, name)
        if result:
            path, issues = result
            results.append((symbol, name, note, path))
            all_issues[name] = issues
    generate_comparison(results)
    for name, issues in all_issues.items():
        logger.info("  %s: %s", name, "通过" if not issues else f"{len(issues)}项校验问题")


# ======================== 主流程 ========================

def main(argv: Optional[list[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="FIDAC 财务与销量数据采集")
    parser.add_argument("--mode", choices=["semiannual", "quarterly", "all"], default="semiannual", help="默认按采购清单采集半年度数据")
    parser.add_argument("--with-sales", action="store_true", help="同时采集汽车行业销量数据")
    parser.add_argument("--companies", nargs="*", default=None, help="仅采集指定公司名称，例如：--companies 赛力斯 长安汽车")
    args = parser.parse_args(argv)

    if args.mode in ("semiannual", "all"):
        run_procurement_collection(args.companies)
    if args.mode in ("quarterly", "all"):
        if args.companies:
            logger.warning("--companies 仅用于采购清单口径，原季度口径仍采集8家公司")
        run_legacy_collection()
    if args.with_sales:
        collect_sales_data()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
