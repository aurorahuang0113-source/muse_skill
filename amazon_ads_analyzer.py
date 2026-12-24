#!/usr/bin/env python3
"""
Amazon Ads Analyzer (亚马逊广告分析器)
=====================================
Supports multi-marketplace data review (default: AMAZON_DE / EUR),
dual-track ACOS (Promoted vs Total/Halo), halo whitelist protection,
configurable thresholds via AnalyzerConfig / JSON, damped bid adjustments,
zero-order stepped decay, and placement Bid+ recommendations.
"""

from __future__ import annotations

import argparse
import io
import json
import math
import re
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


@dataclass
class AnalyzerConfig:
    # 站点与目标 ACOS
    marketplace: str = "AMAZON_DE"
    currency: str = "EUR"
    base_target_acos: float = 0.25
    asin_target_acos_overrides: Dict[str, float] = field(default_factory=dict)
    enable_dynamic_acos_by_aov: bool = True
    dynamic_acos_min: float = 0.20
    dynamic_acos_max: float = 0.30

    # 调价与阻尼
    damping_alpha: float = 0.50
    placement_beta: float = 0.40
    bid_clamp_min: float = 0.75
    bid_clamp_max: float = 1.20
    bid_floor: float = 0.15
    bid_ceiling: float = 5.00
    zero_order_decay_base: float = 0.15
    zero_order_decay_max: float = 0.25
    zero_order_spend_ref: float = 10.0

    # 精准否定
    neg_exact_min_spend: float = 10.0
    neg_exact_min_clicks: int = 18
    neg_exact_logic: str = "OR"

    # 词组否定
    neg_phrase_min_spend: float = 8.0
    neg_phrase_min_clicks: int = 0
    neg_phrase_protect_halo_or_prom: bool = True

    # 精准投放机会
    harvest_min_prom_orders: int = 2
    harvest_require_not_existing_exact: bool = False
    harvest_start_bid_mode: str = "max_cpc_ratio"  # max_cpc_ratio | avg_bid | fixed
    harvest_max_cpc_ratio: float = 0.85
    harvest_fixed_bid: float = 0.60

    # 广告位 Bid+
    placement_min_clicks: int = 5
    placement_min_spend: float = 3.0
    placement_bid_plus_max: float = 2.00
    placement_zero_order_overspend: float = 10.0

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> "AnalyzerConfig":
        valid_fields = {f.name for f in cls.__dataclass_fields__.values()}
        filtered = {k: v for k, v in data.items() if k in valid_fields}
        return cls(**filtered)

    @classmethod
    def from_json(cls, path: Union[str, Path]) -> "AnalyzerConfig":
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        return cls.from_dict(data)

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)


CONFIG_DESCRIPTIONS: Dict[str, Tuple[str, str]] = {
    "marketplace": ("站点与目标 ACOS", "过滤目标站点（如 AMAZON_DE）"),
    "currency": ("站点与目标 ACOS", "过滤目标币种（如 EUR）"),
    "base_target_acos": ("站点与目标 ACOS", "全局基准目标 ACOS"),
    "asin_target_acos_overrides": ("站点与目标 ACOS", "按 ASIN 覆盖目标 ACOS"),
    "enable_dynamic_acos_by_aov": ("站点与目标 ACOS", "是否按客单价动态微调目标 ACOS"),
    "dynamic_acos_min": ("站点与目标 ACOS", "动态目标 ACOS 下限"),
    "dynamic_acos_max": ("站点与目标 ACOS", "动态目标 ACOS 上限"),
    "damping_alpha": ("调价与阻尼", "关键词/投放竞价阻尼系数 α"),
    "placement_beta": ("调价与阻尼", "广告位 Bid+ 阻尼系数 β"),
    "bid_clamp_min": ("调价与阻尼", "单次调价倍率下限（如 0.75 即 -25%）"),
    "bid_clamp_max": ("调价与阻尼", "单次调价倍率上限（如 1.20 即 +20%）"),
    "bid_floor": ("调价与阻尼", "出价地板"),
    "bid_ceiling": ("调价与阻尼", "出价天花板"),
    "zero_order_decay_base": ("调价与阻尼", "零单基础衰减比例"),
    "zero_order_decay_max": ("调价与阻尼", "零单最大衰减比例"),
    "zero_order_spend_ref": ("调价与阻尼", "零单阶梯衰减参考花费"),
    "neg_exact_min_spend": ("精准否定", "触发精准否定的最小花费"),
    "neg_exact_min_clicks": ("精准否定", "触发精准否定的最小点击"),
    "neg_exact_logic": ("精准否定", "花费与点击的组合逻辑（OR / AND）"),
    "neg_phrase_min_spend": ("词组否定", "跨行聚合零单候选的最小花费"),
    "neg_phrase_min_clicks": ("词组否定", "跨行聚合零单候选的最小点击"),
    "neg_phrase_protect_halo_or_prom": ("词组否定", "全表有本品或光环成交时是否自动标为暂缓/保护"),
    "harvest_min_prom_orders": ("精准投放机会", "非精准组升精准的最小本品订单数"),
    "harvest_require_not_existing_exact": ("精准投放机会", "是否自动过滤已有同 ASIN 精准词的项"),
    "harvest_start_bid_mode": ("精准投放机会", "起投价模式（max_cpc_ratio / avg_bid / fixed）"),
    "harvest_max_cpc_ratio": ("精准投放机会", "max_cpc_ratio 模式下的 Max CPC 系数"),
    "harvest_fixed_bid": ("精准投放机会", "fixed 模式下的固定起投价"),
    "placement_min_clicks": ("广告位 Bid+", "进入广告位 Bid+ 建议表的最小点击门槛"),
    "placement_min_spend": ("广告位 Bid+", "进入广告位 Bid+ 建议表的最小花费门槛"),
    "placement_bid_plus_max": ("广告位 Bid+", "最大建议溢价倍率上限（2.00 = 200%）"),
    "placement_zero_order_overspend": ("广告位 Bid+", "广告位零单超量下调阈值"),
}


def clean_id(val: Any) -> str:
    """Clean Amazon CSV IDs wrapped like `="B0FRG1ZHPT"` or `="12345"`."""
    if pd.isna(val):
        return ""
    s = str(val).strip()
    if s.startswith('="') and s.endswith('"'):
        s = s[2:-1]
    elif s.startswith("='") and s.endswith("'"):
        s = s[2:-1]
    s = s.strip().strip('"').strip("'")
    if s.lower() in {"nan", "none", "null", "--"}:
        return ""
    return s


def parse_numeric(val: Any) -> float:
    """Parse numeric values from messy CSV cells (currency symbols, %, --, commas)."""
    if pd.isna(val):
        return 0.0
    if isinstance(val, (int, float)):
        return 0.0 if math.isnan(float(val)) else float(val)
    s = str(val).strip()
    if not s or s in {"--", "-", "N/A", "n/a", "nan", "None"}:
        return 0.0
    # Strip currency symbols and spaces
    s = re.sub(r"[€$£¥\sA-Za-z%]", "", s)
    if not s:
        return 0.0
    # Handle European decimal format if single comma with <=2 digits after and no dot
    if "," in s and "." not in s:
        parts = s.split(",")
        if len(parts) == 2 and len(parts[1]) <= 2:
            s = s.replace(",", ".")
        else:
            s = s.replace(",", "")
    else:
        s = s.replace(",", "")
    try:
        return float(s)
    except ValueError:
        return 0.0


def clip(val: float, low: float, high: float) -> float:
    return max(low, min(high, val))


def read_csv_flexible(source: Union[str, Path, bytes, io.BytesIO]) -> pd.DataFrame:
    """Read CSV with automatic encoding fallback."""
    if isinstance(source, (str, Path)):
        raw = Path(source).read_bytes()
    elif isinstance(source, io.BytesIO):
        raw = source.getvalue()
    else:
        raw = source

    last_err: Optional[Exception] = None
    for enc in ("utf-8-sig", "utf-8", "gb18030", "gbk", "latin1"):
        try:
            df = pd.read_csv(io.BytesIO(raw), encoding=enc, dtype=str)
            df.columns = [str(c).strip() for c in df.columns]
            return df
        except Exception as exc:
            last_err = exc
    raise ValueError(f"Unable to decode CSV file: {last_err}")


def pick_col(df: pd.DataFrame, candidates: List[str], required: bool = False) -> Optional[str]:
    """Find the first matching column name from candidates (exact, then case-insensitive/partial)."""
    cols = list(df.columns)
    for cand in candidates:
        if cand in cols:
            return cand
    lower_map = {c.lower(): c for c in cols}
    for cand in candidates:
        if cand.lower() in lower_map:
            return lower_map[cand.lower()]
    if required:
        raise KeyError(f"Missing required column. Tried {candidates}, found {cols}")
    return None


def filter_marketplace_currency(df: pd.DataFrame, config: AnalyzerConfig) -> pd.DataFrame:
    """Filter DataFrame by marketplace and currency if those columns exist."""
    out = df.copy()
    mkt_col = pick_col(
        out,
        ["转化的商品市场", "市场", "站点", "Marketplace", "Country", "marketplace"],
    )
    if mkt_col and config.marketplace:
        mask = out[mkt_col].astype(str).str.strip().str.upper() == config.marketplace.upper()
        # Only apply if at least some rows or column is populated
        if out[mkt_col].notna().any():
            out = out[mask]

    cur_col = pick_col(out, ["货币", "币种", "Currency", "currency"])
    if cur_col and config.currency:
        if out[cur_col].notna().any():
            mask = out[cur_col].astype(str).str.strip().str.upper() == config.currency.upper()
            out = out[mask]
    return out.reset_index(drop=True)


def is_exact_match(match_type: str) -> bool:
    s = str(match_type).strip().upper()
    return s in {"EXACT", "精准", "精准匹配", "EXACT_MATCH"}


def format_acos(val: Optional[float]) -> Optional[float]:
    if val is None or (isinstance(val, float) and (math.isnan(val) or math.isinf(val))):
        return None
    return round(val, 4)


def _df_to_records(df: pd.DataFrame) -> List[Dict[str, Any]]:
    """Convert DataFrame to JSON-safe list of dicts (None for NaN)."""
    if df.empty:
        return []
    clean = df.where(pd.notnull(df), None)
    records = clean.to_dict(orient="records")
    for row in records:
        for k, v in list(row.items()):
            if isinstance(v, float) and (math.isnan(v) or math.isinf(v)):
                row[k] = None
    return records


class AmazonAdsAnalyzer:
    """Core analyzer engine implementing the dual-track ACOS & damped bidding workflow."""

    def __init__(self, config: Optional[AnalyzerConfig] = None):
        self.config = config or AnalyzerConfig()

    def analyze(
        self,
        template_source: Union[str, Path, bytes, io.BytesIO],
        placement_source: Union[str, Path, bytes, io.BytesIO],
        converted_source: Union[str, Path, bytes, io.BytesIO],
    ) -> Dict[str, Any]:
        raw_tpl = read_csv_flexible(template_source)
        raw_plc = read_csv_flexible(placement_source)
        raw_cvt = read_csv_flexible(converted_source)

        tpl = filter_marketplace_currency(raw_tpl, self.config)
        plc = filter_marketplace_currency(raw_plc, self.config)
        cvt = filter_marketplace_currency(raw_cvt, self.config)

        asin_aov_map, campaign_halo_asins = self._process_converted(cvt)
        tpl_norm = self._normalize_template(tpl)
        plc_norm = self._normalize_placement(plc)

        sheet_0 = self._build_config_sheet()
        sheet_1 = self._build_exact_negatives(tpl_norm)
        sheet_2 = self._build_phrase_negatives(tpl_norm)
        sheet_3 = self._build_harvest_opportunities(tpl_norm, asin_aov_map)
        sheet_4 = self._build_bid_adjustments(tpl_norm, asin_aov_map, campaign_halo_asins)
        sheet_5 = self._build_placement_summary(plc_norm)
        sheet_6 = self._build_placement_bid_plus(plc_norm)

        sheets = {
            "0_参数配置": sheet_0,
            "1_精准否定": sheet_1,
            "2_词组否定复核": sheet_2,
            "3_精准投放机会": sheet_3,
            "4_竞价调整建议": sheet_4,
            "5_广告位汇总": sheet_5,
            "6_广告位BidPlus建议": sheet_6,
        }

        summary = self._build_summary(tpl_norm, plc_norm, sheets)
        return {
            "summary": summary,
            "sheets": sheets,
            "sheets_json": {name: _df_to_records(df) for name, df in sheets.items()},
            "config": self.config.to_dict(),
        }

    def _process_converted(
        self, cvt: pd.DataFrame
    ) -> Tuple[Dict[str, float], Dict[str, str]]:
        """Extract ASIN AOV map and campaign-level halo converted ASINs."""
        if cvt.empty:
            return {}, {}

        camp_col = pick_col(cvt, ["广告活动编号", "Campaign Id", "campaign_id"])
        asin_col = pick_col(cvt, ["达成转化的商品的编号", "转化ASIN", "Converted ASIN", "ASIN"])
        prom_orders_col = pick_col(cvt, ["购买量", "推广购买量", "Purchases", "Orders"])
        prom_sales_col = pick_col(cvt, ["销售额", "推广销售额", "Sales"])
        halo_orders_col = pick_col(cvt, ["购买量（光环）", "光环购买量", "Halo Purchases"])
        halo_sales_col = pick_col(cvt, ["销售额（光环）", "光环销售额", "Halo Sales"])

        asin_aov_map: Dict[str, float] = {}
        campaign_halo_asins: Dict[str, str] = {}

        if asin_col:
            work = cvt.copy()
            work["_asin"] = work[asin_col].map(clean_id)
            work["_prom_orders"] = work[prom_orders_col].map(parse_numeric) if prom_orders_col else 0.0
            work["_prom_sales"] = work[prom_sales_col].map(parse_numeric) if prom_sales_col else 0.0
            work["_halo_orders"] = work[halo_orders_col].map(parse_numeric) if halo_orders_col else 0.0
            work["_halo_sales"] = work[halo_sales_col].map(parse_numeric) if halo_sales_col else 0.0

            grouped = work[work["_asin"] != ""].groupby("_asin", as_index=False)[
                ["_prom_orders", "_prom_sales", "_halo_orders", "_halo_sales"]
            ].sum()
            for _, row in grouped.iterrows():
                orders = row["_prom_orders"] if row["_prom_orders"] > 0 else row["_halo_orders"]
                sales = row["_prom_sales"] if row["_prom_orders"] > 0 else row["_halo_sales"]
                if orders > 0 and sales > 0:
                    asin_aov_map[row["_asin"]] = sales / orders

            if camp_col:
                work["_camp"] = work[camp_col].map(clean_id)
                halo_rows = work[
                    (work["_camp"] != "")
                    & (work["_asin"] != "")
                    & ((work["_halo_orders"] > 0) | (work["_halo_sales"] > 0))
                ]
                for camp_id, grp in halo_rows.groupby("_camp"):
                    asins = sorted(set(grp["_asin"].tolist()))
                    campaign_halo_asins[camp_id] = ", ".join(asins)

        return asin_aov_map, campaign_halo_asins

    def _get_target_acos(self, asin: str, asin_aov_map: Dict[str, float]) -> float:
        if asin and asin in self.config.asin_target_acos_overrides:
            return float(self.config.asin_target_acos_overrides[asin])

        base = float(self.config.base_target_acos)
        if not self.config.enable_dynamic_acos_by_aov or not asin_aov_map or asin not in asin_aov_map:
            return base

        aovs = sorted(asin_aov_map.values())
        median_aov = aovs[len(aovs) // 2]
        if median_aov <= 0:
            return base

        asin_aov = asin_aov_map[asin]
        # Smooth AOV adjustment: +/- 25% sensitivity around median AOV, clamped to [min, max]
        adjusted = base * (1.0 + 0.25 * (asin_aov / median_aov - 1.0))
        return round(clip(adjusted, self.config.dynamic_acos_min, self.config.dynamic_acos_max), 4)

    def _normalize_template(self, df: pd.DataFrame) -> pd.DataFrame:
        if df.empty:
            return pd.DataFrame(
                columns=[
                    "asin", "campaign_id", "campaign_name", "ad_group", "match_type",
                    "search_term", "impressions", "clicks", "spend", "current_bid",
                    "prom_orders", "prom_sales", "halo_orders", "halo_sales",
                    "total_orders", "total_sales", "prom_acos", "total_acos",
                    "halo_protect_flag",
                ]
            )

        asin_col = pick_col(df, ["推广的商品编号", "推广商品编号", "Advertised ASIN", "ASIN"])
        camp_id_col = pick_col(df, ["广告活动编号", "Campaign Id", "campaign_id"])
        camp_name_col = pick_col(df, ["广告活动名称", "Campaign Name", "campaign_name"])
        grp_col = pick_col(df, ["广告组名称", "Ad Group Name", "ad_group"])
        match_col = pick_col(
            df,
            ["投放匹配类型-Targeting match type", "投放匹配类型", "匹配类型", "Targeting match type", "Match Type"],
        )
        term_col = pick_col(df, ["搜索词", "客户搜索词", "Customer Search Term", "Search Term", "Targeting"])
        imp_col = pick_col(df, ["展示量", "Impressions"])
        clk_col = pick_col(df, ["点击量", "Clicks"])
        spend_col = pick_col(df, ["总成本", "花费", "Spend", "Cost"])
        bid_col = pick_col(df, ["目标竞价", "竞价", "Bid", "Target Bid"])

        prom_ord_col = pick_col(df, ["推广商品购买量", "推广归因购买量", "推广的商品购买量", "7天内推广商品购买量", "购买量（推广）"])
        prom_sales_col = pick_col(df, ["推广商品销售额", "推广归因销售额", "推广的商品销售额", "7天内推广商品销售额", "销售额（推广）"])
        halo_ord_col = pick_col(df, ["光环商品购买量", "光环归因购买量", "购买量（光环）", "光环购买量"])
        halo_sales_col = pick_col(df, ["光环商品销售额", "光环归因销售额", "销售额（光环）", "光环销售额"])
        tot_ord_col = pick_col(df, ["总购买量", "购买量", "Orders", "Purchases"])
        tot_sales_col = pick_col(df, ["总销售额", "销售额", "Sales"])

        out = pd.DataFrame()
        out["asin"] = df[asin_col].map(clean_id) if asin_col else ""
        out["campaign_id"] = df[camp_id_col].map(clean_id) if camp_id_col else ""
        out["campaign_name"] = df[camp_name_col].fillna("").astype(str).str.strip() if camp_name_col else ""
        out["ad_group"] = df[grp_col].fillna("").astype(str).str.strip() if grp_col else ""
        out["match_type"] = df[match_col].fillna("").astype(str).str.strip() if match_col else ""
        out["search_term"] = df[term_col].fillna("").astype(str).str.strip() if term_col else ""
        out["impressions"] = df[imp_col].map(parse_numeric).astype(int) if imp_col else 0
        out["clicks"] = df[clk_col].map(parse_numeric).astype(int) if clk_col else 0
        out["spend"] = df[spend_col].map(parse_numeric) if spend_col else 0.0
        out["current_bid"] = df[bid_col].map(parse_numeric) if bid_col else 0.0

        prom_ord = df[prom_ord_col].map(parse_numeric) if prom_ord_col else pd.Series(0.0, index=df.index)
        prom_sales = df[prom_sales_col].map(parse_numeric) if prom_sales_col else pd.Series(0.0, index=df.index)

        if halo_ord_col:
            halo_ord = df[halo_ord_col].map(parse_numeric)
        elif tot_ord_col:
            halo_ord = (df[tot_ord_col].map(parse_numeric) - prom_ord).clip(lower=0.0)
        else:
            halo_ord = pd.Series(0.0, index=df.index)

        if halo_sales_col:
            halo_sales = df[halo_sales_col].map(parse_numeric)
        elif tot_sales_col:
            halo_sales = (df[tot_sales_col].map(parse_numeric) - prom_sales).clip(lower=0.0)
        else:
            halo_sales = pd.Series(0.0, index=df.index)

        out["prom_orders"] = prom_ord
        out["prom_sales"] = prom_sales
        out["halo_orders"] = halo_ord
        out["halo_sales"] = halo_sales
        out["total_orders"] = out["prom_orders"] + out["halo_orders"]
        out["total_sales"] = out["prom_sales"] + out["halo_sales"]

        out["prom_acos"] = [
            format_acos(s / ps) if ps > 0 else None
            for s, ps in zip(out["spend"], out["prom_sales"])
        ]
        out["total_acos"] = [
            format_acos(s / ts) if ts > 0 else None
            for s, ts in zip(out["spend"], out["total_sales"])
        ]

        # Cross-group halo / promoted whitelist protection by search_term
        term_stats = out.groupby("search_term", as_index=False)[["prom_orders", "halo_orders"]].sum()
        protected_terms = set(
            term_stats[(term_stats["prom_orders"] > 0) | (term_stats["halo_orders"] > 0)]["search_term"]
        )
        out["halo_protect_flag"] = [
            (ho > 0) or (term in protected_terms)
            for ho, term in zip(out["halo_orders"], out["search_term"])
        ]
        return out

    def _normalize_placement(self, df: pd.DataFrame) -> pd.DataFrame:
        if df.empty:
            return pd.DataFrame(
                columns=[
                    "campaign_id", "campaign_name", "placement_class", "placement_name",
                    "impressions", "clicks", "spend", "prom_orders", "prom_sales",
                    "halo_orders", "halo_sales", "total_orders", "total_sales",
                ]
            )

        camp_id_col = pick_col(df, ["广告活动编号", "Campaign Id", "campaign_id"])
        camp_name_col = pick_col(df, ["广告活动名称", "Campaign Name", "campaign_name"])
        plc_class_col = pick_col(df, ["广告位分类", "Placement Classification", "Placement"])
        plc_name_col = pick_col(df, ["广告位名称", "Placement Name"])
        imp_col = pick_col(df, ["展示量", "Impressions"])
        clk_col = pick_col(df, ["点击量", "Clicks"])
        spend_col = pick_col(df, ["总成本", "花费", "Spend", "Cost"])

        prom_ord_col = pick_col(df, ["推广商品购买量", "推广购买量", "购买量（推广）"])
        prom_sales_col = pick_col(df, ["推广商品销售额", "推广销售额", "销售额（推广）"])
        halo_ord_col = pick_col(df, ["光环商品购买量", "光环购买量", "购买量（光环）"])
        halo_sales_col = pick_col(df, ["光环商品销售额", "光环销售额", "销售额（光环）"])
        tot_ord_col = pick_col(df, ["购买量", "总购买量", "Orders", "Purchases"])
        tot_sales_col = pick_col(df, ["销售额", "总销售额", "Sales"])

        out = pd.DataFrame()
        out["campaign_id"] = df[camp_id_col].map(clean_id) if camp_id_col else ""
        out["campaign_name"] = df[camp_name_col].fillna("").astype(str).str.strip() if camp_name_col else ""
        plc_class = df[plc_class_col].fillna("").astype(str).str.strip() if plc_class_col else pd.Series("", index=df.index)
        out["placement_class"] = plc_class

        if plc_name_col:
            plc_name = df[plc_name_col].fillna("").astype(str).str.strip()
            out["placement_name"] = [n if n else c for n, c in zip(plc_name, plc_class)]
        else:
            out["placement_name"] = plc_class

        out["impressions"] = df[imp_col].map(parse_numeric).astype(int) if imp_col else 0
        out["clicks"] = df[clk_col].map(parse_numeric).astype(int) if clk_col else 0
        out["spend"] = df[spend_col].map(parse_numeric) if spend_col else 0.0

        tot_ord = df[tot_ord_col].map(parse_numeric) if tot_ord_col else pd.Series(0.0, index=df.index)
        tot_sales = df[tot_sales_col].map(parse_numeric) if tot_sales_col else pd.Series(0.0, index=df.index)
        prom_ord = df[prom_ord_col].map(parse_numeric) if prom_ord_col else tot_ord
        prom_sales = df[prom_sales_col].map(parse_numeric) if prom_sales_col else tot_sales

        if halo_ord_col:
            halo_ord = df[halo_ord_col].map(parse_numeric)
        else:
            halo_ord = (tot_ord - prom_ord).clip(lower=0.0)

        if halo_sales_col:
            halo_sales = df[halo_sales_col].map(parse_numeric)
        else:
            halo_sales = (tot_sales - prom_sales).clip(lower=0.0)

        out["prom_orders"] = prom_ord
        out["prom_sales"] = prom_sales
        out["halo_orders"] = halo_ord
        out["halo_sales"] = halo_sales
        out["total_orders"] = out["prom_orders"] + out["halo_orders"]
        out["total_sales"] = out["prom_sales"] + out["halo_sales"]
        return out

    def _build_config_sheet(self) -> pd.DataFrame:
        rows = []
        for key, val in self.config.to_dict().items():
            grp, desc = CONFIG_DESCRIPTIONS.get(key, ("其他", ""))
            val_str = json.dumps(val, ensure_ascii=False) if isinstance(val, (dict, list)) else val
            rows.append({"参数分组": grp, "参数名": key, "当前生效值": val_str, "说明": desc})
        return pd.DataFrame(rows)

    def _build_exact_negatives(self, tpl: pd.DataFrame) -> pd.DataFrame:
        if tpl.empty:
            return pd.DataFrame()
        non_exact = ~tpl["match_type"].map(is_exact_match)
        zero_prom = tpl["prom_orders"] == 0
        spend_hit = tpl["spend"] >= self.config.neg_exact_min_spend
        click_hit = tpl["clicks"] >= self.config.neg_exact_min_clicks
        if self.config.neg_exact_logic.upper() == "AND":
            cond = spend_hit & click_hit
        else:
            cond = spend_hit | click_hit

        sub = tpl[non_exact & zero_prom & cond].copy()
        if sub.empty:
            return pd.DataFrame(columns=[
                "广告活动编号", "广告活动名称", "广告组名称", "推广的商品编号",
                "投放匹配类型", "搜索词", "展示量", "点击量", "总成本",
                "光环购买量", "光环销售额", "halo_protect_flag", "建议动作"
            ])

        sub["建议动作"] = sub["halo_protect_flag"].map(
            lambda f: "暂缓（光环/跨组白名单保护）" if f else "建议精准否定"
        )
        res = sub[[
            "campaign_id", "campaign_name", "ad_group", "asin", "match_type",
            "search_term", "impressions", "clicks", "spend", "halo_orders",
            "halo_sales", "halo_protect_flag", "建议动作"
        ]].rename(columns={
            "campaign_id": "广告活动编号",
            "campaign_name": "广告活动名称",
            "ad_group": "广告组名称",
            "asin": "推广的商品编号",
            "match_type": "投放匹配类型",
            "search_term": "搜索词",
            "impressions": "展示量",
            "clicks": "点击量",
            "spend": "总成本",
            "halo_orders": "光环购买量",
            "halo_sales": "光环销售额",
        })
        return res.sort_values(by="总成本", ascending=False).reset_index(drop=True)

    def _build_phrase_negatives(self, tpl: pd.DataFrame) -> pd.DataFrame:
        if tpl.empty:
            return pd.DataFrame()
        # Full-table stats per search term
        full_agg = tpl.groupby("search_term", as_index=False).agg(
            全表本品订单=("prom_orders", "sum"),
            全表光环订单=("halo_orders", "sum"),
            全表总花费=("spend", "sum"),
        )
        zero_prom = tpl[tpl["prom_orders"] == 0]
        if zero_prom.empty:
            return pd.DataFrame()

        z_agg = zero_prom.groupby("search_term", as_index=False).agg(
            零单行展示量=("impressions", "sum"),
            零单行点击量=("clicks", "sum"),
            零单行总成本=("spend", "sum"),
            涉及广告组数=("ad_group", "nunique"),
        )
        merged = z_agg.merge(full_agg, on="search_term", how="left")
        filtered = merged[
            (merged["零单行总成本"] >= self.config.neg_phrase_min_spend)
            & (merged["零单行点击量"] >= self.config.neg_phrase_min_clicks)
        ].copy()
        if filtered.empty:
            return pd.DataFrame()

        def classify(row: pd.Series) -> str:
            has_conv = (row["全表本品订单"] > 0) or (row["全表光环订单"] > 0)
            if self.config.neg_phrase_protect_halo_or_prom and has_conv:
                return "暂缓/保护"
            return "建议词组否"

        filtered["复核结论"] = filtered.apply(classify, axis=1)
        filtered = filtered.rename(columns={"search_term": "搜索词"})
        return filtered.sort_values(by="零单行总成本", ascending=False).reset_index(drop=True)

    def _build_harvest_opportunities(
        self, tpl: pd.DataFrame, asin_aov_map: Dict[str, float]
    ) -> pd.DataFrame:
        if tpl.empty:
            return pd.DataFrame()

        exact_pairs = set(
            zip(
                tpl[tpl["match_type"].map(is_exact_match)]["asin"],
                tpl[tpl["match_type"].map(is_exact_match)]["search_term"].str.lower(),
            )
        )

        non_exact = tpl[~tpl["match_type"].map(is_exact_match)].copy()
        if non_exact.empty:
            return pd.DataFrame()

        rows = []
        for _, row in non_exact.iterrows():
            target_acos = self._get_target_acos(row["asin"], asin_aov_map)
            prom_acos = row["prom_acos"]
            if row["prom_orders"] >= self.config.harvest_min_prom_orders and prom_acos is not None and prom_acos <= target_acos:
                has_exact = (row["asin"], row["search_term"].lower()) in exact_pairs
                if self.config.harvest_require_not_existing_exact and has_exact:
                    continue

                max_cpc = (row["prom_sales"] / row["clicks"] * target_acos) if row["clicks"] > 0 else 0.0
                mode = self.config.harvest_start_bid_mode
                if mode == "avg_bid":
                    raw_bid = row["current_bid"] if row["current_bid"] > 0 else (row["spend"] / max(row["clicks"], 1))
                elif mode == "fixed":
                    raw_bid = self.config.harvest_fixed_bid
                else:
                    raw_bid = max_cpc * self.config.harvest_max_cpc_ratio

                start_bid = round(clip(raw_bid, self.config.bid_floor, self.config.bid_ceiling), 2)
                rows.append({
                    "广告活动编号": row["campaign_id"],
                    "广告活动名称": row["campaign_name"],
                    "广告组名称": row["ad_group"],
                    "推广的商品编号": row["asin"],
                    "原匹配类型": row["match_type"],
                    "搜索词": row["search_term"],
                    "点击量": int(row["clicks"]),
                    "总成本": round(row["spend"], 2),
                    "本品购买量": int(row["prom_orders"]),
                    "本品销售额": round(row["prom_sales"], 2),
                    "本品ACOS": prom_acos,
                    "目标ACOS": target_acos,
                    "Max_CPC_本品": round(max_cpc, 2),
                    "has_existing_exact": has_exact,
                    "建议起投价": start_bid,
                })
        if not rows:
            return pd.DataFrame()
        return pd.DataFrame(rows).sort_values(by="本品购买量", ascending=False).reset_index(drop=True)

    def _build_bid_adjustments(
        self,
        tpl: pd.DataFrame,
        asin_aov_map: Dict[str, float],
        campaign_halo_asins: Dict[str, str],
    ) -> pd.DataFrame:
        if tpl.empty:
            return pd.DataFrame()

        active = tpl[tpl["clicks"] > 0].copy()
        rows = []
        for _, row in active.iterrows():
            old_bid = row["current_bid"] if row["current_bid"] > 0 else round(row["spend"] / row["clicks"], 2)
            if old_bid <= 0:
                continue

            target_acos = self._get_target_acos(row["asin"], asin_aov_map)
            prom_acos = row["prom_acos"]
            total_acos = row["total_acos"]
            max_cpc = (row["prom_sales"] / row["clicks"] * target_acos) if (row["clicks"] > 0 and row["prom_sales"] > 0) else 0.0

            if row["prom_orders"] > 0 and prom_acos is not None and prom_acos > 0:
                raw_ratio = (target_acos / prom_acos) ** self.config.damping_alpha
                clamped_ratio = clip(raw_ratio, self.config.bid_clamp_min, self.config.bid_clamp_max)
                new_bid = round(clip(old_bid * clamped_ratio, self.config.bid_floor, self.config.bid_ceiling), 2)
                if new_bid > old_bid:
                    reason = f"本品ACOS({prom_acos:.1%})低于目标({target_acos:.1%})，阻尼上调"
                elif new_bid < old_bid:
                    reason = f"本品ACOS({prom_acos:.1%})高于目标({target_acos:.1%})，阻尼下调"
                else:
                    reason = "本品ACOS接近目标，维持出价"
            elif row["prom_orders"] == 0 and row["halo_orders"] > 0 and total_acos is not None and total_acos > 0:
                if total_acos <= target_acos:
                    new_bid = round(old_bid, 2)
                    reason = f"仅光环成交且总ACOS({total_acos:.1%})达标，保留观察"
                else:
                    raw_ratio = (target_acos / total_acos) ** self.config.damping_alpha
                    clamped_ratio = clip(raw_ratio, self.config.bid_clamp_min, 1.0)
                    new_bid = round(clip(old_bid * clamped_ratio, self.config.bid_floor, self.config.bid_ceiling), 2)
                    reason = f"仅光环成交且总ACOS({total_acos:.1%})超标，按总ACOS阻尼降价"
            else:
                delta = clip(
                    self.config.zero_order_decay_base * (row["spend"] / max(self.config.zero_order_spend_ref, 0.01)),
                    self.config.zero_order_decay_base,
                    self.config.zero_order_decay_max,
                )
                new_bid = round(clip(old_bid * (1.0 - delta), self.config.bid_floor, self.config.bid_ceiling), 2)
                reason = f"零单阶梯衰减（衰减 {delta:.1%}）"

            delta_pct = round((new_bid - old_bid) / old_bid * 100, 1) if old_bid > 0 else 0.0
            rows.append({
                "广告活动编号": row["campaign_id"],
                "广告活动名称": row["campaign_name"],
                "广告组名称": row["ad_group"],
                "推广的商品编号": row["asin"],
                "投放匹配类型": row["match_type"],
                "搜索词": row["search_term"],
                "点击量": int(row["clicks"]),
                "总成本": round(row["spend"], 2),
                "本品购买量": int(row["prom_orders"]),
                "光环购买量": int(row["halo_orders"]),
                "本品ACOS": prom_acos if prom_acos is not None else "N/A",
                "总ACOS": total_acos if total_acos is not None else "N/A",
                "目标ACOS": target_acos,
                "Max_CPC_本品": round(max_cpc, 2),
                "旧竞价": round(old_bid, 2),
                "新竞价": new_bid,
                "调价幅度%": delta_pct,
                "调整理由": reason,
                f"光环转化ASIN({self.config.marketplace})": campaign_halo_asins.get(row["campaign_id"], ""),
            })
        if not rows:
            return pd.DataFrame()
        return pd.DataFrame(rows).sort_values(by="总成本", ascending=False).reset_index(drop=True)

    def _build_placement_summary(self, plc: pd.DataFrame) -> pd.DataFrame:
        if plc.empty:
            return pd.DataFrame()
        grp = plc.groupby("placement_class", as_index=False)[
            ["impressions", "clicks", "spend", "prom_orders", "prom_sales", "halo_orders", "halo_sales", "total_orders", "total_sales"]
        ].sum()

        grp["CTR"] = [round(c / i, 4) if i > 0 else 0.0 for c, i in zip(grp["clicks"], grp["impressions"])]
        grp["CPC"] = [round(s / c, 2) if c > 0 else 0.0 for s, c in zip(grp["spend"], grp["clicks"])]
        grp["本品ACOS"] = [format_acos(s / ps) if ps > 0 else "N/A" for s, ps in zip(grp["spend"], grp["prom_sales"])]
        grp["总ACOS"] = [format_acos(s / ts) if ts > 0 else "N/A" for s, ts in zip(grp["spend"], grp["total_sales"])]

        return grp.rename(columns={
            "placement_class": "广告位分类",
            "impressions": "展示量",
            "clicks": "点击量",
            "spend": "总成本",
            "prom_orders": "推广购买量",
            "prom_sales": "推广销售额",
            "halo_orders": "光环购买量",
            "halo_sales": "光环销售额",
            "total_orders": "总购买量",
            "total_sales": "总销售额",
        }).sort_values(by="总成本", ascending=False).reset_index(drop=True)

    def _build_placement_bid_plus(self, plc: pd.DataFrame) -> pd.DataFrame:
        if plc.empty:
            return pd.DataFrame()

        grp = plc.groupby(["campaign_id", "campaign_name", "placement_class"], as_index=False)[
            ["impressions", "clicks", "spend", "prom_orders", "prom_sales", "halo_orders", "halo_sales", "total_orders", "total_sales"]
        ].sum()

        sub = grp[
            (grp["clicks"] >= self.config.placement_min_clicks)
            & (grp["spend"] >= self.config.placement_min_spend)
        ].copy()
        if sub.empty:
            return pd.DataFrame()

        target_acos = self.config.base_target_acos
        max_pct = self.config.placement_bid_plus_max * 100.0
        rows = []
        for _, row in sub.iterrows():
            prom_acos = (row["spend"] / row["prom_sales"]) if row["prom_sales"] > 0 else None
            total_acos = (row["spend"] / row["total_sales"]) if row["total_sales"] > 0 else None

            if row["prom_orders"] > 0 and prom_acos is not None and prom_acos > 0:
                raw_delta = ((target_acos / prom_acos) ** self.config.placement_beta - 1.0) * 100.0
                delta_pct = round(clip(raw_delta, -25.0, max_pct), 1)
                reason = f"本品有成交（本品ACOS {prom_acos:.1%} vs 目标 {target_acos:.1%}）"
            elif row["halo_orders"] > 0:
                delta_pct = 0.0
                reason = "仅光环成交，暂不加 Bid+"
            else:
                if row["spend"] >= self.config.placement_zero_order_overspend:
                    delta_pct = -20.0
                    reason = f"零单且花费({row['spend']:.2f})超阈值，建议下调"
                else:
                    delta_pct = 0.0
                    reason = "零单未超阈值，暂观望"

            rows.append({
                "广告活动编号": row["campaign_id"],
                "广告活动名称": row["campaign_name"],
                "广告位分类": row["placement_class"],
                "展示量": int(row["impressions"]),
                "点击量": int(row["clicks"]),
                "总成本": round(row["spend"], 2),
                "推广购买量": int(row["prom_orders"]),
                "光环购买量": int(row["halo_orders"]),
                "本品ACOS": round(prom_acos, 4) if prom_acos is not None else "N/A",
                "总ACOS": round(total_acos, 4) if total_acos is not None else "N/A",
                "suggested_bid_plus_delta_%": delta_pct,
                "调价理由": reason,
            })
        return pd.DataFrame(rows).sort_values(by="总成本", ascending=False).reset_index(drop=True)

    def _build_summary(
        self, tpl: pd.DataFrame, plc: pd.DataFrame, sheets: Dict[str, pd.DataFrame]
    ) -> Dict[str, Any]:
        spend = float(tpl["spend"].sum()) if not tpl.empty else 0.0
        prom_sales = float(tpl["prom_sales"].sum()) if not tpl.empty else 0.0
        halo_sales = float(tpl["halo_sales"].sum()) if not tpl.empty else 0.0
        total_sales = float(tpl["total_sales"].sum()) if not tpl.empty else 0.0
        prom_orders = int(tpl["prom_orders"].sum()) if not tpl.empty else 0
        halo_orders = int(tpl["halo_orders"].sum()) if not tpl.empty else 0
        clicks = int(tpl["clicks"].sum()) if not tpl.empty else 0
        impressions = int(tpl["impressions"].sum()) if not tpl.empty else 0

        return {
            "marketplace": self.config.marketplace,
            "currency": self.config.currency,
            "impressions": impressions,
            "clicks": clicks,
            "spend": round(spend, 2),
            "prom_sales": round(prom_sales, 2),
            "halo_sales": round(halo_sales, 2),
            "total_sales": round(total_sales, 2),
            "prom_orders": prom_orders,
            "halo_orders": halo_orders,
            "prom_acos": round(spend / prom_sales, 4) if prom_sales > 0 else None,
            "total_acos": round(spend / total_sales, 4) if total_sales > 0 else None,
            "counts": {
                "exact_negatives": len(sheets["1_精准否定"]),
                "phrase_negatives": len(sheets["2_词组否定复核"]),
                "harvest_opportunities": len(sheets["3_精准投放机会"]),
                "bid_adjustments": len(sheets["4_竞价调整建议"]),
                "placement_rows": len(sheets["5_广告位汇总"]),
                "placement_bid_plus": len(sheets["6_广告位BidPlus建议"]),
            },
        }


def export_to_excel(sheets: Dict[str, pd.DataFrame], output_path: Union[str, Path, io.BytesIO]) -> None:
    """Export the 7 analysis DataFrames to a styled Excel workbook."""
    header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=10)
    body_font = Font(size=10)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        for sheet_name, df in sheets.items():
            safe_name = sheet_name[:31]
            out_df = df if not df.empty else pd.DataFrame({"提示": ["当前筛选条件下无匹配数据"]})
            out_df.to_excel(writer, sheet_name=safe_name, index=False)
            ws = writer.sheets[safe_name]
            ws.freeze_panes = "A2"

            for col_idx, col_name in enumerate(out_df.columns, start=1):
                cell = ws.cell(row=1, column=col_idx)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center")

                # Auto-fit column width with sensible bounds
                max_len = max(
                    [len(str(col_name))] + [len(str(v)) for v in out_df[col_name].head(100)]
                )
                ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 4, 12), 42)

            for row in ws.iter_rows(min_row=2):
                for cell in row:
                    cell.font = body_font


def main() -> None:
    parser = argparse.ArgumentParser(description="亚马逊广告分析器（Amazon Ads Analyzer）")
    parser.add_argument("--template", default="自定义模板.csv", help="主表 CSV 路径")
    parser.add_argument("--placement", default="Placement.csv", help="广告位表 CSV 路径")
    parser.add_argument("--converted", default="Converted_product.csv", help="转化商品表 CSV 路径")
    parser.add_argument("--config", default=None, help="外部 JSON 配置文件路径")
    parser.add_argument("--target-acos", type=float, default=None, help="临时覆盖基准目标 ACOS")
    parser.add_argument("--output", default="亚马逊广告分析器_输出.xlsx", help="输出 Excel 文件路径")
    args = parser.parse_args()

    config = AnalyzerConfig.from_json(args.config) if args.config else AnalyzerConfig()
    if args.target_acos is not None:
        config.base_target_acos = args.target_acos

    analyzer = AmazonAdsAnalyzer(config)
    result = analyzer.analyze(args.template, args.placement, args.converted)
    export_to_excel(result["sheets"], args.output)
    print(f"分析完成，已导出至: {args.output}")
    print(json.dumps(result["summary"], ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
