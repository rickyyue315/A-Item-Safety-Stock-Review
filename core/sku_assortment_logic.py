# -*- coding: utf-8 -*-
"""公司級 SKU 理想數量與保留分析（By SKU 全線彙總報表專用）。

直接採用 By SKU 來源檔的原生財務與鋪貨欄位：
- 真實毛利：GP$ (P90D)（缺欄時退回月度 GP$ 合計，再缺則退回以 Stock Value ÷ Qty 反推）
- 真實銷售：Net Sales (P90D)（缺欄時退回月度 Net Sales 合計）
- 真實庫存成本：Total Stock Value (CM)（全線含倉庫）、WH Stock Value (CM)、Shop Stock Value (CM)
- 主指標：全線 GMROI（含倉庫）＝ 年化 GP$ ÷ Total Stock Value (CM)
- 對照指標：店舖 GMROI（不含倉庫）＝ 年化 GP$ ÷ Shop Stock Value (CM)

維度優先序：
1. Adj. SST（特設 Private Label vs 非 Private Label 總覽對比）
2. Cate（Adj. MCH1）——理想 SKU 上下限由下屬 MCH2 精確加總，保證 MCH2 合計＝Cate 合計＝全公司總計
3. MCH（MCH2）
4. MCH2 × Adj. SST 交叉矩陣
5. SKU 保留建議明細（保留 MC 欄作細項參考，不以 MC 作主彙總）
"""
from __future__ import annotations

import datetime
import io
import math
from typing import Any

import numpy as np
import openpyxl
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .buyer_utils import extract_buyer_number, is_retail_buyer
from .gmroi_guide import (
    GMROI_IMAGE_CONCEPT,
    GMROI_IMAGE_EXAMPLES,
    GMROI_IMAGE_IMPACT,
    GMROI_IMAGE_PARAMS,
    get_virtual_gmroi_examples_df,
    get_params_guide_df,
)

__all__ = [
    "ASSORT_MODE_LABEL",
    "ASSORT_TIER_MUST_CARRY",
    "ASSORT_TIER_CORE",
    "ASSORT_TIER_PL_HIGH_GP",
    "ASSORT_TIER_NEW",
    "ASSORT_TIER_WATCH",
    "ASSORT_TIER_TAIL",
    "ASSORT_TIER_DISCONTINUED",
    "ASSORT_TIER_ORDER",
    "read_by_sku_dataframe",
    "read_must_carry_skus_excel",
    "analyze_by_sku_assortment",
    "build_sku_assortment_wb",
]

ASSORT_MODE_LABEL = "公司級SKU理想數量分析"

ASSORT_TIER_MUST_CARRY = "必留 (Must Carry)"
ASSORT_TIER_CORE = "核心保留"
ASSORT_TIER_PL_HIGH_GP = "高毛利／PL策略保護"
ASSORT_TIER_NEW = "新品保護"
ASSORT_TIER_WATCH = "觀察優化"
ASSORT_TIER_TAIL = "長尾精簡候選"
ASSORT_TIER_DISCONTINUED = "停售待清 (Discontinued)"

ASSORT_TIER_ORDER = [
    ASSORT_TIER_MUST_CARRY,
    ASSORT_TIER_CORE,
    ASSORT_TIER_PL_HIGH_GP,
    ASSORT_TIER_NEW,
    ASSORT_TIER_WATCH,
    ASSORT_TIER_TAIL,
    ASSORT_TIER_DISCONTINUED,
]

_PRIVATE_LABEL_TOKENS = ("03 - private label", "private label")


def _resolve_col(avail: set[str], *candidates: str) -> str | None:
    stripped_map = {str(c).strip(): c for c in avail if isinstance(c, str)}
    for cand in candidates:
        if cand in avail:
            return cand
        if cand.strip() in stripped_map:
            return stripped_map[cand.strip()]
    return None


def _safe_num(series: pd.Series) -> pd.Series:
    return pd.to_numeric(series, errors="coerce").fillna(0.0).astype("float64")


def _safe_ratio(num: float, den: float) -> float:
    if den is None or not np.isfinite(den) or den <= 0.0:
        return np.nan
    if num is None or not np.isfinite(num):
        return np.nan
    return float(num) / float(den)


def _is_private_label(s: pd.Series) -> pd.Series:
    low = s.fillna("").astype(str).str.strip().str.lower()
    mask = pd.Series(False, index=s.index)
    for tok in _PRIVATE_LABEL_TOKENS:
        mask = mask | low.str.contains(tok, regex=False)
    return mask


def _parse_launch_date_series(series: pd.Series) -> pd.Series:
    """解析 Launch Date（相容 YYYYMMDD 字串／數字、YYYY-MM-DD、Excel datetime 等）。"""
    if series is None or len(series) == 0:
        return pd.Series(pd.NaT, index=getattr(series, "index", None))

    def _parse_one(val):
        if val is None or (isinstance(val, float) and np.isnan(val)):
            return pd.NaT
        if isinstance(val, (datetime.datetime, pd.Timestamp)):
            return pd.Timestamp(val.date())
        if isinstance(val, datetime.date):
            return pd.Timestamp(val)
        s = str(val).strip()
        if not s or s.lower() == "nan":
            return pd.NaT
        if s.endswith(".0") and s[:-2].isdigit():
            s = s[:-2]
        if len(s) == 8 and s.isdigit():
            try:
                return pd.Timestamp(int(s[:4]), int(s[4:6]), int(s[6:8]))
            except ValueError:
                return pd.NaT
        try:
            return pd.to_datetime(s, errors="coerce")
        except Exception:
            return pd.NaT

    return series.map(_parse_one)


def read_by_sku_dataframe(file_bytes: bytes) -> pd.DataFrame:
    """從 By SKU Excel 位元組讀取資料表（優先讀取 Export 工作表，否則取第一個工作表）。"""
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True, read_only=True)
    ws = wb["Export"] if "Export" in wb.sheetnames else wb.active
    rows_iter = ws.iter_rows(values_only=True)
    header_row = next(rows_iter, None)
    if not header_row:
        wb.close()
        return pd.DataFrame()
    headers = [str(h).strip() if h is not None else f"Col_{i}" for i, h in enumerate(header_row)]
    width = len(headers)
    records = []
    for raw in rows_iter:
        if not raw:
            continue
        first = raw[0]
        if first == "Total" or (isinstance(first, str) and first.strip().startswith("Applied filters:")):
            continue
        if all(v is None or (isinstance(v, str) and not v.strip()) for v in raw):
            continue
        if len(raw) < width:
            raw = tuple(raw) + (None,) * (width - len(raw))
        elif len(raw) > width:
            raw = raw[:width]
        records.append(raw)
    wb.close()
    return pd.DataFrame(records, columns=headers)


def read_must_carry_skus_excel(file_bytes: bytes) -> set[str]:
    """讀取選填 Must Carry SKU List（.xlsx），尋找 SKU 或 Adj. SKU 欄。"""
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True, read_only=True)
    ws = wb.active
    rows_iter = ws.iter_rows(values_only=True)
    header_row = next(rows_iter, None)
    if not header_row:
        wb.close()
        return set()
    headers = [str(h).strip() if h is not None else "" for h in header_row]
    target_idx = None
    for cand in ("SKU", "Adj. SKU", "sku"):
        for idx, h in enumerate(headers):
            if h.lower() == cand.lower():
                target_idx = idx
                break
        if target_idx is not None:
            break
    if target_idx is None:
        wb.close()
        raise ValueError("Must Carry 清單中找不到「SKU」或「Adj. SKU」欄位。")
    skus: set[str] = set()
    for row in rows_iter:
        if not row or target_idx >= len(row):
            continue
        val = row[target_idx]
        if val is None:
            continue
        s = str(val).strip()
        if s.endswith(".0") and s[:-2].isdigit():
            s = s[:-2]
        if s and s.lower() != "nan":
            skus.add(s)
    wb.close()
    return skus


def _compute_pareto_flags(
    df_active: pd.DataFrame,
    group_col: str | None,
    metric_col: str,
    threshold: float,
) -> pd.Series:
    """在各分組內由高至低累計，首次達到 threshold 比例的列標記 True（同值整組納入或排除）。"""
    result = pd.Series(False, index=df_active.index, dtype=bool)
    if df_active.empty or metric_col not in df_active.columns:
        return result

    vals = pd.to_numeric(df_active[metric_col], errors="coerce").fillna(0.0).clip(lower=0.0)
    if group_col is None or group_col not in df_active.columns:
        groups = [df_active.index]
    else:
        groups = [idx for _, idx in df_active.groupby(df_active[group_col], sort=False).groups.items()]

    for idx in groups:
        gvals = vals.loc[idx]
        total = float(gvals.sum())
        if total <= 0.0:
            continue
        pos = gvals[gvals > 0.0]
        if pos.empty:
            continue
        val_sums = pos.groupby(pos, sort=False).sum().sort_index(ascending=False)
        cum = val_sums.cumsum()
        target = total * float(threshold)
        reached = cum >= target - 1e-12
        cutoff_val = float(val_sums.index[reached.to_numpy().argmax()]) if reached.any() else float(val_sums.index[-1])
        picked = pos.index[pos >= cutoff_val - 1e-12]
        result.loc[picked] = True
    return result


def _agg_pareto_count(df_sub: pd.DataFrame, metric_col: str, threshold: float) -> int:
    if df_sub.empty or metric_col not in df_sub.columns:
        return 0
    return int(_compute_pareto_flags(df_sub, None, metric_col, threshold).sum())


def _mch2_action_hint(active_cnt: int, tail_cnt: int, ideal_hi: int, gmroi_full: float, pl_cnt: int) -> str:
    if active_cnt <= 0:
        return "無活躍 SKU"
    tail_share = tail_cnt / active_cnt
    if max(0, active_cnt - ideal_hi) == 0:
        return "結構精簡，保留新品擴充空間"
    if tail_share >= 0.35 and (np.isnan(gmroi_full) or gmroi_full < 1.5):
        return "長尾偏重且資金效率偏低，建議優先精簡"
    if tail_share >= 0.30:
        return "長尾佔比高，建議分批精簡並推行一進一出"
    if not np.isnan(gmroi_full) and gmroi_full >= 2.5:
        return "資金回報優良，穩守核心並汰弱留強"
    if pl_cnt > 0 and not np.isnan(gmroi_full) and gmroi_full >= 1.5:
        return "毛利表現穩健，保護核心與 Private Label，精簡尾部"
    return "適度精簡長尾，優化庫存周轉"


def _cross_action_tag(is_pl: bool, active_cnt: int, core_cnt: int, tail_cnt: int, gmroi_full: float, min_gmroi: float) -> str:
    if active_cnt <= 0:
        return "無活躍 SKU"
    tail_share = tail_cnt / active_cnt
    if is_pl and (not np.isnan(gmroi_full) and gmroi_full >= min_gmroi * 0.5):
        return "高毛利／Private Label 重點保護"
    if is_pl:
        return "Private Label 需檢討周轉"
    if core_cnt > 0 and (not np.isnan(gmroi_full) and gmroi_full >= min_gmroi * 1.5) and tail_share < 0.35:
        return "核心主力，建議保留"
    if tail_share >= 0.45 or (not np.isnan(gmroi_full) and gmroi_full < min_gmroi):
        return "效率偏低／長尾偏重，優先精簡"
    return "選擇性保留，汰弱留強"


def _build_group_summary(
    sku_df: pd.DataFrame,
    group_cols: list[str],
    *,
    core_pct: float,
    knee_pct: float,
    new_sku_buffer_pct: float,
    min_gmroi: float,
    mch2_targets: dict[tuple[str, str], tuple[int, int]] | None = None,
    include_pl_flag: bool = False,
    include_pl_counts: bool = True,
    include_action_col: str | None = None,
) -> pd.DataFrame:
    if sku_df.empty:
        return pd.DataFrame()

    core_pct_int = int(round(core_pct * 100))
    knee_pct_int = int(round(knee_pct * 100))
    tail_pct_int = max(1, 100 - knee_pct_int)

    total_ann_sales = float(sku_df["年化 Net Sales"].fillna(0.0).sum())
    total_ann_gp = float(sku_df["年化 GP$"].fillna(0.0).sum())
    total_stock_val = float(sku_df["全線庫存成本 (CM)"].fillna(0.0).sum())

    rows: list[dict[str, Any]] = []
    for key, g in sku_df.groupby(group_cols, dropna=False, sort=False):
        if not isinstance(key, tuple):
            key = (key,)
        row: dict[str, Any] = {c: v for c, v in zip(group_cols, key)}

        is_pl_group = False
        if include_pl_flag and "Adj. SST" in group_cols:
            sst_low = str(row.get("Adj. SST", "")).strip().lower()
            is_pl_group = any(tok in sst_low for tok in _PRIVATE_LABEL_TOKENS)
            row["是否 Private Label"] = "是" if is_pl_group else "否"

        total_skus = int(len(g))
        disc_mask = g["保留分級"] == ASSORT_TIER_DISCONTINUED
        disc_cnt = int(disc_mask.sum())
        active = g[~disc_mask]
        active_cnt = int(len(active))
        rf_cnt = int((active["RF 店舖數"] > 0).sum())
        pl_cnt = int((active["是否 Private Label"] == "是").sum())

        ann_sales = float(g["年化 Net Sales"].fillna(0.0).sum())
        has_gp = g["年化 GP$"].notna().any()
        ann_gp = float(g["年化 GP$"].fillna(0.0).sum()) if has_gp else np.nan
        gp_pct = _safe_ratio(ann_gp, ann_sales) if has_gp else np.nan

        full_val = float(g["全線庫存成本 (CM)"].fillna(0.0).sum())
        shop_val = float(g["店舖庫存成本 (CM)"].fillna(0.0).sum())
        wh_val = float(g["倉庫庫存成本 (CM)"].fillna(0.0).sum())
        excess_val = float(g["積壓庫存成本 (Excess)"].fillna(0.0).sum())

        gmroi_full = _safe_ratio(ann_gp, full_val) if has_gp else np.nan
        gmroi_shop = _safe_ratio(ann_gp, shop_val) if has_gp else np.nan

        top_core_sales = _agg_pareto_count(active, "Net Sales (P90D)", core_pct)
        gp_pareto_col = "GP$ (P90D)" if active["GP$ (P90D)"].notna().any() else "Sold Qty (P90D)"
        top_core_gp = _agg_pareto_count(active, gp_pareto_col, core_pct)
        knee_union = (
            _compute_pareto_flags(active, None, "Net Sales (P90D)", knee_pct)
            | _compute_pareto_flags(active, None, gp_pareto_col, knee_pct)
        )
        top_knee_cnt = int(knee_union.sum())
        tail_pareto_mask = ~knee_union
        tail_pareto_cnt = int(tail_pareto_mask.sum())
        tail_pareto_stock = float(active.loc[tail_pareto_mask, "全線庫存成本 (CM)"].fillna(0.0).sum())
        active_full_val = float(active["全線庫存成本 (CM)"].fillna(0.0).sum())

        vc = g["保留分級"].value_counts().to_dict()
        cnt_mc = int(vc.get(ASSORT_TIER_MUST_CARRY, 0))
        cnt_core = int(vc.get(ASSORT_TIER_CORE, 0))
        cnt_pl_gp = int(vc.get(ASSORT_TIER_PL_HIGH_GP, 0))
        cnt_new = int(vc.get(ASSORT_TIER_NEW, 0))
        cnt_watch = int(vc.get(ASSORT_TIER_WATCH, 0))
        cnt_tail = int(vc.get(ASSORT_TIER_TAIL, 0))
        cnt_watch_ok = int(((g["保留分級"] == ASSORT_TIER_WATCH) & (g["__watch_healthy__"] == 1)).sum())

        if mch2_targets is not None and group_cols == ["Adj. MCH1"]:
            mch1_val = row["Adj. MCH1"]
            sub_keys = [k for k in mch2_targets if k[0] == mch1_val]
            ideal_lo = sum(mch2_targets[k][0] for k in sub_keys)
            ideal_hi = sum(mch2_targets[k][1] for k in sub_keys)
        else:
            base_lo = cnt_mc + cnt_core + cnt_pl_gp
            base_hi = base_lo + cnt_watch_ok
            buf_mult = 1.0 + float(new_sku_buffer_pct)
            ideal_lo = int(math.ceil(base_lo * buf_mult)) if base_lo > 0 else min(cnt_new, active_cnt)
            ideal_hi = int(math.ceil(base_hi * buf_mult)) if base_hi > 0 else ideal_lo
            if ideal_hi < ideal_lo:
                ideal_hi = ideal_lo

        cut_by_hi = max(0, active_cnt - ideal_hi)
        cut_by_lo = max(0, active_cnt - ideal_lo)

        row["現有總 SKU 數"] = total_skus
        row["停售 SKU 數"] = disc_cnt
        row["現有活躍 SKU 數"] = active_cnt
        row["RF 活躍 SKU 數"] = rf_cnt
        if include_pl_counts:
            row["Private Label 活躍數"] = pl_cnt
            row["Private Label 佔比 %"] = _safe_ratio(pl_cnt, active_cnt)

        row["年化 Net Sales"] = round(ann_sales, 2)
        row["年化 GP$"] = round(ann_gp, 2) if pd.notna(ann_gp) else np.nan
        row["毛利率 GP%"] = gp_pct
        row["全線庫存成本 (CM)"] = round(full_val, 2)
        row["店舖庫存成本 (CM)"] = round(shop_val, 2)
        row["倉庫庫存成本 (CM)"] = round(wh_val, 2)
        row["全線 GMROI (含倉庫)"] = round(gmroi_full, 2) if pd.notna(gmroi_full) else np.nan
        row["店舖 GMROI (對照)"] = round(gmroi_shop, 2) if pd.notna(gmroi_shop) else np.nan

        row["銷售佔比 %"] = _safe_ratio(ann_sales, total_ann_sales)
        row["毛利佔比 %"] = _safe_ratio(ann_gp, total_ann_gp) if has_gp else np.nan
        row["庫存成本佔比 %"] = _safe_ratio(full_val, total_stock_val)

        row[f"Top {core_pct_int}% 金額 SKU 數"] = top_core_sales
        row[f"Top {core_pct_int}% 毛利 SKU 數"] = top_core_gp
        row[f"Top {knee_pct_int}% 轉折點 SKU 數"] = top_knee_cnt
        row[f"長尾 SKU 數 (最後{tail_pct_int}%)"] = tail_pareto_cnt
        row["長尾佔活躍 %"] = _safe_ratio(tail_pareto_cnt, active_cnt)
        row["長尾全線庫存成本 (CM)"] = round(tail_pareto_stock, 2)
        row["長尾庫存佔比 %"] = _safe_ratio(tail_pareto_stock, active_full_val)
        row["積壓庫存成本 (Excess)"] = round(excess_val, 2)

        row[ASSORT_TIER_MUST_CARRY] = cnt_mc
        row[ASSORT_TIER_CORE] = cnt_core
        row[ASSORT_TIER_PL_HIGH_GP] = cnt_pl_gp
        row[ASSORT_TIER_NEW] = cnt_new
        row[ASSORT_TIER_WATCH] = cnt_watch
        row[ASSORT_TIER_TAIL] = cnt_tail

        row["建議理想 SKU 下限"] = ideal_lo
        row["建議理想 SKU 上限"] = ideal_hi
        row["建議精簡 SKU 數 (按上限)"] = cut_by_hi
        row["建議精簡 SKU 數 (按下限)"] = cut_by_lo
        row["建議精簡幅度 % (按上限)"] = _safe_ratio(cut_by_hi, active_cnt)

        if include_action_col == "mch2":
            row["管理行動建議"] = _mch2_action_hint(active_cnt, cnt_tail, ideal_hi, gmroi_full, pl_cnt)
        elif include_action_col == "cross":
            row["保留評估建議"] = _cross_action_tag(is_pl_group, active_cnt, cnt_core, cnt_tail, gmroi_full, min_gmroi)

        rows.append(row)

    out = pd.DataFrame(rows)
    if not out.empty:
        out = out.sort_values("年化 Net Sales", ascending=False, kind="mergesort").reset_index(drop=True)
        tot: dict[str, Any] = {c: ("總計" if i == 0 else "") for i, c in enumerate(group_cols)}
        if include_pl_flag and "是否 Private Label" in out.columns:
            tot["是否 Private Label"] = ""

        sum_int_cols = [
            "現有總 SKU 數", "停售 SKU 數", "現有活躍 SKU 數", "RF 活躍 SKU 數",
            "Private Label 活躍數",
            f"Top {core_pct_int}% 金額 SKU 數", f"Top {core_pct_int}% 毛利 SKU 數",
            f"Top {knee_pct_int}% 轉折點 SKU 數", f"長尾 SKU 數 (最後{tail_pct_int}%)",
            ASSORT_TIER_MUST_CARRY, ASSORT_TIER_CORE, ASSORT_TIER_PL_HIGH_GP,
            ASSORT_TIER_NEW, ASSORT_TIER_WATCH, ASSORT_TIER_TAIL,
            "建議理想 SKU 下限", "建議理想 SKU 上限",
            "建議精簡 SKU 數 (按上限)", "建議精簡 SKU 數 (按下限)",
        ]
        sum_float_cols = [
            "年化 Net Sales", "年化 GP$",
            "全線庫存成本 (CM)", "店舖庫存成本 (CM)", "倉庫庫存成本 (CM)",
            "長尾全線庫存成本 (CM)", "積壓庫存成本 (Excess)",
        ]
        for c in sum_int_cols:
            if c in out.columns:
                tot[c] = int(out[c].fillna(0).sum())
        for c in sum_float_cols:
            if c in out.columns:
                tot[c] = np.nan if (c == "年化 GP$" and out[c].isna().all()) else round(float(out[c].fillna(0.0).sum()), 2)

        t_act = tot.get("現有活躍 SKU 數", 0)
        t_sales = tot.get("年化 Net Sales", 0.0)
        t_gp = tot.get("年化 GP$", np.nan)
        t_full = tot.get("全線庫存成本 (CM)", 0.0)
        t_shop = tot.get("店舖庫存成本 (CM)", 0.0)
        t_active_full = float(sku_df.loc[sku_df["保留分級"] != ASSORT_TIER_DISCONTINUED, "全線庫存成本 (CM)"].fillna(0.0).sum())

        if include_pl_counts and "Private Label 佔比 %" in out.columns:
            tot["Private Label 佔比 %"] = _safe_ratio(tot.get("Private Label 活躍數", 0), t_act)
        tot["毛利率 GP%"] = _safe_ratio(t_gp, t_sales) if pd.notna(t_gp) else np.nan
        tot["全線 GMROI (含倉庫)"] = round(_safe_ratio(t_gp, t_full), 2) if pd.notna(t_gp) and t_full > 0 else np.nan
        tot["店舖 GMROI (對照)"] = round(_safe_ratio(t_gp, t_shop), 2) if pd.notna(t_gp) and t_shop > 0 else np.nan
        tot["銷售佔比 %"] = 1.0 if t_sales > 0 else np.nan
        tot["毛利佔比 %"] = 1.0 if pd.notna(t_gp) and t_gp > 0 else np.nan
        tot["庫存成本佔比 %"] = 1.0 if t_full > 0 else np.nan
        tot["長尾佔活躍 %"] = _safe_ratio(tot.get(f"長尾 SKU 數 (最後{tail_pct_int}%)", 0), t_act)
        tot["長尾庫存佔比 %"] = _safe_ratio(tot.get("長尾全線庫存成本 (CM)", 0.0), t_active_full)
        tot["建議精簡幅度 % (按上限)"] = _safe_ratio(tot.get("建議精簡 SKU 數 (按上限)", 0), t_act)
        if include_action_col == "mch2":
            tot["管理行動建議"] = ""
        elif include_action_col == "cross":
            tot["保留評估建議"] = ""

        out = pd.concat([out, pd.DataFrame([tot])], ignore_index=True)

    return out


def analyze_by_sku_assortment(
    df: pd.DataFrame,
    *,
    reference_date: datetime.date | None = None,
    new_sku_days: int = 90,
    new_sku_buffer_pct: float = 0.12,
    core_pct: float = 0.80,
    knee_pct: float = 0.95,
    min_monthly_qty_per_shop: float = 1.0,
    min_gmroi: float = 1.0,
    protect_private_label: bool = True,
    pl_relax_factor: float = 0.5,
    exclude_staff_mac: bool = True,
    must_carry_skus: set[str] | list[str] | None = None,
) -> tuple[dict[str, Any], list[str]]:
    """對 By SKU 全線彙總 DataFrame 執行公司級理想 SKU 數量與真實 GMROI 分析。"""
    warnings: list[str] = []
    if df is None or df.empty:
        raise ValueError("來源檔案沒有有效資料列。")

    work = df.copy()
    avail = set(work.columns)

    sku_col = _resolve_col(avail, "SKU", "Adj. SKU")
    if sku_col is None:
        raise ValueError("來源檔案缺少必要欄位「SKU」。")

    # 清理列：剔除 Total／Applied filters／空白 Buyer 或 117 - Marketing／空白 SKU
    first_col = work.columns[0]
    first_str = work[first_col].fillna("").astype(str).str.strip()
    keep_mask = (first_str != "Total") & (~first_str.str.startswith("Applied filters:"))

    buyer_col = _resolve_col(avail, "Buyer")
    excluded_non_retail = 0
    if buyer_col is not None:
        retail_mask = work[buyer_col].map(is_retail_buyer)
        excluded_non_retail = int((keep_mask & (~retail_mask)).sum())
        keep_mask = keep_mask & retail_mask

    sku_desc_col = _resolve_col(avail, "SKU Desc")
    if exclude_staff_mac and sku_desc_col is not None:
        desc_s = work[sku_desc_col].fillna("").astype(str)
        keep_mask = keep_mask & (~desc_s.str.contains("(STAFF)", regex=False)) & (~desc_s.str.contains("(MAC)", regex=False))

    sku_raw = work[sku_col].fillna("").astype(str).str.strip()
    sku_raw = sku_raw.where(~sku_raw.str.endswith(".0"), sku_raw.str[:-2])
    keep_mask = keep_mask & (sku_raw != "") & (sku_raw.str.lower() != "nan")

    work = work[keep_mask].copy()
    work["__sku__"] = sku_raw[keep_mask].values

    if work.empty:
        raise ValueError("清理後沒有有效的 SKU 資料列。")

    # 若來源檔含重複 SKU，按 SKU 保留唯一一列並提示
    dup_cnt = int(work["__sku__"].duplicated().sum())
    if dup_cnt > 0:
        warnings.append(f"來源檔有 {dup_cnt:,} 列重複 SKU，已刪除重複並保留首列。")
        work = work.drop_duplicates(subset=["__sku__"], keep="first").copy()

    ref_date = reference_date if reference_date is not None else (datetime.date.today() - datetime.timedelta(days=1))
    new_sku_days = max(0, int(new_sku_days))
    new_sku_buffer_pct = min(max(float(new_sku_buffer_pct), 0.0), 0.50)
    core_pct = min(max(float(core_pct), 0.50), 0.95)
    knee_pct = min(max(float(knee_pct), core_pct + 0.05), 0.99)
    min_monthly_qty_per_shop = max(0.0, float(min_monthly_qty_per_shop))
    min_gmroi = max(0.0, float(min_gmroi))
    pl_relax_factor = min(max(float(pl_relax_factor), 0.1), 1.0)
    mc_set = {str(x).strip() for x in (must_carry_skus or []) if str(x).strip()}

    # 偵測各欄位
    brand_col = _resolve_col(avail, "Brand")
    sst_col = _resolve_col(avail, "Adj. SST")
    mch1_col = _resolve_col(avail, "Adj. MCH1")
    mch2_col = _resolve_col(avail, "MCH2")
    mc_col = _resolve_col(avail, "MC")
    status_col = _resolve_col(avail, "Item Status")
    item_class_col = _resolve_col(avail, "Item Class")
    launch_col = _resolve_col(avail, "Launch Date")
    supply_col = _resolve_col(avail, "Supply Source")

    carry_col = _resolve_col(avail, "No. of Shop Carry")
    rf_col = _resolve_col(avail, "No. of RF Shop")
    nd_stock_col = _resolve_col(avail, "No. of ND Shop with Stock")
    os_0sales_col = _resolve_col(avail, "No. of Overstock Shop (P90D 0 Sales)")
    monthly_sold_col = _resolve_col(avail, "Shop Monthly Sold Qty (P90D)")
    sold_p90d_col = _resolve_col(avail, "Sold Qty (P90D)")

    ns_p90d_col = _resolve_col(avail, "Net Sales (P90D)")
    ns_m2_col = _resolve_col(avail, "Net Sales (M-2)")
    ns_m1_col = _resolve_col(avail, "Net Sales (M-1)")
    ns_cm_col = _resolve_col(avail, "Net Sales (CM - MTD)")

    gp_p90d_col = _resolve_col(avail, "GP$ (P90D)")
    gp_m2_col = _resolve_col(avail, "GP$ (M-2)")
    gp_m1_col = _resolve_col(avail, "GP$ (M-1)")
    gp_cm_col = _resolve_col(avail, "GP$ (CM - MTD)")

    wh_val_col = _resolve_col(avail, "WH Stock Value (CM)")
    shop_val_col = _resolve_col(avail, "Shop Stock Value (CM)")
    tot_val_col = _resolve_col(avail, "Total Stock Value (CM)")
    wh_qty_col = _resolve_col(avail, "WH Stock Qty (CM)", "D001 Net Stock Qty (CM)")
    shop_qty_col = _resolve_col(avail, "Shop Stock Qty (CM)")
    tot_qty_col = _resolve_col(avail, "Total Stock Qty (CM)")
    tot_td_col = _resolve_col(avail, "Total Turnday (90D COGS)")
    shop_td_col = _resolve_col(avail, "Shop Turnday (90D COGS)")
    excess_val_col = _resolve_col(avail, "Excess Stock Value")

    if sst_col is None:
        warnings.append("來源檔缺少「Adj. SST」欄，Adj. SST 歸類為「(空白)」。")
    if mch1_col is None:
        warnings.append("來源檔缺少「Adj. MCH1」欄，Cate 分組歸類為「(空白)」。")
    if mch2_col is None:
        warnings.append("來源檔缺少「MCH2」欄，將退回以 Adj. MCH1 作為 MCH 分組。")

    def _txt(col: str | None, fallback: str = "") -> pd.Series:
        if col is None:
            return pd.Series(fallback, index=work.index, dtype="object")
        s = work[col].fillna("").astype(str).str.strip()
        return s.where((s != "") & (s.str.lower() != "nan"), fallback)

    def _num(col: str | None) -> np.ndarray:
        if col is None:
            return np.zeros(len(work), dtype="float64")
        return _safe_num(work[col]).to_numpy()

    # 銷售額（優先用 Net Sales (P90D)，缺欄時退回三期合計）
    if ns_p90d_col is not None:
        net_sales_p90d = np.clip(_num(ns_p90d_col), 0.0, None)
        sales_source = "Net Sales (P90D)"
    elif any(c is not None for c in (ns_m2_col, ns_m1_col, ns_cm_col)):
        net_sales_p90d = np.clip(_num(ns_m2_col) + _num(ns_m1_col) + _num(ns_cm_col), 0.0, None)
        sales_source = "Net Sales (M-2+M-1+CM)"
        warnings.append("來源檔缺少「Net Sales (P90D)」，已改用 M-2＋M-1＋CM-MTD 合計替代。")
    else:
        net_sales_p90d = np.zeros(len(work), dtype="float64")
        sales_source = "無"
        warnings.append("來源檔缺少 Net Sales 相關欄位，銷售額以 0 處理。")

    sold_p90d = np.clip(_num(sold_p90d_col), 0.0, None)

    # 庫存金額（優先直接用 Total / WH / Shop Stock Value (CM)）
    wh_val = np.clip(_num(wh_val_col), 0.0, None)
    shop_val = np.clip(_num(shop_val_col), 0.0, None)
    if tot_val_col is not None:
        full_val = np.clip(_num(tot_val_col), 0.0, None)
    else:
        full_val = wh_val + shop_val

    wh_qty = np.clip(_num(wh_qty_col), 0.0, None)
    shop_qty = np.clip(_num(shop_qty_col), 0.0, None)
    tot_qty = np.clip(_num(tot_qty_col), 0.0, None) if tot_qty_col is not None else (wh_qty + shop_qty)

    # 真實毛利（優先用系統自帶 GP$ (P90D)，其次三期 GP$，最後才反推估算）
    if gp_p90d_col is not None:
        gp_p90d = _num(gp_p90d_col)
        gp_source = "系統真實 GP$ (P90D)"
        has_gp_data = True
    elif any(c is not None for c in (gp_m2_col, gp_m1_col, gp_cm_col)):
        gp_p90d = _num(gp_m2_col) + _num(gp_m1_col) + _num(gp_cm_col)
        gp_source = "系統真實 GP$ (M-2+M-1+CM)"
        has_gp_data = True
        warnings.append("來源檔缺少「GP$ (P90D)」，已改用 M-2＋M-1＋CM-MTD 之 GP$ 合計。")
    elif shop_val_col is not None and shop_qty_col is not None:
        uc = np.where((shop_qty > 0) & (shop_val > 0), shop_val / np.where(shop_qty > 0, shop_qty, 1.0), np.nan)
        gp_p90d = np.where(np.isfinite(uc), net_sales_p90d - sold_p90d * uc, np.nan)
        gp_source = "由單位成本反推估算 GP$"
        has_gp_data = bool(np.isfinite(gp_p90d).any())
        warnings.append("來源檔缺少「GP$ (P90D)」，已退回以 Shop Stock Value ÷ Qty 反推估算毛利。")
    else:
        gp_p90d = np.full(len(work), np.nan, dtype="float64")
        gp_source = "無毛利資料"
        has_gp_data = False
        warnings.append("來源檔缺少 GP$ 與 Stock Value 欄位，無法計算毛利率與 GMROI。")

    ann_factor = 365.0 / 90.0
    ann_net_sales = net_sales_p90d * ann_factor
    ann_gp = gp_p90d * ann_factor
    gp_pct = np.where((net_sales_p90d > 0) & np.isfinite(gp_p90d), gp_p90d / np.where(net_sales_p90d > 0, net_sales_p90d, 1.0), np.nan)

    gmroi_full = np.where((full_val > 0) & np.isfinite(ann_gp), ann_gp / np.where(full_val > 0, full_val, 1.0), np.nan)
    gmroi_shop = np.where((shop_val > 0) & np.isfinite(ann_gp), ann_gp / np.where(shop_val > 0, shop_val, 1.0), np.nan)

    # 鋪貨與店均月銷量
    carry_shops = np.clip(_num(carry_col), 0.0, None)
    rf_shops = np.clip(_num(rf_col), 0.0, None)
    nd_stock_shops = np.clip(_num(nd_stock_col), 0.0, None)
    os_0sales_shops = np.clip(_num(os_0sales_col), 0.0, None)
    zero_sales_shop_ratio = np.where(carry_shops > 0, np.minimum(os_0sales_shops / np.where(carry_shops > 0, carry_shops, 1.0), 1.0), np.nan)

    monthly_sold_total = np.clip(_num(monthly_sold_col), 0.0, None) if monthly_sold_col is not None else (sold_p90d / 3.0)
    monthly_qty_per_shop = np.where(carry_shops > 0, monthly_sold_total / np.where(carry_shops > 0, carry_shops, 1.0), 0.0)

    tot_turnday = pd.to_numeric(work[tot_td_col], errors="coerce").to_numpy(dtype="float64") if tot_td_col is not None else np.full(len(work), np.nan)
    shop_turnday = pd.to_numeric(work[shop_td_col], errors="coerce").to_numpy(dtype="float64") if shop_td_col is not None else np.full(len(work), np.nan)
    excess_val = np.clip(_num(excess_val_col), 0.0, None)

    # 分類旗標
    sst_s = _txt(sst_col, "(空白)")
    mch1_s = _txt(mch1_col, "(空白)")
    mch2_s = _txt(mch2_col, "(空白)") if mch2_col is not None else mch1_s
    status_s = _txt(status_col, "")

    is_pl = _is_private_label(sst_s).to_numpy()
    is_disc = (status_s.str.strip().str.lower() == "discontinued").to_numpy()
    is_mc = work["__sku__"].isin(mc_set).to_numpy()

    if launch_col is not None and new_sku_days > 0:
        parsed_launch = _parse_launch_date_series(work[launch_col])
        age_days = (pd.Timestamp(ref_date) - parsed_launch).dt.days
        is_new_sku = (age_days.notna() & (age_days >= 0) & (age_days <= new_sku_days)).to_numpy()
        launch_str = parsed_launch.dt.strftime("%Y-%m-%d").fillna("")
    else:
        is_new_sku = np.zeros(len(work), dtype=bool)
        launch_str = pd.Series("", index=work.index)

    sku_df = pd.DataFrame({
        "SKU": work["__sku__"].values,
        "Brand": _txt(brand_col, "").values,
        "SKU Desc": _txt(sku_desc_col, "").values,
        "Buyer": _txt(buyer_col, "").values,
        "Adj. SST": sst_s.values,
        "是否 Private Label": np.where(is_pl, "是", "否"),
        "Adj. MCH1": mch1_s.values,
        "MCH2": mch2_s.values,
        "MC": _txt(mc_col, "").values,
        "Item Class": _txt(item_class_col, "").values,
        "Supply Source": _txt(supply_col, "").values,
        "Item Status": status_s.values,
        "Launch Date": launch_str.values,
        "是否新品保護": np.where(is_new_sku, f"是 (≤{new_sku_days}日)", "否"),
        "鋪貨店舖數 (Carry)": np.round(carry_shops, 0).astype("int64"),
        "RF 店舖數": np.round(rf_shops, 0).astype("int64"),
        "ND 有貨店數": np.round(nd_stock_shops, 0).astype("int64"),
        "90日零銷積壓店數": np.round(os_0sales_shops, 0).astype("int64"),
        "零銷積壓店佔比": zero_sales_shop_ratio,
        "店均月銷量": np.round(monthly_qty_per_shop, 2),
        "Sold Qty (P90D)": np.round(sold_p90d, 0),
        "Net Sales (P90D)": np.round(net_sales_p90d, 2),
        "年化 Net Sales": np.round(ann_net_sales, 2),
        "GP$ (P90D)": np.round(gp_p90d, 2),
        "年化 GP$": np.round(ann_gp, 2),
        "毛利率 GP%": gp_pct,
        "店舖庫存成本 (CM)": np.round(shop_val, 2),
        "倉庫庫存成本 (CM)": np.round(wh_val, 2),
        "全線庫存成本 (CM)": np.round(full_val, 2),
        "積壓庫存成本 (Excess)": np.round(excess_val, 2),
        "全線庫存件數 (CM)": np.round(tot_qty, 0),
        "全線周轉天數 (90D COGS)": np.round(tot_turnday, 1),
        "店舖周轉天數 (90D COGS)": np.round(shop_turnday, 1),
        "全線 GMROI (含倉庫)": np.round(gmroi_full, 2),
        "店舖 GMROI (對照)": np.round(gmroi_shop, 2),
    })

    # 於每個 MCH2 內對活躍 SKU 計算 Pareto（銷售額 & 毛利）與 GP% 中位數
    active_idx = sku_df.index[~is_disc]
    active_view = sku_df.loc[active_idx]
    gp_pareto_col = "GP$ (P90D)" if active_view["GP$ (P90D)"].notna().any() else "Sold Qty (P90D)"

    core_sales_flags = pd.Series(False, index=sku_df.index, dtype=bool)
    core_gp_flags = pd.Series(False, index=sku_df.index, dtype=bool)
    knee_sales_flags = pd.Series(False, index=sku_df.index, dtype=bool)
    knee_gp_flags = pd.Series(False, index=sku_df.index, dtype=bool)

    core_sales_flags.loc[active_idx] = _compute_pareto_flags(active_view, "MCH2", "Net Sales (P90D)", core_pct)
    core_gp_flags.loc[active_idx] = _compute_pareto_flags(active_view, "MCH2", gp_pareto_col, core_pct)
    knee_sales_flags.loc[active_idx] = _compute_pareto_flags(active_view, "MCH2", "Net Sales (P90D)", knee_pct)
    knee_gp_flags.loc[active_idx] = _compute_pareto_flags(active_view, "MCH2", gp_pareto_col, knee_pct)

    mch2_med_gp = (
        active_view.groupby("MCH2", sort=False)["毛利率 GP%"]
        .median()
        .reindex(sku_df["MCH2"].values)
        .to_numpy(dtype="float64")
    )

    tiers = np.empty(len(sku_df), dtype="object")
    reasons = np.empty(len(sku_df), dtype="object")
    watch_healthy = np.zeros(len(sku_df), dtype="int32")

    cs_arr = core_sales_flags.to_numpy()
    cg_arr = core_gp_flags.to_numpy()
    in_knee = (knee_sales_flags | knee_gp_flags).to_numpy()
    core_pct_int = int(round(core_pct * 100))
    knee_pct_int = int(round(knee_pct * 100))

    for i in range(len(sku_df)):
        if is_disc[i]:
            tiers[i] = ASSORT_TIER_DISCONTINUED
            reasons[i] = "Item Status 為 Discontinued，不計入理想 SKU，建議清理餘貨"
            continue
        if is_mc[i]:
            tiers[i] = ASSORT_TIER_MUST_CARRY
            reasons[i] = "列於公司 Must Carry 清單，強制保留"
            continue
        if is_new_sku[i]:
            tiers[i] = ASSORT_TIER_NEW
            reasons[i] = f"上市不滿 {new_sku_days} 日，處於新品保護觀察期"
            continue

        pl_i = bool(is_pl[i])
        eff_min_qty = min_monthly_qty_per_shop * (pl_relax_factor if (protect_private_label and pl_i) else 1.0)
        eff_min_gmroi = min_gmroi * (pl_relax_factor if (protect_private_label and pl_i) else 1.0)

        g_val = gmroi_full[i]
        has_g = bool(np.isfinite(g_val))
        gmroi_ok = (g_val >= eff_min_gmroi) if has_g else True
        qty_ok = monthly_qty_per_shop[i] >= eff_min_qty
        has_sales = (net_sales_p90d[i] > 0) or (sold_p90d[i] > 0)

        # 1. 核心保留
        if (cs_arr[i] or cg_arr[i]) and has_sales and gmroi_ok:
            tiers[i] = ASSORT_TIER_CORE
            parts = []
            if cs_arr[i]:
                parts.append(f"金額 Top {core_pct_int}%")
            if cg_arr[i]:
                parts.append(f"毛利 Top {core_pct_int}%")
            if has_g:
                parts.append(f"全線 GMROI {g_val:.2f} 達標")
            reasons[i] = "MCH2 內核心主力（" + "、".join(parts) + "）"
            continue

        # 2. 高毛利／PL 策略保護
        gp_i = gp_pct[i]
        med_i = mch2_med_gp[i]
        pl_prot = protect_private_label and pl_i and has_sales and (qty_ok or gmroi_ok) and in_knee[i]
        high_gp_prot = (
            in_knee[i]
            and has_sales
            and np.isfinite(gp_i)
            and np.isfinite(med_i)
            and gp_i >= med_i
            and has_g
            and g_val >= min_gmroi * 1.2
        )
        if pl_prot or high_gp_prot:
            tiers[i] = ASSORT_TIER_PL_HIGH_GP
            if pl_prot:
                reasons[i] = "Private Label 策略保護（放寬門檻後達標，高毛利差異化品項）"
            else:
                reasons[i] = f"毛利率（{gp_i * 100:.1f}%）高於同 MCH2 中位數且全線 GMROI（{g_val:.2f}）優良"
            continue

        # 3. 觀察優化（Top core%–knee% 過渡區，或入核心但 GMROI 不足）
        if in_knee[i] and has_sales:
            tiers[i] = ASSORT_TIER_WATCH
            td_i = tot_turnday[i]
            if qty_ok or (np.isfinite(td_i) and td_i <= 120.0):
                watch_healthy[i] = 1
            zs_r = zero_sales_shop_ratio[i]
            if (cs_arr[i] or cg_arr[i]) and has_g and not gmroi_ok:
                reasons[i] = f"雖入 Top {core_pct_int}% 但全線 GMROI（{g_val:.2f}）低於門檻（{eff_min_gmroi:.2f}），需檢討庫存或毛利"
            elif np.isfinite(zs_r) and zs_r >= 0.40:
                reasons[i] = f"位於過渡區且零銷積壓店偏高（{zs_r * 100:.0f}%），建議縮減鋪貨店數"
            else:
                reasons[i] = f"位於 Top {core_pct_int}%–{knee_pct_int}% 過渡區，建議優化庫存或縮減鋪貨"
            continue

        # 4. 長尾精簡候選
        tiers[i] = ASSORT_TIER_TAIL
        if not has_sales:
            reasons[i] = "成熟 SKU 過去 90 日零銷售，建議列為精簡淘汰候選"
        else:
            reasons[i] = f"落於 MCH2 最後 {100 - knee_pct_int}% 長尾（金額與毛利皆未入 Top {knee_pct_int}%），建議精簡"

    sku_df.insert(14, "保留分級", tiers)
    sku_df.insert(15, "保留／精簡原因", reasons)
    sku_df["__watch_healthy__"] = watch_healthy
    sku_df[f"MCH2 金額 Top {core_pct_int}%"] = np.where(cs_arr, "是", "否")
    sku_df[f"MCH2 毛利 Top {core_pct_int}%"] = np.where(cg_arr, "是", "否")
    sku_df[f"MCH2 效率轉折點 Top {knee_pct_int}%"] = np.where(in_knee, "是", "否")

    tier_rank = {t: idx for idx, t in enumerate(ASSORT_TIER_ORDER)}
    sku_df["__tr__"] = sku_df["保留分級"].map(tier_rank).fillna(99)
    sku_df = sku_df.sort_values(["__tr__", "年化 Net Sales"], ascending=[True, False], kind="mergesort").drop(columns=["__tr__"]).reset_index(drop=True)

    # 彙總表：先算 MCH2 取得精確上下限，再向上彙總至 Cate（保證 100% 一致）
    mch2_df = _build_group_summary(
        sku_df,
        ["Adj. MCH1", "MCH2"],
        core_pct=core_pct,
        knee_pct=knee_pct,
        new_sku_buffer_pct=new_sku_buffer_pct,
        min_gmroi=min_gmroi,
        include_pl_flag=False,
        include_pl_counts=True,
        include_action_col="mch2",
    )
    mch2_targets: dict[tuple[str, str], tuple[int, int]] = {}
    if not mch2_df.empty:
        for _, r in mch2_df.iterrows():
            if r["Adj. MCH1"] == "總計":
                continue
            mch2_targets[(str(r["Adj. MCH1"]), str(r["MCH2"]))] = (
                int(r["建議理想 SKU 下限"]),
                int(r["建議理想 SKU 上限"]),
            )

    cate_df = _build_group_summary(
        sku_df,
        ["Adj. MCH1"],
        core_pct=core_pct,
        knee_pct=knee_pct,
        new_sku_buffer_pct=new_sku_buffer_pct,
        min_gmroi=min_gmroi,
        mch2_targets=mch2_targets,
        include_pl_flag=False,
        include_pl_counts=True,
        include_action_col="mch2",
    )

    sst_df = _build_group_summary(
        sku_df,
        ["Adj. SST"],
        core_pct=core_pct,
        knee_pct=knee_pct,
        new_sku_buffer_pct=new_sku_buffer_pct,
        min_gmroi=min_gmroi,
        include_pl_flag=True,
        include_pl_counts=False,
        include_action_col=None,
    )

    sku_pl = sku_df.copy()
    sku_pl["Private Label 分類"] = np.where(
        sku_pl["是否 Private Label"] == "是",
        "Private Label（自家品牌）",
        "非 Private Label（代理／其他）",
    )
    pl_compare_df = _build_group_summary(
        sku_pl,
        ["Private Label 分類"],
        core_pct=core_pct,
        knee_pct=knee_pct,
        new_sku_buffer_pct=new_sku_buffer_pct,
        min_gmroi=min_gmroi,
        include_pl_flag=False,
        include_pl_counts=False,
        include_action_col=None,
    )

    cross_df = _build_group_summary(
        sku_df,
        ["Adj. MCH1", "MCH2", "Adj. SST"],
        core_pct=core_pct,
        knee_pct=knee_pct,
        new_sku_buffer_pct=new_sku_buffer_pct,
        min_gmroi=min_gmroi,
        include_pl_flag=True,
        include_pl_counts=False,
        include_action_col="cross",
    )

    # 移除內部暫存欄
    sku_df = sku_df.drop(columns=["__watch_healthy__"])

    cate_tot = cate_df.iloc[-1] if not cate_df.empty else {}
    active_total = int(cate_tot.get("現有活躍 SKU 數", 0)) if len(cate_tot) else 0
    ideal_lo_total = int(cate_tot.get("建議理想 SKU 下限", 0)) if len(cate_tot) else 0
    ideal_hi_total = int(cate_tot.get("建議理想 SKU 上限", 0)) if len(cate_tot) else 0
    cut_hi_total = int(cate_tot.get("建議精簡 SKU 數 (按上限)", 0)) if len(cate_tot) else 0
    tail_cnt_total = int((sku_df["保留分級"] == ASSORT_TIER_TAIL).sum())
    tail_stock_total = float(sku_df.loc[sku_df["保留分級"] == ASSORT_TIER_TAIL, "全線庫存成本 (CM)"].fillna(0.0).sum())
    pl_active_total = int(((sku_df["是否 Private Label"] == "是") & (sku_df["保留分級"] != ASSORT_TIER_DISCONTINUED)).sum())

    pl_row = pl_compare_df[pl_compare_df["Private Label 分類"].str.startswith("Private Label")]
    non_pl_row = pl_compare_df[pl_compare_df["Private Label 分類"].str.startswith("非 Private Label")]

    stats = {
        "total_skus": int(len(sku_df)),
        "active_skus": active_total,
        "discontinued_skus": int((sku_df["保留分級"] == ASSORT_TIER_DISCONTINUED).sum()),
        "pl_active_skus": pl_active_total,
        "ideal_lo": ideal_lo_total,
        "ideal_hi": ideal_hi_total,
        "cut_by_hi": cut_hi_total,
        "cut_pct_hi": _safe_ratio(cut_hi_total, active_total),
        "tail_skus": tail_cnt_total,
        "tail_stock_cm": round(tail_stock_total, 2),
        "ann_net_sales": float(cate_tot.get("年化 Net Sales", 0.0)) if len(cate_tot) else 0.0,
        "ann_gp": float(cate_tot.get("年化 GP$", np.nan)) if len(cate_tot) and pd.notna(cate_tot.get("年化 GP$")) else np.nan,
        "gp_pct": float(cate_tot.get("毛利率 GP%", np.nan)) if len(cate_tot) and pd.notna(cate_tot.get("毛利率 GP%")) else np.nan,
        "gmroi_full": float(cate_tot.get("全線 GMROI (含倉庫)", np.nan)) if len(cate_tot) and pd.notna(cate_tot.get("全線 GMROI (含倉庫)")) else np.nan,
        "gmroi_shop": float(cate_tot.get("店舖 GMROI (對照)", np.nan)) if len(cate_tot) and pd.notna(cate_tot.get("店舖 GMROI (對照)")) else np.nan,
        "full_stock_cm": float(cate_tot.get("全線庫存成本 (CM)", 0.0)) if len(cate_tot) else 0.0,
        "pl_gp_pct": float(pl_row["毛利率 GP%"].iloc[0]) if not pl_row.empty and pd.notna(pl_row["毛利率 GP%"].iloc[0]) else np.nan,
        "pl_gmroi_full": float(pl_row["全線 GMROI (含倉庫)"].iloc[0]) if not pl_row.empty and pd.notna(pl_row["全線 GMROI (含倉庫)"].iloc[0]) else np.nan,
        "non_pl_gp_pct": float(non_pl_row["毛利率 GP%"].iloc[0]) if not non_pl_row.empty and pd.notna(non_pl_row["毛利率 GP%"].iloc[0]) else np.nan,
        "non_pl_gmroi_full": float(non_pl_row["全線 GMROI (含倉庫)"].iloc[0]) if not non_pl_row.empty and pd.notna(non_pl_row["全線 GMROI (含倉庫)"].iloc[0]) else np.nan,
        "tier_counts": {t: int((sku_df["保留分級"] == t).sum()) for t in ASSORT_TIER_ORDER},
        "ref_date": ref_date.strftime("%Y-%m-%d"),
        "new_sku_days": new_sku_days,
        "new_sku_buffer_pct": new_sku_buffer_pct,
        "core_pct": core_pct,
        "knee_pct": knee_pct,
        "min_monthly_qty_per_shop": min_monthly_qty_per_shop,
        "min_gmroi": min_gmroi,
        "protect_private_label": protect_private_label,
        "pl_relax_factor": pl_relax_factor,
        "must_carry_count": len(mc_set),
        "exclude_staff_mac": exclude_staff_mac,
        "gp_source": gp_source,
        "sales_source": sales_source,
        "has_gp_data": has_gp_data,
        "excluded_non_retail_rows": excluded_non_retail,
    }

    tier_summary_df, tier_by_buyer_df = _build_tier_summary(sku_df)

    return {
        "sku_df": sku_df,
        "tier_summary_df": tier_summary_df,
        "tier_by_buyer_df": tier_by_buyer_df,
        "pl_compare_df": pl_compare_df,
        "sst_df": sst_df,
        "cate_df": cate_df,
        "mch2_df": mch2_df,
        "cross_df": cross_df,
        "stats": stats,
    }, warnings


_TIER_ACTION_HINTS = {
    ASSORT_TIER_MUST_CARRY: "強制保留，確保不斷貨並維持重點陳列",
    ASSORT_TIER_CORE: "公司核心主力，優先保障存貨供應與貨架資源",
    ASSORT_TIER_PL_HIGH_GP: "高毛利差異化品項，持續保護並強化推廣",
    ASSORT_TIER_NEW: "上市觀察期內，持續追蹤店均銷量與周轉表現",
    ASSORT_TIER_WATCH: "檢討倉庫水位、縮減零銷鋪貨店數或重議毛利",
    ASSORT_TIER_TAIL: "建議停止補貨、分批促銷清貨並執行一進一出",
    ASSORT_TIER_DISCONTINUED: "不計入理想 SKU，優先清理餘貨",
}


def _build_tier_summary(sku_df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    """建立「保留分級總覽」及「各 Buyer × 保留分級分佈」兩張 Summary 分析表。"""
    if sku_df.empty:
        return pd.DataFrame(), pd.DataFrame()

    total_skus = int(len(sku_df))
    active_mask = sku_df["保留分級"] != ASSORT_TIER_DISCONTINUED
    active_total = int(active_mask.sum())
    total_ann_sales = float(sku_df["年化 Net Sales"].fillna(0.0).sum())
    has_gp = sku_df["年化 GP$"].notna().any()
    total_ann_gp = float(sku_df["年化 GP$"].fillna(0.0).sum()) if has_gp else np.nan
    total_full_val = float(sku_df["全線庫存成本 (CM)"].fillna(0.0).sum())

    rows: list[dict[str, Any]] = []
    for tier in ASSORT_TIER_ORDER:
        g = sku_df[sku_df["保留分級"] == tier]
        cnt = int(len(g))
        is_act_tier = tier != ASSORT_TIER_DISCONTINUED
        pl_cnt = int((g["是否 Private Label"] == "是").sum())
        ann_sales = float(g["年化 Net Sales"].fillna(0.0).sum())
        ann_gp = float(g["年化 GP$"].fillna(0.0).sum()) if has_gp else np.nan
        gp_pct = _safe_ratio(ann_gp, ann_sales) if has_gp else np.nan
        full_val = float(g["全線庫存成本 (CM)"].fillna(0.0).sum())
        shop_val = float(g["店舖庫存成本 (CM)"].fillna(0.0).sum())
        wh_val = float(g["倉庫庫存成本 (CM)"].fillna(0.0).sum())
        excess_val = float(g["積壓庫存成本 (Excess)"].fillna(0.0).sum())
        gmroi_full = _safe_ratio(ann_gp, full_val) if has_gp else np.nan
        gmroi_shop = _safe_ratio(ann_gp, shop_val) if has_gp else np.nan

        rows.append({
            "保留分級": tier,
            "SKU 數": cnt,
            "佔總 SKU %": _safe_ratio(cnt, total_skus),
            "佔活躍 SKU %": _safe_ratio(cnt, active_total) if is_act_tier else np.nan,
            "Private Label 數": pl_cnt,
            "年化 Net Sales": round(ann_sales, 2),
            "銷售佔比 %": _safe_ratio(ann_sales, total_ann_sales),
            "年化 GP$": round(ann_gp, 2) if pd.notna(ann_gp) else np.nan,
            "毛利佔比 %": _safe_ratio(ann_gp, total_ann_gp) if has_gp else np.nan,
            "毛利率 GP%": gp_pct,
            "全線庫存成本 (CM)": round(full_val, 2),
            "庫存成本佔比 %": _safe_ratio(full_val, total_full_val),
            "店舖庫存成本 (CM)": round(shop_val, 2),
            "倉庫庫存成本 (CM)": round(wh_val, 2),
            "積壓庫存成本 (Excess)": round(excess_val, 2),
            "全線 GMROI (含倉庫)": round(gmroi_full, 2) if pd.notna(gmroi_full) else np.nan,
            "店舖 GMROI (對照)": round(gmroi_shop, 2) if pd.notna(gmroi_shop) else np.nan,
            "管理行動建議": _TIER_ACTION_HINTS.get(tier, ""),
        })

    t_shop_val = float(sku_df["店舖庫存成本 (CM)"].fillna(0.0).sum())
    t_wh_val = float(sku_df["倉庫庫存成本 (CM)"].fillna(0.0).sum())
    t_excess_val = float(sku_df["積壓庫存成本 (Excess)"].fillna(0.0).sum())
    rows.append({
        "保留分級": "總計",
        "SKU 數": total_skus,
        "佔總 SKU %": 1.0 if total_skus > 0 else np.nan,
        "佔活躍 SKU %": 1.0 if active_total > 0 else np.nan,
        "Private Label 數": int((sku_df["是否 Private Label"] == "是").sum()),
        "年化 Net Sales": round(total_ann_sales, 2),
        "銷售佔比 %": 1.0 if total_ann_sales > 0 else np.nan,
        "年化 GP$": round(total_ann_gp, 2) if pd.notna(total_ann_gp) else np.nan,
        "毛利佔比 %": 1.0 if (has_gp and total_ann_gp > 0) else np.nan,
        "毛利率 GP%": _safe_ratio(total_ann_gp, total_ann_sales) if has_gp else np.nan,
        "全線庫存成本 (CM)": round(total_full_val, 2),
        "庫存成本佔比 %": 1.0 if total_full_val > 0 else np.nan,
        "店舖庫存成本 (CM)": round(t_shop_val, 2),
        "倉庫庫存成本 (CM)": round(t_wh_val, 2),
        "積壓庫存成本 (Excess)": round(t_excess_val, 2),
        "全線 GMROI (含倉庫)": round(_safe_ratio(total_ann_gp, total_full_val), 2) if (has_gp and total_full_val > 0) else np.nan,
        "店舖 GMROI (對照)": round(_safe_ratio(total_ann_gp, t_shop_val), 2) if (has_gp and t_shop_val > 0) else np.nan,
        "管理行動建議": "",
    })
    tier_summary_df = pd.DataFrame(rows)

    # ② 各 Buyer × 保留分級分佈
    buyer_rows: list[dict[str, Any]] = []
    buyers_sorted = sorted(sku_df["Buyer"].dropna().unique(), key=extract_buyer_number)
    for b in buyers_sorted:
        g = sku_df[sku_df["Buyer"] == b]
        vc = g["保留分級"].value_counts().to_dict()
        act_cnt = int((g["保留分級"] != ASSORT_TIER_DISCONTINUED).sum())
        tail_cnt = int(vc.get(ASSORT_TIER_TAIL, 0))
        tail_val = float(g.loc[g["保留分級"] == ASSORT_TIER_TAIL, "全線庫存成本 (CM)"].fillna(0.0).sum())
        b_gp = float(g["年化 GP$"].fillna(0.0).sum()) if has_gp else np.nan
        b_full = float(g["全線庫存成本 (CM)"].fillna(0.0).sum())
        brow: dict[str, Any] = {"Buyer": b}
        for t in ASSORT_TIER_ORDER:
            brow[t] = int(vc.get(t, 0))
        brow["現有活躍 SKU 數"] = act_cnt
        brow["長尾佔活躍 %"] = _safe_ratio(tail_cnt, act_cnt)
        brow["長尾全線庫存成本 (CM)"] = round(tail_val, 2)
        brow["全線 GMROI (含倉庫)"] = round(_safe_ratio(b_gp, b_full), 2) if (has_gp and b_full > 0) else np.nan
        buyer_rows.append(brow)

    if buyer_rows:
        tot_b: dict[str, Any] = {"Buyer": "總計"}
        for t in ASSORT_TIER_ORDER:
            tot_b[t] = int((sku_df["保留分級"] == t).sum())
        tot_tail = tot_b[ASSORT_TIER_TAIL]
        tot_tail_val = float(sku_df.loc[sku_df["保留分級"] == ASSORT_TIER_TAIL, "全線庫存成本 (CM)"].fillna(0.0).sum())
        tot_b["現有活躍 SKU 數"] = active_total
        tot_b["長尾佔活躍 %"] = _safe_ratio(tot_tail, active_total)
        tot_b["長尾全線庫存成本 (CM)"] = round(tot_tail_val, 2)
        tot_b["全線 GMROI (含倉庫)"] = round(_safe_ratio(total_ann_gp, total_full_val), 2) if (has_gp and total_full_val > 0) else np.nan
        buyer_rows.append(tot_b)
    tier_by_buyer_df = pd.DataFrame(buyer_rows)

    return tier_summary_df, tier_by_buyer_df


# ─── Excel 美化匯出 ──────────────────────────────────────────────────────────

_HDR_FILL = PatternFill("solid", start_color="1F4E78")
_HDR_FONT = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
_SUB_FILL = PatternFill("solid", start_color="0077A3")
_SUB_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
_TOT_FILL = PatternFill("solid", start_color="D9E1F2")
_TOT_FONT = Font(name="Calibri", size=10, bold=True, color="1A1A2E")
_BODY_FONT = Font(name="Calibri", size=10)
_BOLD_FONT = Font(name="Calibri", size=10, bold=True)
_PL_FILL = PatternFill("solid", start_color="FFC000")
_GMROI_GOOD_FILL = PatternFill("solid", start_color="C6EFCE")
_GMROI_LOW_FILL = PatternFill("solid", start_color="FFC7CE")
_THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9"),
)

_TIER_FILLS = {
    ASSORT_TIER_MUST_CARRY: PatternFill("solid", start_color="BDD7EE"),
    ASSORT_TIER_CORE: PatternFill("solid", start_color="C6EFCE"),
    ASSORT_TIER_PL_HIGH_GP: PatternFill("solid", start_color="FFE699"),
    ASSORT_TIER_NEW: PatternFill("solid", start_color="DDEBF7"),
    ASSORT_TIER_WATCH: PatternFill("solid", start_color="FCE4D6"),
    ASSORT_TIER_TAIL: PatternFill("solid", start_color="FFC7CE"),
    ASSORT_TIER_DISCONTINUED: PatternFill("solid", start_color="D9D9D9"),
}


def _col_num_fmt(col_name: str) -> str | None:
    if col_name.endswith("%") or "佔比" in col_name or "率" in col_name:
        return "0.0%"
    if "GMROI" in col_name or col_name == "店均月銷量":
        return "#,##0.00"
    if "周轉天數" in col_name:
        return "#,##0.0"
    if any(k in col_name for k in ("Net Sales", "GP$", "庫存成本")):
        return "#,##0"
    if any(k in col_name for k in ("SKU 數", "活躍數", "Label 數", "店舖數", "店數", "件數", "Sold Qty", "下限", "上限")) or col_name in ASSORT_TIER_ORDER:
        return "#,##0"
    return None


def _auto_fit_columns(ws, max_width: int = 34) -> None:
    for col in ws.columns:
        max_len = 8
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.value is None:
                continue
            txt = str(cell.value)
            # 全形字元以寬度 2 估算
            w = sum(2 if ord(ch) > 0x2E7F else 1 for ch in txt)
            if w > max_len:
                max_len = w
        ws.column_dimensions[col_letter].width = min(max_len + 3, max_width)


def _write_table(
    ws,
    df: pd.DataFrame,
    *,
    start_row: int = 1,
    section_title: str | None = None,
    highlight_pl_row: bool = False,
    highlight_gmroi: bool = True,
    highlight_tier_col: bool = False,
    min_gmroi: float = 1.0,
    freeze_cell: str | None = None,
) -> int:
    r = start_row
    ncols = max(len(df.columns), 1)
    if section_title:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncols)
        c = ws.cell(row=r, column=1, value=section_title)
        c.fill = _SUB_FILL
        c.font = _SUB_FONT
        c.alignment = Alignment(vertical="center", horizontal="left")
        ws.row_dimensions[r].height = 24
        r += 1

    if df.empty:
        ws.cell(row=r, column=1, value="（無資料）").font = _BODY_FONT
        return r + 2

    hdr_row = r
    cols = list(df.columns)
    for ci, col_name in enumerate(cols, 1):
        cell = ws.cell(row=hdr_row, column=ci, value=col_name)
        cell.fill = _HDR_FILL
        cell.font = _HDR_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = _THIN_BORDER
    ws.row_dimensions[hdr_row].height = 34
    r += 1

    fmts = [_col_num_fmt(c) for c in cols]
    gmroi_idx = {ci for ci, c in enumerate(cols, 1) if "GMROI" in c}
    tier_idx = cols.index("保留分級") + 1 if (highlight_tier_col and "保留分級" in cols) else None
    sst_idx = cols.index("Adj. SST") + 1 if "Adj. SST" in cols else None
    pl_flag_idx = cols.index("是否 Private Label") + 1 if "是否 Private Label" in cols else None

    for row_vals in df.itertuples(index=False, name=None):
        is_total = str(row_vals[0]).strip() == "總計"
        is_pl_line = False
        if highlight_pl_row:
            if pl_flag_idx is not None and str(row_vals[pl_flag_idx - 1]).strip() == "是":
                is_pl_line = True
            elif "Private Label" in str(row_vals[0]) and not str(row_vals[0]).startswith("非 "):
                is_pl_line = True

        for ci, raw_v in enumerate(row_vals, 1):
            val = None if (isinstance(raw_v, float) and np.isnan(raw_v)) else raw_v
            cell = ws.cell(row=r, column=ci, value=val)
            cell.border = _THIN_BORDER
            cell.font = _TOT_FONT if is_total else _BODY_FONT
            if fmts[ci - 1] is not None and val is not None:
                cell.number_format = fmts[ci - 1]
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

            if is_total:
                cell.fill = _TOT_FILL
            else:
                if is_pl_line and ci in (1, sst_idx, pl_flag_idx):
                    cell.fill = _PL_FILL
                    cell.font = _BOLD_FONT
                if tier_idx is not None and ci == tier_idx and val in _TIER_FILLS:
                    cell.fill = _TIER_FILLS[val]
                    cell.font = _BOLD_FONT
                if highlight_gmroi and ci in gmroi_idx and isinstance(val, (int, float)):
                    if val >= min_gmroi * 1.5:
                        cell.fill = _GMROI_GOOD_FILL
                    elif val < min_gmroi:
                        cell.fill = _GMROI_LOW_FILL
        ws.row_dimensions[r].height = 20
        r += 1

    if freeze_cell:
        ws.freeze_panes = freeze_cell
    ws.auto_filter.ref = f"A{hdr_row}:{get_column_letter(ncols)}{r - 1}"
    return r + 1


def _write_guide(ws, stats: dict[str, Any]) -> None:
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 58
    ws.column_dimensions["C"].width = 62

    core_int = int(round(float(stats.get("core_pct", 0.80)) * 100))
    knee_int = int(round(float(stats.get("knee_pct", 0.95)) * 100))
    tail_int = max(1, 100 - knee_int)
    new_days = int(stats.get("new_sku_days", 90))
    buf_int = int(round(float(stats.get("new_sku_buffer_pct", 0.12)) * 100))
    min_qty = float(stats.get("min_monthly_qty_per_shop", 1.0))
    min_gmroi = float(stats.get("min_gmroi", 1.0))
    pl_on = bool(stats.get("protect_private_label", True))
    pl_relax = int(round(float(stats.get("pl_relax_factor", 0.5)) * 100))

    r = 1
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
    c = ws.cell(row=r, column=1, value="公司級 SKU 理想數量與真實 GMROI 分析（By SKU 管理層報表）")
    c.font = Font(name="Calibri", size=15, bold=True, color="1A1A2E")
    ws.row_dimensions[r].height = 28
    r += 1

    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
    c = ws.cell(row=r, column=1, value="先看 Adj. SST（Private Label 優先），再按 Cate（Adj. MCH1）與 MCH（MCH2）計算理想 SKU 區間與 GMROI")
    c.font = Font(name="Calibri", size=10, italic=True, color="6B7280")
    ws.row_dimensions[r].height = 20
    r += 2

    def _sec(title: str):
        nonlocal r
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        cell = ws.cell(row=r, column=1, value=title)
        cell.fill = _SUB_FILL
        cell.font = _SUB_FONT
        cell.alignment = Alignment(vertical="center")
        ws.row_dimensions[r].height = 24
        r += 1

    _sec("① 本次執行參數與數據概覽")
    params = [
        ("毛利與銷售計算準則", f"{stats.get('gp_source', '')} ／ {stats.get('sales_source', '')}（年化係數 365 ÷ 90）"),
        ("Buyer 篩選範圍", f"僅計算 1 字頭 Retail Buyer（已自動剔除 2 字頭 SSDC、Z 字頭非銷售產品等共 {int(stats.get('excluded_non_retail_rows', 0)):,} 筆非 Retail 紀錄）"),
        ("GMROI 主指標與對照", "全線 GMROI（含倉庫）＝年化 GP$ ÷ Total Stock Value (CM)；對照：店舖 GMROI＝年化 GP$ ÷ Shop Stock Value (CM)"),
        ("新品保護基準日與天數", f"基準日 {stats.get('ref_date', '')}；上市 ≤ {new_days} 日歸為「新品保護」，理想 SKU 預留 +{buf_int}% 新品額度"),
        ("核心線／效率轉折點", f"核心線 Top {core_int}%（銷售額／毛利）；效率轉折點 Top {knee_int}%（最後 {tail_int}% 為長尾）"),
        ("單品最低產出門檻", f"店均月銷量 ≥ {min_qty:.1f} 件／店／月；全線 GMROI ≥ {min_gmroi:.2f}"),
        ("Private Label 策略保護", f"{'開啟' if pl_on else '關閉'}" + (f"（門檻放寬至 {pl_relax}%）" if pl_on else "")),
        ("全公司彙總結果", f"活躍 SKU {int(stats.get('active_skus', 0)):,} 個（PL {int(stats.get('pl_active_skus', 0)):,} 個）→ 建議理想區間 {int(stats.get('ideal_lo', 0)):,}–{int(stats.get('ideal_hi', 0)):,} 個（按上限可精簡 {int(stats.get('cut_by_hi', 0)):,} 個）"),
    ]
    for k, v in params:
        c1 = ws.cell(row=r, column=1, value=k)
        c1.font = _BOLD_FONT
        c1.fill = PatternFill("solid", start_color="E4EEF5")
        c1.border = _THIN_BORDER
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        c2 = ws.cell(row=r, column=2, value=v)
        c2.font = _BODY_FONT
        c2.border = _THIN_BORDER
        ws.cell(row=r, column=3).border = _THIN_BORDER
        c2.alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[r].height = 22
        r += 1
    r += 1

    _sec("② 核心計算與加總規則")
    notes = [
        f"1. 每個 SKU 先於所屬 MCH2 內判定唯一保留分級：停售待清 → 必留 (Must Carry) → 新品保護 (≤{new_days}日) → 核心保留（金額或毛利 Top {core_int}% 且全線 GMROI 達標）→ 高毛利／PL策略保護 → 觀察優化 → 長尾精簡候選（最後 {tail_int}% 或 90 日零銷售）。",
        f"2. 理想 SKU 區間：每個 MCH2 下限＝（必留＋核心保留＋高毛利／PL策略保護）× (1＋{buf_int}%)；上限再納入達標過渡品（店均月銷達標或全線周轉 ≤ 120 日）。Cate（Adj. MCH1）與全公司總計由下屬 MCH2 精確加總，保證三表 100% 對齊。",
        "3. 各彙總表（Adj. SST／Cate／MCH2／交叉表）的 GMROI 皆以「全組年化 GP$ 合計 ÷ 全組庫存成本合計」加權計算，避免個別低庫存單品扭曲平均值。",
        "4. 庫存成本採當月快照（Total Stock Value (CM)／Shop Stock Value (CM)）；落實精簡上限時建議配合各店型貨架陳列容量及新品「一進一出」機制執行。",
    ]
    for line in notes:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        cell = ws.cell(row=r, column=1, value=line)
        cell.font = _BODY_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[r].height = 30
        r += 1
    r += 1

    _sec("③ 工作表導讀（依管理層閱讀優先序）")
    sheets = [
        ("GMROI 說明與範例", "圖解什麼是 GMROI、四大營運影響、4 款虛擬美妝 SKU 對比，以及核心線／效率轉折點／店均月銷／最低 GMROI 設定影響。", "會議簡報或同事初次閱覽報表時，可先參閱此頁以掌握核心概念與參數邏輯。"),
        ("保留分級 Summary", "按保留分級彙總全公司 SKU 數、銷售／毛利／存貨佔比與 GMROI，並附各 Buyer × 保留分級分佈。", "管理層一覽全局結構，並快速鎖定長尾佔比偏高的 Buyer 優先跟進。"),
        ("Adj. SST 分析", "首看 Private Label vs 非 Private Label 兩大類毛利率與 GMROI 對比，再看各 Adj. SST 明細。", "橙底標示 Private Label，優先確認其毛利優勢。"),
        ("Cate 理想數量 (Adj. MCH1)", "按大類（Cate）呈現活躍 SKU、全線／店舖 GMROI、長尾庫存成本與建議理想 SKU 區間。", "適合直接向管理層匯報「公司理想 SKU 總量（By Cate）」。"),
        ("MCH 理想數量 (MCH2)", "按中類（MCH2）拆解集中度、效率轉折點、GMROI、各分級 SKU 數、理想區間與管理行動建議。", "供採購部訂立各 MCH2 的 SKU 上限（Cap）與新品配額。"),
        ("MCH × Adj. SST 交叉", "以 MCH2 × Adj. SST 雙軸呈現每格的毛利率、全線 GMROI 與保留評估建議。", "直接回答「哪類 MCH × SST 應該保留、哪類應優先精簡」。"),
        ("SKU 保留建議明細", "全公司每個 SKU 一列，附毛利率、全線／店舖 GMROI、鋪貨與零銷積壓店數、保留分級與原因。", "保留 MC 欄作細項參考，可按 Buyer／MCH2 篩選落實。"),
    ]
    for ci, h in enumerate(("工作表名稱", "主要內容", "建議使用方式"), 1):
        hc = ws.cell(row=r, column=ci, value=h)
        hc.fill = _HDR_FILL
        hc.font = _HDR_FONT
        hc.alignment = Alignment(horizontal="center", vertical="center")
        hc.border = _THIN_BORDER
    ws.row_dimensions[r].height = 24
    r += 1
    for s_name, s_desc, s_tip in sheets:
        for ci, val in enumerate((s_name, s_desc, s_tip), 1):
            sc = ws.cell(row=r, column=ci, value=val)
            sc.font = _BOLD_FONT if ci == 1 else _BODY_FONT
            sc.alignment = Alignment(wrap_text=True, vertical="center")
            sc.border = _THIN_BORDER
        ws.row_dimensions[r].height = 28
        r += 1


def _write_gmroi_guide_sheet(ws, stats: dict[str, Any] | None = None, min_gmroi: float = 1.0) -> None:
    """建立「GMROI 說明與範例」工作表，含文字摘要、虛擬 SKU 範例表、四大參數設定影響與嵌入式圖解。"""
    stats = stats or {}
    core_int = int(round(float(stats.get("core_pct", 0.80)) * 100))
    knee_int = int(round(float(stats.get("knee_pct", 0.95)) * 100))
    tail_int = max(1, 100 - knee_int)
    min_qty = float(stats.get("min_monthly_qty_per_shop", 1.0))

    col_widths = {
        "A": 18, "B": 28, "C": 22, "D": 15, "E": 12, "F": 15,
        "G": 14, "H": 14, "I": 14, "J": 13, "K": 13, "L": 44,
    }
    for col_letter, w in col_widths.items():
        ws.column_dimensions[col_letter].width = w

    r = 1
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=12)
    c = ws.cell(row=r, column=1, value="GMROI 是什麼？四大核心參數與設定影響說明（附圖解與虛擬產品範例）")
    c.font = Font(name="Calibri", size=15, bold=True, color="1A1A2E")
    ws.row_dimensions[r].height = 28
    r += 1

    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=12)
    c = ws.cell(row=r, column=1, value="⚠️ 本頁所有產品與數字均為 100% 虛擬教學範例，不涉及任何真實 SKU 或公司機密數據。")
    c.font = Font(name="Calibri", size=10, italic=True, color="B3541E")
    ws.row_dimensions[r].height = 20
    r += 2

    def _sec(title: str):
        nonlocal r
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=12)
        cell = ws.cell(row=r, column=1, value=title)
        cell.fill = _SUB_FILL
        cell.font = _SUB_FONT
        cell.alignment = Alignment(vertical="center", horizontal="left")
        ws.row_dimensions[r].height = 24
        r += 1

    _sec("① 什麼是 GMROI？（毛利投資回報率）")
    intro_lines = [
        "• 核心意義：每投入 HK$1 庫存成本（置於店舖及倉庫的存貨），一年可為公司賺取多少 HK$ 毛利。數值愈高代表資金回報愈強；低於 1.0 代表一年未能收回本金。",
        "• 本報表公式：全線 GMROI（含倉庫，主指標）＝ 年化 GP$ ÷ 全線庫存成本 Total Stock Value (CM)；對照：店舖 GMROI ＝ 年化 GP$ ÷ 店舖庫存成本 Shop Stock Value (CM)。",
        "• 核心原理：GMROI ≈ 毛利率 (GP%) × 存貨周轉效率 —— 同時檢視「盈利能力」與「周轉速度」，避免單憑營業額或毛利率判斷的盲點。",
    ]
    for line in intro_lines:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=12)
        cell = ws.cell(row=r, column=1, value=line)
        cell.font = _BODY_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[r].height = 24
        r += 1
    r += 1

    _sec("② GMROI 對公司的 4 大直接影響")
    impact_lines = [
        "1. 現金流與資金效率：同樣 HK$1,000,000 庫存預算，投在 GMROI 0.80 產品一年只賺 $80 萬毛利；投在 GMROI 3.50 主力一年賺 $350 萬（相差 4.4 倍）。",
        "2. 揭露倉庫隱性積壓：對比「全線 GMROI」vs「店舖 GMROI」，可即時找出店舖表現尚可但倉庫囤貨過重的品項（如虛擬 SKU-C）。",
        "3. 決定理想 SKU 總量與貨架分配：清理低 GMROI 長尾品（如虛擬 SKU-D），釋放貨架與資金執行「一進一出」，讓位給高回報皇牌與新品。",
        f"4. 優化品牌組合（Private Label vs 代理）：高毛利自家品牌資金回報遠勝薄利品；本次分析最低全線 GMROI 門檻為 {min_gmroi:.2f}。",
    ]
    for line in impact_lines:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=12)
        cell = ws.cell(row=r, column=1, value=line)
        cell.font = _BODY_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[r].height = 24
        r += 1
    r += 1

    examples_df = get_virtual_gmroi_examples_df()
    r = _write_table(
        ws,
        examples_df,
        start_row=r,
        section_title="③ 4 款虛擬美妝 SKU 實戰對比（100% 虛擬產品，僅作教學示範）",
        highlight_pl_row=False,
        highlight_gmroi=True,
        min_gmroi=min_gmroi,
    )

    _sec(
        f"④ 四大核心參數說明與設定影響（本次設定：核心線 Top {core_int}%｜效率轉折點 Top {knee_int}%（長尾 {tail_int}%）｜"
        f"店均月銷 ≥ {min_qty:.1f} 件／店／月｜最低全線 GMROI ≥ {min_gmroi:.2f}）"
    )
    params_df = get_params_guide_df()
    # 以 12 欄版面兩兩合併寫入 6 欄參數對照表，確保長文字清晰易讀
    col_spans = [(1, 2), (3, 3), (4, 6), (7, 8), (9, 10), (11, 12)]
    p_cols = list(params_df.columns)
    for (c_start, c_end), h_txt in zip(col_spans, p_cols):
        if c_end > c_start:
            ws.merge_cells(start_row=r, start_column=c_start, end_row=r, end_column=c_end)
        hc = ws.cell(row=r, column=c_start, value=h_txt)
        hc.fill = _HDR_FILL
        hc.font = _HDR_FONT
        hc.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for ci in range(c_start, c_end + 1):
            ws.cell(row=r, column=ci).border = _THIN_BORDER
    ws.row_dimensions[r].height = 26
    r += 1

    for row_vals in params_df.itertuples(index=False, name=None):
        for idx_c, ((c_start, c_end), val) in enumerate(zip(col_spans, row_vals)):
            if c_end > c_start:
                ws.merge_cells(start_row=r, start_column=c_start, end_row=r, end_column=c_end)
            sc = ws.cell(row=r, column=c_start, value=val)
            sc.font = _BOLD_FONT if idx_c == 0 else _BODY_FONT
            sc.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            if idx_c == 0:
                sc.fill = PatternFill("solid", start_color="E4EEF5")
            for ci in range(c_start, c_end + 1):
                ws.cell(row=r, column=ci).border = _THIN_BORDER
        ws.row_dimensions[r].height = 54
        r += 1
    r += 1

    # 嵌入圖解 PNG（需要 Pillow；若環境缺少則安全略過）
    imgs = [
        ("圖 1：什麼是 GMROI？公式與健康區間圖解", GMROI_IMAGE_CONCEPT),
        ("圖 2：4 款虛擬美妝 SKU 全線 GMROI 實戰對比", GMROI_IMAGE_EXAMPLES),
        ("圖 3：GMROI 決策四象限、四大營運影響與 HK$100 萬資金效率對比", GMROI_IMAGE_IMPACT),
        ("圖 4：Pareto 累計貢獻曲線示意圖與四大核心參數調高／調低設定影響", GMROI_IMAGE_PARAMS),
    ]
    try:
        from openpyxl.drawing.image import Image as XLImage
        from PIL import Image as PILImage

        _sec("⑤ 視覺圖解（GMROI 概念 × 虛擬產品範例 × 營運影響 × 四大核心參數與 Pareto 曲線）")
        target_w_px = 920
        for cap, img_path in imgs:
            if not img_path.exists():
                continue
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=12)
            cc = ws.cell(row=r, column=1, value=cap)
            cc.font = _BOLD_FONT
            ws.row_dimensions[r].height = 22
            r += 1

            with PILImage.open(img_path) as im:
                orig_w, orig_h = im.size
            scale = target_w_px / float(orig_w)
            disp_w = int(round(orig_w * scale))
            disp_h = int(round(orig_h * scale))

            xl_img = XLImage(str(img_path))
            xl_img.width = disp_w
            xl_img.height = disp_h
            ws.add_image(xl_img, f"A{r}")

            # 預留足夠行高（每預設行約 20px）避免圖片互相重疊
            rows_needed = max(1, int(math.ceil(disp_h / 20.0)) + 2)
            r += rows_needed
    except Exception:
        pass


def build_sku_assortment_wb(bundle: dict[str, Any]) -> Workbook:
    """建立 7 張美化工作表的公司級 SKU 理想數量與真實 GMROI Excel Workbook。"""
    stats = bundle.get("stats") or {}
    min_gmroi = float(stats.get("min_gmroi", 1.0))

    wb = Workbook()

    ws_guide = wb.active
    ws_guide.title = "說明"
    _write_guide(ws_guide, stats)

    ws_gmroi = wb.create_sheet("GMROI 說明與範例")
    _write_gmroi_guide_sheet(ws_gmroi, stats=stats, min_gmroi=min_gmroi)

    ws_tier = wb.create_sheet("保留分級 Summary")
    tier_next_r = _write_table(
        ws_tier,
        bundle.get("tier_summary_df", pd.DataFrame()),
        start_row=1,
        section_title="① 保留分級總覽（全公司 SKU 數、銷售／毛利／存貨佔比、GMROI 與管理行動建議）",
        highlight_gmroi=True,
        highlight_tier_col=True,
        min_gmroi=min_gmroi,
    )
    _write_table(
        ws_tier,
        bundle.get("tier_by_buyer_df", pd.DataFrame()),
        start_row=tier_next_r,
        section_title="② 各 Buyer × 保留分級 SKU 分佈（按 Buyer 檢視長尾佔比與全線 GMROI）",
        highlight_gmroi=True,
        min_gmroi=min_gmroi,
        freeze_cell=f"B{tier_next_r + 2}",
    )
    _auto_fit_columns(ws_tier, max_width=32)

    ws_sst = wb.create_sheet("Adj. SST 分析")
    next_r = _write_table(
        ws_sst,
        bundle.get("pl_compare_df", pd.DataFrame()),
        start_row=1,
        section_title="① Private Label vs 非 Private Label 總覽（優先檢視毛利率與全線 GMROI）",
        highlight_pl_row=True,
        highlight_gmroi=True,
        min_gmroi=min_gmroi,
    )
    _write_table(
        ws_sst,
        bundle.get("sst_df", pd.DataFrame()),
        start_row=next_r,
        section_title="② 各 Adj. SST 詳細分析（橙底標示 Private Label）",
        highlight_pl_row=True,
        highlight_gmroi=True,
        min_gmroi=min_gmroi,
        freeze_cell=f"B{next_r + 2}",
    )
    _auto_fit_columns(ws_sst, max_width=28)

    ws_cate = wb.create_sheet("Cate 理想數量 (Adj. MCH1)")
    _write_table(
        ws_cate,
        bundle.get("cate_df", pd.DataFrame()),
        start_row=1,
        section_title="各 Cate（Adj. MCH1）理想 SKU 數量與全線 GMROI（理想區間由下屬 MCH2 精確加總）",
        highlight_gmroi=True,
        min_gmroi=min_gmroi,
        freeze_cell="B3",
    )
    _auto_fit_columns(ws_cate, max_width=32)

    ws_mch2 = wb.create_sheet("MCH 理想數量 (MCH2)")
    _write_table(
        ws_mch2,
        bundle.get("mch2_df", pd.DataFrame()),
        start_row=1,
        section_title="各 MCH（MCH2）理想 SKU 數量、效率轉折點與管理行動建議",
        highlight_gmroi=True,
        min_gmroi=min_gmroi,
        freeze_cell="C3",
    )
    _auto_fit_columns(ws_mch2, max_width=34)

    ws_cross = wb.create_sheet("MCH × Adj. SST 交叉")
    _write_table(
        ws_cross,
        bundle.get("cross_df", pd.DataFrame()),
        start_row=1,
        section_title="MCH2 × Adj. SST 交叉矩陣（判斷哪類商品結構與定位應保留／精簡）",
        highlight_pl_row=True,
        highlight_gmroi=True,
        min_gmroi=min_gmroi,
        freeze_cell="D3",
    )
    _auto_fit_columns(ws_cross, max_width=32)

    ws_sku = wb.create_sheet("SKU 保留建議明細")
    _write_table(
        ws_sku,
        bundle.get("sku_df", pd.DataFrame()),
        start_row=1,
        section_title="全公司 SKU 保留建議明細（每 SKU 一列；保留 MC 欄作細項參考）",
        highlight_pl_row=True,
        highlight_gmroi=True,
        highlight_tier_col=True,
        min_gmroi=min_gmroi,
        freeze_cell="E3",
    )
    _auto_fit_columns(ws_sku, max_width=36)

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    return wb
