# -*- coding: utf-8 -*-
"""S27 全年（12 個月）公司級 SKU 理想數量與真實 GMROI 分析。

專為 RPT-S27 Weekly SKU Master Report（Cognos 雙層表頭）設計，相較 90 日 By SKU 報表之改良：
1. 採用完整 12 個月實際銷售額、COGS 與毛利（GP$ = Net Sales - COGS），消除單季淡旺季偏差。
2. 上市介乎新品保護期至 12 個月之貨品，按實際在售月數合理年化，避免低估半年度新品。
3. 同時計算近 3 個月（P3M）表現與全年趨勢對比，區分「季節性淡季」與「持續衰退」。
4. 支援 SUMMER／WINTER 季節品及節日品保護，避免淡季品被誤判淘汰。
5. 自動區分「實質活躍 SKU」、「休眠主檔（無銷無貨無單）」與「非活躍／待清」，確保理想 SKU 基數準確。
6. 第二層「問題診斷」與「管理處置象限」：以 0–100 問題分數、P1／P2／P3 等級、5 大處置象限及 14 類問題類型，列出明顯有問題的 SKU，
   並提供精簡情境模擬（清理積壓存貨／精簡長尾後之銷售、毛利保留率、存貨釋放與須取消在途訂單）。

所有文案均採用香港書面語。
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
from .sku_assortment_logic import (
    _BODY_FONT,
    _BOLD_FONT,
    _GMROI_GOOD_FILL,
    _GMROI_LOW_FILL,
    _HDR_FILL,
    _HDR_FONT,
    _PL_FILL,
    _PRIVATE_LABEL_TOKENS,
    _SUB_FILL,
    _SUB_FONT,
    _THIN_BORDER,
    _TOT_FILL,
    _TOT_FONT,
    _auto_fit_columns,
    _compute_pareto_flags,
    _is_private_label,
    _parse_launch_date_series,
    _safe_num,
    _safe_ratio,
    _write_gmroi_guide_sheet,
)

__all__ = [
    "S27_MODE_LABEL",
    "S27_TIER_MUST_CARRY",
    "S27_TIER_CORE",
    "S27_TIER_PL_HIGH_GP",
    "S27_TIER_SEASONAL",
    "S27_TIER_NEW",
    "S27_TIER_WATCH",
    "S27_TIER_TAIL",
    "S27_TIER_DORMANT",
    "S27_TIER_INACTIVE",
    "S27_TIER_ORDER",
    "S27_QUAD_ORDER",
    "get_s27_problem_guide_df",
    "read_s27_dataframe",
    "analyze_s27_assortment",
    "build_s27_assortment_wb",
]

S27_MODE_LABEL = "S27 全年SKU理想數量分析 (12個月)"

S27_TIER_MUST_CARRY = "必留 (Must Carry)"
S27_TIER_CORE = "核心保留"
S27_TIER_PL_HIGH_GP = "高毛利／PL策略保護"
S27_TIER_SEASONAL = "季節品保護 (SUMMER/WINTER)"
S27_TIER_NEW = "新品保護"
S27_TIER_WATCH = "觀察優化"
S27_TIER_TAIL = "長尾精簡候選"
S27_TIER_DORMANT = "休眠主檔 (無銷無貨無單)"
S27_TIER_INACTIVE = "非活躍／待清 (Discontinued/Pending)"

S27_TIER_ORDER = [
    S27_TIER_MUST_CARRY,
    S27_TIER_CORE,
    S27_TIER_PL_HIGH_GP,
    S27_TIER_SEASONAL,
    S27_TIER_NEW,
    S27_TIER_WATCH,
    S27_TIER_TAIL,
    S27_TIER_DORMANT,
    S27_TIER_INACTIVE,
]

_S27_TIER_FILLS = {
    S27_TIER_MUST_CARRY: PatternFill("solid", start_color="BDD7EE"),
    S27_TIER_CORE: PatternFill("solid", start_color="C6EFCE"),
    S27_TIER_PL_HIGH_GP: PatternFill("solid", start_color="FFE699"),
    S27_TIER_SEASONAL: PatternFill("solid", start_color="D9EAD3"),
    S27_TIER_NEW: PatternFill("solid", start_color="DDEBF7"),
    S27_TIER_WATCH: PatternFill("solid", start_color="FCE4D6"),
    S27_TIER_TAIL: PatternFill("solid", start_color="FFC7CE"),
    S27_TIER_DORMANT: PatternFill("solid", start_color="EDEDED"),
    S27_TIER_INACTIVE: PatternFill("solid", start_color="D9D9D9"),
}

# ─── 第二層分類：SKU 問題診斷（保留決策 × 健康狀態） ────────────────────────

S27_PROBLEM_P1 = "P1 嚴重"
S27_PROBLEM_P2 = "P2 優先"
S27_PROBLEM_P3 = "P3 監察"
S27_PROBLEM_OK = "正常"
S27_PROBLEM_NA = "— (不計)"

S27_PROBLEM_GRADE_ORDER = [
    S27_PROBLEM_P1,
    S27_PROBLEM_P2,
    S27_PROBLEM_P3,
    S27_PROBLEM_OK,
    S27_PROBLEM_NA,
]

# 管理處置象限（結合保留分級 × 問題等級，方便管理層及採購即時分派行動）
S27_QUAD_HEALTHY_CORE = "🟢 健康主力（維持供應）"
S27_QUAD_SICK_CORE = "🟡 帶病主力（保留但須即時介入）"
S27_QUAD_CUT_NOW = "🔴 立即停單清貨（長尾／停售＋嚴重問題）"
S27_QUAD_TUNE = "🟠 優化調整（觀察／輕微異常）"
S27_QUAD_CLEANUP = "⚪ 主檔清理（休眠／無貨停售）"

S27_QUAD_ORDER = [
    S27_QUAD_SICK_CORE,
    S27_QUAD_CUT_NOW,
    S27_QUAD_TUNE,
    S27_QUAD_HEALTHY_CORE,
    S27_QUAD_CLEANUP,
]

_S27_QUAD_FILLS = {
    S27_QUAD_HEALTHY_CORE: PatternFill("solid", start_color="C6EFCE"),
    S27_QUAD_SICK_CORE: PatternFill("solid", start_color="FFE699"),
    S27_QUAD_CUT_NOW: PatternFill("solid", start_color="F4B6B6"),
    S27_QUAD_TUNE: PatternFill("solid", start_color="FCE4D6"),
    S27_QUAD_CLEANUP: PatternFill("solid", start_color="EDEDED"),
}

_S27_QUAD_ACTION = {
    S27_QUAD_SICK_CORE: "不可輕易淘汰；即時介入處理毛利、倉庫積壓、倉店錯配或主力缺貨問題",
    S27_QUAD_CUT_NOW: "即時檢討取消在途採購單並安排清貨，優先釋放現金與貨架空間",
    S27_QUAD_TUNE: "縮減鋪貨分店數、檢討補貨批量或設 90 日觀察期決定去留",
    S27_QUAD_HEALTHY_CORE: "維持穩定供應與重點陳列，保障公司核心銷售與毛利",
    S27_QUAD_CLEANUP: "無現金佔用；於系統將休眠或無貨停售主檔轉為 Inactive",
}

S27_PT_LOW_MARGIN = "毛利偏低／負毛利"
S27_PT_DEAD_STOCK = "零銷積壓存貨"
S27_PT_TAIL_ON_ORDER = "長尾／低效仍有在途採購單"
S27_PT_INACTIVE_STOCK = "停售仍有存貨／在途"
S27_PT_HERO_OOS = "主力品缺貨預警"
S27_PT_OVERSTOCK = "存貨嚴重積壓"
S27_PT_WH_SHOP_MISMATCH = "倉店錯配（倉庫積壓／店舖缺貨）"
S27_PT_STOP_FLOW = "長期零銷售"
S27_PT_DISCOUNT = "高折扣低毛利"
S27_PT_MARGIN_DROP = "毛利惡化"
S27_PT_WIDE_DIST = "鋪貨範圍過廣"
S27_PT_NEW_FAIL = "新品表現未達標"
S27_PT_LOCKED = "倉庫鎖定存貨"
S27_PT_OVERLAP = "同質化末位"

S27_ABC_A_GRADES = frozenset({"A1", "A2", "A3"})

# 順序即「主要問題」優先級：越前越先歸因
_S27_PROBLEM_META: list[tuple[str, str, str]] = [
    (S27_PT_LOW_MARGIN, "12M 毛利率低於門檻（預設 < 15%；負毛利按金額即時列為 P1）", "檢討採購成本、售價與促銷深度；負毛利貨品應即時停止促銷性銷售"),
    (S27_PT_DEAD_STOCK, "12M 零銷售但仍有存貨成本（非新品、非試用裝）", "停止補貨，安排折扣、組合銷售或員工內購清貨，釋放存貨現金"),
    (S27_PT_TAIL_ON_ORDER, "長尾精簡候選，或非 A 類（A1/A2/A3）低 GMROI 兼存貨偏高（>6 個月可售或 >2 倍理想周轉）之觀察貨品仍有在途採購單", "立即審視能否取消、減單或延期，避免同時清理舊貨與購入新貨"),
    (S27_PT_INACTIVE_STOCK, "停售／休眠主檔仍有存貨、在途採購單或倉庫鎖定", "取消或延期在途訂單，清理餘貨後正式關閉主檔"),
    (S27_PT_HERO_OOS, "必留／核心／PL 主力貨品觸發缺貨預警（Code 1/2/3/4/8）", "優先催貨及調整分店補貨分配，防止高回報主力斷貨損失銷售"),
    (S27_PT_STOP_FLOW, "成熟非季節／非節日貨品連續 ≥ 6 個月零銷（12M 曾有銷售）", "確認是否斷貨或需求消失；評估轉停售並安排清貨"),
    (S27_PT_NEW_FAIL, "上市 91–240 日但店均月銷 < 0.5 件或有銷店舖 < 30%", "啟動新品 90 日檢討：加強推廣、調整陳列或及早淘汰"),
    (S27_PT_OVERSTOCK, "全線周轉 > 2 倍理想或存貨可售 > 24 個月，且存貨達門檻（預設 ≥ $10,000）", "暫停補貨並設定消化目標，檢討安全存貨與採購批量"),
    (S27_PT_WH_SHOP_MISMATCH, "倉庫存貨達門檻（預設 ≥ $10,000）但店舖零存貨或倉庫佔比 ≥ 85%", "毋須急於淘汰，優先安排由倉庫調撥或補鋪至高產出分店"),
    (S27_PT_DISCOUNT, "零售折扣達門檻（預設 ≥ 30%）且 12M 毛利率 < 25%", "收緊促銷力度，重新檢視折扣後的毛利結構"),
    (S27_PT_MARGIN_DROP, "MTD 毛利率較 12M 平均下跌 ≥ 8pp", "檢查近期成本、售價或產品組合變化，防止毛利持續下滑"),
    (S27_PT_WIDE_DIST, "鋪貨店數達門檻（預設 ≥ 20 店）但有銷店舖佔比 < 40%", "將鋪貨收窄至高產出分店，提升店均銷量與 GMROI"),
    (S27_PT_LOCKED, "倉庫 Blocked／QI 不可售存貨 > 0", "通知倉務及質素控制部門跟進檢驗、退貨或報廢"),
    (S27_PT_OVERLAP, "同 MCH2 × Function × 價格帶 ≥ 6 款中銷售排名最後 20%（非核心）", "優先精簡重複款式，保留差異化功能或價格帶代表款"),
]

S27_PROBLEM_TYPE_ORDER = [t for t, _, _ in _S27_PROBLEM_META]
_S27_PROBLEM_ACTION = {t: act for t, _, act in _S27_PROBLEM_META}
_S27_PROBLEM_TRIGGER = {t: trig for t, trig, _ in _S27_PROBLEM_META}

_PROBLEM_GRADE_FILLS = {
    S27_PROBLEM_P1: PatternFill("solid", start_color="F4B6B6"),
    S27_PROBLEM_P2: PatternFill("solid", start_color="FBD5A5"),
    S27_PROBLEM_P3: PatternFill("solid", start_color="FFF2CC"),
    S27_PROBLEM_OK: PatternFill("solid", start_color="E2EFDA"),
    S27_PROBLEM_NA: PatternFill("solid", start_color="EDEDED"),
}


def _clean_str(val: Any) -> str:
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return ""
    s = str(val).replace("\n", " ").strip()
    return "" if s.lower() == "nan" else s


def _parse_report_date_from_preamble(preamble_rows: list[tuple[Any, ...]]) -> datetime.date | None:
    """嘗試從 Cognos S27 報表前段擷取 Selected Year / Month / Day。"""
    y_val = m_val = d_val = None
    month_map = {
        "jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6,
        "jul": 7, "aug": 8, "sep": 9, "oct": 10, "nov": 11, "dec": 12,
    }
    for row in preamble_rows:
        if not row or row[0] is None:
            continue
        txt = _clean_str(row[0])
        if txt.startswith("Selected Year:"):
            try:
                y_val = int(txt.split(":", 1)[1].strip())
            except ValueError:
                pass
        elif txt.startswith("Selected Month:"):
            m_txt = txt.split(":", 1)[1].strip()[:3].lower()
            m_val = month_map.get(m_txt)
        elif txt.startswith("Selected Day:"):
            try:
                d_val = int(txt.split(":", 1)[1].strip())
            except ValueError:
                pass
    if y_val and m_val and d_val:
        try:
            return datetime.date(y_val, m_val, d_val)
        except ValueError:
            return None
    return None


def read_s27_dataframe(file_bytes: bytes) -> tuple[pd.DataFrame, dict[str, Any]]:
    """讀取 RPT-S27 Weekly SKU Master Report，動態定位雙層表頭與 12 個月主零售欄位。"""
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True, read_only=True)
    if "Export" in wb.sheetnames and "Page1_1" not in wb.sheetnames:
        wb.close()
        raise ValueError(
            "偵測到此檔案包含「Export」工作表，似乎是 90 日 By SKU 報表而非 RPT-S27 報表。"
            "請切換至「公司級SKU理想數量分析」模式，或上載 RPT-S27 Weekly SKU Master Report。"
        )
    ws = wb["Page1_1"] if "Page1_1" in wb.sheetnames else wb.active
    ws.reset_dimensions()

    rows_iter = ws.iter_rows(values_only=True)
    preamble: list[tuple[Any, ...]] = []
    header_row = None
    sub_row = None

    for idx, row in enumerate(rows_iter, 1):
        if idx > 40:
            break
        if not row:
            continue
        clean_cells = [_clean_str(c) for c in row[:30]]
        if "Buyer" in clean_cells and "SKU" in clean_cells and ("MCH1" in clean_cells or "MCH2" in clean_cells):
            header_row = row
            sub_row = next(rows_iter, None)
            break
        preamble.append(row)

    if header_row is None:
        wb.close()
        raise ValueError(
            "無法在檔案前 40 列找到 RPT-S27 表頭（需包含 Buyer、SKU、MCH1／MCH2）。"
            "請確認上載的是 RPT-S27 Weekly SKU Master Report。"
        )

    report_date = _parse_report_date_from_preamble(preamble)
    h1 = [_clean_str(c) for c in header_row]
    h2 = [_clean_str(c) for c in (sub_row or ())]
    if len(h2) < len(h1):
        h2.extend([""] * (len(h1) - len(h2)))

    # 定位單欄索引（首次出現）
    single_idx: dict[str, int] = {}
    for i, name in enumerate(h1):
        if name and name not in single_idx:
            single_idx[name] = i

    # 動態定位 12 個月主零售欄位（排除 SSDC）
    qty_cols = [i for i, sub in enumerate(h2) if sub.lower() == "sold quantity"]
    sales_cols = [i for i, sub in enumerate(h2) if sub.lower() in ("net sales amount", "net sales amount hkd")]
    cogs_cols = [i for i, sub in enumerate(h2) if sub.lower() == "cogs"]

    if not sales_cols or not cogs_cols:
        wb.close()
        raise ValueError("在 RPT-S27 副表頭找不到 12 個月 Net Sales Amount／COGS 欄位，請確認報表格式完整。")

    def _fmt_ym(val: Any) -> str:
        if isinstance(val, (datetime.datetime, datetime.date)):
            return val.strftime("%Y-%m")
        s = _clean_str(val)
        return s[:7] if len(s) >= 7 else s

    month_labels = [_fmt_ym(header_row[i]) for i in sales_cols]
    p3m_qty_cols = qty_cols[-3:] if len(qty_cols) >= 3 else qty_cols
    p3m_sales_cols = sales_cols[-3:] if len(sales_cols) >= 3 else sales_cols
    p3m_cogs_cols = cogs_cols[-3:] if len(cogs_cols) >= 3 else cogs_cols

    def _pick(name: str, *alts: str) -> int | None:
        for cand in (name, *alts):
            if cand in single_idx:
                return single_idx[cand]
        return None

    idx_buyer = _pick("Buyer")
    idx_brand = _pick("Brand")
    idx_sku = _pick("SKU")
    idx_desc = _pick("Description", "SKU Desc")
    idx_sst = _pick("Source Sub Type", "Adj. SST")
    idx_vendor = _pick("Major Vendor")
    idx_mch1 = _pick("MCH1", "Adj. MCH1")
    idx_mch2 = _pick("MCH2")
    idx_mc = _pick("MC")
    idx_func = _pick("Function")
    idx_size = _pick("Size")
    idx_segment = _pick("Market Segment")
    idx_sample = _pick("Mini/Deluxe Sample")
    idx_status = _pick("Status", "Item Status")
    idx_launch = _pick("Launch Date")
    idx_abc = _pick("Company ABC", "Item Class")
    idx_seasonal = _pick("Seasonal")
    idx_festival = _pick("Festival")
    idx_supply = _pick("Supply Source")
    idx_retail_price = _pick("Retail Price")
    idx_retail_disc = _pick("Retail Sales Discount (%off)")
    idx_mtd_gp_pct = _pick("MTD GP%")
    idx_wh_blocked = _pick("Warehouse Blocked Stock Qty")
    idx_wh_qi = _pick("Warehouse QI Stock Qty")
    idx_wh_val = _pick("Warehouse Stock Value", "WH Stock Value (CM)")
    idx_shop_val = _pick("Shop Stock Value", "Shop Stock Value (CM)")
    idx_tot_val = _pick("Total Stock Value", "Total Stock Value (CM)")
    idx_wh_qty = _pick("Warehouse Net Stock Qty", "Warehouse Stock Qty")
    idx_shop_qty = _pick("Shop Stock Qty")
    idx_tot_qty = _pick("Total Stock Qty")
    idx_tot_td = _pick("Total Turnday")
    idx_shop_td = _pick("Shop Turnday")
    idx_ideal_td = _pick("Ideal Turnday")
    idx_lead = _pick("Lead Time")
    idx_carry = _pick("No of Store Carry", "No. of Shop Carry")
    idx_store_sales = _pick("No of Store with Sales")
    idx_inv_status = _pick("Inventory Status")
    idx_on_order = _pick("Total On Order Qty", "On Order Qty")
    idx_oos_code = _pick("Potential Out of Stock Classification")

    def _cell(r: tuple[Any, ...], idx: int | None) -> Any:
        if idx is None or idx >= len(r):
            return None
        return r[idx]

    def _num_val(r: tuple[Any, ...], ci: int) -> float:
        if ci >= len(r):
            return 0.0
        v = r[ci]
        if isinstance(v, (int, float)) and not (isinstance(v, float) and math.isnan(v)):
            return float(v)
        return 0.0

    def _sum_cols(r: tuple[Any, ...], cols: list[int]) -> float:
        return sum(_num_val(r, ci) for ci in cols)

    n_months = len(sales_cols)
    half_idx = n_months // 2
    h1_sales_cols = sales_cols[:half_idx]
    h2_sales_cols = sales_cols[half_idx:]

    records = []
    for row in rows_iter:
        if not row:
            continue
        sku_val = _cell(row, idx_sku)
        if sku_val is None:
            continue
        sku_s = _clean_str(sku_val)
        if sku_s.endswith(".0") and sku_s[:-2].isdigit():
            sku_s = sku_s[:-2]
        if not sku_s or sku_s.lower() in ("sku", "total"):
            continue

        qty_12m = _sum_cols(row, qty_cols)
        sales_12m = _sum_cols(row, sales_cols)
        cogs_12m = _sum_cols(row, cogs_cols)
        qty_p3m = _sum_cols(row, p3m_qty_cols)
        sales_p3m = _sum_cols(row, p3m_sales_cols)
        cogs_p3m = _sum_cols(row, p3m_cogs_cols)
        sales_h1 = _sum_cols(row, h1_sales_cols)
        sales_h2 = _sum_cols(row, h2_sales_cols)

        # 逐月動能：有銷月數 & 尾端連續零銷月數
        active_months_12m = 0
        consec_zero = 0
        counting_tail = True
        for mi in range(n_months - 1, -1, -1):
            s_m = _num_val(row, sales_cols[mi])
            q_m = _num_val(row, qty_cols[mi]) if mi < len(qty_cols) else 0.0
            if s_m > 0.0 or q_m > 0.0:
                active_months_12m += 1
                counting_tail = False
            elif counting_tail:
                consec_zero += 1

        oos_raw = _clean_str(_cell(row, idx_oos_code))
        if oos_raw.endswith(".0") and oos_raw[:-2].isdigit():
            oos_raw = oos_raw[:-2]

        records.append({
            "SKU": sku_s,
            "Buyer": _clean_str(_cell(row, idx_buyer)),
            "Brand": _clean_str(_cell(row, idx_brand)),
            "Major Vendor": _clean_str(_cell(row, idx_vendor)),
            "Description": _clean_str(_cell(row, idx_desc)),
            "Source Sub Type": _clean_str(_cell(row, idx_sst)),
            "MCH1": _clean_str(_cell(row, idx_mch1)),
            "MCH2": _clean_str(_cell(row, idx_mch2)),
            "MC": _clean_str(_cell(row, idx_mc)),
            "Function": _clean_str(_cell(row, idx_func)),
            "Size": _clean_str(_cell(row, idx_size)),
            "Market Segment": _clean_str(_cell(row, idx_segment)),
            "Mini/Deluxe Sample": _clean_str(_cell(row, idx_sample)),
            "Status": _clean_str(_cell(row, idx_status)),
            "Launch Date": _cell(row, idx_launch),
            "Company ABC": _clean_str(_cell(row, idx_abc)),
            "Seasonal": _clean_str(_cell(row, idx_seasonal)).upper(),
            "Festival": _clean_str(_cell(row, idx_festival)),
            "Supply Source": _clean_str(_cell(row, idx_supply)),
            "Retail Price": _cell(row, idx_retail_price),
            "Retail Sales Discount (%off)": _cell(row, idx_retail_disc),
            "MTD GP%": _cell(row, idx_mtd_gp_pct),
            "Sold Qty (12M)": qty_12m,
            "Net Sales (12M)": sales_12m,
            "COGS (12M)": cogs_12m,
            "GP$ (12M)": sales_12m - cogs_12m,
            "Sold Qty (P3M)": qty_p3m,
            "Net Sales (P3M)": sales_p3m,
            "COGS (P3M)": cogs_p3m,
            "GP$ (P3M)": sales_p3m - cogs_p3m,
            "Net Sales (H1)": sales_h1,
            "Net Sales (H2)": sales_h2,
            "Active Sales Months (12M)": active_months_12m,
            "Consecutive Zero Months": consec_zero,
            "Warehouse Blocked Stock Qty": _cell(row, idx_wh_blocked),
            "Warehouse QI Stock Qty": _cell(row, idx_wh_qi),
            "Warehouse Stock Value": _cell(row, idx_wh_val),
            "Shop Stock Value": _cell(row, idx_shop_val),
            "Total Stock Value": _cell(row, idx_tot_val),
            "Warehouse Stock Qty": _cell(row, idx_wh_qty),
            "Shop Stock Qty": _cell(row, idx_shop_qty),
            "Total Stock Qty": _cell(row, idx_tot_qty),
            "Total Turnday": _cell(row, idx_tot_td),
            "Shop Turnday": _cell(row, idx_shop_td),
            "Ideal Turnday": _cell(row, idx_ideal_td),
            "Lead Time": _cell(row, idx_lead),
            "No of Store Carry": _cell(row, idx_carry),
            "No of Store with Sales": _cell(row, idx_store_sales),
            "Inventory Status": _clean_str(_cell(row, idx_inv_status)),
            "Total On Order Qty": _cell(row, idx_on_order),
            "Potential OOS Code": oos_raw,
        })

    wb.close()
    meta = {
        "report_date": report_date,
        "months_count": len(sales_cols),
        "month_range": f"{month_labels[0]} 至 {month_labels[-1]}" if month_labels else "過去 12 個月",
        "p3m_range": f"{month_labels[-3]} 至 {month_labels[-1]}" if len(month_labels) >= 3 else "近 3 個月",
        "h1_range": (
            f"{month_labels[0]} 至 {month_labels[half_idx - 1]}"
            if half_idx >= 1 and len(month_labels) >= half_idx
            else ""
        ),
        "h2_range": (
            f"{month_labels[half_idx]} 至 {month_labels[-1]}"
            if len(month_labels) > half_idx
            else ""
        ),
    }
    return pd.DataFrame(records), meta


def _s27_mch2_action_hint(active_cnt: int, tail_cnt: int, ideal_hi: int, gmroi_full: float, pl_cnt: int) -> str:
    if active_cnt <= 0:
        return "無實質活躍 SKU"
    tail_share = tail_cnt / active_cnt
    if max(0, active_cnt - ideal_hi) == 0:
        return "結構精簡，保留新品擴充空間"
    if tail_share >= 0.35 and (np.isnan(gmroi_full) or gmroi_full < 1.5):
        return "長尾偏重且全年資金效率偏低，建議優先精簡"
    if tail_share >= 0.30:
        return "長尾佔比高，建議分批精簡並推行一進一出"
    if not np.isnan(gmroi_full) and gmroi_full >= 2.5:
        return "全年資金回報優良，穩守核心並汰弱留強"
    if pl_cnt > 0 and not np.isnan(gmroi_full) and gmroi_full >= 1.5:
        return "毛利表現穩健，保護核心與 Private Label，精簡尾部"
    return "適度精簡長尾，改善存貨周轉"


def _s27_cross_action_tag(is_pl: bool, active_cnt: int, core_cnt: int, tail_cnt: int, gmroi_full: float, min_gmroi: float) -> str:
    if active_cnt <= 0:
        return "無實質活躍 SKU"
    tail_share = tail_cnt / active_cnt
    if is_pl and (not np.isnan(gmroi_full) and gmroi_full >= min_gmroi * 0.5):
        return "高毛利／Private Label 重點保護"
    if is_pl:
        return "Private Label 須檢討存貨周轉"
    if core_cnt > 0 and (not np.isnan(gmroi_full) and gmroi_full >= min_gmroi * 1.5) and tail_share < 0.35:
        return "核心主力，建議保留"
    if tail_share >= 0.45 or (not np.isnan(gmroi_full) and gmroi_full < min_gmroi):
        return "全年效率偏低／長尾偏重，優先精簡"
    return "選擇性保留，汰弱留強"


def _agg_pareto_count(df_sub: pd.DataFrame, metric_col: str, threshold: float) -> int:
    if df_sub.empty or metric_col not in df_sub.columns:
        return 0
    return int(_compute_pareto_flags(df_sub, None, metric_col, threshold).sum())


_S27_PT_MULTI = "綜合表現偏弱"
_S27_PROBLEM_ACTION[_S27_PT_MULTI] = "逐一檢視銷售、毛利、存貨與鋪貨數據，制定單品改善或淘汰計劃"
_S27_PROBLEM_TRIGGER[_S27_PT_MULTI] = "問題分數 ≥ 18 但未觸發單一明確門檻（多維度同時偏弱）"


def _build_s27_problem_profile(
    sku_df: pd.DataFrame,
    *,
    reference_date: datetime.date | None = None,
    min_gmroi: float = 1.0,
    low_margin_pct: float = 0.15,
    overstock_val_min: float = 10000.0,
    discount_pct_min: float = 0.30,
    wide_dist_min_stores: int = 20,
) -> pd.DataFrame:
    """建立第二層「SKU 健康狀態」診斷：問題分數、問題等級、管理處置象限、問題類型與建議行動。

    問題分數（0–100）由五個維度合成，各維度取最嚴重情況後相加，避免重複計分：
      銷售動能 25、毛利質素 25、存貨效率 25、鋪貨效率 15、供應鏈錯配 10。
    分數僅描述「健康程度」，與保留分級（是否值得保留）互不影響，形成二維分類：
      保留分級 × 問題等級 → 進一步濃縮為 5 大「管理處置象限」，一目了然分辨「帶病主力」與「立即停單清貨」。
    """
    out_cols = [
        "管理處置象限", "問題分數", "問題等級", "主要問題", "問題類型", "建議行動",
        "存貨可售月數", "MCH2 內銷售排名", "同 MCH2 活躍 SKU 數",
    ]
    if sku_df.empty:
        return pd.DataFrame(columns=out_cols)

    n = len(sku_df)
    tier = sku_df["保留分級"].fillna("").astype(str)
    tier_arr = tier.to_numpy()
    non_oper = tier.isin([S27_TIER_DORMANT, S27_TIER_INACTIVE]).to_numpy()
    is_new = sku_df["是否新品保護"].fillna("").astype(str).str.startswith("是").to_numpy()
    seasonal = (
        sku_df["季節標記"].fillna("").astype(str).str.upper().isin(["SUMMER", "WINTER"]).to_numpy()
    )
    has_festival = (
        sku_df["節日標記"].fillna("").astype(str).str.strip().ne("").to_numpy()
        if "節日標記" in sku_df.columns
        else np.zeros(n, dtype=bool)
    )
    seasonal_or_fest = seasonal | has_festival
    is_sample = (
        sku_df["是否試用裝／贈品"].fillna("").astype(str).eq("是").to_numpy()
        if "是否試用裝／贈品" in sku_df.columns
        else np.zeros(n, dtype=bool)
    )
    oos_codes = (
        sku_df["Potential OOS 級別"].fillna("").astype(str).str.strip().to_numpy()
        if "Potential OOS 級別" in sku_df.columns
        else np.full(n, "", dtype=object)
    )
    high_oos_codes = {"1", "2", "3", "4", "8"}
    hero_tiers = {S27_TIER_MUST_CARRY, S27_TIER_CORE, S27_TIER_PL_HIGH_GP}
    abc_arr = (
        sku_df["Company ABC"].fillna("").astype(str).str.strip().str.upper().to_numpy()
        if "Company ABC" in sku_df.columns
        else np.full(n, "", dtype=object)
    )
    is_abc_a = np.isin(abc_arr, tuple(S27_ABC_A_GRADES))

    def _num(col: str) -> np.ndarray:
        return pd.to_numeric(sku_df[col], errors="coerce").to_numpy(dtype="float64")

    ns12 = _safe_num(sku_df["12M Net Sales"]).to_numpy(dtype="float64")
    sold12 = _safe_num(sku_df["12M Sold Qty"]).to_numpy(dtype="float64")
    p3m_ns = _safe_num(sku_df["近3個月 Net Sales"]).to_numpy(dtype="float64")
    ann_ns = _safe_num(sku_df["年化 Net Sales (12M)"]).to_numpy(dtype="float64")
    stock_val = _safe_num(sku_df["全線存貨成本"]).to_numpy(dtype="float64")
    wh_val = _safe_num(sku_df["倉庫存貨成本"]).to_numpy(dtype="float64")
    shop_val = _safe_num(sku_df["店舖存貨成本"]).to_numpy(dtype="float64")
    stock_qty = _safe_num(sku_df["全線存貨件數"]).to_numpy(dtype="float64")
    on_order = _safe_num(sku_df["在途採購單件數"]).to_numpy(dtype="float64")
    locked = _safe_num(sku_df["倉庫鎖定件數（Blocked＋QI）"]).to_numpy(dtype="float64")
    carry = _safe_num(sku_df["鋪貨店舖數 (Carry)"]).to_numpy(dtype="float64")
    csq = _safe_num(sku_df["連續零銷月數"]).to_numpy(dtype="float64")
    mqps = _safe_num(sku_df["店均月銷量 (12M)"]).to_numpy(dtype="float64")

    asr = _num("有銷店舖佔比 %")
    turnday_ratio = _num("周轉超標倍數 (實際÷理想)")
    gmroi = _num("全線 GMROI (含倉庫)")
    gp_pct = _num("毛利率 GP%")
    gp_delta = _num("毛利變化 (MTD−12M)")
    disc = _num("零售折扣 %off")

    launch = pd.to_datetime(sku_df["Launch Date"], errors="coerce")
    ref_ts = (
        pd.Timestamp(reference_date)
        if reference_date is not None
        else pd.Timestamp.today().normalize()
    )
    age_days = (ref_ts - launch).dt.days.to_numpy(dtype="float64")
    recent_launch = np.isfinite(age_days) & (age_days >= 0.0) & (age_days <= 240.0)

    avg_month = sold12 / 12.0
    with np.errstate(divide="ignore", invalid="ignore"):
        cover = np.where(stock_qty > 0.0, stock_qty / np.where(avg_month > 0.0, avg_month, 1.0), 0.0)
    cover = np.where((stock_qty > 0.0) & (avg_month <= 0.0), np.inf, cover)

    p3m_ratio = np.where(ann_ns > 0.0, (p3m_ns * 4.0) / np.where(ann_ns > 0.0, ann_ns, 1.0), np.nan)

    oper_idx = ~non_oper
    rank = np.full(n, np.nan)
    grp_cnt = np.zeros(n)
    overlap_bottom = np.zeros(n, dtype=bool)
    if oper_idx.any():
        sub = sku_df.loc[oper_idx]
        rank[oper_idx] = (
            sub.groupby("MCH2", sort=False)["年化 Net Sales (12M)"]
            .rank(method="min", ascending=False)
            .to_numpy(dtype="float64")
        )
        grp_cnt[oper_idx] = (
            sub.groupby("MCH2", sort=False)["SKU"].transform("size").to_numpy(dtype="float64")
        )
        keys = ["MCH1", "MCH2", "Function", "價格帶"]
        gsize = sub.groupby(keys, dropna=False, sort=False)["年化 Net Sales (12M)"].transform("size")
        grank = sub.groupby(keys, dropna=False, sort=False)["年化 Net Sales (12M)"].rank(
            method="min", ascending=False
        )
        overlap_bottom[oper_idx] = ((gsize >= 6) & (grank > gsize * 0.8)).to_numpy(dtype=bool)

    scores = np.full(n, np.nan)
    grades = np.empty(n, dtype=object)
    quads = np.empty(n, dtype=object)
    tags_out = np.empty(n, dtype=object)
    primary_out = np.empty(n, dtype=object)
    action_out = np.empty(n, dtype=object)

    for i in range(n):
        # 非活躍／休眠：不作商業健康評分，僅按「仍佔用資源」程度分級
        if non_oper[i]:
            exposure = stock_val[i]
            if exposure <= 0.0 and on_order[i] <= 0.0 and locked[i] <= 0.0:
                grades[i] = S27_PROBLEM_NA
                quads[i] = S27_QUAD_CLEANUP
                tags_out[i] = ""
                primary_out[i] = ""
                action_out[i] = ""
                continue
            scores[i] = round(min(50.0, 30.0 + 20.0 * min(1.0, exposure / 50000.0)), 0)
            grades[i] = (
                S27_PROBLEM_P2 if (exposure >= 20000.0 or on_order[i] > 0.0) else S27_PROBLEM_P3
            )
            quads[i] = S27_QUAD_CUT_NOW
            tags_out[i] = S27_PT_INACTIVE_STOCK
            primary_out[i] = S27_PT_INACTIVE_STOCK
            action_out[i] = _S27_PROBLEM_ACTION[S27_PT_INACTIVE_STOCK]
            continue

        # 1) 銷售動能（0–25）
        if ns12[i] <= 0.0 and sold12[i] <= 0.0:
            s_sales = 25.0
        elif csq[i] >= 6.0 and not seasonal_or_fest[i]:
            s_sales = 22.0
        elif csq[i] >= 3.0 and not seasonal_or_fest[i]:
            s_sales = 15.0
        elif p3m_ns[i] <= 0.0 and not seasonal_or_fest[i]:
            s_sales = 12.0
        elif np.isfinite(p3m_ratio[i]) and p3m_ratio[i] < 0.5 and not seasonal_or_fest[i]:
            s_sales = 10.0
        elif np.isfinite(p3m_ratio[i]) and p3m_ratio[i] < 0.8 and not seasonal_or_fest[i]:
            s_sales = 6.0
        else:
            s_sales = 0.0
        if is_new[i] or is_sample[i]:  # 新品首 90 日及試用裝不因銷量低而重罰
            s_sales = min(s_sales, 8.0)

        # 2) 毛利質素（0–25）
        if ns12[i] <= 0.0 or not np.isfinite(gp_pct[i]) or is_sample[i]:
            s_margin = 0.0
        elif gp_pct[i] < 0.0:
            s_margin = 25.0
        elif gp_pct[i] < min(0.10, low_margin_pct):
            s_margin = 20.0
        elif gp_pct[i] < low_margin_pct:
            s_margin = 16.0
        elif gp_pct[i] < max(0.20, low_margin_pct + 0.05):
            s_margin = 12.0
        elif gp_pct[i] < 0.30:
            s_margin = 6.0
        else:
            s_margin = 0.0
        if not is_sample[i] and np.isfinite(gp_delta[i]):
            if gp_delta[i] <= -0.08:
                s_margin += 8.0
            elif gp_delta[i] <= -0.05:
                s_margin += 5.0
        s_margin = min(25.0, s_margin)

        # 3) 存貨效率（0–25）
        if stock_val[i] <= 0.0:
            s_stock = 0.0
        elif sold12[i] <= 0.0 and not is_new[i] and not is_sample[i]:
            s_stock = 25.0
        else:
            s_stock = 0.0
            tr = turnday_ratio[i]
            if np.isfinite(tr):
                if tr > 4.0:
                    s_stock = 20.0
                elif tr > 3.0:
                    s_stock = 15.0
                elif tr > 2.0:
                    s_stock = 10.0
                elif tr > 1.5:
                    s_stock = 5.0
            if np.isfinite(gmroi[i]):
                if gmroi[i] < min_gmroi * 0.5:
                    s_stock += 8.0
                elif gmroi[i] < min_gmroi:
                    s_stock += 4.0
            if np.isfinite(cover[i]):
                if cover[i] > 24.0:
                    s_stock += 5.0
                elif cover[i] > 18.0:
                    s_stock += 3.0
            s_stock = min(25.0, s_stock)

        # 4) 鋪貨效率（0–15）
        s_dist = 0.0
        if np.isfinite(asr[i]):
            if carry[i] >= wide_dist_min_stores and asr[i] < 0.25:
                s_dist = 15.0
            elif carry[i] >= wide_dist_min_stores and asr[i] < 0.40:
                s_dist = 10.0
            elif carry[i] >= max(10, wide_dist_min_stores // 2) and asr[i] < 0.30:
                s_dist = 7.0
            elif carry[i] >= 5.0 and asr[i] < 0.20:
                s_dist = 4.0

        # 5) 供應鏈錯配（0–10）
        watch_slow_on_order = (
            tier_arr[i] == S27_TIER_WATCH
            and (not is_abc_a[i])
            and np.isfinite(gmroi[i])
            and gmroi[i] < min_gmroi
            and (
                (np.isfinite(turnday_ratio[i]) and turnday_ratio[i] > 2.0)
                or (np.isfinite(cover[i]) and cover[i] > 6.0)
            )
        )
        has_tail_on_order = (
            on_order[i] > 0.0
            and (
                tier_arr[i] == S27_TIER_TAIL
                or watch_slow_on_order
            )
        )
        has_hero_oos = (tier_arr[i] in hero_tiers) and (oos_codes[i] in high_oos_codes)
        has_wh_mismatch = (
            wh_val[i] >= overstock_val_min
            and not is_new[i]
            and not is_sample[i]
            and (shop_val[i] <= 0.0 or (stock_val[i] > 0.0 and (wh_val[i] / stock_val[i]) >= 0.85))
        )

        s_supply = 0.0
        if has_tail_on_order:
            s_supply = 10.0
        elif has_hero_oos:
            s_supply = 9.0
        elif has_wh_mismatch:
            s_supply = 7.0
        elif locked[i] > 0.0:
            s_supply = 6.0

        score = float(min(100.0, s_sales + s_margin + s_stock + s_dist + s_supply))

        has_low_margin = (
            not is_sample[i] and ns12[i] > 0.0 and np.isfinite(gp_pct[i]) and gp_pct[i] < low_margin_pct
        )
        has_dead = (
            not is_sample[i] and stock_val[i] > 0.0 and sold12[i] <= 0.0 and not recent_launch[i]
        )
        has_overstock = (
            not is_sample[i]
            and stock_val[i] >= overstock_val_min
            and not is_new[i]
            and (
                (np.isfinite(turnday_ratio[i]) and turnday_ratio[i] > 2.0)
                or (np.isfinite(cover[i]) and cover[i] > 24.0)
            )
        )
        has_stop = (
            not is_sample[i]
            and csq[i] >= 6.0
            and ns12[i] > 0.0
            and not seasonal_or_fest[i]
            and not recent_launch[i]
        )
        has_discount = (
            not is_sample[i]
            and np.isfinite(disc[i])
            and disc[i] >= discount_pct_min
            and np.isfinite(gp_pct[i])
            and gp_pct[i] < 0.25
        )
        has_mdrop = not is_sample[i] and np.isfinite(gp_delta[i]) and gp_delta[i] <= -0.08
        has_wide = (
            not is_sample[i]
            and carry[i] >= wide_dist_min_stores
            and np.isfinite(asr[i])
            and asr[i] < 0.40
            and not is_new[i]
            and sold12[i] > 0.0
        )
        has_newfail = (
            not is_sample[i]
            and np.isfinite(age_days[i])
            and 90.0 < age_days[i] <= 240.0
            and (mqps[i] < 0.5 or (np.isfinite(asr[i]) and asr[i] < 0.30))
            and (sold12[i] > 0.0 or stock_val[i] > 0.0)
        )

        flags = {
            S27_PT_LOW_MARGIN: has_low_margin,
            S27_PT_DEAD_STOCK: has_dead,
            S27_PT_TAIL_ON_ORDER: has_tail_on_order,
            S27_PT_HERO_OOS: has_hero_oos,
            S27_PT_OVERSTOCK: has_overstock,
            S27_PT_WH_SHOP_MISMATCH: has_wh_mismatch,
            S27_PT_STOP_FLOW: has_stop,
            S27_PT_DISCOUNT: has_discount,
            S27_PT_MARGIN_DROP: has_mdrop,
            S27_PT_WIDE_DIST: has_wide,
            S27_PT_NEW_FAIL: has_newfail,
            S27_PT_LOCKED: locked[i] > 0.0,
            S27_PT_OVERLAP: bool(overlap_bottom[i])
            and tier_arr[i] in (S27_TIER_WATCH, S27_TIER_TAIL)
            and sold12[i] > 0.0
            and not is_sample[i],
        }
        types = [t for t in S27_PROBLEM_TYPE_ORDER if flags.get(t, False)]
        if not types and score >= 18.0:
            types = [_S27_PT_MULTI]

        # 對會直接升級至 P1 的問題設定分數下限，確保分數與等級一致、排序不會誤導
        # 同時按金額分層，避免數百元零星存貨與數十萬元積壓存貨同列 P1，令清單失焦
        if has_dead:
            if stock_val[i] >= overstock_val_min:
                score = max(score, 65.0)
            elif stock_val[i] >= 2000.0:
                score = max(score, 45.0)
            else:
                score = max(score, 25.0)
        if not is_sample[i] and np.isfinite(gp_pct[i]) and gp_pct[i] < 0.0:
            if ann_ns[i] >= 100000.0 or stock_val[i] >= overstock_val_min:
                score = max(score, 62.0)
            else:
                score = max(score, 45.0)
        if has_tail_on_order:
            score = max(score, 55.0)
        if has_hero_oos:
            if oos_codes[i] in ("1", "2") and ann_ns[i] >= 100000.0:
                score = max(score, 56.0)
            else:
                score = max(score, 42.0)
        if has_overstock and stock_val[i] >= max(50000.0, overstock_val_min * 5.0):
            score = max(score, 55.0)
        elif has_overstock and (
            (np.isfinite(turnday_ratio[i]) and turnday_ratio[i] > 4.0)
            or (np.isfinite(cover[i]) and cover[i] > 36.0)
        ):
            score = max(score, 40.0)
        if has_wh_mismatch:
            score = max(score, 38.0)
        if has_stop:
            score = max(score, 40.0)
        if has_newfail:
            score = max(score, 38.0)
        if has_low_margin and gp_pct[i] < min(0.10, low_margin_pct):
            score = max(score, 40.0)
        score = float(min(100.0, score))

        if score >= 55.0:
            grade = S27_PROBLEM_P1
        elif score >= 35.0:
            grade = S27_PROBLEM_P2
        elif score >= 18.0 or types:
            grade = S27_PROBLEM_P3
        else:
            grade = S27_PROBLEM_OK

        # 管理處置象限（5 大行動桶）
        t_i = tier_arr[i]
        if t_i in (S27_TIER_MUST_CARRY, S27_TIER_CORE, S27_TIER_PL_HIGH_GP, S27_TIER_SEASONAL):
            quad = S27_QUAD_SICK_CORE if grade in (S27_PROBLEM_P1, S27_PROBLEM_P2) else S27_QUAD_HEALTHY_CORE
        elif t_i == S27_TIER_NEW:
            quad = S27_QUAD_TUNE if grade in (S27_PROBLEM_P1, S27_PROBLEM_P2) else S27_QUAD_HEALTHY_CORE
        elif t_i == S27_TIER_TAIL:
            quad = S27_QUAD_CUT_NOW if grade in (S27_PROBLEM_P1, S27_PROBLEM_P2) else S27_QUAD_TUNE
        else:  # S27_TIER_WATCH
            quad = S27_QUAD_TUNE

        scores[i] = round(score, 0)
        grades[i] = grade
        quads[i] = quad
        tags_out[i] = "｜".join(types)
        primary_out[i] = types[0] if types else ""
        action_out[i] = _S27_PROBLEM_ACTION.get(types[0], "") if types else ""

    cover_out: list[Any] = []
    for i in range(n):
        if stock_qty[i] <= 0.0:
            cover_out.append(0.0)
        elif avg_month[i] <= 0.0:
            cover_out.append("∞ (零銷)")
        else:
            cover_out.append(round(float(cover[i]), 1))

    return pd.DataFrame(
        {
            "管理處置象限": quads,
            "問題分數": scores,
            "問題等級": grades,
            "主要問題": primary_out,
            "問題類型": tags_out,
            "建議行動": action_out,
            "存貨可售月數": cover_out,
            "MCH2 內銷售排名": np.where(oper_idx, rank, np.nan),
            "同 MCH2 活躍 SKU 數": grp_cnt.astype("int64"),
        },
        index=sku_df.index,
    )


_S27_PROBLEM_GRADE_DESC = {
    S27_PROBLEM_P1: "即時處理（≥55分）：大額零銷積壓、大額負毛利、長尾仍有在途單、高銷主力急迫缺貨或巨額積壓",
    S27_PROBLEM_P2: "本週優先跟進（35–54分）：中額零銷、超低毛利、連續 ≥6 個月零銷、倉店錯配或一般主力缺貨",
    S27_PROBLEM_P3: "定期監察（18–34分或輕微異常）：小額零銷餘貨、高折扣低毛利、毛利回落、鋪貨過廣或同質化末位",
    S27_PROBLEM_OK: "表現健康（<18分且無異常）：維持現有供應與陳列策略",
    S27_PROBLEM_NA: "不作評分：休眠主檔或無貨無單停售品，純系統清理主檔",
}


def get_s27_problem_guide_df(
    *,
    low_margin_pct: float = 0.15,
    overstock_val_min: float = 10000.0,
    discount_pct_min: float = 0.30,
    wide_dist_min_stores: int = 20,
    new_sku_days: int = 90,
) -> pd.DataFrame:
    """回傳 P1／P2／P3 問題等級與觸發情況速查表（供 Streamlit 與 Excel 說明頁共用）。"""
    lm_pct = int(round(float(low_margin_pct) * 100))
    os_val = int(round(float(overstock_val_min)))
    os_p1_val = int(round(max(50000.0, float(overstock_val_min) * 5.0)))
    disc_pct = int(round(float(discount_pct_min) * 100))
    wd_stores = int(wide_dist_min_stores)
    return pd.DataFrame([
        {
            "問題等級": S27_PROBLEM_P1,
            "分數線": "≥ 55 分",
            "常見觸發情況（具體例子）": (
                f"① 12M 零銷且存貨 ≥ ${os_val:,}；② 負毛利（<0%）且年銷 ≥ $100,000 或存貨 ≥ ${os_val:,}；"
                f"③ 長尾品，或非 A 類（A1/A2/A3）低 GMROI 兼存貨偏高（>6 個月可售或 >2 倍理想周轉）之觀察品仍有在途採購單；④ 高銷主力急迫缺貨（Code 1/2 且年銷 ≥ $100,000）；"
                f"⑤ 存貨嚴重積壓且存貨 ≥ ${os_p1_val:,}；⑥ 多項中度問題同時爆發累加 ≥ 55 分。"
            ),
            "建議處理節奏": "即時處理：先截停在途採購單、救治高銷主力缺貨與負毛利，再安排清貨釋放現金。",
        },
        {
            "問題等級": S27_PROBLEM_P2,
            "分數線": "35–54 分",
            "常見觸發情況（具體例子）": (
                f"① 12M 零銷且存貨 $2,000–${max(2000, os_val - 1):,}；② 小額負毛利或超低毛利（<10%）；"
                f"③ 連續 ≥ 6 個月零銷（非季節／非節日品）；④ 倉店錯配（倉庫 ≥ ${os_val:,} 且店舖零貨或倉庫佔比 ≥ 85%）；"
                f"⑤ 一般主力缺貨（Code 1/2/3/4/8）；⑥ 上市 91–240 日新品未達標；⑦ 停售品仍有存貨 ≥ $20,000 或在途單。"
            ),
            "建議處理節奏": "本週／短期優先跟進：安排倉店調撥、檢討補貨及促銷毛利，或啟動清貨與淘汰審批。",
        },
        {
            "問題等級": S27_PROBLEM_P3,
            "分數線": "18–34 分或有異常標籤",
            "常見觸發情況（具體例子）": (
                f"① 小額零銷餘貨（存貨 < $2,000）；② 單一中輕度異常：毛利 < {lm_pct}%、高折扣（≥ {disc_pct}%）低毛利、"
                f"MTD 毛利急跌 ≥ 8pp、鋪貨 ≥ {wd_stores} 店但有銷店舖 < 40%、倉庫 Blocked／QI 鎖定存貨、同質化末位 20%；"
                "③ 停售品僅剩小額餘貨（< $20,000 且無在途單）。"
            ),
            "建議處理節奏": "定期監察：縮減鋪貨分店數、檢視折扣力度或通知倉務跟進鎖定存貨，防止惡化至 P2。",
        },
        {
            "問題等級": S27_PROBLEM_OK,
            "分數線": "< 18 分且無異常",
            "常見觸發情況（具體例子）": (
                f"銷售、毛利、存貨周轉與鋪貨效率均達健康水平。（註：上市 ≤ {int(new_sku_days)} 日新品、SUMMER／WINTER 季節品、"
                "節日品及 Mini/Deluxe Sample 均設有防誤判保護，不會因淡季或試用裝特性被推上 P1。）"
            ),
            "建議處理節奏": "維持現有供應、補貨與陳列策略。",
        },
        {
            "問題等級": S27_PROBLEM_NA,
            "分數線": "不評分",
            "常見觸發情況（具體例子）": "休眠主檔（12M 無銷無貨無單無鋪貨）或已停售且無存貨、無在途採購單、無倉庫鎖定存貨。",
            "建議處理節奏": "不佔用現金；於系統直接關閉或轉為 Inactive 清理主檔。",
        },
    ])


def _build_s27_problem_summary(sku_df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    """建立「問題等級總覽」與「問題類型總覽」兩張診斷彙總表。"""
    if sku_df.empty or "問題等級" not in sku_df.columns:
        return pd.DataFrame(), pd.DataFrame()

    score_s = pd.to_numeric(sku_df["問題分數"], errors="coerce")
    stock_s = _safe_num(sku_df["全線存貨成本"])
    ns_s = _safe_num(sku_df["12M Net Sales"])
    gp_s = _safe_num(sku_df["12M GP$"])
    oo_s = _safe_num(sku_df["在途採購單件數"])
    graded_total = int((sku_df["問題等級"] != S27_PROBLEM_NA).sum())

    grade_rows: list[dict[str, Any]] = []
    for grade in S27_PROBLEM_GRADE_ORDER:
        g = sku_df[sku_df["問題等級"] == grade]
        cnt = int(len(g))
        s_sales = float(ns_s.loc[g.index].sum())
        s_gp = float(gp_s.loc[g.index].sum())
        s_stock = float(stock_s.loc[g.index].sum())
        grade_rows.append({
            "問題等級": grade,
            "SKU 數": cnt,
            "佔已評分 SKU %": _safe_ratio(cnt, graded_total) if grade != S27_PROBLEM_NA else np.nan,
            "12M Net Sales": round(s_sales, 2),
            "銷售佔比 %": _safe_ratio(s_sales, float(ns_s.sum())),
            "12M GP$": round(s_gp, 2),
            "毛利率 GP%": _safe_ratio(s_gp, s_sales),
            "全線存貨成本": round(s_stock, 2),
            "存貨佔比 %": _safe_ratio(s_stock, float(stock_s.sum())),
            "全線 GMROI (含倉庫)": round(_safe_ratio(s_gp, s_stock), 2) if s_stock > 0 else np.nan,
            "平均問題分數": round(float(score_s.loc[g.index].mean()), 1) if cnt else np.nan,
            "涉及在途採購單件數": int(round(float(oo_s.loc[g.index].sum()))),
            "等級定義與行動節奏": _S27_PROBLEM_GRADE_DESC.get(grade, ""),
        })
    grade_rows.append({
        "問題等級": "總計",
        "SKU 數": int(len(sku_df)),
        "佔已評分 SKU %": np.nan,
        "12M Net Sales": round(float(ns_s.sum()), 2),
        "銷售佔比 %": 1.0 if float(ns_s.sum()) > 0 else np.nan,
        "12M GP$": round(float(gp_s.sum()), 2),
        "毛利率 GP%": _safe_ratio(float(gp_s.sum()), float(ns_s.sum())),
        "全線存貨成本": round(float(stock_s.sum()), 2),
        "存貨佔比 %": 1.0 if float(stock_s.sum()) > 0 else np.nan,
        "全線 GMROI (含倉庫)": round(_safe_ratio(float(gp_s.sum()), float(stock_s.sum())), 2),
        "平均問題分數": round(float(score_s.mean()), 1) if score_s.notna().any() else np.nan,
        "涉及在途採購單件數": int(round(float(oo_s.sum()))),
        "等級定義與行動節奏": "問題分數滿分 100 ＝ 銷售動能 25 ＋ 毛利質素 25 ＋ 存貨效率 25 ＋ 鋪貨效率 15 ＋ 供應鏈錯配 10",
    })
    grade_df = pd.DataFrame(grade_rows)

    tag_s = sku_df["問題類型"].fillna("").astype(str)
    type_rows: list[dict[str, Any]] = []
    for ptype in [*S27_PROBLEM_TYPE_ORDER, _S27_PT_MULTI]:
        m = tag_s.str.contains(ptype, regex=False)
        g = sku_df[m]
        cnt = int(len(g))
        s_sales = float(ns_s.loc[g.index].sum())
        s_gp = float(gp_s.loc[g.index].sum())
        s_stock = float(stock_s.loc[g.index].sum())
        type_rows.append({
            "問題類型": ptype,
            "觸發條件": _S27_PROBLEM_TRIGGER.get(ptype, ""),
            "涉及 SKU 數": cnt,
            "其中 P1 數": int((g["問題等級"] == S27_PROBLEM_P1).sum()),
            "12M Net Sales": round(s_sales, 2),
            "12M GP$": round(s_gp, 2),
            "毛利率 GP%": _safe_ratio(s_gp, s_sales),
            "全線存貨成本": round(s_stock, 2),
            "全線 GMROI (含倉庫)": round(_safe_ratio(s_gp, s_stock), 2) if s_stock > 0 else np.nan,
            "平均問題分數": round(float(score_s.loc[g.index].mean()), 1) if cnt else np.nan,
            "建議行動": _S27_PROBLEM_ACTION.get(ptype, ""),
        })
    all_tagged = sku_df[tag_s != ""]
    type_rows.append({
        "問題類型": "總計（去重後有問題 SKU）",
        "觸發條件": "至少觸發上述 1 類問題（同一 SKU 可同時帶有多類問題）",
        "涉及 SKU 數": int(len(all_tagged)),
        "其中 P1 數": int((all_tagged["問題等級"] == S27_PROBLEM_P1).sum()),
        "12M Net Sales": round(float(ns_s.loc[all_tagged.index].sum()), 2),
        "12M GP$": round(float(gp_s.loc[all_tagged.index].sum()), 2),
        "毛利率 GP%": _safe_ratio(
            float(gp_s.loc[all_tagged.index].sum()), float(ns_s.loc[all_tagged.index].sum())
        ),
        "全線存貨成本": round(float(stock_s.loc[all_tagged.index].sum()), 2),
        "全線 GMROI (含倉庫)": round(
            _safe_ratio(float(gp_s.loc[all_tagged.index].sum()), float(stock_s.loc[all_tagged.index].sum())), 2
        ),
        "平均問題分數": round(float(score_s.loc[all_tagged.index].mean()), 1) if len(all_tagged) else np.nan,
        "建議行動": "按「P1 嚴重 → P2 優先」順序逐項處理，優先釋放零銷積壓存貨與停售餘貨",
    })
    type_df = pd.DataFrame(type_rows)
    return grade_df, type_df


def _build_s27_problem_detail(sku_df: pd.DataFrame) -> pd.DataFrame:
    """列出明確有問題（P1／P2）的 SKU，按嚴重度與存貨金額排序。"""
    if sku_df.empty or "問題等級" not in sku_df.columns:
        return pd.DataFrame()

    target = sku_df[sku_df["問題等級"].isin([S27_PROBLEM_P1, S27_PROBLEM_P2])].copy()
    if target.empty:
        return pd.DataFrame()

    cols = [
        "Buyer", "SKU", "SKU Desc", "Brand", "Major Vendor", "MCH2", "保留分級",
        "管理處置象限", "問題等級", "問題分數", "主要問題", "問題類型", "建議行動",
        "12M Net Sales", "12M GP$", "毛利率 GP%", "全線 GMROI (含倉庫)",
        "存貨可售月數", "全線存貨成本", "倉庫存貨成本", "店舖存貨成本",
        "在途採購單件數", "Potential OOS 級別", "連續零銷月數",
        "有銷店舖佔比 %", "鋪貨店舖數 (Carry)", "周轉超標倍數 (實際÷理想)",
        "行動警示標籤",
    ]
    avail = [c for c in cols if c in target.columns]
    order = {g: i for i, g in enumerate(S27_PROBLEM_GRADE_ORDER)}
    target["__g__"] = target["問題等級"].map(order).fillna(9)
    target = target.sort_values(
        ["__g__", "問題分數", "全線存貨成本"], ascending=[True, False, False], kind="mergesort"
    )
    return target[avail].reset_index(drop=True)


def _build_s27_quadrant_summary(sku_df: pd.DataFrame) -> pd.DataFrame:
    """建立「管理處置象限總覽」（5 大行動桶），方便管理層及採購即時分派跟進。"""
    if sku_df.empty or "管理處置象限" not in sku_df.columns:
        return pd.DataFrame()

    total_skus = int(len(sku_df))
    ns_s = _safe_num(sku_df["年化 Net Sales (12M)"])
    gp_s = _safe_num(sku_df["年化 GP$ (12M)"])
    stock_s = _safe_num(sku_df["全線存貨成本"])
    oo_s = _safe_num(sku_df["在途採購單件數"])
    tot_ns = float(ns_s.sum())
    tot_gp = float(gp_s.sum())
    tot_stock = float(stock_s.sum())

    rows: list[dict[str, Any]] = []
    for quad in S27_QUAD_ORDER:
        g = sku_df[sku_df["管理處置象限"] == quad]
        cnt = int(len(g))
        q_ns = float(ns_s.loc[g.index].sum())
        q_gp = float(gp_s.loc[g.index].sum())
        q_stock = float(stock_s.loc[g.index].sum())
        rows.append({
            "管理處置象限": quad,
            "SKU 數": cnt,
            "佔總 SKU %": _safe_ratio(cnt, total_skus),
            "年化 Net Sales (12M)": round(q_ns, 2),
            "銷售佔比 %": _safe_ratio(q_ns, tot_ns),
            "年化 GP$ (12M)": round(q_gp, 2),
            "毛利佔比 %": _safe_ratio(q_gp, tot_gp),
            "毛利率 GP%": _safe_ratio(q_gp, q_ns),
            "全線存貨成本": round(q_stock, 2),
            "存貨佔比 %": _safe_ratio(q_stock, tot_stock),
            "全線 GMROI (含倉庫)": round(_safe_ratio(q_gp, q_stock), 2) if q_stock > 0 else np.nan,
            "涉及在途採購單件數": int(round(float(oo_s.loc[g.index].sum()))),
            "管理處置建議": _S27_QUAD_ACTION.get(quad, ""),
        })

    rows.append({
        "管理處置象限": "總計",
        "SKU 數": total_skus,
        "佔總 SKU %": 1.0 if total_skus > 0 else np.nan,
        "年化 Net Sales (12M)": round(tot_ns, 2),
        "銷售佔比 %": 1.0 if tot_ns > 0 else np.nan,
        "年化 GP$ (12M)": round(tot_gp, 2),
        "毛利佔比 %": 1.0 if tot_gp > 0 else np.nan,
        "毛利率 GP%": _safe_ratio(tot_gp, tot_ns),
        "全線存貨成本": round(tot_stock, 2),
        "存貨佔比 %": 1.0 if tot_stock > 0 else np.nan,
        "全線 GMROI (含倉庫)": round(_safe_ratio(tot_gp, tot_stock), 2) if tot_stock > 0 else np.nan,
        "涉及在途採購單件數": int(round(float(oo_s.sum()))),
        "管理處置建議": "",
    })
    return pd.DataFrame(rows)


def _build_s27_scenario(sku_df: pd.DataFrame) -> pd.DataFrame:
    """精簡情境模擬：量化「削減長尾／清理積壓存貨／處理 P1 嚴重貨品」對銷售、毛利、存貨與 GMROI 的影響。"""
    if sku_df.empty or "問題類型" not in sku_df.columns:
        return pd.DataFrame()

    tier_s = sku_df["保留分級"].fillna("").astype(str)
    oper = ~tier_s.isin([S27_TIER_DORMANT, S27_TIER_INACTIVE])
    inact = tier_s == S27_TIER_INACTIVE
    tags_s = sku_df["問題類型"].fillna("").astype(str)
    dead = tags_s.str.contains(S27_PT_DEAD_STOCK, regex=False)
    tail = tier_s == S27_TIER_TAIL
    p1_cut = oper & (sku_df["問題等級"] == S27_PROBLEM_P1) & tail

    ns = _safe_num(sku_df["年化 Net Sales (12M)"])
    gp = _safe_num(sku_df["年化 GP$ (12M)"])
    stock = _safe_num(sku_df["全線存貨成本"])
    oo = _safe_num(sku_df["在途採購單件數"])

    base_cnt = int(oper.sum())
    base_ns = float(ns[oper].sum())
    base_gp = float(gp[oper].sum())
    base_stock = float(stock[oper].sum())
    inact_stock = float(stock[inact].sum())
    inact_oo = int(round(float(oo[inact].sum())))

    scenarios: list[tuple[str, pd.Series, float, int, str]] = [
        ("現況（全部實質活躍 SKU）", pd.Series(False, index=sku_df.index), 0.0, 0, "比較基準（不含休眠及非活躍主檔）"),
        ("僅清理零銷積壓存貨", oper & dead, 0.0, 0, "該等貨品並無銷售，清理不損失銷售，可直接釋放存貨"),
        ("優先清理「長尾＋P1 嚴重」SKU", p1_cut, 0.0, 0, "第一階段速贏方案：先淘汰最嚴重的長尾問題貨品並截停在途訂單"),
        ("精簡全部長尾（建議主方案）", oper & tail, 0.0, 0, "建議執行方案：先清理積壓存貨，再精簡長尾；長尾仍貢獻少量銷售，須留意保留率"),
        ("精簡全部長尾 ＋ 清理非活躍餘貨", oper & tail, inact_stock, inact_oo, "全公司最大現金釋放方案：長尾精簡同步清走 Discontinued／Pending 餘貨及在途訂單"),
    ]

    rows: list[dict[str, Any]] = []
    for name, remove_mask, extra_stock, extra_oo, note in scenarios:
        remain = oper & ~remove_mask
        r_cnt = int(remain.sum())
        r_ns = float(ns[remain].sum())
        r_gp = float(gp[remain].sum())
        r_stock = float(stock[remain].sum())
        cut_oo = int(round(float(oo[remove_mask].sum()))) + extra_oo
        rows.append({
            "情境": name,
            "剩餘活躍 SKU 數": r_cnt,
            "削減活躍 SKU 數": base_cnt - r_cnt,
            "年化 Net Sales": round(r_ns, 2),
            "銷售保留 %": _safe_ratio(r_ns, base_ns),
            "年化 GP$": round(r_gp, 2),
            "毛利保留 %": _safe_ratio(r_gp, base_gp),
            "毛利率 GP%": _safe_ratio(r_gp, r_ns),
            "剩餘全線存貨成本": round(r_stock, 2),
            "總存貨釋放": round((base_stock - r_stock) + extra_stock, 2),
            "須審視／取消在途採購單件數": cut_oo,
            "全線 GMROI (含倉庫)": round(_safe_ratio(r_gp, r_stock), 2) if r_stock > 0 else np.nan,
            "說明": note,
        })
    return pd.DataFrame(rows)


def _build_s27_tier_health(sku_df: pd.DataFrame) -> pd.DataFrame:
    """保留分級 × 問題等級 交叉表，突顯「應保留但須介入」與「應淘汰且佔用現金」兩類 SKU。"""
    if sku_df.empty or "問題等級" not in sku_df.columns:
        return pd.DataFrame()

    rows: list[dict[str, Any]] = []
    stock = _safe_num(sku_df["全線存貨成本"])
    for tier in S27_TIER_ORDER:
        m = sku_df["保留分級"] == tier
        g = sku_df[m]
        if g.empty:
            continue
        row: dict[str, Any] = {"保留分級": tier, "SKU 數": int(len(g))}
        for grade in S27_PROBLEM_GRADE_ORDER:
            row[grade] = int((g["問題等級"] == grade).sum())
        bad = g["問題等級"].isin([S27_PROBLEM_P1, S27_PROBLEM_P2])
        row["P1+P2 合計"] = int(bad.sum())
        row["P1+P2 佔比 %"] = _safe_ratio(int(bad.sum()), int(len(g)))
        row["P1+P2 存貨成本"] = round(float(stock.loc[g.index][bad].sum()), 2)
        rows.append(row)

    out = pd.DataFrame(rows)
    if not out.empty:
        tot: dict[str, Any] = {"保留分級": "總計", "SKU 數": int(len(sku_df))}
        for grade in S27_PROBLEM_GRADE_ORDER:
            tot[grade] = int((sku_df["問題等級"] == grade).sum())
        bad_all = sku_df["問題等級"].isin([S27_PROBLEM_P1, S27_PROBLEM_P2])
        tot["P1+P2 合計"] = int(bad_all.sum())
        tot["P1+P2 佔比 %"] = _safe_ratio(int(bad_all.sum()), int(len(sku_df)))
        tot["P1+P2 存貨成本"] = round(float(stock[bad_all].sum()), 2)
        out = pd.concat([out, pd.DataFrame([tot])], ignore_index=True)
    return out


def _build_s27_data_quality(
    sku_df: pd.DataFrame, mch2_missing: np.ndarray | None = None
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """主檔資料質素檢查：找出會令分析失真或無法執行的資料缺漏。"""
    if sku_df.empty:
        return pd.DataFrame(), pd.DataFrame()

    def _blank(series: pd.Series) -> pd.Series:
        return series.fillna("").astype(str).str.strip().isin(["", "nan", "None", "(空白)"])

    def _num(col: str) -> pd.Series:
        return pd.to_numeric(sku_df[col], errors="coerce")

    n = len(sku_df)
    if "__mch2_missing__" in sku_df.columns:
        mch2_missing = sku_df["__mch2_missing__"].fillna(False).astype(bool).to_numpy()
    if mch2_missing is None or len(mch2_missing) != n:
        mch2_missing = _blank(sku_df["MCH2"]).to_numpy()

    checks: list[tuple[str, str, str, np.ndarray]] = [
        (
            "MCH2 空白（已暫以 MCH1 代替）",
            "中類層級 Pareto 與理想 SKU 上限會失真",
            "補回 MCH2 主檔分類",
            np.asarray(mch2_missing, dtype=bool),
        ),
        ("Brand 空白", "品牌層級汰弱留強分析會出現空白群組", "補回 Brand 主檔", _blank(sku_df["Brand"]).to_numpy()),
        (
            "Major Vendor 空白",
            "供應商議價與整批檢討無法歸類",
            "補回 Major Vendor 主檔",
            _blank(sku_df["Major Vendor"]).to_numpy(),
        ),
        (
            "零售價 ≤ 0 或非數字",
            "價格帶分析與折扣評估失效",
            "核對零售價主檔",
            (_num("零售價").fillna(0.0) <= 0.0).to_numpy(),
        ),
        (
            "上市日期空白",
            "新品保護與半年度年化無法判斷",
            "補回 Launch Date",
            _blank(sku_df["Launch Date"]).to_numpy(),
        ),
        ("Status 空白", "無法區分活躍與停售，影響活躍基數", "補回 Status", _blank(sku_df["Status"]).to_numpy()),
        (
            "有銷售但鋪貨店數 = 0",
            "銷售與鋪貨紀錄不一致，店均銷量會被高估",
            "核對店舖鋪貨紀錄",
            ((_num("12M Sold Qty") > 0) & (_num("鋪貨店舖數 (Carry)") <= 0)).to_numpy(),
        ),
        (
            "有存貨件數但存貨成本 = 0",
            "GMROI 分母偏低，回報會被高估",
            "核對存貨估值",
            ((_num("全線存貨件數") > 0) & (_num("全線存貨成本") <= 0)).to_numpy(),
        ),
        (
            "有存貨成本但存貨件數 = 0",
            "存貨可售月數失效，無法判斷存貨積壓程度",
            "核對存貨件數",
            ((_num("全線存貨成本") > 0) & (_num("全線存貨件數") <= 0)).to_numpy(),
        ),
        (
            "有銷量但 12M Net Sales ≤ 0",
            "毛利率與 GMROI 無法計算",
            "核對銷售金額",
            ((_num("12M Sold Qty") > 0) & (_num("12M Net Sales") <= 0)).to_numpy(),
        ),
        (
            "有銷店舖數 > 鋪貨店舖數",
            "店舖數據邏輯矛盾，鋪貨效率分析失真",
            "核對店舖數據",
            (_num("有銷店舖數") > _num("鋪貨店舖數 (Carry)")).to_numpy(),
        ),
    ]

    summary_rows: list[dict[str, Any]] = []
    issue_map: dict[int, list[str]] = {}
    for name, impact, action, mask in checks:
        cnt = int(np.asarray(mask.sum()))
        summary_rows.append({
            "檢查項目": name,
            "涉及 SKU 數": cnt,
            "佔全部 SKU %": _safe_ratio(cnt, n),
            "影響": impact,
            "建議行動": action,
        })
        for pos in np.flatnonzero(np.asarray(mask)):
            issue_map.setdefault(int(pos), []).append(name)
    summary_rows.append({
        "檢查項目": "有至少 1 項異常的 SKU（去重）",
        "涉及 SKU 數": int(len(issue_map)),
        "佔全部 SKU %": _safe_ratio(len(issue_map), n),
        "影響": "上述缺漏會令相關 SKU 的分類、GMROI 或理想數量出現偏差",
        "建議行動": "於下一次 S27 匯出前先在主檔修正",
    })
    summary_df = pd.DataFrame(summary_rows)

    if issue_map:
        idx = sorted(issue_map)
        detail = sku_df.iloc[idx][
            [c for c in ("SKU", "SKU Desc", "Buyer", "Brand", "MCH2", "保留分級") if c in sku_df.columns]
        ].copy()
        detail["異常項目"] = ["；".join(issue_map[i]) for i in idx]
        detail["異常項數"] = [len(issue_map[i]) for i in idx]
        detail = detail.sort_values(["異常項數", "SKU"], ascending=[False, True], kind="mergesort")
        detail = detail.drop(columns=["異常項數"]).reset_index(drop=True)
    else:
        detail = pd.DataFrame()
    return summary_df, detail


def _build_s27_group_summary(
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
    include_problem_counts: bool = False,
) -> pd.DataFrame:
    if sku_df.empty:
        return pd.DataFrame()

    core_pct_int = int(round(core_pct * 100))
    knee_pct_int = int(round(knee_pct * 100))
    tail_pct_int = max(1, 100 - knee_pct_int)

    # 全公司佔比分母以實質活躍＋非活躍（全部有效資料）之年化業績及存貨計算
    total_ann_sales = float(sku_df["年化 Net Sales (12M)"].fillna(0.0).sum())
    total_ann_gp = float(sku_df["年化 GP$ (12M)"].fillna(0.0).sum())
    total_stock_val = float(sku_df["全線存貨成本"].fillna(0.0).sum())

    rows: list[dict[str, Any]] = []
    for key, g in sku_df.groupby(group_cols, dropna=False, sort=False):
        if not isinstance(key, tuple):
            key = (key,)
        row: dict[str, Any] = {c: v for c, v in zip(group_cols, key)}

        is_pl_group = False
        if include_pl_flag and "Source Sub Type" in group_cols:
            sst_low = str(row.get("Source Sub Type", "")).strip().lower()
            is_pl_group = any(tok in sst_low for tok in _PRIVATE_LABEL_TOKENS)
            row["是否 Private Label"] = "是" if is_pl_group else "否"

        total_skus = int(len(g))
        inact_mask = g["保留分級"] == S27_TIER_INACTIVE
        dorm_mask = g["保留分級"] == S27_TIER_DORMANT
        active_mask = ~(inact_mask | dorm_mask)

        inact_cnt = int(inact_mask.sum())
        dorm_cnt = int(dorm_mask.sum())
        active = g[active_mask]
        active_cnt = int(len(active))
        pl_cnt = int((active["是否 Private Label"] == "是").sum())
        seasonal_cnt = int((active["季節標記"] != "").sum())

        sales_12m = float(g["12M Net Sales"].fillna(0.0).sum())
        gp_12m = float(g["12M GP$"].fillna(0.0).sum())
        ann_sales = float(g["年化 Net Sales (12M)"].fillna(0.0).sum())
        ann_gp = float(g["年化 GP$ (12M)"].fillna(0.0).sum())
        gp_pct = _safe_ratio(ann_gp, ann_sales)

        full_val = float(g["全線存貨成本"].fillna(0.0).sum())
        shop_val = float(g["店舖存貨成本"].fillna(0.0).sum())
        wh_val = float(g["倉庫存貨成本"].fillna(0.0).sum())

        gmroi_full = _safe_ratio(ann_gp, full_val)
        gmroi_shop = _safe_ratio(ann_gp, shop_val)

        top_core_sales = _agg_pareto_count(active, "年化 Net Sales (12M)", core_pct)
        top_core_gp = _agg_pareto_count(active, "年化 GP$ (12M)", core_pct)
        knee_union = (
            _compute_pareto_flags(active, None, "年化 Net Sales (12M)", knee_pct)
            | _compute_pareto_flags(active, None, "年化 GP$ (12M)", knee_pct)
        )
        top_knee_cnt = int(knee_union.sum())
        tail_pareto_mask = ~knee_union
        tail_pareto_cnt = int(tail_pareto_mask.sum())
        tail_pareto_stock = float(active.loc[tail_pareto_mask, "全線存貨成本"].fillna(0.0).sum())
        active_full_val = float(active["全線存貨成本"].fillna(0.0).sum())

        vc = g["保留分級"].value_counts().to_dict()
        cnt_mc = int(vc.get(S27_TIER_MUST_CARRY, 0))
        cnt_core = int(vc.get(S27_TIER_CORE, 0))
        cnt_pl_gp = int(vc.get(S27_TIER_PL_HIGH_GP, 0))
        cnt_seas = int(vc.get(S27_TIER_SEASONAL, 0))
        cnt_new = int(vc.get(S27_TIER_NEW, 0))
        cnt_watch = int(vc.get(S27_TIER_WATCH, 0))
        cnt_tail = int(vc.get(S27_TIER_TAIL, 0))
        cnt_watch_ok = int(((g["保留分級"] == S27_TIER_WATCH) & (g["__watch_healthy__"] == 1)).sum())

        if mch2_targets is not None and group_cols == ["MCH1"]:
            mch1_val = row["MCH1"]
            sub_keys = [k for k in mch2_targets if k[0] == mch1_val]
            ideal_lo = sum(mch2_targets[k][0] for k in sub_keys)
            ideal_hi = sum(mch2_targets[k][1] for k in sub_keys)
        else:
            base_lo = cnt_mc + cnt_core + cnt_pl_gp + cnt_seas
            base_hi = base_lo + cnt_watch_ok
            buf_mult = 1.0 + float(new_sku_buffer_pct)
            ideal_lo = int(math.ceil(base_lo * buf_mult)) if base_lo > 0 else min(cnt_new, active_cnt)
            ideal_hi = int(math.ceil(base_hi * buf_mult)) if base_hi > 0 else ideal_lo
            if ideal_hi < ideal_lo:
                ideal_hi = ideal_lo

        cut_by_hi = max(0, active_cnt - ideal_hi)
        cut_by_lo = max(0, active_cnt - ideal_lo)

        row["總主檔 SKU 數"] = total_skus
        row["非活躍／待清數"] = inact_cnt
        row["休眠主檔數"] = dorm_cnt
        row["實質活躍 SKU 數"] = active_cnt
        if include_pl_counts:
            row["Private Label 活躍數"] = pl_cnt
            row["Private Label 佔比 %"] = _safe_ratio(pl_cnt, active_cnt)
            row["季節品活躍數"] = seasonal_cnt

        row["12M 實際 Net Sales"] = round(sales_12m, 2)
        row["12M 實際 GP$"] = round(gp_12m, 2)
        row["年化 Net Sales (12M)"] = round(ann_sales, 2)
        row["年化 GP$ (12M)"] = round(ann_gp, 2)
        row["毛利率 GP%"] = gp_pct
        row["全線存貨成本"] = round(full_val, 2)
        row["店舖存貨成本"] = round(shop_val, 2)
        row["倉庫存貨成本"] = round(wh_val, 2)
        row["全線 GMROI (含倉庫)"] = round(gmroi_full, 2) if pd.notna(gmroi_full) else np.nan
        row["店舖 GMROI (對照)"] = round(gmroi_shop, 2) if pd.notna(gmroi_shop) else np.nan

        row["銷售佔比 %"] = _safe_ratio(ann_sales, total_ann_sales)
        row["毛利佔比 %"] = _safe_ratio(ann_gp, total_ann_gp)
        row["存貨成本佔比 %"] = _safe_ratio(full_val, total_stock_val)

        row[f"Top {core_pct_int}% 金額 SKU 數"] = top_core_sales
        row[f"Top {core_pct_int}% 毛利 SKU 數"] = top_core_gp
        row[f"Top {knee_pct_int}% 轉折點 SKU 數"] = top_knee_cnt
        row[f"長尾 SKU 數 (最後{tail_pct_int}%)"] = tail_pareto_cnt
        row["長尾佔活躍 %"] = _safe_ratio(tail_pareto_cnt, active_cnt)
        row["長尾全線存貨成本"] = round(tail_pareto_stock, 2)
        row["長尾存貨佔比 %"] = _safe_ratio(tail_pareto_stock, active_full_val)

        row[S27_TIER_MUST_CARRY] = cnt_mc
        row[S27_TIER_CORE] = cnt_core
        row[S27_TIER_PL_HIGH_GP] = cnt_pl_gp
        row[S27_TIER_SEASONAL] = cnt_seas
        row[S27_TIER_NEW] = cnt_new
        row[S27_TIER_WATCH] = cnt_watch
        row[S27_TIER_TAIL] = cnt_tail

        row["建議理想 SKU 下限"] = ideal_lo
        row["建議理想 SKU 上限"] = ideal_hi
        row["建議精簡 SKU 數 (按上限)"] = cut_by_hi
        row["建議精簡 SKU 數 (按下限)"] = cut_by_lo
        row["建議精簡幅度 % (按上限)"] = _safe_ratio(cut_by_hi, active_cnt)

        if include_problem_counts and "問題等級" in g.columns:
            row["P1 嚴重數"] = int((g["問題等級"] == S27_PROBLEM_P1).sum())
            row["P2 優先數"] = int((g["問題等級"] == S27_PROBLEM_P2).sum())
            bad_m = g["問題等級"].isin([S27_PROBLEM_P1, S27_PROBLEM_P2])
            row["問題存貨成本"] = round(float(g.loc[bad_m, "全線存貨成本"].fillna(0.0).sum()), 2)

        if include_action_col == "mch2":
            row["管理行動建議"] = _s27_mch2_action_hint(active_cnt, cnt_tail, ideal_hi, gmroi_full, pl_cnt)
        elif include_action_col == "cross":
            row["保留評估建議"] = _s27_cross_action_tag(is_pl_group, active_cnt, cnt_core, cnt_tail, gmroi_full, min_gmroi)

        rows.append(row)

    out = pd.DataFrame(rows)
    if not out.empty:
        out = out.sort_values("年化 Net Sales (12M)", ascending=False, kind="mergesort").reset_index(drop=True)
        tot: dict[str, Any] = {c: ("總計" if i == 0 else "") for i, c in enumerate(group_cols)}
        if include_pl_flag and "是否 Private Label" in out.columns:
            tot["是否 Private Label"] = ""

        sum_int_cols = [
            "總主檔 SKU 數", "非活躍／待清數", "休眠主檔數", "實質活躍 SKU 數",
            "Private Label 活躍數", "季節品活躍數",
            f"Top {core_pct_int}% 金額 SKU 數", f"Top {core_pct_int}% 毛利 SKU 數",
            f"Top {knee_pct_int}% 轉折點 SKU 數", f"長尾 SKU 數 (最後{tail_pct_int}%)",
            S27_TIER_MUST_CARRY, S27_TIER_CORE, S27_TIER_PL_HIGH_GP,
            S27_TIER_SEASONAL, S27_TIER_NEW, S27_TIER_WATCH, S27_TIER_TAIL,
            "建議理想 SKU 下限", "建議理想 SKU 上限",
            "建議精簡 SKU 數 (按上限)", "建議精簡 SKU 數 (按下限)",
            "P1 嚴重數", "P2 優先數",
        ]
        sum_float_cols = [
            "12M 實際 Net Sales", "12M 實際 GP$",
            "年化 Net Sales (12M)", "年化 GP$ (12M)",
            "全線存貨成本", "店舖存貨成本", "倉庫存貨成本",
            "長尾全線存貨成本", "問題存貨成本",
        ]
        for c in sum_int_cols:
            if c in out.columns:
                tot[c] = int(out[c].fillna(0).sum())
        for c in sum_float_cols:
            if c in out.columns:
                tot[c] = round(float(out[c].fillna(0.0).sum()), 2)

        t_act = tot.get("實質活躍 SKU 數", 0)
        t_sales = tot.get("年化 Net Sales (12M)", 0.0)
        t_gp = tot.get("年化 GP$ (12M)", 0.0)
        t_full = tot.get("全線存貨成本", 0.0)
        t_shop = tot.get("店舖存貨成本", 0.0)
        t_active_full = float(
            sku_df.loc[
                ~sku_df["保留分級"].isin([S27_TIER_INACTIVE, S27_TIER_DORMANT]),
                "全線存貨成本",
            ].fillna(0.0).sum()
        )

        if include_pl_counts and "Private Label 佔比 %" in out.columns:
            tot["Private Label 佔比 %"] = _safe_ratio(tot.get("Private Label 活躍數", 0), t_act)
        tot["毛利率 GP%"] = _safe_ratio(t_gp, t_sales)
        tot["全線 GMROI (含倉庫)"] = round(_safe_ratio(t_gp, t_full), 2) if t_full > 0 else np.nan
        tot["店舖 GMROI (對照)"] = round(_safe_ratio(t_gp, t_shop), 2) if t_shop > 0 else np.nan
        tot["銷售佔比 %"] = 1.0 if t_sales > 0 else np.nan
        tot["毛利佔比 %"] = 1.0 if t_gp > 0 else np.nan
        tot["存貨成本佔比 %"] = 1.0 if t_full > 0 else np.nan
        tot["長尾佔活躍 %"] = _safe_ratio(tot.get(f"長尾 SKU 數 (最後{tail_pct_int}%)", 0), t_act)
        tot["長尾存貨佔比 %"] = _safe_ratio(tot.get("長尾全線存貨成本", 0.0), t_active_full)
        tot["建議精簡幅度 % (按上限)"] = _safe_ratio(tot.get("建議精簡 SKU 數 (按上限)", 0), t_act)
        if include_action_col == "mch2":
            tot["管理行動建議"] = ""
        elif include_action_col == "cross":
            tot["保留評估建議"] = ""

        out = pd.concat([out, pd.DataFrame([tot])], ignore_index=True)

    return out


def analyze_s27_assortment(
    df: pd.DataFrame,
    *,
    meta: dict[str, Any] | None = None,
    reference_date: datetime.date | None = None,
    new_sku_days: int = 90,
    new_sku_buffer_pct: float = 0.12,
    core_pct: float = 0.80,
    knee_pct: float = 0.95,
    min_monthly_qty_per_shop: float = 1.0,
    min_gmroi: float = 1.0,
    protect_private_label: bool = True,
    pl_relax_factor: float = 0.5,
    protect_seasonal: bool = True,
    annualize_midyear_launch: bool = True,
    exclude_staff_mac: bool = True,
    exclude_samples: bool = False,
    low_margin_pct: float = 0.15,
    overstock_val_min: float = 10000.0,
    discount_pct_min: float = 0.30,
    wide_dist_min_stores: int = 20,
    must_carry_skus: set[str] | list[str] | None = None,
) -> tuple[dict[str, Any], list[str]]:
    """執行 S27 全年（12 個月）公司級 SKU 理想數量與真實 GMROI 分析。"""
    warnings: list[str] = []
    meta = meta or {}
    if df is None or df.empty:
        raise ValueError("S27 來源檔案沒有有效資料列。")

    work = df.copy()

    # 清理列：僅保留 1 字頭 Retail Buyer（自動剔除 2 字頭 SSDC、Z 字頭非銷售產品及 117 - Marketing 等非 Retail Buyer）
    retail_mask = work["Buyer"].map(is_retail_buyer)
    excluded_non_retail = int((~retail_mask).sum())
    keep_mask = retail_mask
    if exclude_staff_mac:
        desc_s = work["Description"].fillna("").astype(str)
        keep_mask = keep_mask & (~desc_s.str.contains("(STAFF)", regex=False)) & (~desc_s.str.contains("(MAC)", regex=False))

    sample_raw_all = (
        work["Mini/Deluxe Sample"].fillna("").astype(str).str.strip().str.upper()
        if "Mini/Deluxe Sample" in work.columns
        else pd.Series("", index=work.index)
    )
    sample_mask_all = ~sample_raw_all.isin(["", "N", "NO", "0", "FALSE", "NONE", "-"])
    excluded_samples = 0
    if exclude_samples:
        excluded_samples = int((keep_mask & sample_mask_all).sum())
        keep_mask = keep_mask & (~sample_mask_all)

    sku_raw = work["SKU"].fillna("").astype(str).str.strip()
    keep_mask = keep_mask & (sku_raw != "")
    work = work[keep_mask].copy()

    if work.empty:
        raise ValueError("清理後沒有有效的 S27 SKU 資料列。")

    dup_cnt = int(work["SKU"].duplicated().sum())
    if dup_cnt > 0:
        warnings.append(f"S27 來源檔有 {dup_cnt:,} 列重複 SKU，已刪除重複並保留首列。")
        work = work.drop_duplicates(subset=["SKU"], keep="first").copy()

    ref_date = reference_date or meta.get("report_date") or (datetime.date.today() - datetime.timedelta(days=1))
    new_sku_days = max(0, int(new_sku_days))
    new_sku_buffer_pct = min(max(float(new_sku_buffer_pct), 0.0), 0.50)
    core_pct = min(max(float(core_pct), 0.50), 0.95)
    knee_pct = min(max(float(knee_pct), core_pct + 0.05), 0.99)
    min_monthly_qty_per_shop = max(0.0, float(min_monthly_qty_per_shop))
    min_gmroi = max(0.0, float(min_gmroi))
    pl_relax_factor = min(max(float(pl_relax_factor), 0.1), 1.0)
    low_margin_pct = min(max(float(low_margin_pct), 0.0), 0.50)
    overstock_val_min = max(0.0, float(overstock_val_min))
    discount_pct_min = min(max(float(discount_pct_min), 0.05), 0.90)
    wide_dist_min_stores = max(1, int(wide_dist_min_stores))
    mc_set = {str(x).strip() for x in (must_carry_skus or []) if str(x).strip()}

    # 基礎數值
    sold_12m = np.clip(_safe_num(work["Sold Qty (12M)"]).to_numpy(), 0.0, None)
    ns_12m = np.clip(_safe_num(work["Net Sales (12M)"]).to_numpy(), 0.0, None)
    cogs_12m = _safe_num(work["COGS (12M)"]).to_numpy()
    gp_12m = ns_12m - cogs_12m

    sold_p3m = np.clip(_safe_num(work["Sold Qty (P3M)"]).to_numpy(), 0.0, None)
    ns_p3m = np.clip(_safe_num(work["Net Sales (P3M)"]).to_numpy(), 0.0, None)
    cogs_p3m = _safe_num(work["COGS (P3M)"]).to_numpy()
    gp_p3m = ns_p3m - cogs_p3m

    wh_val = np.clip(_safe_num(work["Warehouse Stock Value"]).to_numpy(), 0.0, None)
    shop_val = np.clip(_safe_num(work["Shop Stock Value"]).to_numpy(), 0.0, None)
    full_val = np.clip(_safe_num(work["Total Stock Value"]).to_numpy(), 0.0, None)
    # 若 Total Stock Value 為 0 但分項有值則補回加總
    full_val = np.where((full_val == 0.0) & ((wh_val + shop_val) > 0.0), wh_val + shop_val, full_val)

    tot_qty = np.clip(_safe_num(work["Total Stock Qty"]).to_numpy(), 0.0, None)
    on_order_qty = np.clip(_safe_num(work["Total On Order Qty"]).to_numpy(), 0.0, None)
    carry_shops = np.clip(_safe_num(work["No of Store Carry"]).to_numpy(), 0.0, None)
    sales_shops = np.clip(_safe_num(work["No of Store with Sales"]).to_numpy(), 0.0, None)
    active_shop_ratio = np.where(
        carry_shops > 0,
        np.minimum(sales_shops / np.where(carry_shops > 0, carry_shops, 1.0), 1.0),
        np.nan,
    )

    tot_turnday = pd.to_numeric(work["Total Turnday"], errors="coerce").to_numpy(dtype="float64")
    shop_turnday = pd.to_numeric(work["Shop Turnday"], errors="coerce").to_numpy(dtype="float64")
    ideal_turnday = pd.to_numeric(work["Ideal Turnday"], errors="coerce").to_numpy(dtype="float64")
    lead_time = pd.to_numeric(work["Lead Time"], errors="coerce").to_numpy(dtype="float64")

    # 上市日數、新品判斷與半年度新品公平年化
    parsed_launch = _parse_launch_date_series(work["Launch Date"])
    age_days = (pd.Timestamp(ref_date) - parsed_launch).dt.days.to_numpy(dtype="float64")
    launch_str = parsed_launch.dt.strftime("%Y-%m-%d").fillna("")

    is_new_sku = np.isfinite(age_days) & (age_days >= 0) & (age_days <= new_sku_days) if new_sku_days > 0 else np.zeros(len(work), dtype=bool)
    if annualize_midyear_launch:
        is_midyear = np.isfinite(age_days) & (age_days > new_sku_days) & (age_days < 365.0)
        active_months = np.where(is_midyear, np.clip(age_days / 30.4375, 3.0, 12.0), 12.0)
    else:
        active_months = np.full(len(work), 12.0, dtype="float64")
    ann_factor = 12.0 / active_months

    ann_net_sales = ns_12m * ann_factor
    ann_gp = gp_12m * ann_factor
    gp_pct = np.where(ns_12m > 0, gp_12m / np.where(ns_12m > 0, ns_12m, 1.0), np.nan)

    gmroi_full = np.where(full_val > 0, ann_gp / np.where(full_val > 0, full_val, 1.0), np.nan)
    gmroi_shop = np.where(shop_val > 0, ann_gp / np.where(shop_val > 0, shop_val, 1.0), np.nan)
    monthly_qty_per_shop = np.where(
        carry_shops > 0,
        (sold_12m / active_months) / np.where(carry_shops > 0, carry_shops, 1.0),
        0.0,
    )

    # 近 3 個月 vs 全年趨勢 & 12 個月進階 SKU 評估欄位
    p3m_vs_12m = np.where(
        ann_net_sales > 0,
        (ns_p3m * 4.0) / np.where(ann_net_sales > 0, ann_net_sales, 1.0),
        np.nan,
    )
    ns_h1 = np.clip(_safe_num(work["Net Sales (H1)"]).to_numpy(), 0.0, None)
    ns_h2 = np.clip(_safe_num(work["Net Sales (H2)"]).to_numpy(), 0.0, None)
    h2_vs_h1 = np.where(ns_h1 > 0, (ns_h2 - ns_h1) / np.where(ns_h1 > 0, ns_h1, 1.0), np.nan)
    active_months_12m = _safe_num(work["Active Sales Months (12M)"]).to_numpy().astype("int64")
    consec_zero_m = _safe_num(work["Consecutive Zero Months"]).to_numpy().astype("int64")

    retail_price = pd.to_numeric(work["Retail Price"], errors="coerce").to_numpy(dtype="float64")
    retail_disc = pd.to_numeric(work["Retail Sales Discount (%off)"], errors="coerce").to_numpy(dtype="float64")
    mtd_gp_pct = pd.to_numeric(work["MTD GP%"], errors="coerce").to_numpy(dtype="float64")
    gp_delta_mtd = np.where(np.isfinite(mtd_gp_pct) & np.isfinite(gp_pct), mtd_gp_pct - gp_pct, np.nan)

    wh_blocked = np.clip(_safe_num(work["Warehouse Blocked Stock Qty"]).to_numpy(), 0.0, None)
    wh_qi = np.clip(_safe_num(work["Warehouse QI Stock Qty"]).to_numpy(), 0.0, None)
    locked_qty = wh_blocked + wh_qi
    turnday_ratio = np.where(
        np.isfinite(tot_turnday) & np.isfinite(ideal_turnday) & (ideal_turnday > 0),
        tot_turnday / np.where(ideal_turnday > 0, ideal_turnday, 1.0),
        np.nan,
    )
    oos_codes = work["Potential OOS Code"].fillna("").astype(str).str.strip().to_numpy()
    high_oos_codes = {"1", "2", "3", "4", "8"}

    def _price_band(p: float) -> str:
        if not np.isfinite(p) or p <= 0:
            return "未設定"
        if p < 100:
            return "<$100"
        if p < 200:
            return "$100–$199"
        if p < 400:
            return "$200–$399"
        if p < 700:
            return "$400–$699"
        return "$700+"

    price_bands = np.array([_price_band(float(p)) for p in retail_price], dtype="object")
    vendor_s = work["Major Vendor"].replace("", "(空白)")
    func_s = work["Function"].replace("", "(未分類)")

    # 分類欄位
    sst_s = work["Source Sub Type"].replace("", "(空白)")
    mch1_s = work["MCH1"].replace("", "(空白)")
    mch2_s = work["MCH2"].where(work["MCH2"] != "", mch1_s)
    mch2_missing = (work["MCH2"].fillna("").astype(str).str.strip() == "").to_numpy()
    status_s = work["Status"].fillna("").astype(str).str.strip()
    seasonal_s = work["Seasonal"].fillna("").astype(str).str.strip().str.upper()

    is_pl = _is_private_label(sst_s).to_numpy()
    is_active_status = (status_s.str.lower() == "active").to_numpy()
    is_inactive = ~is_active_status
    has_any_activity = (ns_12m > 0) | (sold_12m > 0) | (full_val > 0) | (tot_qty > 0) | (on_order_qty > 0) | (carry_shops > 0)
    is_dormant = is_active_status & (~has_any_activity) & (~is_new_sku)
    is_seasonal = seasonal_s.isin(["SUMMER", "WINTER"]).to_numpy()
    festival_s = work["Festival"].fillna("").astype(str).str.strip()
    has_festival = festival_s.ne("").to_numpy()
    is_seasonal_or_fest = is_seasonal | has_festival
    sample_s = (
        work["Mini/Deluxe Sample"].fillna("").astype(str).str.strip().str.upper()
        if "Mini/Deluxe Sample" in work.columns
        else pd.Series("", index=work.index)
    )
    is_sample = ~sample_s.isin(["", "N", "NO", "0", "FALSE", "NONE", "-"]).to_numpy()
    segment_s = (
        work["Market Segment"].fillna("").astype(str).str.strip().replace("", "(未分類)")
        if "Market Segment" in work.columns
        else pd.Series("(未分類)", index=work.index)
    )
    is_mc = work["SKU"].isin(mc_set).to_numpy()

    trend_labels = np.empty(len(work), dtype="object")
    lifecycle_labels = np.empty(len(work), dtype="object")
    for i in range(len(work)):
        if ns_12m[i] <= 0 and sold_12m[i] <= 0:
            trend_labels[i] = "12 個月零銷售"
            lifecycle_labels[i] = "12 個月零銷售"
        elif ns_p3m[i] <= 0 and sold_p3m[i] <= 0:
            trend_labels[i] = "淡季休眠 (季節／節日品)" if is_seasonal_or_fest[i] else "近 3 個月零銷售"
            lifecycle_labels[i] = "季節／節日波動" if is_seasonal_or_fest[i] else f"連續零銷售（{int(consec_zero_m[i])} 個月）"
        elif np.isfinite(p3m_vs_12m[i]) and p3m_vs_12m[i] >= 1.2:
            trend_labels[i] = "近期上升 (≥+20%)"
            lifecycle_labels[i] = "新品觀察" if is_new_sku[i] else "上升增長"
        elif np.isfinite(p3m_vs_12m[i]) and p3m_vs_12m[i] < 0.8:
            trend_labels[i] = "淡季轉弱 (季節／節日品)" if is_seasonal_or_fest[i] else "近期轉弱 (<-20%)"
            lifecycle_labels[i] = "季節／節日波動" if is_seasonal_or_fest[i] else ("連續零銷售（≥3 個月）" if consec_zero_m[i] >= 3 else "動能衰退")
        else:
            trend_labels[i] = "走勢平穩"
            if is_new_sku[i]:
                lifecycle_labels[i] = "新品觀察"
            elif consec_zero_m[i] >= 3 and not is_seasonal_or_fest[i]:
                lifecycle_labels[i] = f"連續零銷售（{int(consec_zero_m[i])} 個月）"
            elif active_months_12m[i] >= 10:
                lifecycle_labels[i] = "穩定常青"
            elif np.isfinite(h2_vs_h1[i]) and h2_vs_h1[i] <= -0.25 and not is_seasonal_or_fest[i]:
                lifecycle_labels[i] = "動能衰退"
            else:
                lifecycle_labels[i] = "間歇銷售"

    sku_df = pd.DataFrame({
        "SKU": work["SKU"].values,
        "Brand": work["Brand"].values,
        "Major Vendor": vendor_s.values,
        "SKU Desc": work["Description"].values,
        "Buyer": work["Buyer"].values,
        "Source Sub Type": sst_s.values,
        "是否 Private Label": np.where(is_pl, "是", "否"),
        "MCH1": mch1_s.values,
        "MCH2": mch2_s.values,
        "MC": work["MC"].values,
        "Function": func_s.values,
        "Market Segment": segment_s.values,
        "是否試用裝／贈品": np.where(is_sample, "是", "否"),
        "零售價": np.round(retail_price, 1),
        "價格帶": price_bands,
        "Company ABC": work["Company ABC"].values,
        "Supply Source": work["Supply Source"].values,
        "Status": status_s.values,
        "季節標記": seasonal_s.values,
        "節日標記": festival_s.values,
        "Launch Date": launch_str.values,
        "是否新品保護": np.where(is_new_sku, f"是 (≤{new_sku_days}日)", "否"),
        "年化係數": np.round(ann_factor, 2),
        "鋪貨店舖數 (Carry)": np.round(carry_shops, 0).astype("int64"),
        "有銷店舖數": np.round(sales_shops, 0).astype("int64"),
        "有銷店舖佔比 %": active_shop_ratio,
        "店均月銷量 (12M)": np.round(monthly_qty_per_shop, 2),
        "有銷月數 (12M)": active_months_12m,
        "連續零銷月數": consec_zero_m,
        "生命週期階段": lifecycle_labels,
        "H2 vs H1 變化 %": h2_vs_h1,
        "12M Sold Qty": np.round(sold_12m, 0),
        "12M Net Sales": np.round(ns_12m, 2),
        "12M GP$": np.round(gp_12m, 2),
        "年化 Net Sales (12M)": np.round(ann_net_sales, 2),
        "年化 GP$ (12M)": np.round(ann_gp, 2),
        "毛利率 GP%": gp_pct,
        "零售折扣 %off": retail_disc,
        "MTD GP%": mtd_gp_pct,
        "毛利變化 (MTD−12M)": gp_delta_mtd,
        "近3個月 Net Sales": np.round(ns_p3m, 2),
        "近3個月 GP$": np.round(gp_p3m, 2),
        "近3個月趨勢狀態": trend_labels,
        "店舖存貨成本": np.round(shop_val, 2),
        "倉庫存貨成本": np.round(wh_val, 2),
        "全線存貨成本": np.round(full_val, 2),
        "全線存貨件數": np.round(tot_qty, 0),
        "倉庫鎖定件數（Blocked＋QI）": np.round(locked_qty, 0),
        "在途採購單件數": np.round(on_order_qty, 0),
        "Potential OOS 級別": oos_codes,
        "全線周轉日數": np.round(tot_turnday, 1),
        "店舖周轉日數": np.round(shop_turnday, 1),
        "理想周轉日數": np.round(ideal_turnday, 1),
        "周轉超標倍數 (實際÷理想)": np.round(turnday_ratio, 2),
        "採購交貨期 (日)": np.round(lead_time, 0),
        "全線 GMROI (含倉庫)": np.round(gmroi_full, 2),
        "店舖 GMROI (對照)": np.round(gmroi_shop, 2),
        "__mch2_missing__": mch2_missing,
    })

    # 於每個 MCH2 內對「實質活躍 SKU」計算 12 個月 Pareto 核心線／效率轉折點與 GP% 中位數
    oper_mask = ~(is_inactive | is_dormant)
    active_idx = sku_df.index[oper_mask]
    active_view = sku_df.loc[active_idx]

    core_sales_flags = pd.Series(False, index=sku_df.index, dtype=bool)
    core_gp_flags = pd.Series(False, index=sku_df.index, dtype=bool)
    knee_sales_flags = pd.Series(False, index=sku_df.index, dtype=bool)
    knee_gp_flags = pd.Series(False, index=sku_df.index, dtype=bool)

    core_sales_flags.loc[active_idx] = _compute_pareto_flags(active_view, "MCH2", "年化 Net Sales (12M)", core_pct)
    core_gp_flags.loc[active_idx] = _compute_pareto_flags(active_view, "MCH2", "年化 GP$ (12M)", core_pct)
    knee_sales_flags.loc[active_idx] = _compute_pareto_flags(active_view, "MCH2", "年化 Net Sales (12M)", knee_pct)
    knee_gp_flags.loc[active_idx] = _compute_pareto_flags(active_view, "MCH2", "年化 GP$ (12M)", knee_pct)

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

    abc_norm = (
        sku_df["Company ABC"].fillna("").astype(str).str.strip().str.upper().to_numpy()
        if "Company ABC" in sku_df.columns
        else np.full(len(sku_df), "", dtype=object)
    )
    is_abc_a = np.isin(abc_norm, tuple(S27_ABC_A_GRADES))
    avg_month_12m = sold_12m / 12.0
    with np.errstate(divide="ignore", invalid="ignore"):
        cover_months = np.where(tot_qty > 0.0, tot_qty / np.where(avg_month_12m > 0.0, avg_month_12m, 1.0), 0.0)
    cover_months = np.where((tot_qty > 0.0) & (avg_month_12m <= 0.0), np.inf, cover_months)

    for i in range(len(sku_df)):
        if is_inactive[i]:
            tiers[i] = S27_TIER_INACTIVE
            reasons[i] = f"Status 為 {status_s.iloc[i] or '非活躍'}，不計入理想 SKU，建議清理餘貨或跟進狀態"
            continue
        if is_dormant[i]:
            tiers[i] = S27_TIER_DORMANT
            reasons[i] = "雖為 Active 但過去 12 個月無銷售、無存貨、無在途及無鋪貨，建議轉為 Inactive 清理主檔"
            continue
        if is_mc[i]:
            tiers[i] = S27_TIER_MUST_CARRY
            reasons[i] = "列於公司 Must Carry 清單，強制保留"
            continue
        if is_new_sku[i]:
            tiers[i] = S27_TIER_NEW
            reasons[i] = f"上市不滿 {new_sku_days} 日，處於新品保護觀察期"
            continue

        pl_i = bool(is_pl[i])
        eff_min_qty = min_monthly_qty_per_shop * (pl_relax_factor if (protect_private_label and pl_i) else 1.0)
        eff_min_gmroi = min_gmroi * (pl_relax_factor if (protect_private_label and pl_i) else 1.0)

        g_val = gmroi_full[i]
        has_g = bool(np.isfinite(g_val))
        gmroi_ok = (g_val >= eff_min_gmroi) if has_g else True
        qty_ok = monthly_qty_per_shop[i] >= eff_min_qty
        has_sales = (ns_12m[i] > 0) or (sold_12m[i] > 0)

        # 1. 核心保留（含 Active Company A1/A2/A3 高周轉引流主力保護）
        abc_a_healthy = (
            bool(is_abc_a[i])
            and has_sales
            and gp_12m[i] > 0
            and (
                gmroi_ok
                or (np.isfinite(turnday_ratio[i]) and turnday_ratio[i] <= 2.0)
                or (np.isfinite(gmroi_shop[i]) and gmroi_shop[i] >= eff_min_gmroi)
                or (np.isfinite(tot_turnday[i]) and tot_turnday[i] <= 120.0)
            )
        )
        if ((cs_arr[i] or cg_arr[i]) and has_sales and gmroi_ok) or abc_a_healthy:
            tiers[i] = S27_TIER_CORE
            if bool(is_abc_a[i]) and has_g and not gmroi_ok:
                reasons[i] = (
                    f"Company {abc_norm[i]} 引流主力（高周轉／店舖 GMROI 優良；"
                    f"全線 GMROI {g_val:.2f} 低於門檻 {eff_min_gmroi:.2f}，宜留意倉庫備貨水位或毛利）"
                )
            else:
                parts = []
                if bool(is_abc_a[i]):
                    parts.append(f"Company {abc_norm[i]}")
                if cs_arr[i]:
                    parts.append(f"12M 金額 Top {core_pct_int}%")
                if cg_arr[i]:
                    parts.append(f"12M 毛利 Top {core_pct_int}%")
                if has_g:
                    parts.append(f"全線 GMROI {g_val:.2f} 達標")
                reasons[i] = "MCH2 全年核心主力（" + "、".join(parts) + "）"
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
            tiers[i] = S27_TIER_PL_HIGH_GP
            if pl_prot:
                reasons[i] = "Private Label 策略保護（放寬門檻後全年達標，高毛利差異化貨品）"
            else:
                reasons[i] = f"全年毛利率（{gp_i * 100:.1f}%）高於同 MCH2 中位數且全線 GMROI（{g_val:.2f}）優良"
            continue

        # 3. 季節品保護（SUMMER / WINTER 過去 12 個月入轉折點且有正毛利）
        if protect_seasonal and is_seasonal[i] and has_sales and gp_12m[i] > 0 and in_knee[i]:
            tiers[i] = S27_TIER_SEASONAL
            reasons[i] = f"{seasonal_s.iloc[i]} 季節商品：過去 12 個月具實績且位處效率轉折點內，避免淡季誤刪"
            continue

        # 4. 觀察優化
        if in_knee[i] and has_sales:
            tiers[i] = S27_TIER_WATCH
            td_i = tot_turnday[i]
            if qty_ok or (np.isfinite(td_i) and td_i <= 120.0):
                watch_healthy[i] = 1
            as_r = active_shop_ratio[i]
            if (cs_arr[i] or cg_arr[i]) and has_g and not gmroi_ok:
                reasons[i] = f"雖入 12M Top {core_pct_int}% 但全線 GMROI（{g_val:.2f}）低於門檻（{eff_min_gmroi:.2f}），須檢討存貨水位或毛利"
            elif np.isfinite(as_r) and as_r < 0.50:
                reasons[i] = f"位於過渡區且有銷店舖佔比偏低（{as_r * 100:.0f}%），建議縮減鋪貨店數"
            else:
                reasons[i] = f"位於 12M Top {core_pct_int}%–{knee_pct_int}% 過渡區，建議改善周轉或精準鋪貨"
            continue

        # 5. 長尾精簡候選
        tiers[i] = S27_TIER_TAIL
        if not has_sales:
            reasons[i] = "實質活躍貨品但過去 12 個月零銷售（仍有存貨／在途／鋪貨），建議清貨及淘汰"
        else:
            reasons[i] = f"落於 MCH2 全年最後 {100 - knee_pct_int}% 長尾（金額與毛利皆未入 Top {knee_pct_int}%），建議精簡"

    # 綜合行動警示標籤（結合 6 大進階評估維度）
    alert_tags = np.empty(len(sku_df), dtype="object")
    alert_priority = np.full(len(sku_df), 99, dtype="int32")
    hero_tiers = {S27_TIER_MUST_CARRY, S27_TIER_CORE, S27_TIER_PL_HIGH_GP}
    for i in range(len(sku_df)):
        t_i = tiers[i]
        tags: list[str] = []
        prio = 99
        g_i = gmroi_full[i]
        is_oper = t_i not in (S27_TIER_DORMANT, S27_TIER_INACTIVE)

        # 1. 長尾／停售／低效滯銷觀察但仍有在途採購單（排除 Active Company A1/A2/A3 及正常快流補貨）
        watch_slow_po = (
            t_i == S27_TIER_WATCH
            and (not is_abc_a[i])
            and np.isfinite(g_i)
            and g_i < min_gmroi
            and (
                (np.isfinite(turnday_ratio[i]) and turnday_ratio[i] > 2.0)
                or (np.isfinite(cover_months[i]) and cover_months[i] > 6.0)
            )
        )
        if on_order_qty[i] > 0 and (
            t_i in (S27_TIER_TAIL, S27_TIER_INACTIVE)
            or watch_slow_po
        ):
            tags.append("🛑長尾／停售仍有在途採購單")
            prio = min(prio, 1)

        # 2. 高 GMROI 核心／必留／PL 主力品缺貨預警（Read Me 高急迫代碼 1/2/3/4/8）
        if t_i in hero_tiers and oos_codes[i] in high_oos_codes:
            tags.append(f"🚨主力品缺貨預警(Code {oos_codes[i]})")
            prio = min(prio, 2)

        # 3. 實質活躍成熟品連續 ≥3 個月零銷（非新品、非季節／節日品、非試用裝）
        if is_oper and (not is_new_sku[i]) and (not is_seasonal_or_fest[i]) and (not is_sample[i]) and consec_zero_m[i] >= 3 and ns_12m[i] > 0:
            tags.append("⚠️連續零銷售（≥3 個月）")
            prio = min(prio, 3)

        # 4. 高折扣低毛利 或 近期毛利惡化 (>5pp)
        if is_oper and (not is_sample[i]) and (
            (np.isfinite(retail_disc[i]) and retail_disc[i] >= discount_pct_min and np.isfinite(gp_pct[i]) and gp_pct[i] < 0.25)
            or (np.isfinite(gp_delta_mtd[i]) and gp_delta_mtd[i] <= -0.05)
        ):
            tags.append("💸高折扣／毛利惡化")
            prio = min(prio, 4)

        # 5. 存貨嚴重積壓（>2 倍理想周轉且全線存貨達門檻）
        if is_oper and (not is_sample[i]) and np.isfinite(turnday_ratio[i]) and turnday_ratio[i] > 2.0 and full_val[i] >= overstock_val_min:
            tags.append("📦存貨嚴重積壓（>2 倍理想周轉）")
            prio = min(prio, 5)

        # 6. 倉庫鎖定存貨（Blocked + QI > 0）
        if locked_qty[i] > 0:
            tags.append("🔒倉庫鎖定存貨（Blocked／QI）")
            prio = min(prio, 6)

        # 7. 鋪貨範圍過廣 (Carry >= 門檻且有銷店舖佔比 < 40%)
        if is_oper and (not is_sample[i]) and carry_shops[i] >= wide_dist_min_stores and np.isfinite(active_shop_ratio[i]) and active_shop_ratio[i] < 0.40:
            tags.append("📍鋪貨範圍過廣（建議縮減店數）")
            prio = min(prio, 7)

        alert_tags[i] = "｜".join(tags)
        alert_priority[i] = prio

    sku_df.insert(18, "保留分級", tiers)
    sku_df.insert(19, "保留／精簡原因", reasons)
    sku_df.insert(20, "行動警示標籤", alert_tags)

    # 第二層分類：SKU 問題診斷（保留決策 × 健康狀態 → 管理處置象限）
    problem_df = _build_s27_problem_profile(
        sku_df,
        reference_date=ref_date,
        min_gmroi=min_gmroi,
        low_margin_pct=low_margin_pct,
        overstock_val_min=overstock_val_min,
        discount_pct_min=discount_pct_min,
        wide_dist_min_stores=wide_dist_min_stores,
    )
    for offset, col in enumerate(problem_df.columns):
        sku_df.insert(21 + offset, col, problem_df[col].to_numpy())

    sku_df["__watch_healthy__"] = watch_healthy
    sku_df["__alert_prio__"] = alert_priority
    sku_df[f"MCH2 12M金額 Top {core_pct_int}%"] = np.where(cs_arr, "是", "否")
    sku_df[f"MCH2 12M毛利 Top {core_pct_int}%"] = np.where(cg_arr, "是", "否")
    sku_df[f"MCH2 效率轉折點 Top {knee_pct_int}%"] = np.where(in_knee, "是", "否")

    tier_rank = {t: idx for idx, t in enumerate(S27_TIER_ORDER)}
    sku_df["__tr__"] = sku_df["保留分級"].map(tier_rank).fillna(99)
    sku_df = sku_df.sort_values(["__tr__", "年化 Net Sales (12M)"], ascending=[True, False], kind="mergesort").drop(columns=["__tr__"]).reset_index(drop=True)

    # 彙總表：先算 MCH2 取得精確上下限，再向上彙總至 Cate（MCH1），確保 100% 一致
    mch2_df = _build_s27_group_summary(
        sku_df,
        ["MCH1", "MCH2"],
        core_pct=core_pct,
        knee_pct=knee_pct,
        new_sku_buffer_pct=new_sku_buffer_pct,
        min_gmroi=min_gmroi,
        include_pl_flag=False,
        include_pl_counts=True,
        include_action_col="mch2",
        include_problem_counts=True,
    )
    mch2_targets: dict[tuple[str, str], tuple[int, int]] = {}
    if not mch2_df.empty:
        for _, r in mch2_df.iterrows():
            if r["MCH1"] == "總計":
                continue
            mch2_targets[(str(r["MCH1"]), str(r["MCH2"]))] = (
                int(r["建議理想 SKU 下限"]),
                int(r["建議理想 SKU 上限"]),
            )

    cate_df = _build_s27_group_summary(
        sku_df,
        ["MCH1"],
        core_pct=core_pct,
        knee_pct=knee_pct,
        new_sku_buffer_pct=new_sku_buffer_pct,
        min_gmroi=min_gmroi,
        mch2_targets=mch2_targets,
        include_pl_flag=False,
        include_pl_counts=True,
        include_action_col="mch2",
        include_problem_counts=True,
    )

    sst_df = _build_s27_group_summary(
        sku_df,
        ["Source Sub Type"],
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
    pl_compare_df = _build_s27_group_summary(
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

    cross_df = _build_s27_group_summary(
        sku_df,
        ["MCH1", "MCH2", "Source Sub Type"],
        core_pct=core_pct,
        knee_pct=knee_pct,
        new_sku_buffer_pct=new_sku_buffer_pct,
        min_gmroi=min_gmroi,
        include_pl_flag=True,
        include_pl_counts=False,
        include_action_col="cross",
    )

    alerts_summary_df, alerts_detail_df = _build_s27_action_alerts(sku_df)
    brand_df, vendor_df = _build_s27_brand_vendor(sku_df, min_gmroi=min_gmroi)
    overlap_df = _build_s27_price_func_overlap(sku_df, min_gmroi=min_gmroi)
    problem_grade_df, problem_type_df = _build_s27_problem_summary(sku_df)
    problem_detail_df = _build_s27_problem_detail(sku_df)
    quadrant_summary_df = _build_s27_quadrant_summary(sku_df)
    scenario_df = _build_s27_scenario(sku_df)
    tier_health_df = _build_s27_tier_health(sku_df)
    dq_summary_df, dq_detail_df = _build_s27_data_quality(sku_df, mch2_missing)

    sku_df = sku_df.drop(columns=["__watch_healthy__", "__alert_prio__", "__mch2_missing__"])

    cate_tot = cate_df.iloc[-1] if not cate_df.empty else {}
    active_total = int(cate_tot.get("實質活躍 SKU 數", 0)) if len(cate_tot) else 0
    ideal_lo_total = int(cate_tot.get("建議理想 SKU 下限", 0)) if len(cate_tot) else 0
    ideal_hi_total = int(cate_tot.get("建議理想 SKU 上限", 0)) if len(cate_tot) else 0
    cut_hi_total = int(cate_tot.get("建議精簡 SKU 數 (按上限)", 0)) if len(cate_tot) else 0
    tail_cnt_total = int((sku_df["保留分級"] == S27_TIER_TAIL).sum())
    tail_stock_total = float(sku_df.loc[sku_df["保留分級"] == S27_TIER_TAIL, "全線存貨成本"].fillna(0.0).sum())
    pl_active_total = int(
        ((sku_df["是否 Private Label"] == "是") & (~sku_df["保留分級"].isin([S27_TIER_INACTIVE, S27_TIER_DORMANT]))).sum()
    )
    seasonal_prot_total = int((sku_df["保留分級"] == S27_TIER_SEASONAL).sum())

    pl_row = pl_compare_df[pl_compare_df["Private Label 分類"].str.startswith("Private Label")]
    non_pl_row = pl_compare_df[pl_compare_df["Private Label 分類"].str.startswith("非 Private Label")]

    stats = {
        "total_skus": int(len(sku_df)),
        "active_skus": active_total,
        "dormant_skus": int((sku_df["保留分級"] == S27_TIER_DORMANT).sum()),
        "inactive_skus": int((sku_df["保留分級"] == S27_TIER_INACTIVE).sum()),
        "pl_active_skus": pl_active_total,
        "seasonal_protected_skus": seasonal_prot_total,
        "ideal_lo": ideal_lo_total,
        "ideal_hi": ideal_hi_total,
        "cut_by_hi": cut_hi_total,
        "cut_pct_hi": _safe_ratio(cut_hi_total, active_total),
        "tail_skus": tail_cnt_total,
        "tail_stock_cm": round(tail_stock_total, 2),
        "sales_12m": float(cate_tot.get("12M 實際 Net Sales", 0.0)) if len(cate_tot) else 0.0,
        "gp_12m": float(cate_tot.get("12M 實際 GP$", 0.0)) if len(cate_tot) else 0.0,
        "ann_net_sales": float(cate_tot.get("年化 Net Sales (12M)", 0.0)) if len(cate_tot) else 0.0,
        "ann_gp": float(cate_tot.get("年化 GP$ (12M)", np.nan)) if len(cate_tot) else np.nan,
        "gp_pct": float(cate_tot.get("毛利率 GP%", np.nan)) if len(cate_tot) else np.nan,
        "gmroi_full": float(cate_tot.get("全線 GMROI (含倉庫)", np.nan)) if len(cate_tot) else np.nan,
        "gmroi_shop": float(cate_tot.get("店舖 GMROI (對照)", np.nan)) if len(cate_tot) else np.nan,
        "full_stock_cm": float(cate_tot.get("全線存貨成本", 0.0)) if len(cate_tot) else 0.0,
        "pl_gp_pct": float(pl_row["毛利率 GP%"].iloc[0]) if not pl_row.empty and pd.notna(pl_row["毛利率 GP%"].iloc[0]) else np.nan,
        "pl_gmroi_full": float(pl_row["全線 GMROI (含倉庫)"].iloc[0]) if not pl_row.empty and pd.notna(pl_row["全線 GMROI (含倉庫)"].iloc[0]) else np.nan,
        "non_pl_gp_pct": float(non_pl_row["毛利率 GP%"].iloc[0]) if not non_pl_row.empty and pd.notna(non_pl_row["毛利率 GP%"].iloc[0]) else np.nan,
        "non_pl_gmroi_full": float(non_pl_row["全線 GMROI (含倉庫)"].iloc[0]) if not non_pl_row.empty and pd.notna(non_pl_row["全線 GMROI (含倉庫)"].iloc[0]) else np.nan,
        "tier_counts": {t: int((sku_df["保留分級"] == t).sum()) for t in S27_TIER_ORDER},
        "ref_date": ref_date.strftime("%Y-%m-%d"),
        "month_range": meta.get("month_range", "過去 12 個月"),
        "p3m_range": meta.get("p3m_range", "近 3 個月"),
        "h1_range": meta.get("h1_range", ""),
        "h2_range": meta.get("h2_range", ""),
        "new_sku_days": new_sku_days,
        "new_sku_buffer_pct": new_sku_buffer_pct,
        "core_pct": core_pct,
        "knee_pct": knee_pct,
        "min_monthly_qty_per_shop": min_monthly_qty_per_shop,
        "min_gmroi": min_gmroi,
        "protect_private_label": protect_private_label,
        "pl_relax_factor": pl_relax_factor,
        "protect_seasonal": protect_seasonal,
        "annualize_midyear_launch": annualize_midyear_launch,
        "must_carry_count": len(mc_set),
        "exclude_staff_mac": exclude_staff_mac,
        "exclude_samples": exclude_samples,
        "excluded_sample_rows": excluded_samples,
        "excluded_non_retail_rows": excluded_non_retail,
        "low_margin_pct": low_margin_pct,
        "overstock_val_min": overstock_val_min,
        "discount_pct_min": discount_pct_min,
        "wide_dist_min_stores": wide_dist_min_stores,
        "alert_skus_count": int(len(alerts_detail_df)),
        "sick_core_skus": int((sku_df["管理處置象限"] == S27_QUAD_SICK_CORE).sum()),
        "cut_now_skus": int((sku_df["管理處置象限"] == S27_QUAD_CUT_NOW).sum()),
        "p1_skus": int((sku_df["問題等級"] == S27_PROBLEM_P1).sum()),
        "p2_skus": int((sku_df["問題等級"] == S27_PROBLEM_P2).sum()),
        "p3_skus": int((sku_df["問題等級"] == S27_PROBLEM_P3).sum()),
        "problem_skus": int(sku_df["問題等級"].isin([S27_PROBLEM_P1, S27_PROBLEM_P2]).sum()),
        "problem_stock_cm": round(
            float(
                sku_df.loc[
                    sku_df["問題等級"].isin([S27_PROBLEM_P1, S27_PROBLEM_P2]), "全線存貨成本"
                ]
                .fillna(0.0)
                .sum()
            ),
            2,
        ),
        "dead_stock_skus": int(
            sku_df["問題類型"].fillna("").astype(str).str.contains(S27_PT_DEAD_STOCK, regex=False).sum()
        ),
        "dead_stock_cm": round(
            float(
                sku_df.loc[
                    sku_df["問題類型"].fillna("").astype(str).str.contains(S27_PT_DEAD_STOCK, regex=False),
                    "全線存貨成本",
                ]
                .fillna(0.0)
                .sum()
            ),
            2,
        ),
    }

    tier_summary_df, tier_by_buyer_df = _build_s27_tier_summary(sku_df)

    return {
        "sku_df": sku_df,
        "tier_summary_df": tier_summary_df,
        "tier_by_buyer_df": tier_by_buyer_df,
        "quadrant_summary_df": quadrant_summary_df,
        "alerts_summary_df": alerts_summary_df,
        "alerts_detail_df": alerts_detail_df,
        "problem_grade_df": problem_grade_df,
        "problem_type_df": problem_type_df,
        "problem_detail_df": problem_detail_df,
        "scenario_df": scenario_df,
        "tier_health_df": tier_health_df,
        "data_quality_summary_df": dq_summary_df,
        "data_quality_detail_df": dq_detail_df,
        "brand_df": brand_df,
        "vendor_df": vendor_df,
        "overlap_df": overlap_df,
        "pl_compare_df": pl_compare_df,
        "sst_df": sst_df,
        "cate_df": cate_df,
        "mch2_df": mch2_df,
        "cross_df": cross_df,
        "stats": stats,
    }, warnings


_S27_TIER_ACTION_HINTS = {
    S27_TIER_MUST_CARRY: "強制保留，確保不斷貨並維持重點陳列",
    S27_TIER_CORE: "公司全年核心主力，優先保障存貨供應與貨架資源",
    S27_TIER_PL_HIGH_GP: "高毛利差異化貨品，持續保護並強化推廣",
    S27_TIER_SEASONAL: "季節性主力貨品，配合淡旺季彈性控倉",
    S27_TIER_NEW: "上市觀察期內，持續追蹤店均銷量與周轉表現",
    S27_TIER_WATCH: "檢討倉庫水位、縮減零銷鋪貨店數或重議毛利",
    S27_TIER_TAIL: "建議停止補貨、分批促銷清貨，並按先出後進原則控制存貨",
    S27_TIER_DORMANT: "建議於系統轉為 Inactive，清理無效空主檔",
    S27_TIER_INACTIVE: "不計入理想 SKU，優先清理餘貨或跟進狀態",
}


def _build_s27_tier_summary(sku_df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    """建立 S27「保留分級總覽」及「各 Buyer × 保留分級分佈」兩張 Summary 分析表。"""
    if sku_df.empty:
        return pd.DataFrame(), pd.DataFrame()

    total_skus = int(len(sku_df))
    non_oper_tiers = {S27_TIER_DORMANT, S27_TIER_INACTIVE}
    active_total = int((~sku_df["保留分級"].isin(non_oper_tiers)).sum())
    total_sales_12m = float(sku_df["12M Net Sales"].fillna(0.0).sum())
    total_gp_12m = float(sku_df["12M GP$"].fillna(0.0).sum())
    total_ann_sales = float(sku_df["年化 Net Sales (12M)"].fillna(0.0).sum())
    total_ann_gp = float(sku_df["年化 GP$ (12M)"].fillna(0.0).sum())
    total_full_val = float(sku_df["全線存貨成本"].fillna(0.0).sum())

    rows: list[dict[str, Any]] = []
    for tier in S27_TIER_ORDER:
        g = sku_df[sku_df["保留分級"] == tier]
        cnt = int(len(g))
        is_act_tier = tier not in non_oper_tiers
        pl_cnt = int((g["是否 Private Label"] == "是").sum())
        seas_cnt = int((g["季節標記"] != "").sum())
        sales_12m = float(g["12M Net Sales"].fillna(0.0).sum())
        gp_12m = float(g["12M GP$"].fillna(0.0).sum())
        ann_sales = float(g["年化 Net Sales (12M)"].fillna(0.0).sum())
        ann_gp = float(g["年化 GP$ (12M)"].fillna(0.0).sum())
        gp_pct = _safe_ratio(ann_gp, ann_sales)
        full_val = float(g["全線存貨成本"].fillna(0.0).sum())
        shop_val = float(g["店舖存貨成本"].fillna(0.0).sum())
        wh_val = float(g["倉庫存貨成本"].fillna(0.0).sum())
        gmroi_full = _safe_ratio(ann_gp, full_val)
        gmroi_shop = _safe_ratio(ann_gp, shop_val)

        rows.append({
            "保留分級": tier,
            "SKU 數": cnt,
            "佔總 SKU %": _safe_ratio(cnt, total_skus),
            "佔實質活躍 %": _safe_ratio(cnt, active_total) if is_act_tier else np.nan,
            "Private Label 數": pl_cnt,
            "季節品數": seas_cnt,
            "12M 實際 Net Sales": round(sales_12m, 2),
            "12M 實際 GP$": round(gp_12m, 2),
            "年化 Net Sales (12M)": round(ann_sales, 2),
            "銷售佔比 %": _safe_ratio(ann_sales, total_ann_sales),
            "年化 GP$ (12M)": round(ann_gp, 2),
            "毛利佔比 %": _safe_ratio(ann_gp, total_ann_gp),
            "毛利率 GP%": gp_pct,
            "全線存貨成本": round(full_val, 2),
            "存貨成本佔比 %": _safe_ratio(full_val, total_full_val),
            "店舖存貨成本": round(shop_val, 2),
            "倉庫存貨成本": round(wh_val, 2),
            "全線 GMROI (含倉庫)": round(gmroi_full, 2) if pd.notna(gmroi_full) else np.nan,
            "店舖 GMROI (對照)": round(gmroi_shop, 2) if pd.notna(gmroi_shop) else np.nan,
            "管理行動建議": _S27_TIER_ACTION_HINTS.get(tier, ""),
        })

    t_shop_val = float(sku_df["店舖存貨成本"].fillna(0.0).sum())
    t_wh_val = float(sku_df["倉庫存貨成本"].fillna(0.0).sum())
    rows.append({
        "保留分級": "總計",
        "SKU 數": total_skus,
        "佔總 SKU %": 1.0 if total_skus > 0 else np.nan,
        "佔實質活躍 %": 1.0 if active_total > 0 else np.nan,
        "Private Label 數": int((sku_df["是否 Private Label"] == "是").sum()),
        "季節品數": int((sku_df["季節標記"] != "").sum()),
        "12M 實際 Net Sales": round(total_sales_12m, 2),
        "12M 實際 GP$": round(total_gp_12m, 2),
        "年化 Net Sales (12M)": round(total_ann_sales, 2),
        "銷售佔比 %": 1.0 if total_ann_sales > 0 else np.nan,
        "年化 GP$ (12M)": round(total_ann_gp, 2),
        "毛利佔比 %": 1.0 if total_ann_gp > 0 else np.nan,
        "毛利率 GP%": _safe_ratio(total_ann_gp, total_ann_sales),
        "全線存貨成本": round(total_full_val, 2),
        "存貨成本佔比 %": 1.0 if total_full_val > 0 else np.nan,
        "店舖存貨成本": round(t_shop_val, 2),
        "倉庫存貨成本": round(t_wh_val, 2),
        "全線 GMROI (含倉庫)": round(_safe_ratio(total_ann_gp, total_full_val), 2) if total_full_val > 0 else np.nan,
        "店舖 GMROI (對照)": round(_safe_ratio(total_ann_gp, t_shop_val), 2) if t_shop_val > 0 else np.nan,
        "管理行動建議": "",
    })
    tier_summary_df = pd.DataFrame(rows)

    # ② 各 Buyer × 保留分級分佈
    buyer_rows: list[dict[str, Any]] = []
    buyers_sorted = sorted(sku_df["Buyer"].dropna().unique(), key=extract_buyer_number)
    for b in buyers_sorted:
        g = sku_df[sku_df["Buyer"] == b]
        vc = g["保留分級"].value_counts().to_dict()
        act_cnt = int((~g["保留分級"].isin(non_oper_tiers)).sum())
        tail_cnt = int(vc.get(S27_TIER_TAIL, 0))
        tail_val = float(g.loc[g["保留分級"] == S27_TIER_TAIL, "全線存貨成本"].fillna(0.0).sum())
        b_gp = float(g["年化 GP$ (12M)"].fillna(0.0).sum())
        b_full = float(g["全線存貨成本"].fillna(0.0).sum())
        brow: dict[str, Any] = {"Buyer": b}
        for t in S27_TIER_ORDER:
            brow[t] = int(vc.get(t, 0))
        brow["實質活躍 SKU 數"] = act_cnt
        brow["長尾佔活躍 %"] = _safe_ratio(tail_cnt, act_cnt)
        brow["長尾全線存貨成本"] = round(tail_val, 2)
        bad_m = g["問題等級"].isin([S27_PROBLEM_P1, S27_PROBLEM_P2]) if "問題等級" in g.columns else pd.Series(False, index=g.index)
        brow["P1 嚴重數"] = int((g["問題等級"] == S27_PROBLEM_P1).sum()) if "問題等級" in g.columns else 0
        brow["P2 優先數"] = int((g["問題等級"] == S27_PROBLEM_P2).sum()) if "問題等級" in g.columns else 0
        brow["問題存貨成本"] = round(float(g.loc[bad_m, "全線存貨成本"].fillna(0.0).sum()), 2)
        brow["全線 GMROI (含倉庫)"] = round(_safe_ratio(b_gp, b_full), 2) if b_full > 0 else np.nan
        buyer_rows.append(brow)

    if buyer_rows:
        tot_b: dict[str, Any] = {"Buyer": "總計"}
        for t in S27_TIER_ORDER:
            tot_b[t] = int((sku_df["保留分級"] == t).sum())
        tot_tail = tot_b[S27_TIER_TAIL]
        tot_tail_val = float(sku_df.loc[sku_df["保留分級"] == S27_TIER_TAIL, "全線存貨成本"].fillna(0.0).sum())
        tot_b["實質活躍 SKU 數"] = active_total
        tot_b["長尾佔活躍 %"] = _safe_ratio(tot_tail, active_total)
        tot_b["長尾全線存貨成本"] = round(tot_tail_val, 2)
        if "問題等級" in sku_df.columns:
            bad_all = sku_df["問題等級"].isin([S27_PROBLEM_P1, S27_PROBLEM_P2])
            tot_b["P1 嚴重數"] = int((sku_df["問題等級"] == S27_PROBLEM_P1).sum())
            tot_b["P2 優先數"] = int((sku_df["問題等級"] == S27_PROBLEM_P2).sum())
            tot_b["問題存貨成本"] = round(
                float(sku_df.loc[bad_all, "全線存貨成本"].fillna(0.0).sum()), 2
            )
        else:
            tot_b["P1 嚴重數"] = 0
            tot_b["P2 優先數"] = 0
            tot_b["問題存貨成本"] = 0.0
        tot_b["全線 GMROI (含倉庫)"] = round(_safe_ratio(total_ann_gp, total_full_val), 2) if total_full_val > 0 else np.nan
        buyer_rows.append(tot_b)
    tier_by_buyer_df = pd.DataFrame(buyer_rows)

    return tier_summary_df, tier_by_buyer_df


_S27_ALERT_META = [
    ("🛑長尾／停售仍有在途採購單", "長尾／停售，或非 A 類（A1/A2/A3）低 GMROI 兼存貨偏高（>6 個月可售或 >2 倍理想周轉）之觀察品仍有在途採購單", "立即審視能否取消、減單或延期，避免同時清理舊貨與購入新貨"),
    ("🚨主力品缺貨預警", "核心／必留／Private Label 主力品缺貨風險（Code 1/2/3/4/8）", "優先催貨及調整補貨分配，防止高回報主力斷貨損失銷售"),
    ("⚠️連續零銷售（≥3 個月）", "實質活躍成熟品連續 ≥3 個月零銷", "確認是否斷貨或失去需求，評估轉為停售及安排清貨"),
    ("💸高折扣／毛利惡化", "高折扣低毛利或 MTD 毛利較全年跌逾 5%", "檢討促銷力度與採購成本，防止持續侵蝕整體毛利"),
    ("📦存貨嚴重積壓（>2 倍理想周轉）", "實際周轉逾理想周轉 2 倍且存貨 ≥ $10,000", "暫停補貨並檢討安全存貨水位，加速消化多餘倉庫存貨"),
    ("🔒倉庫鎖定存貨（Blocked／QI）", "倉庫 Blocked／QI 不可售存貨 > 0", "通知倉務及質素控制部門跟進檢驗放行、退貨或報廢，釋放存貨成本"),
    ("📍鋪貨範圍過廣（建議縮減店數）", "鋪貨 ≥20 店但有銷店舖佔比 < 40%", "毋須淘汰 SKU，將鋪貨收窄至高產出核心分店即可推高 GMROI"),
]


def _build_s27_action_alerts(sku_df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    """建立「採購行動警示總覽」與「採購行動警示明細」。"""
    if sku_df.empty:
        return pd.DataFrame(), pd.DataFrame()

    tag_s = sku_df["行動警示標籤"].fillna("").astype(str)
    has_alert = tag_s != ""

    sum_rows: list[dict[str, Any]] = []
    for token, desc, action in _S27_ALERT_META:
        m = tag_s.str.contains(token, regex=False)
        sub = sku_df[m]
        sum_rows.append({
            "警示類別": token,
            "觸發條件說明": desc,
            "涉及 SKU 數": int(len(sub)),
            "涉及全線存貨成本": round(float(sub["全線存貨成本"].fillna(0.0).sum()), 2),
            "涉及在途採購單件數": int(round(float(sub["在途採購單件數"].fillna(0.0).sum()))),
            "涉及倉庫鎖定件數": int(round(float(sub["倉庫鎖定件數（Blocked＋QI）"].fillna(0.0).sum()))),
            "建議行動": action,
        })
    any_sub = sku_df[has_alert]
    sum_rows.append({
        "警示類別": "總計（去重後涉及 SKU）",
        "觸發條件說明": "至少觸發上述 1 項警示之 SKU（單品可同時帶有多項警示）",
        "涉及 SKU 數": int(len(any_sub)),
        "涉及全線存貨成本": round(float(any_sub["全線存貨成本"].fillna(0.0).sum()), 2),
        "涉及在途採購單件數": int(round(float(any_sub["在途採購單件數"].fillna(0.0).sum()))),
        "涉及倉庫鎖定件數": int(round(float(any_sub["倉庫鎖定件數（Blocked＋QI）"].fillna(0.0).sum()))),
        "建議行動": "建議優先處理「🛑長尾／停售仍有在途採購單」及「🚨主力品缺貨預警」",
    })
    alerts_summary_df = pd.DataFrame(sum_rows)

    detail_cols = [
        "Buyer", "Brand", "Major Vendor", "SKU", "SKU Desc", "MCH2", "保留分級",
        "行動警示標籤", "全線 GMROI (含倉庫)", "毛利率 GP%", "MTD GP%", "毛利變化 (MTD−12M)",
        "零售折扣 %off", "在途採購單件數", "Potential OOS 級別", "倉庫鎖定件數（Blocked＋QI）",
        "全線存貨成本", "全線周轉日數", "理想周轉日數", "周轉超標倍數 (實際÷理想)",
        "連續零銷月數", "鋪貨店舖數 (Carry)", "有銷店舖佔比 %", "生命週期階段",
    ]
    avail_cols = [c for c in detail_cols if c in sku_df.columns]
    alerts_detail = sku_df.loc[has_alert].sort_values(
        ["__alert_prio__", "全線存貨成本"], ascending=[True, False], kind="mergesort"
    )[avail_cols].reset_index(drop=True)

    return alerts_summary_df, alerts_detail


def _build_s27_brand_vendor(sku_df: pd.DataFrame, *, min_gmroi: float = 1.0) -> tuple[pd.DataFrame, pd.DataFrame]:
    """按 Brand 與 Major Vendor 彙總全年績效，支援品牌汰弱留強與供應商議價。"""
    if sku_df.empty:
        return pd.DataFrame(), pd.DataFrame()

    non_oper_tiers = {S27_TIER_DORMANT, S27_TIER_INACTIVE}
    total_ann_sales = float(sku_df["年化 Net Sales (12M)"].fillna(0.0).sum())
    total_ann_gp = float(sku_df["年化 GP$ (12M)"].fillna(0.0).sum())
    total_full_val = float(sku_df["全線存貨成本"].fillna(0.0).sum())

    def _agg_entity(col: str) -> pd.DataFrame:
        rows: list[dict[str, Any]] = []
        for ent, g in sku_df.groupby(col, dropna=False, sort=False):
            ent_name = str(ent).strip() or "(空白)"
            act = g[~g["保留分級"].isin(non_oper_tiers)]
            act_cnt = int(len(act))
            core_cnt = int((g["保留分級"] == S27_TIER_CORE).sum())
            tail_cnt = int((g["保留分級"] == S27_TIER_TAIL).sum())
            alert_cnt = int((g["行動警示標籤"].fillna("") != "").sum())
            stop_po_cnt = int(g["行動警示標籤"].fillna("").str.contains("🛑長尾／停售仍有在途採購單", regex=False).sum())
            ann_sales = float(g["年化 Net Sales (12M)"].fillna(0.0).sum())
            ann_gp = float(g["年化 GP$ (12M)"].fillna(0.0).sum())
            full_val = float(g["全線存貨成本"].fillna(0.0).sum())
            shop_val = float(g["店舖存貨成本"].fillna(0.0).sum())
            tail_val = float(g.loc[g["保留分級"] == S27_TIER_TAIL, "全線存貨成本"].fillna(0.0).sum())
            oo_qty = int(round(float(g["在途採購單件數"].fillna(0.0).sum())))
            gmroi_f = _safe_ratio(ann_gp, full_val)
            gmroi_s = _safe_ratio(ann_gp, shop_val)
            tail_ratio = _safe_ratio(tail_cnt, act_cnt)

            if act_cnt == 0:
                hint = "無實質活躍 SKU，建議清理主檔"
            elif np.isfinite(gmroi_f) and gmroi_f >= min_gmroi * 2.5 and (np.isnan(tail_ratio) or tail_ratio < 0.30):
                hint = "高回報核心夥伴，優先擴展及保護"
            elif (np.isfinite(gmroi_f) and gmroi_f < min_gmroi) or (np.isfinite(tail_ratio) and tail_ratio >= 0.50):
                hint = "整體效率偏低或長尾過半，建議重議條件或整批精簡"
            elif stop_po_cnt > 0:
                hint = f"有 {stop_po_cnt} 款低效品仍在途採購單，建議優先檢討訂單"
            else:
                hint = "表現穩健，持續汰弱留強"

            bad_m = (
                g["問題等級"].isin([S27_PROBLEM_P1, S27_PROBLEM_P2])
                if "問題等級" in g.columns
                else pd.Series(False, index=g.index)
            )
            rows.append({
                col: ent_name,
                "總 SKU 數": int(len(g)),
                "實質活躍 SKU 數": act_cnt,
                "核心保留數": core_cnt,
                "長尾精簡候選數": tail_cnt,
                "長尾佔活躍 %": tail_ratio,
                "P1 嚴重數": int((g["問題等級"] == S27_PROBLEM_P1).sum()) if "問題等級" in g.columns else 0,
                "P2 優先數": int((g["問題等級"] == S27_PROBLEM_P2).sum()) if "問題等級" in g.columns else 0,
                "問題存貨成本": round(float(g.loc[bad_m, "全線存貨成本"].fillna(0.0).sum()), 2),
                "年化 Net Sales (12M)": round(ann_sales, 2),
                "銷售佔比 %": _safe_ratio(ann_sales, total_ann_sales),
                "年化 GP$ (12M)": round(ann_gp, 2),
                "毛利佔比 %": _safe_ratio(ann_gp, total_ann_gp),
                "毛利率 GP%": _safe_ratio(ann_gp, ann_sales),
                "全線存貨成本": round(full_val, 2),
                "長尾存貨成本": round(tail_val, 2),
                "全線 GMROI (含倉庫)": round(gmroi_f, 2) if pd.notna(gmroi_f) else np.nan,
                "店舖 GMROI (對照)": round(gmroi_s, 2) if pd.notna(gmroi_s) else np.nan,
                "在途採購單件數": oo_qty,
                "警示 SKU 數": alert_cnt,
                "品牌／供應商建議": hint,
            })

        out = pd.DataFrame(rows)
        if not out.empty:
            out = out.sort_values("年化 Net Sales (12M)", ascending=False, kind="mergesort").reset_index(drop=True)
            t_act = int(out["實質活躍 SKU 數"].sum())
            t_tail = int(out["長尾精簡候選數"].sum())
            t_shop = float(sku_df["店舖存貨成本"].fillna(0.0).sum())
            tot = {
                col: "總計",
                "總 SKU 數": int(out["總 SKU 數"].sum()),
                "實質活躍 SKU 數": t_act,
                "核心保留數": int(out["核心保留數"].sum()),
                "長尾精簡候選數": t_tail,
                "長尾佔活躍 %": _safe_ratio(t_tail, t_act),
                "P1 嚴重數": int(out["P1 嚴重數"].sum()),
                "P2 優先數": int(out["P2 優先數"].sum()),
                "問題存貨成本": round(float(out["問題存貨成本"].sum()), 2),
                "年化 Net Sales (12M)": round(total_ann_sales, 2),
                "銷售佔比 %": 1.0 if total_ann_sales > 0 else np.nan,
                "年化 GP$ (12M)": round(total_ann_gp, 2),
                "毛利佔比 %": 1.0 if total_ann_gp > 0 else np.nan,
                "毛利率 GP%": _safe_ratio(total_ann_gp, total_ann_sales),
                "全線存貨成本": round(total_full_val, 2),
                "長尾存貨成本": round(float(out["長尾存貨成本"].sum()), 2),
                "全線 GMROI (含倉庫)": round(_safe_ratio(total_ann_gp, total_full_val), 2) if total_full_val > 0 else np.nan,
                "店舖 GMROI (對照)": round(_safe_ratio(total_ann_gp, t_shop), 2) if t_shop > 0 else np.nan,
                "在途採購單件數": int(out["在途採購單件數"].sum()),
                "警示 SKU 數": int(out["警示 SKU 數"].sum()),
                "品牌／供應商建議": "",
            }
            out = pd.concat([out, pd.DataFrame([tot])], ignore_index=True)
        return out

    return _agg_entity("Brand"), _agg_entity("Major Vendor")


def _build_s27_price_func_overlap(sku_df: pd.DataFrame, *, min_gmroi: float = 1.0) -> pd.DataFrame:
    """按 MCH1 × MCH2 × Function × 價格帶 彙總同質化擁擠度，協助精簡重複款而非獨特款。"""
    if sku_df.empty:
        return pd.DataFrame()

    non_oper_tiers = {S27_TIER_DORMANT, S27_TIER_INACTIVE}
    oper = sku_df[~sku_df["保留分級"].isin(non_oper_tiers)]
    if oper.empty:
        return pd.DataFrame()

    rows: list[dict[str, Any]] = []
    for (m1, m2, fn, pb), g in oper.groupby(["MCH1", "MCH2", "Function", "價格帶"], dropna=False, sort=False):
        act_cnt = int(len(g))
        core_cnt = int((g["保留分級"] == S27_TIER_CORE).sum())
        tail_cnt = int((g["保留分級"] == S27_TIER_TAIL).sum())
        ann_sales = float(g["年化 Net Sales (12M)"].fillna(0.0).sum())
        ann_gp = float(g["年化 GP$ (12M)"].fillna(0.0).sum())
        full_val = float(g["全線存貨成本"].fillna(0.0).sum())
        gmroi_f = _safe_ratio(ann_gp, full_val)
        tail_ratio = _safe_ratio(tail_cnt, act_cnt)

        if act_cnt >= 10 and ((np.isfinite(tail_ratio) and tail_ratio >= 0.35) or (np.isfinite(gmroi_f) and gmroi_f < min_gmroi)):
            tag = "🔴 同質化擁擠，優先精簡重複長尾款"
        elif act_cnt >= 6 and np.isfinite(tail_ratio) and tail_ratio >= 0.30:
            tag = "🟠 款式偏多，建議汰弱留強"
        elif np.isfinite(gmroi_f) and gmroi_f >= min_gmroi * 2.0:
            tag = "🟢 高效差異化區間，可保留或適度擴充"
        else:
            tag = "⚪ 結構尚算平衡"

        rows.append({
            "MCH1": m1,
            "MCH2": m2,
            "Function": fn,
            "價格帶": pb,
            "實質活躍 SKU 數": act_cnt,
            "核心保留數": core_cnt,
            "長尾精簡候選數": tail_cnt,
            "長尾佔活躍 %": tail_ratio,
            "年化 Net Sales (12M)": round(ann_sales, 2),
            "年化 GP$ (12M)": round(ann_gp, 2),
            "毛利率 GP%": _safe_ratio(ann_gp, ann_sales),
            "全線存貨成本": round(full_val, 2),
            "全線 GMROI (含倉庫)": round(gmroi_f, 2) if pd.notna(gmroi_f) else np.nan,
            "同質化擁擠評估": tag,
        })

    out = pd.DataFrame(rows)
    if not out.empty:
        out = out.sort_values(["實質活躍 SKU 數", "長尾精簡候選數"], ascending=[False, False], kind="mergesort").reset_index(drop=True)
    return out


# ─── S27 Excel 美化匯出 ──────────────────────────────────────────────────────

def _s27_col_num_fmt(col_name: str) -> str | None:
    if col_name == "問題分數" or "排名" in col_name:
        return "#,##0"
    if "可售月數" in col_name:
        return "#,##0.0"
    if col_name.endswith("%") or "佔比" in col_name or "率" in col_name or "%off" in col_name or "變化" in col_name:
        return "0.0%"
    if "GMROI" in col_name or "店均月銷量" in col_name or col_name == "年化係數" or "倍數" in col_name:
        return "#,##0.00"
    if "周轉日數" in col_name or col_name == "零售價":
        return "#,##0.0"
    if any(k in col_name for k in ("Net Sales", "GP$", "存貨成本", "存貨釋放")):
        return "#,##0"
    if any(k in col_name for k in ("SKU 數", "活躍數", "保留數", "候選數", "Label 數", "季節品數", "主檔數", "待清數", "店舖數", "件數", "月數", "嚴重數", "優先數", "Sold Qty", "下限", "上限", "交貨期")) or col_name in S27_TIER_ORDER:
        return "#,##0"
    return None


def _write_s27_table(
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

    fmts = [_s27_col_num_fmt(c) for c in cols]
    gmroi_idx = {ci for ci, c in enumerate(cols, 1) if "GMROI" in c}
    tier_idx = cols.index("保留分級") + 1 if (highlight_tier_col and "保留分級" in cols) else None
    problem_idx = cols.index("問題等級") + 1 if "問題等級" in cols else None
    quad_idx = cols.index("管理處置象限") + 1 if "管理處置象限" in cols else None
    sst_idx = cols.index("Source Sub Type") + 1 if "Source Sub Type" in cols else None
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
                if tier_idx is not None and ci == tier_idx and val in _S27_TIER_FILLS:
                    cell.fill = _S27_TIER_FILLS[val]
                    cell.font = _BOLD_FONT
                if problem_idx is not None and ci == problem_idx and val in _PROBLEM_GRADE_FILLS:
                    cell.fill = _PROBLEM_GRADE_FILLS[val]
                    cell.font = _BOLD_FONT
                if quad_idx is not None and ci == quad_idx and val in _S27_QUAD_FILLS:
                    cell.fill = _S27_QUAD_FILLS[val]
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


def _write_s27_guide(ws, stats: dict[str, Any]) -> None:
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
    seas_on = bool(stats.get("protect_seasonal", True))
    mid_ann = bool(stats.get("annualize_midyear_launch", True))
    h1_range = str(stats.get("h1_range") or "前 6 個月")
    h2_range = str(stats.get("h2_range") or "後 6 個月")

    r = 1
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
    c = ws.cell(row=r, column=1, value="S27 全年（12 個月）公司級 SKU 理想數量與真實 GMROI 分析報表")
    c.font = Font(name="Calibri", size=15, bold=True, color="1A1A2E")
    ws.row_dimensions[r].height = 28
    r += 1

    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
    c = ws.cell(row=r, column=1, value="以 RPT-S27 完整 12 個月實際銷售與毛利計算全年 GMROI，結合季節品保護與休眠主檔篩除")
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

    _sec("① 本次 S27 執行參數與數據概覽")
    params = [
        ("數據來源與期間", f"RPT-S27 Weekly SKU Master Report（全年：{stats.get('month_range', '')}；近 3 個月趨勢：{stats.get('p3m_range', '')}）"),
        ("Buyer 篩選範圍", f"僅計算 1 字頭 Retail Buyer（已自動剔除 2 字頭 SSDC、Z 字頭非銷售產品等共 {int(stats.get('excluded_non_retail_rows', 0)):,} 項非 Retail 紀錄）"),
        ("全年毛利計算準則", "12 個月實際 GP$ ＝ 12 個月 Net Sales － 12 個月 COGS；" + ("上市 3–12 個月之新品按實際在售月數公平年化" if mid_ann else "直接採用 12 個月實績")),
        ("GMROI 主指標與對照", "全線 GMROI（含倉庫）＝ 年化 GP$ ÷ 全線存貨成本；對照：店舖 GMROI ＝ 年化 GP$ ÷ 店舖存貨成本"),
        ("新品與季節品保護", f"基準日 {stats.get('ref_date', '')}；上市 ≤ {new_days} 日為新品保護（預留 +{buf_int}% 額度）；季節品保護（SUMMER／WINTER）：{'開啟' if seas_on else '關閉'}"),
        ("核心線／效率轉折點", f"核心線 Top {core_int}%（12M 銷售額／毛利）；效率轉折點 Top {knee_int}%（最後 {tail_int}% 為長尾）"),
        ("H1／H2 期間切分", f"H1＝{h1_range}；H2＝{h2_range}（按報表月份順序各 6 個月，非日曆年或財政年度）"),
        ("單品門檻與 PL 保護", f"店均月銷量 ≥ {min_qty:.1f} 件／店／月；全線 GMROI ≥ {min_gmroi:.2f}；Private Label 保護：{'開啟（門檻折讓至 ' + str(pl_relax) + '%）' if pl_on else '關閉'}"),
        ("全公司彙總結果", f"實質活躍 SKU {int(stats.get('active_skus', 0)):,} 個（另剔除休眠主檔 {int(stats.get('dormant_skus', 0)):,} 個、非活躍／待清 {int(stats.get('inactive_skus', 0)):,} 個）→ 建議理想區間 {int(stats.get('ideal_lo', 0)):,}–{int(stats.get('ideal_hi', 0)):,} 個（按上限可精簡 {int(stats.get('cut_by_hi', 0)):,} 個）"),
        ("問題診斷結果", f"P1 嚴重 {int(stats.get('p1_skus', 0)):,} 個、P2 優先 {int(stats.get('p2_skus', 0)):,} 個、P3 監察 {int(stats.get('p3_skus', 0)):,} 個；帶病主力 {int(stats.get('sick_core_skus', 0)):,} 個、立即停單清貨 {int(stats.get('cut_now_skus', 0)):,} 個；P1＋P2 合計佔用存貨 ${float(stats.get('problem_stock_cm', 0.0)):,.0f}，其中零銷積壓存貨 {int(stats.get('dead_stock_skus', 0)):,} 個（${float(stats.get('dead_stock_cm', 0.0)):,.0f}）"),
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
        ws.row_dimensions[r].height = 24
        r += 1
    r += 1

    _sec("② S27 改良計算與加總規則")
    notes = [
        "1. 實質活躍基數：先排除非活躍／待清（Discontinued、Write-off、Pending*）及休眠主檔（雖為 Active 但 12 個月無銷售、無存貨、無在途採購單、無鋪貨），確保理想 SKU 與精簡比率不被空主檔扭曲。",
        f"2. 保留分級判定（每個 MCH2 內獨立計算）：必留 (Must Carry) → 新品保護 (≤{new_days}日) → 核心保留（12M 金額或毛利 Top {core_int}% 且全線 GMROI 達標，或 Active Company A1/A2/A3 高周轉引流主力）→ 高毛利／PL策略保護 → 季節品保護 (SUMMER/WINTER) → 觀察優化 → 長尾精簡候選（最後 {tail_int}% 或 12 個月零銷）。",
        f"3. 理想 SKU 區間：每個 MCH2 下限 ＝（必留＋核心保留＋高毛利／PL策略保護＋季節品保護）× (1＋{buf_int}%)；上限再納入達標過渡品（12M 店均月銷達標或全線周轉 ≤ 120 日）。Cate（MCH1）與全公司總計由下屬 MCH2 精確加總，保證三表 100% 對齊。",
        "4. 加權 GMROI 與存貨快照提示：所有彙總表的 GMROI 皆以「全組年化 GP$ 合計 ÷ 全組存貨成本合計」加權計算，避免個別極低存貨單品扭曲平均值；由於存貨分母仍屬報表日快照，單品於大型促銷備貨或斷貨期間可能出現短期波動。",
        "5. 第二層分類（問題診斷與管理處置象限）：保留分級回答「是否保留」，問題等級回答「健康程度」，兩者結合為 5 大管理處置象限（健康主力／帶病主力／立即停單清貨／優化調整／主檔清理）。問題分數 0–100 ＝ 銷售動能 25 ＋ 毛利質素 25 ＋ 存貨效率 25 ＋ 鋪貨效率 15 ＋ 供應鏈錯配 10；≥55 為 P1、35–54 為 P2、18–34 為 P3。新品首 90 日及試用裝不因銷量低而重罰，季節品與節日品不因淡季而重罰。",
        "6. 問題類型可多於一項，但「主要問題」按嚴重度優先序僅取第一項（毛利偏低／負毛利 → 零銷積壓存貨 → 長尾／低效仍有在途採購單 → 停售仍有存貨／在途 → 主力品缺貨預警 → 長期零銷售 → 新品表現未達標 → 存貨嚴重積壓 → 倉店錯配 → 高折扣低毛利 → 毛利惡化 → 鋪貨範圍過廣 → 倉庫鎖定存貨 → 同質化末位 → 綜合表現偏弱），方便直接分派跟進。",
        "7. 精簡情境模擬：以實質活躍 SKU 為基準，模擬清理零銷積壓、優先處理長尾 P1、精簡全部長尾及同步清理非活躍餘貨後，剩餘活躍 SKU 數、銷售／毛利保留比例、總存貨釋放、須審視／取消的在途採購單件數與全線 GMROI。",
        "8. 「H2 vs H1 變化 %」＝（後 6 個月 Net Sales－前 6 個月）÷ 前 6 個月；正數為後半年轉強、負數為轉弱，H1 為 0 時留空。此為報表滾動期間，並非日曆年度。",
        "9. 此欄僅作中期動能參考；系統於非新品、非季節品、有銷月數少於 10 個月且變化 ≤ −25% 時，才會在「生命週期階段」標示「動能衰退」。",
    ]
    for line in notes:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        cell = ws.cell(row=r, column=1, value=line)
        cell.font = _BODY_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[r].height = 34
        r += 1
    r += 1

    _sec("③ 問題等級（P1／P2／P3）速查表（按本次執行門檻動態產生）")
    guide_df = get_s27_problem_guide_df(
        low_margin_pct=float(stats.get("low_margin_pct", 0.15)),
        overstock_val_min=float(stats.get("overstock_val_min", 10000.0)),
        discount_pct_min=float(stats.get("discount_pct_min", 0.30)),
        wide_dist_min_stores=int(stats.get("wide_dist_min_stores", 20)),
        new_sku_days=new_days,
    )
    for ci, h in enumerate(("問題等級（分數線）", "常見觸發情況（具體例子）", "建議處理節奏"), 1):
        hc = ws.cell(row=r, column=ci, value=h)
        hc.fill = _HDR_FILL
        hc.font = _HDR_FONT
        hc.alignment = Alignment(horizontal="center", vertical="center")
        hc.border = _THIN_BORDER
    ws.row_dimensions[r].height = 24
    r += 1
    for _, gr in guide_df.iterrows():
        g_name = str(gr["問題等級"])
        g_label = f"{g_name}（{gr['分數線']}）"
        for ci, val in enumerate((g_label, str(gr["常見觸發情況（具體例子）"]), str(gr["建議處理節奏"])), 1):
            sc = ws.cell(row=r, column=ci, value=val)
            sc.font = _BOLD_FONT if ci == 1 else _BODY_FONT
            if ci == 1 and g_name in _PROBLEM_GRADE_FILLS:
                sc.fill = _PROBLEM_GRADE_FILLS[g_name]
            sc.alignment = Alignment(wrap_text=True, vertical="center")
            sc.border = _THIN_BORDER
        ws.row_dimensions[r].height = 46 if g_name in (S27_PROBLEM_P1, S27_PROBLEM_P2, S27_PROBLEM_P3) else 34
        r += 1
    r += 1

    _sec("④ 工作表導讀（依管理層閱讀優先序）")
    sheets = [
        ("GMROI 說明與範例", "圖解什麼是 GMROI、四大營運影響、4 款虛擬美妝 SKU 對比，以及核心線／效率轉折點／店均月銷／最低 GMROI 設定影響。", "會議簡報或同事初次閱覽報表時，先閱覽此頁即可掌握核心概念與參數邏輯。"),
        ("保留分級 Summary", "按保留分級彙總全公司 12 個月 SKU 數、銷售／毛利／存貨佔比與 GMROI；②管理處置象限（5 大行動桶）；③各 Buyer 分佈（含 P1／P2 問題數）；④保留分級 × 問題等級交叉表。", "管理層一覽全年結構，即時鎖定「帶病主力」與「立即停單清貨」的 SKU。"),
        ("問題 SKU 分析", "問題等級總覽、14 類問題類型總覽（含長尾在途、主力缺貨、倉店錯配）、僅列 P1／P2 的問題 SKU 清單（附管理處置象限、問題分數、主要問題、建議行動、可售月數），以及 5 種精簡情境模擬。", "採購每週跟進的工作清單：先處理 P1，再按存貨金額處理 P2；匯報前先參閱情境模擬的銷售／毛利保留率。"),
        ("數據質素檢查", "檢查 MCH2／Brand／Vendor 空白、零售價缺失、有貨無值、有銷量無金額等 11 項主檔問題。", "匯出報表前先修正，避免分類與 GMROI 失真。"),
        ("採購行動警示清單", "濃縮 7 大異常警示（長尾仍有在途採購單、主力品缺貨預警、連續零銷售、高折扣毛利惡化、存貨嚴重積壓、倉庫鎖定存貨、鋪貨範圍過廣）。", "採購會議即時逐項跟進異常與防止斷貨，最具即時執行價值。"),
        ("Source Sub Type 分析", "首看 Private Label vs 非 Private Label 兩大類全年毛利率與 GMROI 對比，再檢視各 Source Sub Type 明細。", "橙底標示 Private Label，優先確認其高毛利優勢。"),
        ("Brand 與供應商分析", "按 Brand 及 Major Vendor 彙總活躍 SKU、長尾佔比、全年毛利率、全線 GMROI、在途採購單 與警示數。", "支援品牌層級汰弱留強及供應商年度議價談判。"),
        ("Cate 理想數量 (MCH1)", "按大類（Cate）呈現實質活躍 SKU、全年全線／店舖 GMROI、長尾存貨成本與建議理想 SKU 區間。", "適合直接向管理層匯報「公司全年理想 SKU 總量（By Cate）」。"),
        ("MCH 理想數量 (MCH2)", "按中類（MCH2）拆解全年集中度、效率轉折點、GMROI、各分級 SKU 數與管理行動建議。", "供採購部訂立各 MCH2 的 SKU 上限（Cap）與新品配額。"),
        ("價格帶與功能重疊", "按 MCH1 × MCH2 × Function × 價格帶 檢視款式擁擠度、長尾佔比與 GMROI。", "精簡 SKU 時優先刪除高度重疊款，保留具差異化功能與價格帶空缺貨品。"),
        ("MCH × SST 交叉", "以 MCH2 × Source Sub Type 雙軸呈現每格全年毛利率、全線 GMROI 與保留評估建議。", "直接回答「哪類 MCH × SST 應保留、哪類應優先精簡」。"),
        ("SKU 保留建議明細", "全公司每個 SKU 一列，附 12M 實績、管理處置象限、生命週期階段、H2 vs H1 變化 %、連續零銷月數、折扣與毛利變化、周轉超標倍數、Potential OOS、倉庫鎖定件數及行動警示標籤。", "可按 Buyer／MCH2／保留分級／管理處置象限／行動警示篩選落實。"),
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


def build_s27_assortment_wb(bundle: dict[str, Any]) -> Workbook:
    """建立 13 張美化工作表的 S27 全年（12 個月）公司級 SKU 理想數量與真實 GMROI Excel Workbook。"""
    stats = bundle.get("stats") or {}
    min_gmroi = float(stats.get("min_gmroi", 1.0))

    wb = Workbook()

    ws_guide = wb.active
    ws_guide.title = "說明"
    _write_s27_guide(ws_guide, stats)

    ws_gmroi = wb.create_sheet("GMROI 說明與範例")
    _write_gmroi_guide_sheet(ws_gmroi, stats=stats, min_gmroi=min_gmroi)

    ws_tier = wb.create_sheet("保留分級 Summary")
    tier_next_r = _write_s27_table(
        ws_tier,
        bundle.get("tier_summary_df", pd.DataFrame()),
        start_row=1,
        section_title="① 保留分級總覽（全公司 12 個月 SKU 數、銷售／毛利／存貨佔比、GMROI 與管理行動建議）",
        highlight_gmroi=True,
        highlight_tier_col=True,
        min_gmroi=min_gmroi,
    )
    quad_next_r = _write_s27_table(
        ws_tier,
        bundle.get("quadrant_summary_df", pd.DataFrame()),
        start_row=tier_next_r,
        section_title="② 管理處置象限總覽（5 大行動桶：帶病主力／立即停單清貨／優化調整／健康主力／主檔清理）",
        highlight_gmroi=True,
        min_gmroi=min_gmroi,
    )
    tier_buyer_next_r = _write_s27_table(
        ws_tier,
        bundle.get("tier_by_buyer_df", pd.DataFrame()),
        start_row=quad_next_r,
        section_title="③ 各 Buyer × 保留分級 SKU 分佈（按 Buyer 檢視長尾佔比、P1／P2 問題數與全線 GMROI）",
        highlight_gmroi=True,
        min_gmroi=min_gmroi,
    )
    _write_s27_table(
        ws_tier,
        bundle.get("tier_health_df", pd.DataFrame()),
        start_row=tier_buyer_next_r,
        section_title="④ 保留分級 × 問題等級 交叉表（同時檢視「是否保留」與「健康程度」）",
        highlight_gmroi=False,
        min_gmroi=min_gmroi,
        highlight_tier_col=True,
    )
    _auto_fit_columns(ws_tier, max_width=32)

    ws_prob = wb.create_sheet("問題 SKU 分析")
    prob_next_r = _write_s27_table(
        ws_prob,
        bundle.get("problem_grade_df", pd.DataFrame()),
        start_row=1,
        section_title="① 問題等級總覽（P1 嚴重／P2 優先／P3 監察；按銷售、毛利與存貨透視問題集中度）",
        highlight_gmroi=True,
        min_gmroi=min_gmroi,
    )
    prob_type_next_r = _write_s27_table(
        ws_prob,
        bundle.get("problem_type_df", pd.DataFrame()),
        start_row=prob_next_r,
        section_title="② 問題類型總覽（14 類問題 ＋ 綜合表現偏弱；各自涉及多少 SKU、多少存貨與毛利）",
        highlight_gmroi=True,
        min_gmroi=min_gmroi,
    )
    prob_detail_next_r = _write_s27_table(
        ws_prob,
        bundle.get("problem_detail_df", pd.DataFrame()),
        start_row=prob_type_next_r,
        section_title="③ 問題 SKU 清單（僅列 P1 嚴重及 P2 優先；按問題分數及存貨成本排序，即為跟進工作清單）",
        highlight_gmroi=True,
        highlight_tier_col=True,
        min_gmroi=min_gmroi,
    )
    _write_s27_table(
        ws_prob,
        bundle.get("scenario_df", pd.DataFrame()),
        start_row=prob_detail_next_r,
        section_title="④ 精簡情境模擬（削減長尾／清理積壓存貨後，銷售與毛利保留多少、可釋放多少存貨）",
        highlight_gmroi=True,
        min_gmroi=min_gmroi,
    )
    _auto_fit_columns(ws_prob, max_width=36)

    ws_dq = wb.create_sheet("數據質素檢查")
    dq_next_r = _write_s27_table(
        ws_dq,
        bundle.get("data_quality_summary_df", pd.DataFrame()),
        start_row=1,
        section_title="① 主檔資料質素檢查總覽（哪些缺漏會令分類、GMROI 或理想數量失真）",
        highlight_gmroi=False,
        min_gmroi=min_gmroi,
    )
    _write_s27_table(
        ws_dq,
        bundle.get("data_quality_detail_df", pd.DataFrame()),
        start_row=dq_next_r,
        section_title="② 異常 SKU 明細（建議於下一次 S27 匯出前先修正主檔）",
        highlight_gmroi=False,
        min_gmroi=min_gmroi,
    )
    _auto_fit_columns(ws_dq, max_width=40)

    ws_alerts = wb.create_sheet("採購行動警示清單")
    al_next_r = _write_s27_table(
        ws_alerts,
        bundle.get("alerts_summary_df", pd.DataFrame()),
        start_row=1,
        section_title="① 採購行動警示總覽（7 大異常類別彙總）",
        highlight_gmroi=False,
        min_gmroi=min_gmroi,
    )
    _write_s27_table(
        ws_alerts,
        bundle.get("alerts_detail_df", pd.DataFrame()),
        start_row=al_next_r,
        section_title="② 採購行動警示明細（依緊急度排序：優先處理長尾仍在途採購單 及主力品缺貨預警）",
        highlight_gmroi=True,
        highlight_tier_col=True,
        min_gmroi=min_gmroi,
        freeze_cell=f"F{al_next_r + 2}",
    )
    _auto_fit_columns(ws_alerts, max_width=34)

    ws_sst = wb.create_sheet("Source Sub Type 分析")
    next_r = _write_s27_table(
        ws_sst,
        bundle.get("pl_compare_df", pd.DataFrame()),
        start_row=1,
        section_title="① Private Label vs 非 Private Label 全年總覽（12 個月實績毛利率與全線 GMROI）",
        highlight_pl_row=True,
        highlight_gmroi=True,
        min_gmroi=min_gmroi,
    )
    _write_s27_table(
        ws_sst,
        bundle.get("sst_df", pd.DataFrame()),
        start_row=next_r,
        section_title="② 各 Source Sub Type 詳細分析（橙底標示 Private Label）",
        highlight_pl_row=True,
        highlight_gmroi=True,
        min_gmroi=min_gmroi,
        freeze_cell=f"B{next_r + 2}",
    )
    _auto_fit_columns(ws_sst, max_width=28)

    ws_bv = wb.create_sheet("Brand 與供應商分析")
    bv_next_r = _write_s27_table(
        ws_bv,
        bundle.get("brand_df", pd.DataFrame()),
        start_row=1,
        section_title="① 按 Brand 彙總全年績效（活躍 SKU、長尾佔比、全線 GMROI 與在途採購單）",
        highlight_gmroi=True,
        min_gmroi=min_gmroi,
    )
    _write_s27_table(
        ws_bv,
        bundle.get("vendor_df", pd.DataFrame()),
        start_row=bv_next_r,
        section_title="② 按 Major Vendor 彙總全年績效（支援供應商談判與整批檢討）",
        highlight_gmroi=True,
        min_gmroi=min_gmroi,
        freeze_cell=f"B{bv_next_r + 2}",
    )
    _auto_fit_columns(ws_bv, max_width=34)

    ws_cate = wb.create_sheet("Cate 理想數量 (MCH1)")
    _write_s27_table(
        ws_cate,
        bundle.get("cate_df", pd.DataFrame()),
        start_row=1,
        section_title="各 Cate（MCH1）全年理想 SKU 數量與全線 GMROI（理想區間由下屬 MCH2 精確加總）",
        highlight_gmroi=True,
        min_gmroi=min_gmroi,
        freeze_cell="B3",
    )
    _auto_fit_columns(ws_cate, max_width=32)

    ws_mch2 = wb.create_sheet("MCH 理想數量 (MCH2)")
    _write_s27_table(
        ws_mch2,
        bundle.get("mch2_df", pd.DataFrame()),
        start_row=1,
        section_title="各 MCH（MCH2）全年理想 SKU 數量、效率轉折點與管理行動建議",
        highlight_gmroi=True,
        min_gmroi=min_gmroi,
        freeze_cell="C3",
    )
    _auto_fit_columns(ws_mch2, max_width=34)

    ws_ov = wb.create_sheet("價格帶與功能重疊")
    _write_s27_table(
        ws_ov,
        bundle.get("overlap_df", pd.DataFrame()),
        start_row=1,
        section_title="MCH1 × MCH2 × Function × 價格帶 同質化擁擠度分析（優先精簡重複款、保留差異化款）",
        highlight_gmroi=True,
        min_gmroi=min_gmroi,
        freeze_cell="E3",
    )
    _auto_fit_columns(ws_ov, max_width=32)

    ws_cross = wb.create_sheet("MCH × SST 交叉")
    _write_s27_table(
        ws_cross,
        bundle.get("cross_df", pd.DataFrame()),
        start_row=1,
        section_title="MCH2 × Source Sub Type 交叉矩陣（全年毛利率、全線 GMROI 與保留評估建議）",
        highlight_pl_row=True,
        highlight_gmroi=True,
        min_gmroi=min_gmroi,
        freeze_cell="D3",
    )
    _auto_fit_columns(ws_cross, max_width=32)

    ws_sku = wb.create_sheet("SKU 保留建議明細")
    _write_s27_table(
        ws_sku,
        bundle.get("sku_df", pd.DataFrame()),
        start_row=1,
        section_title="S27 全公司 SKU 全年保留建議明細（含 12M 實績、近 3 個月趨勢、季節標記與在途採購單）",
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
