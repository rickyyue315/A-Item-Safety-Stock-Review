import io
import datetime
import time

import streamlit as st
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
import pandas as pd

from core import (
    SAFETY_ORDER,
    YELLOW_FILL,
    AMBER_FILL,
    DARK_RED_FONT,
    PCT_FORMAT,
    YELLOW_COLUMNS,
    get_safety_checking,
    extract_buyer_number,
    is_retail_buyer,
    get_col_idx,
    normalize_row,
    compute_nd_checking,
    filter_ndrf_data,
    get_new_launch_flag,
    get_launch_days,
    get_default_reference_date,
    DEFAULT_TOTAL_SHOPS,
    is_aitem_overstock_short_d001,
    is_aitem_overstock_short_d001_tier2,
    is_aitem_overstock_short_d001_tier3,
    build_row,
    build_intermediate_wb,
    build_final_wb,
    build_nd_wb,
    build_overstock_ratio_wb,
    filter_overstock_ratio_data,
    OVERSTOCK_RATIO_MIN,
    OVERSTOCK_RATIO_MAX,
    OVERSTOCK_RATIO_HEADER,
    wb_to_bytes,
    is_sensitive_safety_column,
    filter_safety_headers,
    ASSORT_MODE_LABEL,
    ASSORT_TIER_ORDER,
    read_by_sku_dataframe,
    read_must_carry_skus_excel,
    analyze_by_sku_assortment,
    build_sku_assortment_wb,
    render_gmroi_guide_streamlit,
    S27_MODE_LABEL,
    S27_TIER_ORDER,
    S27_QUAD_ORDER,
    get_s27_problem_guide_df,
    read_s27_dataframe,
    analyze_s27_assortment,
    build_s27_assortment_wb,
)

CACHE_TTL_SECONDS = 10 * 60
IDLE_TIMEOUT_SECONDS = 15 * 60

# 網頁底部顯示的版本號：每次 Push 前請更新此處，方便確認是否正在使用最新版本。
APP_VERSION = "v2026.12.06.12"
APP_UPDATED = "2026-12-06"

# set_page_config must be the first Streamlit UI command for every run.
st.set_page_config(page_title="Safety Stock Review", page_icon="\U0001f4ca", layout="wide")


def _clear_sensitive_data(reset_upload=False):
    """Clear server-side cached data and optionally reset the upload widget."""
    st.cache_data.clear()
    if reset_upload:
        current_version = int(st.session_state.get("_upload_widget_version", 0))
        st.session_state["_upload_widget_version"] = current_version + 1


def _cleanup_after_download():
    """Clean cached upload/processing data after a download button is clicked."""
    _clear_sensitive_data(reset_upload=True)
    st.session_state["_last_activity"] = time.time()


def _enforce_idle_cleanup():
    """Clear temporary data after 15 minutes without a Streamlit interaction."""
    now = time.time()
    last_activity = st.session_state.get("_last_activity")
    expired = last_activity is not None and now - last_activity > IDLE_TIMEOUT_SECONDS
    if expired:
        _clear_sensitive_data(reset_upload=True)
    st.session_state["_last_activity"] = now
    return expired

LIGHT_THEME_CSS = """
<style>
.stApp, .main {
    background: #ffffff !important;
    color: #1f2328 !important;
}

h1 {
    color: #0a3d62 !important;
    text-shadow: none;
    font-weight: 900 !important;
}
h2, h3 {
    color: #b3541e !important;
    text-shadow: none;
}

hr {
    border: none;
    height: 2px;
    background: linear-gradient(90deg, transparent, #0a3d62, transparent) !important;
    margin: 1.5rem 0 !important;
}

[data-testid="stDataFrame"] {
    background: #ffffff !important;
    border-radius: 12px !important;
    border: 1px solid #d0d7de !important;
}
[data-testid="stDataFrame"] th {
    background: linear-gradient(135deg, #f6f8fa 0%, #eaeef2 100%) !important;
    color: #0a3d62 !important;
    font-weight: 700 !important;
    border-bottom: 2px solid #b3541e !important;
}
[data-testid="stDataFrame"] td {
    color: #1f2328 !important;
    border-color: #e1e4e8 !important;
}
[data-testid="stDataFrame"] tr:hover {
    background: #eef4fb !important;
}

.stButton > button {
    background: linear-gradient(135deg, #0969da 0%, #084298 100%) !important;
    color: #ffffff !important;
    border: none !important;
    border-radius: 12px !important;
    font-weight: 700 !important;
    padding: 0.8rem 2.5rem !important;
    box-shadow: 0 4px 12px rgba(9,105,218,0.3) !important;
    transition: all 0.3s ease !important;
}
.stButton > button:hover {
    transform: scale(1.05);
    box-shadow: 0 6px 20px rgba(9,105,218,0.45) !important;
}

.stDownloadButton > button {
    background: linear-gradient(135deg, #1a7f37 0%, #0f5e25 100%) !important;
    color: #ffffff !important;
    font-weight: 700 !important;
}

.streamlit-expanderHeader {
    background: linear-gradient(90deg, rgba(9,105,218,0.08) 0%, rgba(179,84,30,0.06) 100%) !important;
    border-radius: 12px !important;
    border: 1px solid #d0d7de !important;
    color: #0a3d62 !important;
    font-weight: 700 !important;
}

[data-testid="stFileUploadDropzone"] {
    background: #f6f8fa !important;
    border: 2px dashed #0969da !important;
    border-radius: 16px !important;
}

.stSuccess {
    background: rgba(26,127,55,0.1) !important;
    border: 1px solid #1a7f37 !important;
    color: #0f5e25 !important;
}
.stError {
    background: rgba(207,34,46,0.1) !important;
    border: 1px solid #cf242e !important;
    color: #a40e26 !important;
}

.stTabs [data-baseweb="tab"] {
    background: #f6f8fa !important;
    border-radius: 8px 8px 0 0 !important;
    color: #1f2328 !important;
}
.stTabs [aria-selected="true"] {
    background: rgba(9,105,218,0.12) !important;
    color: #0969da !important;
    font-weight: 700 !important;
}

.metric-grid {
    display: grid;
    grid-template-columns: repeat(4, 1fr);
    gap: 16px;
    margin: 1rem 0 1.5rem 0;
}

.metric-card {
    background: linear-gradient(135deg, #ffffff 0%, #f6f8fa 100%);
    border-radius: 14px;
    border: 1px solid #d0d7de;
    padding: 1.25rem 1.5rem;
    position: relative;
    overflow: hidden;
    transition: all 0.3s ease;
    min-height: 130px;
    display: flex;
    align-items: stretch;
    box-shadow: 0 2px 8px rgba(0,0,0,0.05);
}

.metric-card:hover {
    transform: translateY(-3px);
    box-shadow: 0 12px 40px rgba(0,0,0,0.12);
    border-color: #0969da;
}

.metric-card__bar {
    position: absolute;
    left: 0;
    top: 8px;
    bottom: 8px;
    width: 4px;
    border-radius: 0 4px 4px 0;
}

.metric-card__content {
    display: flex;
    flex-direction: column;
    justify-content: center;
    gap: 6px;
    margin-left: 16px;
    width: 100%;
}

.metric-card__title {
    font-size: 1.17rem;
    font-weight: 700;
    color: #0a3d62;
    letter-spacing: 0.5px;
}

.metric-card__value {
    font-size: 2.1rem;
    font-weight: 900;
    color: #1f2328;
    line-height: 1.1;
    letter-spacing: -0.5px;
}

.metric-card__description {
    font-size: 1.05rem;
    color: #57606a;
    margin-top: 1px;
    line-height: 1.3;
}

@media (max-width: 1100px) {
    .metric-grid {
        grid-template-columns: repeat(3, 1fr);
    }
}

@media (max-width: 768px) {
    .metric-grid {
        grid-template-columns: repeat(2, 1fr);
    }
}

@media (max-width: 480px) {
    .metric-grid {
        grid-template-columns: 1fr;
    }
}
</style>
"""


@st.cache_data(show_spinner=False, ttl=CACHE_TTL_SECONDS, max_entries=1)
def process_uploaded_file_cached(file_bytes: bytes):
    """Cached version of file processing without progress callback."""
    start_time = time.time()
    wb_in = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True, read_only=True)
    ws = wb_in["Export"]
    raw_headers = [cell.value for cell in ws[1]]
    col_idx = get_col_idx(raw_headers)

    item_col_idx = col_idx["Item"]
    buyer_col_idx = col_idx["Buyer"]
    ratio_col_idx = col_idx["Safety VS Monthly Sold Qty"]
    item_class_idx = col_idx["Item Class"]
    sku_desc_col_idx = col_idx["SKU Desc"]

    data_rows = []
    width = len(raw_headers)
    for r, row in enumerate(ws.iter_rows(min_row=2, values_only=True), 2):
        if not row:
            continue
        row = normalize_row(row, width)
        col_a_val = row[0]
        if col_a_val == "Total" or (isinstance(col_a_val, str) and col_a_val.startswith("Applied filters:")):
            continue
        item_val = row[item_col_idx]
        buyer_val = row[buyer_col_idx]
        if buyer_val is None or item_val is None:
            continue
        if not is_retail_buyer(buyer_val):
            continue
        sku_desc_val = str(row[sku_desc_col_idx]) if row[sku_desc_col_idx] else ""
        if "(STAFF)" in sku_desc_val or "(MAC)" in sku_desc_val:
            continue
        ratio_val = row[ratio_col_idx]
        item_class_val = row[item_class_idx]
        sasa_abc = str(item_class_val)[0] if item_class_val else ""
        safety_val = get_safety_checking(ratio_val, sasa_abc)
        data_rows.append((list(row), safety_val))

    wb_in.close()

    new_headers = list(raw_headers)
    new_headers.insert(col_idx["Item Class"] + 1, "SASA ABC")
    new_headers.insert(new_headers.index("Safety VS Monthly Sold Qty") + 1, "Safety Checking")

    elapsed = time.time() - start_time
    return raw_headers, new_headers, data_rows, elapsed


@st.cache_data(show_spinner=False, ttl=CACHE_TTL_SECONDS, max_entries=1)
def _compute_nd_cached(file_bytes, total_shops, reference_date, sub_mode):
    """Pure ND computation (no Streamlit calls)."""
    wb_in = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True, read_only=True)
    ws = wb_in["Export"]
    raw_headers, data_rows = filter_ndrf_data(ws, progress_callback=None)
    wb_in.close()

    col_idx = get_col_idx(raw_headers)
    buyer_col_idx = col_idx["Buyer"]
    launch_date_col_idx = col_idx["Launch Date"]
    rf_shop_col_idx = col_idx["No. of RF Shop"]
    today = reference_date if reference_date is not None else datetime.date.today()

    enriched_data = []
    for raw_values in data_rows:
        nd_ratios, nd_checking = compute_nd_checking(raw_values[rf_shop_col_idx], total_shops)
        new_launch_flag = get_new_launch_flag(raw_values[launch_date_col_idx], today)
        launch_days = get_launch_days(raw_values[launch_date_col_idx], today)
        enriched_data.append((raw_values, nd_ratios, nd_checking, new_launch_flag, launch_days))

    if sub_mode == "只顯示 New SKU":
        enriched_data = [x for x in enriched_data if x[3] == "New SKU"]

    buyer_counts = {}
    for rv, _, nc, *_ in enriched_data:
        buyer = rv[buyer_col_idx]
        if buyer not in buyer_counts:
            buyer_counts[buyer] = {"ND Ratio > 80%": 0, "ND Ratio 70%-80%": 0, "Total": 0}
        if nc == "ND Ratio > 80%":
            buyer_counts[buyer]["ND Ratio > 80%"] += 1
        elif nc == "ND Ratio 70%-80%":
            buyer_counts[buyer]["ND Ratio 70%-80%"] += 1
        buyer_counts[buyer]["Total"] += 1

    return raw_headers, enriched_data, buyer_counts


def process_ndrf_mode(file_bytes, total_shops, sub_mode="顯示所有 SKU", reference_date=None):
    with st.spinner("Processing ND data..."):
        raw_headers, enriched_data, buyer_counts = _compute_nd_cached(
            file_bytes, total_shops, reference_date, sub_mode,
        )

    col_idx = get_col_idx(raw_headers)
    buyer_col_idx = col_idx["Buyer"]

    total_sku = len(enriched_data)
    gt_80 = btw_70_80 = check_nd = ok_nd = 0
    for item in enriched_data:
        nc = item[2] if len(item) >= 3 else None
        if nc == "ND Ratio > 80%":
            gt_80 += 1
        elif nc == "ND Ratio 70%-80%":
            btw_70_80 += 1
        elif nc == "Check":
            check_nd += 1
        else:
            ok_nd += 1

    METRIC_ACCENT_ND = {
        "Total Filtered SKU": "#0969da",
        "ND Ratio > 80%": "#d6336c",
        "ND Ratio 70%-80%": "#e8590c",
        "Check": "#f08c00",
        "ND Ratio < 70%": "#2f9e44",
    }
    METRIC_DESC_ND = {
        "Total Filtered SKU": "SKUs after first-layer filtering",
        "ND Ratio > 80%": "ND ratio exceeds 80% threshold",
        "ND Ratio 70%-80%": "ND ratio between 70%-80%",
        "Check": "Data anomaly: RF shops exceed total shops",
        "ND Ratio < 70%": "ND ratio within acceptable range",
    }

    st.subheader("Key Metrics")
    metric_items = [
        ("Total Filtered SKU", total_sku),
        ("ND Ratio > 80%", gt_80),
        ("ND Ratio 70%-80%", btw_70_80),
        ("Check", check_nd),
        ("ND Ratio < 70%", ok_nd),
    ]
    cards = []
    for key, val in metric_items:
        accent = METRIC_ACCENT_ND.get(key, "#00f5ff")
        desc = METRIC_DESC_ND.get(key, "")
        cards.append(
            f'<div class="metric-card">'
            f'<div class="metric-card__bar" style="background:{accent};box-shadow:0 0 10px {accent}66;"></div>'
            f'<div class="metric-card__content">'
            f'<div class="metric-card__title">{key}</div>'
            f'<div class="metric-card__value">{val:,}</div>'
            f'<div class="metric-card__description">{desc}</div>'
            f'</div>'
            f'</div>'
        )
    st.markdown(
        f'<div class="metric-grid">{"".join(cards)}</div>',
        unsafe_allow_html=True
    )

    st.markdown("---")

    sorted_buyers = sorted(buyer_counts.keys(), key=extract_buyer_number)

    st.subheader("Summary by Buyer")
    st.caption("Filtered: Warehouse only ≥ 100 units; Vendor only ≥ 200 units. 'Total' = all filtered SKUs (incl. ND Ratio < 70%).")
    st.caption(f"Current Total Shops = {total_shops}")
    summary_rows = []
    for buyer in sorted_buyers:
        bc = buyer_counts[buyer]
        total = bc["Total"]
        gt80 = bc["ND Ratio > 80%"]
        btw = bc["ND Ratio 70%-80%"]
        summary_rows.append({
            "Buyer": buyer,
            "ND Ratio > 80%": gt80,
            "ND Ratio 70%-80%": btw,
            "ND Ratio > 80% %": f"{gt80/total*100:.1f}%" if total > 0 else "0%",
            "ND Ratio 70%-80% %": f"{btw/total*100:.1f}%" if total > 0 else "0%",
            "Total": total,
        })

    grand_gt80 = sum(bc["ND Ratio > 80%"] for bc in buyer_counts.values())
    grand_btw = sum(bc["ND Ratio 70%-80%"] for bc in buyer_counts.values())
    grand_total = sum(bc["Total"] for bc in buyer_counts.values())
    summary_rows.append({
        "Buyer": "Grand Total",
        "ND Ratio > 80%": grand_gt80,
        "ND Ratio 70%-80%": grand_btw,
        "ND Ratio > 80% %": f"{grand_gt80/grand_total*100:.1f}%" if grand_total > 0 else "0%",
        "ND Ratio 70%-80% %": f"{grand_btw/grand_total*100:.1f}%" if grand_total > 0 else "0%",
        "Total": grand_total,
    })

    summary_df = pd.DataFrame(summary_rows)
    # Show every row (incl. Grand Total) without scrolling, for easy screenshotting.
    # height = header (~40px) + rows (each ~35px) + small buffer.
    df_height = len(summary_df) * 35 + 55
    st.dataframe(summary_df, width="stretch", hide_index=True, height=df_height)

    st.markdown("---")

    sku_col_idx = col_idx["SKU"]
    sku_desc_col_idx = col_idx["SKU Desc"]
    brand_col_idx = col_idx["Brand"]
    rf_shop_idx = col_idx["No. of RF Shop"]
    nd_shop_stock_idx = col_idx["No. of ND Shop with Stock"]

    gt80_data = []
    btw70_80_data = []
    for item in enriched_data:
        if len(item) == 5:
            raw_values, nd_ratios, nd_checking, new_launch_flag, launch_days = item
        else:
            raw_values, nd_ratios, nd_checking, new_launch_flag = item
            launch_days = get_launch_days(raw_values[col_idx["Launch Date"]], reference_date if reference_date is not None else datetime.date.today())
        if nd_checking == "ND Ratio > 80%":
            gt80_data.append({
                "Buyer": raw_values[buyer_col_idx],
                "SKU": raw_values[sku_col_idx],
                "SKU Desc": raw_values[sku_desc_col_idx],
                "Brand": raw_values[brand_col_idx],
                "No. of RF Shop": raw_values[rf_shop_idx],
                "No. of ND Shop with Stock": raw_values[nd_shop_stock_idx],
                "ND ratios": f"{nd_ratios*100:.1f}%",
                "ND Checking": nd_checking,
                "New Launch Flag (L3M)": new_launch_flag,
                "Days Since Launch": launch_days,
            })
        elif nd_checking == "ND Ratio 70%-80%":
            btw70_80_data.append({
                "Buyer": raw_values[buyer_col_idx],
                "SKU": raw_values[sku_col_idx],
                "SKU Desc": raw_values[sku_desc_col_idx],
                "Brand": raw_values[brand_col_idx],
                "No. of RF Shop": raw_values[rf_shop_idx],
                "No. of ND Shop with Stock": raw_values[nd_shop_stock_idx],
                "ND ratios": f"{nd_ratios*100:.1f}%",
                "ND Checking": nd_checking,
                "New Launch Flag (L3M)": new_launch_flag,
                "Days Since Launch": launch_days,
            })

    if gt80_data:
        with st.expander(f"ND Ratio > 80% Problem SKUs ({len(gt80_data)} SKUs)"):
            gt80_df = pd.DataFrame(gt80_data)
            st.dataframe(gt80_df, width="stretch", hide_index=True, height=min(len(gt80_df), 50) * 35 + 38)

    if btw70_80_data:
        with st.expander(f"ND Ratio 70%-80% Problem SKUs ({len(btw70_80_data)} SKUs)"):
            btw70_80_df = pd.DataFrame(btw70_80_data)
            st.dataframe(btw70_80_df, width="stretch", hide_index=True, height=min(len(btw70_80_df), 50) * 35 + 38)

    st.markdown("---")

    if st.button("Generate Output Files", type="primary"):
        gen_progress = st.progress(0)
        gen_status = st.empty()
        gen_start = time.time()

        gen_status.markdown("📝 Building workbook (RAW + Summary + problem sheets)...")
        gen_progress.progress(0.3)

        wb = build_nd_wb(enriched_data, buyer_counts, raw_headers, total_shops, reference_date)

        gen_progress.progress(0.8)
        gen_status.markdown("💾 Converting to bytes...")
        wb_bytes = wb_to_bytes(wb)

        gen_progress.progress(1.0)
        today = datetime.date.today()
        date_str = today.strftime("%d%b%Y")
        filename = f"Check NDRF_To Buyer_{date_str}.xlsx"
        gen_m, gen_s = divmod(int(time.time() - gen_start), 60)
        gen_status.markdown(f"✅ **File generated!** (`{gen_m:02d}:{gen_s:02d}`)")

        st.caption("下載後系統會清除暫存資料，需重新上載檔案。")
        st.download_button(
            label=f"Download {filename}",
            data=wb_bytes,
            file_name=filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            on_click=_cleanup_after_download,
        )


@st.cache_data(show_spinner=False, ttl=CACHE_TTL_SECONDS, max_entries=1)
def _compute_overstock_ratio_cached(file_bytes):
    """Pure overstock ratio computation (no Streamlit calls)."""
    wb_in = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True, read_only=True)
    ws = wb_in["Export"]
    result = filter_overstock_ratio_data(ws)
    wb_in.close()
    return result


def process_overstock_ratio_mode(file_bytes):
    with st.spinner("Processing overstock ratio..."):
        raw_headers, matched_rows, total_sku, no_carry_sku = _compute_overstock_ratio_cached(file_bytes)

    col_idx = get_col_idx(raw_headers)
    matched_label = f"Overstock Shop Ratio {OVERSTOCK_RATIO_MIN:.1%}-{OVERSTOCK_RATIO_MAX:.0%}"

    METRIC_ACCENT_OVERSTOCK = {
        "Total SKU": "#0969da",
        "No. of Shop Carry blank/0": "#f08c00",
        matched_label: "#2f9e44",
    }
    METRIC_DESC_OVERSTOCK = {
        "Total SKU": "SKUs analyzed (footer rows excluded)",
        "No. of Shop Carry blank/0": "Ratio cannot be calculated, excluded",
        matched_label: "Matched SKUs (both ends inclusive)",
    }

    st.subheader("Key Metrics")
    metric_items = [
        ("Total SKU", total_sku),
        ("No. of Shop Carry blank/0", no_carry_sku),
        (matched_label, len(matched_rows)),
    ]
    cards = []
    for key, val in metric_items:
        accent = METRIC_ACCENT_OVERSTOCK.get(key, "#00f5ff")
        desc = METRIC_DESC_OVERSTOCK.get(key, "")
        cards.append(
            f'<div class="metric-card">'
            f'<div class="metric-card__bar" style="background:{accent};box-shadow:0 0 10px {accent}66;"></div>'
            f'<div class="metric-card__content">'
            f'<div class="metric-card__title">{key}</div>'
            f'<div class="metric-card__value">{val:,}</div>'
            f'<div class="metric-card__description">{desc}</div>'
            f'</div>'
            f'</div>'
        )
    st.markdown(
        f'<div class="metric-grid">{"".join(cards)}</div>',
        unsafe_allow_html=True
    )

    st.markdown("---")

    st.subheader("Overstock Shop Ratio SKUs")
    st.caption(
        "Ratio = No. of Overstock Shop (P90D 0 Sales) ÷ No. of Shop Carry；"
        f"篩選範圍 {OVERSTOCK_RATIO_MIN:.1%} ≤ Ratio ≤ {OVERSTOCK_RATIO_MAX:.0%}（包括上下限）；"
        "No. of Shop Carry 為空白或 0 的 SKU 不會計算。"
    )

    if not matched_rows:
        st.info("No SKU matched the Overstock Shop Ratio filter.")
        return

    ratio_table_rows = []
    for raw_values, ratio in matched_rows:
        ratio_table_rows.append({
            "Buyer": raw_values[col_idx["Buyer"]],
            "Brand": raw_values[col_idx["Brand"]],
            "SKU": raw_values[col_idx["SKU"]],
            "SKU Desc": raw_values[col_idx["SKU Desc"]],
            "Supply Source": raw_values[col_idx["Supply Source"]],
            "No. of Shop Carry": raw_values[col_idx["No. of Shop Carry"]],
            "No. of Overstock Shop (P90D 0 Sales)": raw_values[col_idx["No. of Overstock Shop (P90D 0 Sales)"]] or 0,
            OVERSTOCK_RATIO_HEADER: ratio,
        })
    ratio_df = pd.DataFrame(ratio_table_rows)
    st.dataframe(
        ratio_df,
        width="stretch",
        hide_index=True,
        height=min(len(ratio_df), 50) * 35 + 38,
        column_config={OVERSTOCK_RATIO_HEADER: st.column_config.NumberColumn(format="percent")},
    )

    st.markdown("---")

    if st.button("Generate Output Files", type="primary", key="overstock_generate"):
        wb = build_overstock_ratio_wb(raw_headers, matched_rows)
        wb_bytes = wb_to_bytes(wb)

        today = datetime.date.today()
        date_str = today.strftime("%d%b%Y")
        filename = f"Overstock Shop Ratio_{date_str}.xlsx"

        st.caption("下載後系統會清除暫存資料，需重新上載檔案。")
        st.download_button(
            label=f"Download {filename}",
            data=wb_bytes,
            file_name=filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            on_click=_cleanup_after_download,
        )


@st.cache_data(show_spinner=False, ttl=CACHE_TTL_SECONDS, max_entries=1)
def _compute_assortment_cached(
    file_bytes,
    reference_date,
    new_sku_days,
    new_sku_buffer_pct,
    core_pct,
    knee_pct,
    min_monthly_qty_per_shop,
    min_gmroi,
    protect_private_label,
    pl_relax_factor,
    exclude_staff_mac,
    must_carry_tuple,
):
    df = read_by_sku_dataframe(file_bytes)
    return analyze_by_sku_assortment(
        df,
        reference_date=reference_date,
        new_sku_days=new_sku_days,
        new_sku_buffer_pct=new_sku_buffer_pct,
        core_pct=core_pct,
        knee_pct=knee_pct,
        min_monthly_qty_per_shop=min_monthly_qty_per_shop,
        min_gmroi=min_gmroi,
        protect_private_label=protect_private_label,
        pl_relax_factor=pl_relax_factor,
        exclude_staff_mac=exclude_staff_mac,
        must_carry_skus=list(must_carry_tuple) if must_carry_tuple else None,
    )


def process_sku_assortment_mode(
    file_bytes,
    *,
    reference_date,
    new_sku_days,
    new_sku_buffer_pct,
    core_pct,
    knee_pct,
    min_monthly_qty_per_shop,
    min_gmroi,
    protect_private_label,
    pl_relax_factor,
    exclude_staff_mac,
    must_carry_skus,
):
    with st.spinner("計算公司級 SKU 理想數量與真實 GMROI..."):
        bundle, warns = _compute_assortment_cached(
            file_bytes,
            reference_date,
            new_sku_days,
            new_sku_buffer_pct,
            core_pct,
            knee_pct,
            min_monthly_qty_per_shop,
            min_gmroi,
            protect_private_label,
            pl_relax_factor,
            exclude_staff_mac,
            tuple(sorted(must_carry_skus)) if must_carry_skus else (),
        )

    for w in warns:
        st.warning(f"⚠️ {w}")

    ast = bundle.get("stats") or {}

    def _fmt_n(v, fmt="{:.2f}", empty="—"):
        return fmt.format(v) if (v is not None and not pd.isna(v)) else empty

    def _fmt_p(v):
        return f"{v * 100:.1f}%" if (v is not None and not pd.isna(v)) else "—"

    cut_pct_txt = _fmt_p(ast.get("cut_pct_hi"))
    st.subheader("公司級 SKU 理想數量與 GMROI 關鍵指標")

    row1 = [
        ("現有活躍 SKU 數", f"{int(ast.get('active_skus', 0)):,}", f"總計 {int(ast.get('total_skus', 0)):,}（停售 {int(ast.get('discontinued_skus', 0)):,}；PL {int(ast.get('pl_active_skus', 0)):,}）", "#0969da"),
        ("建議理想 SKU 區間", f"{int(ast.get('ideal_lo', 0)):,} – {int(ast.get('ideal_hi', 0)):,}", f"由各 MCH2 精確加總（含 +{int(round(float(ast.get('new_sku_buffer_pct', 0.12)) * 100))}% 新品額度）", "#2f9e44"),
        ("建議精簡 SKU（按上限）", f"{int(ast.get('cut_by_hi', 0)):,}", f"佔活躍 SKU {cut_pct_txt}（長尾候選 {int(ast.get('tail_skus', 0)):,} 個）", "#e8590c"),
        ("長尾全線存貨成本 (CM)", f"${float(ast.get('tail_stock_cm', 0.0)):,.0f}", "長尾精簡候選佔用之 Total Stock Value", "#d6336c"),
    ]
    row2 = [
        ("全線 GMROI (含倉庫)", _fmt_n(ast.get("gmroi_full")), f"主指標：年化 GP$ ÷ Total Stock Value (CM)", "#0a3d62"),
        ("店舖 GMROI (對照)", _fmt_n(ast.get("gmroi_shop")), "不含倉庫存貨：年化 GP$ ÷ Shop Stock Value (CM)", "#6741d9"),
        ("全公司毛利率 GP%", _fmt_p(ast.get("gp_pct")), f"計算準則：{ast.get('gp_source', '')}", "#0b7285"),
        ("PL vs 非 PL 毛利率", f"{_fmt_p(ast.get('pl_gp_pct'))} vs {_fmt_p(ast.get('non_pl_gp_pct'))}", f"全線 GMROI：PL {_fmt_n(ast.get('pl_gmroi_full'))} vs 非 PL {_fmt_n(ast.get('non_pl_gmroi_full'))}", "#f08c00"),
    ]

    for card_row in (row1, row2):
        cards_html = []
        for title, val, desc, accent in card_row:
            cards_html.append(
                f'<div class="metric-card">'
                f'<div class="metric-card__bar" style="background:{accent};box-shadow:0 0 10px {accent}66;"></div>'
                f'<div class="metric-card__content">'
                f'<div class="metric-card__title">{title}</div>'
                f'<div class="metric-card__value">{val}</div>'
                f'<div class="metric-card__description">{desc}</div>'
                f'</div>'
                f'</div>'
            )
        st.markdown(f'<div class="metric-grid">{"".join(cards_html)}</div>', unsafe_allow_html=True)

    st.caption(
        f"📌 計算準則：{ast.get('gp_source', '')} ／ {ast.get('sales_source', '')}（年化 365÷90）；"
        f"僅計算 1 字頭 Retail Buyer（已排除 2 字頭 SSDC 及 Z 字頭非銷售貨品共 {int(ast.get('excluded_non_retail_rows', 0)):,} 項）；"
        "各分組 GMROI 採「全組年化 GP$ 合計 ÷ 全組存貨成本合計」加權計算，且 MCH2 理想 SKU 合計＝Cate 合計＝全公司總計。"
    )

    def _pct_cfg(df_in: pd.DataFrame) -> dict:
        if df_in is None or df_in.empty:
            return {}
        return {
            c: st.column_config.NumberColumn(format="percent")
            for c in df_in.columns
            if c.endswith("%") or "佔比" in c or "%off" in c or "變化" in c
        }

    tab0, tab1, tab2, tab3, tab4, tab5, tab6 = st.tabs([
        "📊 保留分級 Summary",
        "🏷️ Adj. SST（Private Label 優先）",
        "📂 Cate 理想數量 (Adj. MCH1)",
        "📦 MCH 理想數量 (MCH2)",
        "🔀 MCH × Adj. SST 交叉",
        "📋 SKU 保留建議明細",
        "📘 GMROI 與參數說明",
    ])
    with tab0:
        st.markdown("##### ① 保留分級總覽（全公司 SKU 數、銷售／毛利／存貨佔比與 GMROI）")
        tier_sum_df = bundle.get("tier_summary_df", pd.DataFrame())
        st.dataframe(
            tier_sum_df,
            width="stretch",
            hide_index=True,
            height=len(tier_sum_df) * 35 + 42 if not tier_sum_df.empty else None,
            column_config=_pct_cfg(tier_sum_df),
        )
        st.markdown("##### ② 各 Buyer × 保留分級 SKU 分佈")
        tier_buyer_df = bundle.get("tier_by_buyer_df", pd.DataFrame())
        st.dataframe(
            tier_buyer_df,
            width="stretch",
            hide_index=True,
            height=len(tier_buyer_df) * 35 + 42 if not tier_buyer_df.empty else None,
            column_config=_pct_cfg(tier_buyer_df),
        )
    with tab1:
        st.markdown("##### ① Private Label vs 非 Private Label 總覽")
        _pl_df = bundle.get("pl_compare_df", pd.DataFrame())
        st.dataframe(_pl_df, width="stretch", hide_index=True, column_config=_pct_cfg(_pl_df))
        st.markdown("##### ② 各 Adj. SST 明細分析")
        _sst_df = bundle.get("sst_df", pd.DataFrame())
        st.dataframe(_sst_df, width="stretch", hide_index=True, column_config=_pct_cfg(_sst_df))
    with tab2:
        st.markdown("##### 各 Cate（Adj. MCH1）理想 SKU 數量與全線 GMROI")
        _cate_df = bundle.get("cate_df", pd.DataFrame())
        st.dataframe(_cate_df, width="stretch", hide_index=True, column_config=_pct_cfg(_cate_df))
    with tab3:
        st.markdown("##### 各 MCH（MCH2）理想 SKU 數量、效率轉折點與管理行動建議")
        _mch2_df = bundle.get("mch2_df", pd.DataFrame())
        st.dataframe(_mch2_df, width="stretch", hide_index=True, column_config=_pct_cfg(_mch2_df))
    with tab4:
        st.markdown("##### MCH2 × Adj. SST 交叉矩陣")
        cross_df = bundle.get("cross_df", pd.DataFrame())
        st.dataframe(cross_df.head(300), width="stretch", hide_index=True, column_config=_pct_cfg(cross_df))
        if len(cross_df) > 300:
            st.caption(f"僅預覽前 300 列，完整 {len(cross_df):,} 列見匯出 Excel。")
    with tab5:
        sku_df = bundle.get("sku_df", pd.DataFrame())
        fc1, fc2 = st.columns([2, 1])
        with fc1:
            tier_pick = st.multiselect(
                "篩選保留分級",
                options=ASSORT_TIER_ORDER,
                default=ASSORT_TIER_ORDER,
                key="assort_tier_filter",
            )
        with fc2:
            pl_pick = st.selectbox(
                "篩選 Private Label",
                options=["全部", "只看 Private Label", "只看非 Private Label"],
                index=0,
                key="assort_pl_filter",
            )
        view_df = sku_df
        if not view_df.empty:
            if tier_pick:
                view_df = view_df[view_df["保留分級"].isin(tier_pick)]
            if pl_pick == "只看 Private Label":
                view_df = view_df[view_df["是否 Private Label"] == "是"]
            elif pl_pick == "只看非 Private Label":
                view_df = view_df[view_df["是否 Private Label"] == "否"]
        st.dataframe(view_df.head(300), width="stretch", hide_index=True, column_config=_pct_cfg(view_df))
        st.caption(f"篩選後共 {len(view_df):,} 個 SKU（預覽前 300 項；完整 {len(sku_df):,} 個 SKU 見匯出 Excel）。")
    with tab6:
        render_gmroi_guide_streamlit(
            st,
            core_pct=core_pct,
            knee_pct=knee_pct,
            min_monthly_qty_per_shop=min_monthly_qty_per_shop,
            min_gmroi=min_gmroi,
        )

    st.markdown("---")
    if st.button("產生公司級 SKU 理想數量與 GMROI 報表 (.xlsx)", type="primary", key="assort_generate"):
        wb = build_sku_assortment_wb(bundle)
        wb_bytes = wb_to_bytes(wb)
        date_str = datetime.date.today().strftime("%d%b%Y")
        filename = f"Company_SKU_Assortment_GMROI_{date_str}.xlsx"
        st.caption("下載後系統會清除暫存資料，需重新上載檔案。")
        st.download_button(
            label=f"📥 下載 {filename}",
            data=wb_bytes,
            file_name=filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            on_click=_cleanup_after_download,
        )


@st.cache_data(show_spinner=False, ttl=CACHE_TTL_SECONDS, max_entries=1)
def _compute_s27_assortment_cached(
    file_bytes,
    reference_date,
    new_sku_days,
    new_sku_buffer_pct,
    core_pct,
    knee_pct,
    min_monthly_qty_per_shop,
    min_gmroi,
    protect_private_label,
    pl_relax_factor,
    protect_seasonal,
    annualize_midyear_launch,
    exclude_staff_mac,
    exclude_samples,
    low_margin_pct,
    overstock_val_min,
    discount_pct_min,
    wide_dist_min_stores,
    must_carry_tuple,
):
    df, meta = read_s27_dataframe(file_bytes)
    return analyze_s27_assortment(
        df,
        meta=meta,
        reference_date=reference_date,
        new_sku_days=new_sku_days,
        new_sku_buffer_pct=new_sku_buffer_pct,
        core_pct=core_pct,
        knee_pct=knee_pct,
        min_monthly_qty_per_shop=min_monthly_qty_per_shop,
        min_gmroi=min_gmroi,
        protect_private_label=protect_private_label,
        pl_relax_factor=pl_relax_factor,
        protect_seasonal=protect_seasonal,
        annualize_midyear_launch=annualize_midyear_launch,
        exclude_staff_mac=exclude_staff_mac,
        exclude_samples=exclude_samples,
        low_margin_pct=low_margin_pct,
        overstock_val_min=overstock_val_min,
        discount_pct_min=discount_pct_min,
        wide_dist_min_stores=wide_dist_min_stores,
        must_carry_skus=list(must_carry_tuple) if must_carry_tuple else None,
    )


def process_s27_assortment_mode(
    file_bytes,
    *,
    reference_date,
    new_sku_days,
    new_sku_buffer_pct,
    core_pct,
    knee_pct,
    min_monthly_qty_per_shop,
    min_gmroi,
    protect_private_label,
    pl_relax_factor,
    protect_seasonal,
    annualize_midyear_launch,
    exclude_staff_mac,
    exclude_samples,
    low_margin_pct,
    overstock_val_min,
    discount_pct_min,
    wide_dist_min_stores,
    must_carry_skus,
):
    with st.spinner("讀取 RPT-S27 並計算 12 個月全年理想 SKU 數量與真實 GMROI..."):
        bundle, warns = _compute_s27_assortment_cached(
            file_bytes,
            reference_date,
            new_sku_days,
            new_sku_buffer_pct,
            core_pct,
            knee_pct,
            min_monthly_qty_per_shop,
            min_gmroi,
            protect_private_label,
            pl_relax_factor,
            protect_seasonal,
            annualize_midyear_launch,
            exclude_staff_mac,
            exclude_samples,
            low_margin_pct,
            overstock_val_min,
            discount_pct_min,
            wide_dist_min_stores,
            tuple(sorted(must_carry_skus)) if must_carry_skus else (),
        )

    for w in warns:
        st.warning(f"⚠️ {w}")

    ast = bundle.get("stats") or {}

    def _fmt_n(v, fmt="{:.2f}", empty="—"):
        return fmt.format(v) if (v is not None and not pd.isna(v)) else empty

    def _fmt_p(v):
        return f"{v * 100:.1f}%" if (v is not None and not pd.isna(v)) else "—"

    cut_pct_txt = _fmt_p(ast.get("cut_pct_hi"))
    st.subheader("S27 全年（12 個月）公司級 SKU 理想數量與 GMROI 關鍵指標")

    row1 = [
        (
            "實質活躍 SKU 數",
            f"{int(ast.get('active_skus', 0)):,}",
            f"總主檔 {int(ast.get('total_skus', 0)):,}（已排除休眠 {int(ast.get('dormant_skus', 0)):,}、非活躍 {int(ast.get('inactive_skus', 0)):,}；PL {int(ast.get('pl_active_skus', 0)):,}）",
            "#0969da",
        ),
        (
            "建議理想 SKU 區間",
            f"{int(ast.get('ideal_lo', 0)):,} – {int(ast.get('ideal_hi', 0)):,}",
            f"由各 MCH2 精確加總（含 +{int(round(float(ast.get('new_sku_buffer_pct', 0.12)) * 100))}% 新品額度；季節保護 {int(ast.get('seasonal_protected_skus', 0)):,}）",
            "#2f9e44",
        ),
        (
            "建議精簡 SKU（按上限）",
            f"{int(ast.get('cut_by_hi', 0)):,}",
            f"佔實質活躍 SKU {cut_pct_txt}（長尾候選 {int(ast.get('tail_skus', 0)):,} 個）",
            "#e8590c",
        ),
        (
            "長尾全線存貨成本",
            f"${float(ast.get('tail_stock_cm', 0.0)):,.0f}",
            "長尾精簡候選佔用之 Total Stock Value",
            "#d6336c",
        ),
    ]
    row2 = [
        ("全線 GMROI (12M 含倉庫)", _fmt_n(ast.get("gmroi_full")), "主指標：12M 年化 GP$ ÷ Total Stock Value", "#0a3d62"),
        ("店舖 GMROI (12M 對照)", _fmt_n(ast.get("gmroi_shop")), "不含倉庫存貨：12M 年化 GP$ ÷ Shop Stock Value", "#6741d9"),
        ("全年毛利率 GP% (12M)", _fmt_p(ast.get("gp_pct")), f"期間：{ast.get('month_range', '')}", "#0b7285"),
        (
            "PL vs 非 PL 全年毛利率",
            f"{_fmt_p(ast.get('pl_gp_pct'))} vs {_fmt_p(ast.get('non_pl_gp_pct'))}",
            f"全線 GMROI：PL {_fmt_n(ast.get('pl_gmroi_full'))} vs 非 PL {_fmt_n(ast.get('non_pl_gmroi_full'))}",
            "#f08c00",
        ),
    ]
    row3 = [
        (
            "🔴 P1 嚴重問題 SKU",
            f"{int(ast.get('p1_skus', 0)):,}",
            f"另有 P2 優先 {int(ast.get('p2_skus', 0)):,} 個、P3 監察 {int(ast.get('p3_skus', 0)):,} 個",
            "#c92a2a",
        ),
        (
            "🟡 帶病主力（須即時介入）",
            f"{int(ast.get('sick_core_skus', 0)):,}",
            f"另「立即停單清貨」象限 {int(ast.get('cut_now_skus', 0)):,} 個",
            "#e8590c",
        ),
        (
            "零銷積壓 SKU",
            f"{int(ast.get('dead_stock_skus', 0)):,}",
            f"佔用存貨 ${float(ast.get('dead_stock_cm', 0.0)):,.0f}",
            "#a61e4d",
        ),
        (
            "P1＋P2 問題存貨成本",
            f"${float(ast.get('problem_stock_cm', 0.0)):,.0f}",
            "問題 SKU 合計佔用之全線存貨成本",
            "#862e9c",
        ),
    ]

    for card_row in (row1, row2, row3):
        cards_html = []
        for title, val, desc, accent in card_row:
            cards_html.append(
                f'<div class="metric-card">'
                f'<div class="metric-card__bar" style="background:{accent};box-shadow:0 0 10px {accent}66;"></div>'
                f'<div class="metric-card__content">'
                f'<div class="metric-card__title">{title}</div>'
                f'<div class="metric-card__value">{val}</div>'
                f'<div class="metric-card__description">{desc}</div>'
                f'</div>'
                f'</div>'
            )
        st.markdown(f'<div class="metric-grid">{"".join(cards_html)}</div>', unsafe_allow_html=True)

    st.caption(
        f"📌 S27 計算準則：12 個月實績（{ast.get('month_range', '')}；近 3 個月趨勢：{ast.get('p3m_range', '')}）；"
        f"僅計算 1 字頭 Retail Buyer（已自動剔除 2 字頭 SSDC 及 Z 字頭非銷售貨品共 {int(ast.get('excluded_non_retail_rows', 0)):,} 項"
        + (f"；另剔除試用裝／贈品 {int(ast.get('excluded_sample_rows', 0)):,} 項" if ast.get("exclude_samples") else "")
        + "）；"
        "半年度新品（上市 3–12 個月）" + ("已按實際在售月數公平年化" if ast.get("annualize_midyear_launch") else "直接採用 12 個月實績") + "；"
        "各分組 GMROI 採「全組年化 GP$ 合計 ÷ 全組存貨成本合計」加權計算，且 MCH2 理想 SKU 合計＝Cate 合計＝全公司總計；"
        "問題等級為獨立第二層分類（0–100 問題分數：P1≥55、P2 35–54、P3 18–34），並結合保留分級歸納為 5 大「管理處置象限」。"
    )

    def _s27_pct_cfg(df_in: pd.DataFrame) -> dict:
        if df_in is None or df_in.empty:
            return {}
        return {
            c: st.column_config.NumberColumn(format="percent")
            for c in df_in.columns
            if c.endswith("%") or "佔比" in c or "%off" in c or "變化" in c
        }

    tab0, tab_pb, tab_al, tab1, tab_bv, tab2, tab3, tab_ov, tab4, tab5, tab6 = st.tabs([
        "📊 保留分級 Summary",
        "🚩 問題 SKU",
        "🚨 採購行動警示",
        "🏷️ Source Sub Type（PL優先）",
        "🏢 Brand 與供應商",
        "📂 Cate 理想數量 (MCH1)",
        "📦 MCH 理想數量 (MCH2)",
        "🎯 價格帶與功能重疊",
        "🔀 MCH × SST 交叉",
        "📋 SKU 保留建議明細",
        "📘 GMROI 與參數說明",
    ])
    with tab0:
        st.markdown("##### ① S27 保留分級總覽（全公司 12 個月 SKU 數、銷售／毛利／存貨佔比與 GMROI）")
        s27_tier_sum_df = bundle.get("tier_summary_df", pd.DataFrame())
        st.dataframe(
            s27_tier_sum_df,
            width="stretch",
            hide_index=True,
            height=len(s27_tier_sum_df) * 35 + 42 if not s27_tier_sum_df.empty else None,
            column_config=_s27_pct_cfg(s27_tier_sum_df),
        )
        st.markdown("##### ② 管理處置象限總覽（5 大行動桶：帶病主力／立即停單清貨／優化調整／健康主力／主檔清理）")
        quad_sum_df = bundle.get("quadrant_summary_df", pd.DataFrame())
        st.dataframe(
            quad_sum_df,
            width="stretch",
            hide_index=True,
            height=len(quad_sum_df) * 35 + 42 if not quad_sum_df.empty else None,
            column_config=_s27_pct_cfg(quad_sum_df),
        )
        st.markdown("##### ③ 各 Buyer × 保留分級 SKU 分佈（僅含 1 字頭 Retail Buyer）")
        s27_tier_buyer_df = bundle.get("tier_by_buyer_df", pd.DataFrame())
        st.dataframe(
            s27_tier_buyer_df,
            width="stretch",
            hide_index=True,
            height=len(s27_tier_buyer_df) * 35 + 42 if not s27_tier_buyer_df.empty else None,
            column_config=_s27_pct_cfg(s27_tier_buyer_df),
        )
        st.markdown("##### ④ 保留分級 × 問題等級 交叉表（同時檢視「是否保留」與「健康程度」）")
        tier_health_df = bundle.get("tier_health_df", pd.DataFrame())
        st.dataframe(
            tier_health_df,
            width="stretch",
            hide_index=True,
            height=len(tier_health_df) * 35 + 42 if not tier_health_df.empty else None,
            column_config=_s27_pct_cfg(tier_health_df),
        )
    with tab_pb:
        with st.expander("📖 什麼是 P1 嚴重／P2 優先／P3 監察？分級準則與免誤判保護（速查）", expanded=False):
            st.markdown(
                "**問題分數（0–100 分）**由 5 大維度合成：**銷售動能 25 ＋ 毛利質素 25 ＋ 存貨效率 25 ＋ 鋪貨效率 15 ＋ 供應鏈錯配 10**。"
                "分數越高代表健康風險越大，與「保留分級」獨立計算；兩者結合即可分辨**「🟡 帶病主力（不可刪但須即救）」**與**「🔴 立即停單清貨」**。"
            )
            _pb_guide_df = get_s27_problem_guide_df(
                low_margin_pct=float(ast.get("low_margin_pct", 0.15)),
                overstock_val_min=float(ast.get("overstock_val_min", 10000.0)),
                discount_pct_min=float(ast.get("discount_pct_min", 0.30)),
                wide_dist_min_stores=int(ast.get("wide_dist_min_stores", 20)),
                new_sku_days=int(ast.get("new_sku_days", 90)),
            )
            st.dataframe(
                _pb_guide_df,
                width="stretch",
                hide_index=True,
                height=len(_pb_guide_df) * 58 + 42,
            )
            st.caption(
                "🛡️ 免誤判保護：上市保護期內新品不因銷量低而重罰；SUMMER／WINTER 季節品及節日品（Festival）不因淡季零銷被罰分；"
                "試用裝／贈品（Mini/Deluxe Sample）不會觸發零銷積壓或負毛利 P1 警示。"
            )
        st.markdown("##### ① 問題等級總覽（P1 嚴重／P2 優先／P3 監察）")
        grade_df = bundle.get("problem_grade_df", pd.DataFrame())
        st.dataframe(
            grade_df,
            width="stretch",
            hide_index=True,
            height=len(grade_df) * 35 + 42 if not grade_df.empty else None,
            column_config=_s27_pct_cfg(grade_df),
        )
        st.markdown("##### ② 問題類型總覽（14 類問題 ＋ 綜合表現偏弱，各自涉及多少 SKU、存貨與毛利）")
        type_df = bundle.get("problem_type_df", pd.DataFrame())
        st.dataframe(
            type_df,
            width="stretch",
            hide_index=True,
            height=len(type_df) * 35 + 42 if not type_df.empty else None,
            column_config=_s27_pct_cfg(type_df),
        )
        st.markdown("##### ③ 問題 SKU 清單（僅列 P1／P2，按問題分數及存貨成本排序）")
        pb_df = bundle.get("problem_detail_df", pd.DataFrame())
        if pb_df.empty:
            st.success("✅ 未發現 P1／P2 問題 SKU。")
        else:
            pc1, pc2, pc3, pc4 = st.columns([1, 1.6, 1.4, 1])
            with pc1:
                g_opts = [g for g in ("P1 嚴重", "P2 優先") if (pb_df["問題等級"] == g).any()]
                g_pick = st.multiselect("篩選問題等級", options=g_opts, default=g_opts, key="s27_pb_grade")
            with pc2:
                t_opts = sorted(
                    {
                        t
                        for s in pb_df["問題類型"].fillna("").astype(str)
                        for t in str(s).split("｜")
                        if t
                    }
                )
                t_pick = st.multiselect("篩選問題類型", options=t_opts, default=[], key="s27_pb_type")
            with pc3:
                q_opts = [q for q in S27_QUAD_ORDER if "管理處置象限" in pb_df.columns and (pb_df["管理處置象限"] == q).any()]
                q_pick = st.multiselect("篩選管理處置象限", options=q_opts, default=[], key="s27_pb_quad")
            with pc4:
                b_opts = ["全部"] + sorted(pb_df["Buyer"].dropna().unique().tolist())
                b_pick = st.selectbox("篩選 Buyer", options=b_opts, index=0, key="s27_pb_buyer")

            pc5, pc6, pc7 = st.columns([1.3, 1.3, 1.4])
            with pc5:
                tier_pb_opts = [t for t in S27_TIER_ORDER if (pb_df["保留分級"] == t).any()]
                tier_pb_pick = st.multiselect("篩選保留分級（例：抽出核心／必留帶病主力）", options=tier_pb_opts, default=[], key="s27_pb_tier")
            with pc6:
                mch2_pb_opts = ["全部 MCH2"] + sorted(pb_df["MCH2"].dropna().astype(str).unique().tolist())
                mch2_pb_pick = st.selectbox("篩選 MCH2", options=mch2_pb_opts, index=0, key="s27_pb_mch2")
            with pc7:
                kw_pb = st.text_input("搜尋 SKU／Brand／商品描述", value="", key="s27_pb_kw", placeholder="輸入關鍵字篩選...")

            pb_view = pb_df
            if g_pick:
                pb_view = pb_view[pb_view["問題等級"].isin(g_pick)]
            if t_pick:
                pb_view = pb_view[
                    pb_view["問題類型"].fillna("").astype(str).apply(
                        lambda s: any(t in s.split("｜") for t in t_pick)
                    )
                ]
            if q_pick and "管理處置象限" in pb_view.columns:
                pb_view = pb_view[pb_view["管理處置象限"].isin(q_pick)]
            if b_pick != "全部":
                pb_view = pb_view[pb_view["Buyer"] == b_pick]
            if tier_pb_pick:
                pb_view = pb_view[pb_view["保留分級"].isin(tier_pb_pick)]
            if mch2_pb_pick != "全部 MCH2":
                pb_view = pb_view[pb_view["MCH2"].astype(str) == mch2_pb_pick]
            if kw_pb.strip():
                _kw = kw_pb.strip().lower()
                _mask_kw = (
                    pb_view["SKU"].fillna("").astype(str).str.lower().str.contains(_kw, regex=False)
                    | pb_view["Brand"].fillna("").astype(str).str.lower().str.contains(_kw, regex=False)
                    | pb_view["SKU Desc"].fillna("").astype(str).str.lower().str.contains(_kw, regex=False)
                )
                pb_view = pb_view[_mask_kw]
            st.dataframe(pb_view.head(500), width="stretch", hide_index=True, column_config=_s27_pct_cfg(pb_view))
            _pb_stock = float(pd.to_numeric(pb_view["全線存貨成本"], errors="coerce").fillna(0.0).sum())
            st.caption(
                f"篩選後共 {len(pb_view):,} 個問題 SKU（預覽前 500 項；完整 {len(pb_df):,} 項見匯出 Excel「問題 SKU 分析」），"
                f"合計佔用存貨成本 ${_pb_stock:,.0f}。"
            )
        st.markdown("##### ④ 精簡情境模擬（削減長尾／清理積壓存貨後，銷售與毛利保留多少、可釋放多少存貨）")
        sc_df = bundle.get("scenario_df", pd.DataFrame())
        st.dataframe(
            sc_df,
            width="stretch",
            hide_index=True,
            column_config=_s27_pct_cfg(sc_df),
        )
        st.markdown("##### ⑤ 數據質素檢查（會令分類／GMROI 失真的主檔缺漏）")
        dq_sum_df = bundle.get("data_quality_summary_df", pd.DataFrame())
        st.dataframe(
            dq_sum_df,
            width="stretch",
            hide_index=True,
            height=len(dq_sum_df) * 35 + 42 if not dq_sum_df.empty else None,
            column_config=_s27_pct_cfg(dq_sum_df),
        )
    with tab_al:
        st.markdown("##### ① 採購行動警示總覽（7 大即時異常彙總）")
        al_sum_df = bundle.get("alerts_summary_df", pd.DataFrame())
        st.dataframe(
            al_sum_df,
            width="stretch",
            hide_index=True,
            height=len(al_sum_df) * 35 + 42 if not al_sum_df.empty else None,
            column_config=_s27_pct_cfg(al_sum_df),
        )
        st.markdown("##### ② 採購行動警示明細（依緊急度排序）")
        al_det_df = bundle.get("alerts_detail_df", pd.DataFrame())
        al_opts = [
            "全部警示",
            "🛑長尾／停售仍有在途採購單",
            "🚨主力品缺貨預警",
            "⚠️連續零銷售（≥3 個月）",
            "💸高折扣／毛利惡化",
            "📦存貨嚴重積壓（>2 倍理想周轉）",
            "🔒倉庫鎖定存貨（Blocked／QI）",
            "📍鋪貨範圍過廣（建議縮減店數）",
        ]
        al_pick = st.selectbox("篩選警示類別", options=al_opts, index=0, key="s27_alert_type_filter")
        al_view = al_det_df
        if not al_view.empty and al_pick != "全部警示":
            al_view = al_view[al_view["行動警示標籤"].fillna("").str.contains(al_pick, regex=False)]
        st.dataframe(al_view.head(300), width="stretch", hide_index=True, column_config=_s27_pct_cfg(al_view))
        st.caption(f"篩選後共 {len(al_view):,} 個警示 SKU（預覽前 300 項；完整 {len(al_det_df):,} 項見匯出 Excel「採購行動警示清單」）。")
    with tab1:
        st.markdown("##### ① Private Label vs 非 Private Label 全年總覽（12 個月）")
        _s27_pl_df = bundle.get("pl_compare_df", pd.DataFrame())
        st.dataframe(_s27_pl_df, width="stretch", hide_index=True, column_config=_s27_pct_cfg(_s27_pl_df))
        st.markdown("##### ② 各 Source Sub Type 明細分析")
        _s27_sst_df = bundle.get("sst_df", pd.DataFrame())
        st.dataframe(_s27_sst_df, width="stretch", hide_index=True, column_config=_s27_pct_cfg(_s27_sst_df))
    with tab_bv:
        st.markdown("##### ① 按 Brand 彙總全年績效（支援品牌汰弱留強）")
        brand_df = bundle.get("brand_df", pd.DataFrame())
        st.dataframe(brand_df.head(300), width="stretch", hide_index=True, column_config=_s27_pct_cfg(brand_df))
        if len(brand_df) > 300:
            st.caption(f"僅預覽前 300 個品牌，完整 {len(brand_df):,} 列見匯出 Excel。")
        st.markdown("##### ② 按 Major Vendor 彙總全年績效（支援供應商談判）")
        vendor_df = bundle.get("vendor_df", pd.DataFrame())
        st.dataframe(vendor_df.head(300), width="stretch", hide_index=True, column_config=_s27_pct_cfg(vendor_df))
        if len(vendor_df) > 300:
            st.caption(f"僅預覽前 300 個供應商，完整 {len(vendor_df):,} 列見匯出 Excel。")
    with tab2:
        st.markdown("##### 各 Cate（MCH1）全年理想 SKU 數量與全線 GMROI")
        _s27_cate_df = bundle.get("cate_df", pd.DataFrame())
        st.dataframe(_s27_cate_df, width="stretch", hide_index=True, column_config=_s27_pct_cfg(_s27_cate_df))
    with tab3:
        st.markdown("##### 各 MCH（MCH2）全年理想 SKU 數量、效率轉折點與管理行動建議")
        _s27_mch2_df = bundle.get("mch2_df", pd.DataFrame())
        st.dataframe(_s27_mch2_df, width="stretch", hide_index=True, column_config=_s27_pct_cfg(_s27_mch2_df))
    with tab_ov:
        st.markdown("##### MCH1 × MCH2 × Function × 價格帶 同質化擁擠度分析")
        ov_df = bundle.get("overlap_df", pd.DataFrame())
        if not ov_df.empty:
            mch2_opts = ["全部 MCH2"] + sorted(ov_df["MCH2"].dropna().astype(str).unique().tolist())
            ov_mch2 = st.selectbox("篩選 MCH2", options=mch2_opts, index=0, key="s27_ov_mch2_filter")
            ov_view = ov_df if ov_mch2 == "全部 MCH2" else ov_df[ov_df["MCH2"] == ov_mch2]
        else:
            ov_view = ov_df
        st.dataframe(ov_view.head(300), width="stretch", hide_index=True, column_config=_s27_pct_cfg(ov_view))
        st.caption(f"篩選後共 {len(ov_view):,} 組組合（預覽前 300 列；完整 {len(ov_df):,} 列見匯出 Excel「價格帶與功能重疊」）。")
    with tab4:
        st.markdown("##### MCH2 × Source Sub Type 交叉矩陣")
        cross_df = bundle.get("cross_df", pd.DataFrame())
        st.dataframe(cross_df.head(300), width="stretch", hide_index=True, column_config=_s27_pct_cfg(cross_df))
        if len(cross_df) > 300:
            st.caption(f"僅預覽前 300 列，完整 {len(cross_df):,} 列見匯出 Excel。")
    with tab5:
        sku_df = bundle.get("sku_df", pd.DataFrame())
        fc1, fc2, fc3, fc4, fc5 = st.columns([2, 1, 1, 1, 1])
        with fc1:
            default_tiers = [t for t in S27_TIER_ORDER if t not in ("休眠主檔 (無銷無貨無單)", "非活躍／待清 (Discontinued/Pending)")]
            tier_pick = st.multiselect(
                "篩選保留分級（預設顯示實質活躍貨品）",
                options=S27_TIER_ORDER,
                default=default_tiers,
                key="s27_tier_filter",
            )
        with fc2:
            pl_pick = st.selectbox(
                "篩選 Private Label",
                options=["全部", "只看 Private Label", "只看非 Private Label"],
                index=0,
                key="s27_pl_filter",
            )
        with fc3:
            seas_pick = st.selectbox(
                "篩選季節標記",
                options=["全部", "SUMMER", "WINTER", "非季節品"],
                index=0,
                key="s27_seas_filter",
            )
        with fc4:
            alert_only = st.selectbox(
                "篩選行動警示",
                options=["全部", "只看有警示 SKU", "🛑長尾／停售仍有在途採購單", "🚨主力品缺貨預警"],
                index=0,
                key="s27_sku_alert_filter",
            )
        with fc5:
            prob_pick = st.multiselect(
                "篩選問題等級",
                options=["P1 嚴重", "P2 優先", "P3 監察", "正常", "— (不計)"],
                default=[],
                key="s27_sku_prob_filter",
            )
        view_df = sku_df
        if not view_df.empty:
            if tier_pick:
                view_df = view_df[view_df["保留分級"].isin(tier_pick)]
            if pl_pick == "只看 Private Label":
                view_df = view_df[view_df["是否 Private Label"] == "是"]
            elif pl_pick == "只看非 Private Label":
                view_df = view_df[view_df["是否 Private Label"] == "否"]
            if seas_pick in ("SUMMER", "WINTER"):
                view_df = view_df[view_df["季節標記"] == seas_pick]
            elif seas_pick == "非季節品":
                view_df = view_df[view_df["季節標記"] == ""]
            if alert_only == "只看有警示 SKU":
                view_df = view_df[view_df["行動警示標籤"].fillna("") != ""]
            elif alert_only != "全部":
                view_df = view_df[view_df["行動警示標籤"].fillna("").str.contains(alert_only, regex=False)]
            if prob_pick:
                view_df = view_df[view_df["問題等級"].isin(prob_pick)]
        st.dataframe(view_df.head(300), width="stretch", hide_index=True, column_config=_s27_pct_cfg(view_df))
        st.caption(f"篩選後共 {len(view_df):,} 個 SKU（預覽前 300 項；完整 {len(sku_df):,} 個 SKU 見匯出 Excel）。")
    with tab6:
        render_gmroi_guide_streamlit(
            st,
            core_pct=core_pct,
            knee_pct=knee_pct,
            min_monthly_qty_per_shop=min_monthly_qty_per_shop,
            min_gmroi=min_gmroi,
        )

    st.markdown("---")
    if st.button("產生 S27 全年 SKU 理想數量與 GMROI 報表 (.xlsx)", type="primary", key="s27_generate"):
        wb = build_s27_assortment_wb(bundle)
        wb_bytes = wb_to_bytes(wb)
        date_str = datetime.date.today().strftime("%d%b%Y")
        filename = f"S27_Company_SKU_Assortment_GMROI_{date_str}.xlsx"
        st.caption("下載後系統會清除暫存資料，需重新上載檔案。")
        st.download_button(
            label=f"📥 下載 {filename}",
            data=wb_bytes,
            file_name=filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            on_click=_cleanup_after_download,
        )


if _enforce_idle_cleanup():
    st.info("由於超過 15 分鐘沒有操作，已清除暫存資料。")

st.markdown(LIGHT_THEME_CSS, unsafe_allow_html=True)
if st.sidebar.button("清除暫存資料", key="cleanup_button"):
    _clear_sensitive_data(reset_upload=True)
    st.rerun()
st.sidebar.caption("超過 15 分鐘沒有操作會自動清除暫存資料")

st.title("A Item Safety Stock Review vs Monthly Sold Qty")
st.markdown("---")

mode = st.radio(
    "Mode",
    ["Review Safety", "ND Ratio Review", "Overstock Ratio Review", ASSORT_MODE_LABEL, S27_MODE_LABEL],
    index=0,
    horizontal=True,
)

if mode == S27_MODE_LABEL:
    _upload_label = "\U0001f4c1  Upload RPT-S27 Weekly SKU Master Report (.xlsx)"
    _upload_help = "Select RPT-S27 Weekly SKU Master Report ('Page1_1' sheet with 12-month sales & COGS)"
else:
    _upload_label = "\U0001f4c1  Upload By SKU_RAW.xlsx"
    _upload_help = "Select the RAW export file with 'Export' sheet"

uploaded_file = st.file_uploader(
    _upload_label,
    type=["xlsx"],
    help=_upload_help,
    key=f"uploaded_file_{st.session_state.get('_upload_widget_version', 0)}"
)

if mode == "ND Ratio Review":
    total_shops = st.number_input(
        "Total Shops",
        min_value=1, max_value=500, value=DEFAULT_TOTAL_SHOPS, step=1,
        help="Total number of shops used for ND ratio calculation"
    )
    st.caption(f"備註：目前 Total Shops = {total_shops}")
    reference_date = st.date_input(
        "Reference Date (New Launch cutoff)",
        value=get_default_reference_date(),
        help="Used to decide New SKU (launch within last 3 months). "
             "Defaults to yesterday (T-1) in Hong Kong time, since uploaded data is usually T-1."
    )
    nd_sub_mode = st.radio(
        "ND Ratio 顯示模式",
        ["顯示所有 SKU", "只顯示 New SKU"],
        index=0,
        horizontal=True
    )

if mode == ASSORT_MODE_LABEL:
    st.markdown("#### 🎯 公司級 SKU 理想數量與真實 GMROI 參數")
    ac1, ac2, ac3 = st.columns(3)
    with ac1:
        assort_ref_date = st.date_input(
            "📅 基準日（T-1，計算新品上市日數）",
            value=get_default_reference_date(),
            key="assort_ref_date",
        )
    with ac2:
        assort_new_days = int(st.number_input(
            "🛡️ 新品保護日數（日）",
            min_value=0, max_value=365, value=90, step=15,
            key="assort_new_days",
            help="沿用 90 日預設，可自訂；上市不超過此日數的 SKU 歸為「新品保護」。",
        ))
    with ac3:
        assort_buffer_pct = st.slider(
            "📈 新品預留額度（%）",
            min_value=0, max_value=30, value=12, step=1,
            key="assort_buffer_pct",
            help="理想 SKU 數量中預留予新品上架的滾動空間（建議 10%–15%，預設 12%）。",
        ) / 100.0

    ac4, ac5, ac6, ac7 = st.columns(4)
    with ac4:
        assort_core_pct = st.selectbox(
            "🎯 核心線（Top %）",
            options=[0.70, 0.75, 0.80, 0.85],
            index=2,
            format_func=lambda v: f"Top {int(round(v * 100))}%",
            key="assort_core_pct",
            help="每個 MCH2 內累計貢獻達此比例（銷售額或毛利）的主力商品；調高會保留較多 SKU，調低則更嚴格。",
        )
    with ac5:
        _knee_opts = [v for v in (0.90, 0.95) if v > assort_core_pct] or [0.95]
        assort_knee_pct = st.selectbox(
            "📉 效率轉折點（Top %）",
            options=_knee_opts,
            index=len(_knee_opts) - 1,
            format_func=lambda v: f"Top {int(round(v * 100))}%（最後 {int(round((1 - v) * 100))}% 為長尾）",
            key="assort_knee_pct",
            help="累計貢獻曲線趨平的邊際效率分界線；金額與毛利皆跌出此線的成熟 SKU 列為「長尾精簡候選」。調低（如 90%）精簡力度更大。",
        )
    with ac6:
        assort_min_qty = float(st.number_input(
            "⚖️ 店均月銷門檻（件／店／月）",
            min_value=0.0, max_value=20.0, value=1.0, step=0.5,
            key="assort_min_qty",
            help="每間鋪貨店平均每月銷量門檻，用以審核過渡區 SKU 是否計入「理想上限」及 Private Label 策略保護；調高會收緊上限。",
        ))
    with ac7:
        assort_min_gmroi = float(st.number_input(
            "💰 最低全線 GMROI（含倉庫）",
            min_value=0.0, max_value=10.0, value=1.0, step=0.25,
            key="assort_min_gmroi",
            help="年化 GP$ ÷ 全線存貨成本底線；核心線 SKU 未達標亦會降格為「觀察優化」。調高會找出倉庫囤貨過重的低效品。",
        ))

    with st.expander("🏷️ Private Label 策略保護、篩選與 Must Carry 清單（可自訂）", expanded=False):
        pc1, pc2, pc3 = st.columns([1.2, 1, 1])
        with pc1:
            assort_protect_pl = st.checkbox(
                "放寬 Private Label 門檻並優先保護",
                value=True,
                key="assort_protect_pl",
            )
        with pc2:
            assort_pl_relax = st.slider(
                "Private Label 門檻折讓（%）",
                min_value=20, max_value=100, value=50, step=10,
                disabled=not assort_protect_pl,
                key="assort_pl_relax",
            ) / 100.0
        with pc3:
            assort_excl_staff = st.checkbox(
                "剔除 (STAFF)／(MAC) 貨品",
                value=True,
                key="assort_excl_staff",
            )
        assort_mc_file = st.file_uploader(
            "📋 上載 Must Carry SKU List（選填，.xlsx；讀取 SKU 或 Adj. SKU 欄）",
            type=["xlsx"],
            key="assort_mc_file",
        )
        assort_must_carry = set()
        if assort_mc_file is not None:
            try:
                assort_must_carry = read_must_carry_skus_excel(assort_mc_file.read())
                st.success(f"✅ 已讀取 Must Carry 清單：**{len(assort_must_carry):,}** 個 SKU")
            except Exception as _mc_e:
                st.error(f"❌ 讀取 Must Carry 清單失敗：{_mc_e}")

    with st.expander(
        "📘 什麼是 GMROI？四大核心參數與設定影響說明（附圖解與虛擬產品範例）",
        expanded=(uploaded_file is None),
    ):
        render_gmroi_guide_streamlit(
            st,
            core_pct=assort_core_pct,
            knee_pct=assort_knee_pct,
            min_monthly_qty_per_shop=assort_min_qty,
            min_gmroi=assort_min_gmroi,
        )

if mode == S27_MODE_LABEL:
    st.markdown("#### 🎯 S27 全年（12 個月）公司級 SKU 理想數量與真實 GMROI 參數")
    st.caption(
        "✨ S27 改良邏輯：僅計算 1 字頭 Retail Buyer（自動剔除 2 字頭 SSDC 及 Z 字頭非銷售產品）、採用完整 12 個月實際銷售額與毛利（消除單季淡旺季偏差）、"
        "自動篩除休眠空主檔、支援 SUMMER／WINTER 季節品保護及半年度新品公平年化，並附帶近 3 個月趨勢對照。"
    )
    sc1, sc2, sc3 = st.columns(3)
    with sc1:
        s27_ref_date = st.date_input(
            "📅 基準日（計算新品及半年度上市日數）",
            value=get_default_reference_date(),
            key="s27_ref_date",
        )
    with sc2:
        s27_new_days = int(st.number_input(
            "🛡️ 新品保護日數（日）",
            min_value=0, max_value=365, value=90, step=15,
            key="s27_new_days",
            help="上市不超過此日數的 SKU 歸為「新品保護」。",
        ))
    with sc3:
        s27_buffer_pct = st.slider(
            "📈 新品預留額度（%）",
            min_value=0, max_value=30, value=12, step=1,
            key="s27_buffer_pct",
            help="理想 SKU 數量中預留予新品上架的滾動空間（建議 10%–15%，預設 12%）。",
        ) / 100.0

    sc4, sc5, sc6, sc7 = st.columns(4)
    with sc4:
        s27_core_pct = st.selectbox(
            "🎯 核心線（Top %）",
            options=[0.70, 0.75, 0.80, 0.85],
            index=2,
            format_func=lambda v: f"Top {int(round(v * 100))}%",
            key="s27_core_pct",
            help="每個 MCH2 內 12 個月累計貢獻達此比例（銷售額或毛利）的主力商品；調高會保留較多 SKU，調低則更嚴格。",
        )
    with sc5:
        _s27_knee_opts = [v for v in (0.90, 0.95) if v > s27_core_pct] or [0.95]
        s27_knee_pct = st.selectbox(
            "📉 效率轉折點（Top %）",
            options=_s27_knee_opts,
            index=len(_s27_knee_opts) - 1,
            format_func=lambda v: f"Top {int(round(v * 100))}%（最後 {int(round((1 - v) * 100))}% 為長尾）",
            key="s27_knee_pct",
            help="累計貢獻曲線趨平的邊際效率分界線；12 個月金額與毛利皆跌出此線的成熟 SKU 列為「長尾精簡候選」。",
        )
    with sc6:
        s27_min_qty = float(st.number_input(
            "⚖️ 店均月銷門檻（件／店／月）",
            min_value=0.0, max_value=20.0, value=1.0, step=0.5,
            key="s27_min_qty",
            help="以 12 個月平均計算每間鋪貨店每月銷量門檻，用以審核過渡區 SKU 是否計入「理想上限」及 Private Label 保護。",
        ))
    with sc7:
        s27_min_gmroi = float(st.number_input(
            "💰 最低全線 GMROI（含倉庫）",
            min_value=0.0, max_value=10.0, value=1.0, step=0.25,
            key="s27_min_gmroi",
            help="12 個月年化 GP$ ÷ 全線存貨成本底線；核心線 SKU 未達標亦會降格為「觀察優化」。",
        ))

    with st.expander("🏷️ S27 進階保護選項、問題診斷門檻與 Must Carry 清單", expanded=False):
        sp1, sp2, sp3 = st.columns([1.2, 1, 1])
        with sp1:
            s27_protect_pl = st.checkbox(
                "放寬 Private Label 門檻並優先保護",
                value=True,
                key="s27_protect_pl",
            )
            s27_protect_seasonal = st.checkbox(
                "保護季節品（SUMMER／WINTER）",
                value=True,
                key="s27_protect_seasonal",
                help="具 SUMMER／WINTER 標記且過去 12 個月有正毛利並位處效率轉折點內之商品，避免因淡季被誤刪。",
            )
        with sp2:
            s27_pl_relax = st.slider(
                "Private Label 門檻折讓（%）",
                min_value=20, max_value=100, value=50, step=10,
                disabled=not s27_protect_pl,
                key="s27_pl_relax",
            ) / 100.0
            s27_annualize_mid = st.checkbox(
                "半年度新品公平年化（上市 3–12 個月）",
                value=True,
                key="s27_annualize_mid",
                help="上市超過新品保護期但未滿 12 個月之貨品，按實際在售月數換算年化業績，避免低估新品。",
            )
        with sp3:
            s27_excl_staff = st.checkbox(
                "剔除 (STAFF)／(MAC) 貨品",
                value=True,
                key="s27_excl_staff",
            )
            s27_excl_samples = st.checkbox(
                "剔除試用裝／贈品（Mini/Deluxe Sample）",
                value=False,
                key="s27_excl_samples",
                help="勾選後將完全剔除 Mini/Deluxe Sample；不勾選時系統亦會自動避免將試用裝誤判為零銷積壓或負毛利 P1 問題。",
            )
        st.markdown("###### 🚩 問題 SKU 診斷門檻（可微調）")
        dp1, dp2, dp3, dp4 = st.columns(4)
        with dp1:
            s27_low_margin_pct = st.number_input(
                "低毛利率門檻 (%)",
                min_value=0, max_value=40, value=15, step=5,
                key="s27_low_margin_pct",
                help="12M 毛利率低於此數值即觸發「毛利偏低／負毛利」。",
            ) / 100.0
        with dp2:
            s27_overstock_val_min = float(st.number_input(
                "存貨積壓／倉店錯配金額門檻 ($)",
                min_value=0, max_value=200000, value=10000, step=5000,
                key="s27_overstock_val_min",
                help="存貨成本達此金額才會觸發「存貨嚴重積壓」或「倉店錯配」問題標籤。",
            ))
        with dp3:
            s27_discount_pct_min = st.number_input(
                "高折扣門檻 (%off)",
                min_value=10, max_value=70, value=30, step=5,
                key="s27_discount_pct_min",
                help="零售折扣達此數值且毛利率 < 25% 即觸發「高折扣低毛利」。",
            ) / 100.0
        with dp4:
            s27_wide_dist_stores = int(st.number_input(
                "鋪貨過廣最少店數",
                min_value=5, max_value=100, value=20, step=5,
                key="s27_wide_dist_stores",
                help="鋪貨店數達此門檻且有銷店舖佔比 < 40% 即觸發「鋪貨範圍過廣」。",
            ))
        s27_mc_file = st.file_uploader(
            "📋 上載 Must Carry SKU List（選填，.xlsx；讀取 SKU 或 Adj. SKU 欄）",
            type=["xlsx"],
            key="s27_mc_file",
        )
        s27_must_carry = set()
        if s27_mc_file is not None:
            try:
                s27_must_carry = read_must_carry_skus_excel(s27_mc_file.read())
                st.success(f"✅ 已讀取 Must Carry 清單：**{len(s27_must_carry):,}** 個 SKU")
            except Exception as _s27_mc_e:
                st.error(f"❌ 讀取 Must Carry 清單失敗：{_s27_mc_e}")

    with st.expander(
        "📘 什麼是 GMROI？四大核心參數與設定影響說明（附圖解與虛擬產品範例）",
        expanded=(uploaded_file is None),
    ):
        render_gmroi_guide_streamlit(
            st,
            core_pct=s27_core_pct,
            knee_pct=s27_knee_pct,
            min_monthly_qty_per_shop=s27_min_qty,
            min_gmroi=s27_min_gmroi,
        )

if uploaded_file is not None:
    try:
        file_bytes = uploaded_file.read()

        if mode == "ND Ratio Review":
            try:
                process_ndrf_mode(file_bytes, total_shops, nd_sub_mode, reference_date)
            except Exception as e:
                st.error(f"ND Mode Error: {e}")
                st.exception(e)

        elif mode == "Overstock Ratio Review":
            try:
                process_overstock_ratio_mode(file_bytes)
            except Exception as e:
                st.error(f"Overstock Ratio Mode Error: {e}")
                st.exception(e)

        elif mode == ASSORT_MODE_LABEL:
            try:
                process_sku_assortment_mode(
                    file_bytes,
                    reference_date=assort_ref_date,
                    new_sku_days=assort_new_days,
                    new_sku_buffer_pct=assort_buffer_pct,
                    core_pct=assort_core_pct,
                    knee_pct=assort_knee_pct,
                    min_monthly_qty_per_shop=assort_min_qty,
                    min_gmroi=assort_min_gmroi,
                    protect_private_label=assort_protect_pl,
                    pl_relax_factor=assort_pl_relax,
                    exclude_staff_mac=assort_excl_staff,
                    must_carry_skus=assort_must_carry,
                )
            except Exception as e:
                st.error(f"公司級SKU理想數量分析錯誤: {e}")
                st.exception(e)

        elif mode == S27_MODE_LABEL:
            try:
                process_s27_assortment_mode(
                    file_bytes,
                    reference_date=s27_ref_date,
                    new_sku_days=s27_new_days,
                    new_sku_buffer_pct=s27_buffer_pct,
                    core_pct=s27_core_pct,
                    knee_pct=s27_knee_pct,
                    min_monthly_qty_per_shop=s27_min_qty,
                    min_gmroi=s27_min_gmroi,
                    protect_private_label=s27_protect_pl,
                    pl_relax_factor=s27_pl_relax,
                    protect_seasonal=s27_protect_seasonal,
                    annualize_midyear_launch=s27_annualize_mid,
                    exclude_staff_mac=s27_excl_staff,
                    exclude_samples=s27_excl_samples,
                    low_margin_pct=s27_low_margin_pct,
                    overstock_val_min=s27_overstock_val_min,
                    discount_pct_min=s27_discount_pct_min,
                    wide_dist_min_stores=s27_wide_dist_stores,
                    must_carry_skus=s27_must_carry,
                )
            except Exception as e:
                st.error(f"S27 全年SKU理想數量分析錯誤: {e}")
                st.exception(e)

        else:
            # Safety Review path. File parsing is cached by Streamlit
            # (@st.cache_data on process_uploaded_file_cached), so the second run
            # onward is instant and there is no per-row progress to report.
            # Show an honest "processing / done" status instead of a fake bar.
            status_text = st.empty()
            elapsed_text = st.empty()
            processing_start = time.time()

            status_text.markdown("🔄 **Processing file...**")
            raw_headers, new_headers, data_rows, file_elapsed = process_uploaded_file_cached(file_bytes)

            total_elapsed = time.time() - processing_start
            mins, secs = divmod(int(total_elapsed), 60)
            status_text.markdown(
                f"✅ **Read complete!** `{len(data_rows):,}` valid rows processed"
            )
            elapsed_text.markdown(
                f"⏱️ **Total read time:** `{mins:02d}:{secs:02d}`"
            )

            with st.expander(f"SKU 工作表實際輸出欄位（{len(filter_safety_headers(new_headers))} 欄，已移除 Value/GP$/COGS）— 展開查閱", expanded=False):
                dropped = [h for h in new_headers if is_sensitive_safety_column(h)]
                out_headers = filter_safety_headers(new_headers)
                st.code("\n".join(f"{i+1:02d}. {h}" for i, h in enumerate(out_headers)))
                if dropped:
                    st.caption(f"已移除敏感欄位（{len(dropped)}）：" + ", ".join(str(x) for x in dropped))
                st.caption("欄位次序 = 上載檔 Export 第一行原有欄位 + SASA ABC + Safety Checking，再移除含 Value/GP$/COGS 的欄位。code: core/excel_processing.py:is_sensitive_safety_column")

            categories_display = sorted(set(sv for _, sv in data_rows), key=lambda x: SAFETY_ORDER.get(x, 99))
            safety_counts = {cat: 0 for cat in categories_display}
            for _, sv in data_rows:
                safety_counts[sv] += 1

            st.subheader("Key Metrics")

            METRIC_LABELS = {
                "Total SKU": "Total SKU",
                "Aitem<25%": "A Item < 25%",
                "New item<15%": "New < 15%",
                "B/C/D item<15%": "B/C/D < 15%",
                "Aitem>75%": "A Item > 75%",
                "New item>100%": "New > 100%",
                "B/C/D item>100%": "B/C/D > 100%",
                "OK": "OK",
                "Check": "Check",
                "Aitem>200% & D001<20pcs": "A Item > 200% & D001 < 20pcs",
                "Aitem>150% & D001<50pcs": "A Item > 150% & D001 < 50pcs",
                "Aitem>100% & D001<100pcs": "A Item > 100% & D001 < 100pcs",
            }
            METRIC_DESC = {
                "Total SKU": "Total SKUs analyzed",
                "Aitem<25%": "Safety stock below 25% threshold",
                "New item<15%": "New items below 15% threshold",
                "B/C/D item<15%": "B/C/D items below 15% threshold",
                "Aitem>75%": "Safety stock above 75% threshold",
                "New item>100%": "New items exceed 100% of sold qty",
                "B/C/D item>100%": "B/C/D items exceed 100% of sold qty",
                "OK": "Within normal safety stock range",
                "Check": "Requires manual review",
                "Aitem>200% & D001<20pcs": "Safety stock >200% with D001 below 20pcs",
                "Aitem>150% & D001<50pcs": "Safety stock >150% with D001 below 50pcs",
                "Aitem>100% & D001<100pcs": "Safety stock >100% with D001 below 100pcs",
            }
            METRIC_ACCENT = {
                "Total SKU": "#0969da",
                "Aitem<25%": "#d6336c",
                "New item<15%": "#e8590c",
                "B/C/D item<15%": "#f08c00",
                "Aitem>75%": "#6741d9",
                "New item>100%": "#c2255c",
                "B/C/D item>100%": "#e64980",
                "OK": "#2f9e44",
                "Check": "#f08c00",
                "Aitem>200% & D001<20pcs": "#9a3412",
                "Aitem>150% & D001<50pcs": "#e8590c",
                "Aitem>100% & D001<100pcs": "#f08c00",
            }

            metric_items = [("Total SKU", len(data_rows))] + [
                (cat, safety_counts[cat]) for cat in categories_display
            ]

            kpi_col_idx = get_col_idx(raw_headers)
            kpi_ratio_idx = kpi_col_idx["Safety VS Monthly Sold Qty"]
            kpi_item_class_idx = kpi_col_idx["Item Class"]
            kpi_supply_idx = kpi_col_idx["Supply Source"]
            kpi_d001_idx = kpi_col_idx["D001 Net Stock Qty (CM)"]

            kpi_count_200 = sum(
                1 for raw_values, _ in data_rows
                if is_aitem_overstock_short_d001(
                    raw_values[kpi_ratio_idx],
                    raw_values[kpi_item_class_idx],
                    raw_values[kpi_supply_idx],
                    raw_values[kpi_d001_idx],
                )
            )
            kpi_count_150 = sum(
                1 for raw_values, _ in data_rows
                if is_aitem_overstock_short_d001_tier2(
                    raw_values[kpi_ratio_idx],
                    raw_values[kpi_item_class_idx],
                    raw_values[kpi_supply_idx],
                    raw_values[kpi_d001_idx],
                )
            )
            kpi_count_100 = sum(
                1 for raw_values, _ in data_rows
                if is_aitem_overstock_short_d001_tier3(
                    raw_values[kpi_ratio_idx],
                    raw_values[kpi_item_class_idx],
                    raw_values[kpi_supply_idx],
                    raw_values[kpi_d001_idx],
                )
            )

            metric_items += [
                ("Aitem>200% & D001<20pcs", kpi_count_200),
                ("Aitem>150% & D001<50pcs", kpi_count_150),
                ("Aitem>100% & D001<100pcs", kpi_count_100),
            ]
            cards = []
            for key, val in metric_items:
                label = METRIC_LABELS.get(key, key)
                desc = METRIC_DESC.get(key, "")
                accent = METRIC_ACCENT.get(key, "#00f5ff")
                cards.append(
                    f'<div class="metric-card">'
                    f'<div class="metric-card__bar" style="background:{accent};box-shadow:0 0 10px {accent}66;"></div>'
                    f'<div class="metric-card__content">'
                    f'<div class="metric-card__title">{label}</div>'
                    f'<div class="metric-card__value">{val:,}</div>'
                    f'<div class="metric-card__description">{desc}</div>'
                    f'</div>'
                    f'</div>'
                )
            st.markdown(
                f'<div class="metric-grid">{"".join(cards)}</div>',
                unsafe_allow_html=True
            )

            st.markdown("---")

            col_idx = get_col_idx(raw_headers)
            buyer_col_idx = col_idx["Buyer"]
            categories = sorted(set(sv for _, sv in data_rows), key=lambda x: SAFETY_ORDER.get(x, 99))

            buyer_data = {}
            for raw_values, safety_val in data_rows:
                buyer = raw_values[buyer_col_idx]
                if buyer not in buyer_data:
                    buyer_data[buyer] = {cat: 0 for cat in categories}
                buyer_data[buyer][safety_val] += 1

            sorted_buyers = sorted(buyer_data.keys(), key=extract_buyer_number)

            summary_data = []
            for buyer in sorted_buyers:
                total = sum(buyer_data[buyer][cat] for cat in categories)
                row = {"Buyer": buyer}
                for cat in categories:
                    row[cat] = buyer_data[buyer][cat]
                    row[f"{cat} %"] = f"{buyer_data[buyer][cat]/total*100:.1f}%" if total > 0 else "0%"
                row["Total"] = total
                summary_data.append(row)

            grand_total = sum(sum(buyer_data[b][cat] for cat in categories) for b in sorted_buyers)
            total_row = {"Buyer": "Grand Total"}
            for cat in categories:
                cat_total = sum(buyer_data[b][cat] for b in sorted_buyers)
                total_row[cat] = cat_total
                total_row[f"{cat} %"] = f"{cat_total/grand_total*100:.1f}%" if grand_total > 0 else "0%"
            total_row["Total"] = grand_total
            summary_data.append(total_row)

            st.subheader("Summary by Buyer")
            summary_df = pd.DataFrame(summary_data)
            st.dataframe(summary_df, width="stretch", hide_index=True, height=min(len(summary_df), 50) * 35 + 38)

            st.markdown("---")

            st.subheader("Aitem<25% Problem SKUs & Buyer Info")

            supply_source_col_idx = col_idx["Supply Source"]
            shop_stock_col_idx = col_idx["Shop Stock Qty (CM)"]
            safety_stock_col_idx = col_idx["Adj. Safety Stock"]
            shop_monthly_sold_col_idx = col_idx["Shop Monthly Sold Qty (P90D)"]
            d001_net_stock_col_idx = col_idx["D001 Net Stock Qty (CM)"]
            sku_col_idx = col_idx["SKU"]
            sku_desc_col_idx = col_idx["SKU Desc"]
            brand_col_idx = col_idx["Brand"]
            ratio_col_idx = col_idx["Safety VS Monthly Sold Qty"]

            problem_data = []
            for raw_values, safety_val in data_rows:
                if safety_val == "Aitem<25%":
                    buyer = raw_values[buyer_col_idx]
                    sku = raw_values[sku_col_idx]
                    sku_desc = raw_values[sku_desc_col_idx]
                    brand = raw_values[brand_col_idx]
                    supply_source = str(raw_values[supply_source_col_idx]) if raw_values[supply_source_col_idx] else ""
                    safety_stock = raw_values[safety_stock_col_idx]
                    shop_monthly_sold = raw_values[shop_monthly_sold_col_idx]
                    ratio = raw_values[ratio_col_idx]
                    d001_net_stock = raw_values[d001_net_stock_col_idx]
                    shop_stock = raw_values[shop_stock_col_idx]
                    problem_data.append({
                        "Buyer": buyer,
                        "SKU": sku,
                        "SKU Desc": sku_desc,
                        "Brand": brand,
                        "Supply Source": supply_source,
                        "Safety Stock Qty": safety_stock,
                        "Shop Monthly Sold Qty (P90D)": int(shop_monthly_sold) if shop_monthly_sold is not None else None,
                        "Safety/Monthly %": f"{ratio*100:.1f}%" if ratio is not None else "N/A",
                        "D001 Net Stock Qty (CM)": d001_net_stock,
                        "Shop Stock Qty (CM)": shop_stock
                    })

            if problem_data:
                problem_df = pd.DataFrame(problem_data)

                tab1, tab2 = st.tabs(["All Problem SKUs", "By Buyer"])
                with tab1:
                    st.dataframe(problem_df, width="stretch", hide_index=True, height=min(len(problem_df), 50) * 35 + 38)
                    st.info(f"**{len(problem_df)}** Aitem<25% problem SKUs found")

                with tab2:
                    buyer_summary = problem_df.groupby("Buyer").agg(
                        Problem_SKU_Count=("SKU", "count"),
                        Brands=("Brand", lambda x: ", ".join(sorted(set(x))))
                    ).reset_index()
                    buyer_summary = buyer_summary.sort_values("Problem_SKU_Count", ascending=False)
                    st.dataframe(buyer_summary, width="stretch", hide_index=True, height=min(len(buyer_summary), 50) * 35 + 38)
            else:
                st.success("No Aitem<25% problem SKUs found!")

            # ── New Section: Aitem>200% & D001<20pcs ──
            st.subheader("Aitem>200% & D001<20pcs Problem SKUs & Buyer Info")
            st.caption("Supply Source = Warehouse only (Vendor items do not go through D001)")

            ratio_col_idx_200 = col_idx["Safety VS Monthly Sold Qty"]
            supply_source_col_idx = col_idx["Supply Source"]
            d001_net_stock_col_idx = col_idx["D001 Net Stock Qty (CM)"]
            shop_stock_col_idx = col_idx["Shop Stock Qty (CM)"]
            safety_stock_col_idx = col_idx["Adj. Safety Stock"]
            shop_monthly_sold_col_idx = col_idx["Shop Monthly Sold Qty (P90D)"]
            sku_col_idx_200 = col_idx["SKU"]
            sku_desc_col_idx_200 = col_idx["SKU Desc"]
            brand_col_idx_200 = col_idx["Brand"]
            item_class_idx = col_idx["Item Class"]

            problem_data_200 = []
            for raw_values, safety_val in data_rows:
                ratio = raw_values[ratio_col_idx_200]
                item_class_val = raw_values[item_class_idx]
                supply_source = raw_values[supply_source_col_idx]
                d001_net_stock = raw_values[d001_net_stock_col_idx]

                if is_aitem_overstock_short_d001(ratio, item_class_val, supply_source, d001_net_stock):
                    buyer = raw_values[buyer_col_idx]
                    sku = raw_values[sku_col_idx_200]
                    sku_desc = raw_values[sku_desc_col_idx_200]
                    brand = raw_values[brand_col_idx_200]
                    shop_stock = raw_values[shop_stock_col_idx]
                    safety_stock = raw_values[safety_stock_col_idx]
                    shop_monthly_sold = raw_values[shop_monthly_sold_col_idx]
                    problem_data_200.append({
                        "Buyer": buyer,
                        "SKU": sku,
                        "SKU Desc": sku_desc,
                        "Brand": brand,
                        "Supply Source": str(supply_source) if supply_source else "",
                        "Safety Stock Qty": safety_stock,
                        "Shop Monthly Sold Qty (P90D)": int(shop_monthly_sold) if shop_monthly_sold is not None else None,
                        "Safety/Monthly %": f"{ratio*100:.1f}%" if ratio is not None else "N/A",
                        "D001 Net Stock Qty (CM)": d001_net_stock,
                        "Shop Stock Qty (CM)": shop_stock
                    })

            if problem_data_200:
                problem_df_200 = pd.DataFrame(problem_data_200)

                tab_200_1, tab_200_2 = st.tabs(["All Problem SKUs", "By Buyer"])
                with tab_200_1:
                    st.dataframe(problem_df_200, width="stretch", hide_index=True, height=min(len(problem_df_200), 50) * 35 + 38)
                    st.info(f"**{len(problem_df_200)}** Aitem>200% & D001<20pcs problem SKUs found")

                with tab_200_2:
                    buyer_summary_200 = problem_df_200.groupby("Buyer").agg(
                        Problem_SKU_Count=("SKU", "count"),
                        Brands=("Brand", lambda x: ", ".join(sorted(set(x))))
                    ).reset_index()
                    buyer_summary_200 = buyer_summary_200.sort_values("Problem_SKU_Count", ascending=False)
                    st.dataframe(buyer_summary_200, width="stretch", hide_index=True, height=min(len(buyer_summary_200), 50) * 35 + 38)
            else:
                st.success("No Aitem>200% & D001<20pcs problem SKUs found!")

            # ── New Section: Aitem>150% & D001<50pcs ──
            st.subheader("Aitem>150% & D001<50pcs Problem SKUs & Buyer Info")
            st.caption("Supply Source = Warehouse only (Vendor items do not go through D001). Includes the Aitem>200% & D001<20pcs SKUs above.")

            ratio_col_idx_150 = col_idx["Safety VS Monthly Sold Qty"]
            supply_source_col_idx_t2 = col_idx["Supply Source"]
            d001_net_stock_col_idx_t2 = col_idx["D001 Net Stock Qty (CM)"]
            shop_stock_col_idx_t2 = col_idx["Shop Stock Qty (CM)"]
            safety_stock_col_idx_t2 = col_idx["Adj. Safety Stock"]
            shop_monthly_sold_col_idx_t2 = col_idx["Shop Monthly Sold Qty (P90D)"]
            sku_col_idx_150 = col_idx["SKU"]
            sku_desc_col_idx_150 = col_idx["SKU Desc"]
            brand_col_idx_150 = col_idx["Brand"]
            item_class_idx_t2 = col_idx["Item Class"]

            problem_data_150 = []
            for raw_values, safety_val in data_rows:
                ratio = raw_values[ratio_col_idx_150]
                item_class_val = raw_values[item_class_idx_t2]
                supply_source = raw_values[supply_source_col_idx_t2]
                d001_net_stock = raw_values[d001_net_stock_col_idx_t2]

                if is_aitem_overstock_short_d001_tier2(ratio, item_class_val, supply_source, d001_net_stock):
                    buyer = raw_values[buyer_col_idx]
                    sku = raw_values[sku_col_idx_150]
                    sku_desc = raw_values[sku_desc_col_idx_150]
                    brand = raw_values[brand_col_idx_150]
                    shop_stock = raw_values[shop_stock_col_idx_t2]
                    safety_stock = raw_values[safety_stock_col_idx_t2]
                    shop_monthly_sold = raw_values[shop_monthly_sold_col_idx_t2]
                    problem_data_150.append({
                        "Buyer": buyer,
                        "SKU": sku,
                        "SKU Desc": sku_desc,
                        "Brand": brand,
                        "Supply Source": str(supply_source) if supply_source else "",
                        "Safety Stock Qty": safety_stock,
                        "Shop Monthly Sold Qty (P90D)": int(shop_monthly_sold) if shop_monthly_sold is not None else None,
                        "Safety/Monthly %": f"{ratio*100:.1f}%" if ratio is not None else "N/A",
                        "D001 Net Stock Qty (CM)": d001_net_stock,
                        "Shop Stock Qty (CM)": shop_stock
                    })

            if problem_data_150:
                problem_df_150 = pd.DataFrame(problem_data_150)

                tab_150_1, tab_150_2 = st.tabs(["All Problem SKUs", "By Buyer"])
                with tab_150_1:
                    st.dataframe(problem_df_150, width="stretch", hide_index=True, height=min(len(problem_df_150), 50) * 35 + 38)
                    st.info(f"**{len(problem_df_150)}** Aitem>150% & D001<50pcs problem SKUs found")

                with tab_150_2:
                    buyer_summary_150 = problem_df_150.groupby("Buyer").agg(
                        Problem_SKU_Count=("SKU", "count"),
                        Brands=("Brand", lambda x: ", ".join(sorted(set(x))))
                    ).reset_index()
                    buyer_summary_150 = buyer_summary_150.sort_values("Problem_SKU_Count", ascending=False)
                    st.dataframe(buyer_summary_150, width="stretch", hide_index=True, height=min(len(buyer_summary_150), 50) * 35 + 38)
            else:
                st.success("No Aitem>150% & D001<50pcs problem SKUs found!")

            # ── New Section: Aitem>100% & D001<100pcs ──
            st.subheader("Aitem>100% & D001<100pcs Problem SKUs & Buyer Info")
            st.caption("Supply Source = Warehouse only (Vendor items do not go through D001). Includes the Aitem>200% & D001<20pcs and Aitem>150% & D001<50pcs SKUs above.")

            ratio_col_idx_100 = col_idx["Safety VS Monthly Sold Qty"]
            supply_source_col_idx_t3 = col_idx["Supply Source"]
            d001_net_stock_col_idx_t3 = col_idx["D001 Net Stock Qty (CM)"]
            shop_stock_col_idx_t3 = col_idx["Shop Stock Qty (CM)"]
            safety_stock_col_idx_t3 = col_idx["Adj. Safety Stock"]
            shop_monthly_sold_col_idx_t3 = col_idx["Shop Monthly Sold Qty (P90D)"]
            sku_col_idx_100 = col_idx["SKU"]
            sku_desc_col_idx_100 = col_idx["SKU Desc"]
            brand_col_idx_100 = col_idx["Brand"]
            item_class_idx_t3 = col_idx["Item Class"]

            problem_data_100 = []
            for raw_values, safety_val in data_rows:
                ratio = raw_values[ratio_col_idx_100]
                item_class_val = raw_values[item_class_idx_t3]
                supply_source = raw_values[supply_source_col_idx_t3]
                d001_net_stock = raw_values[d001_net_stock_col_idx_t3]

                if is_aitem_overstock_short_d001_tier3(ratio, item_class_val, supply_source, d001_net_stock):
                    buyer = raw_values[buyer_col_idx]
                    sku = raw_values[sku_col_idx_100]
                    sku_desc = raw_values[sku_desc_col_idx_100]
                    brand = raw_values[brand_col_idx_100]
                    shop_stock = raw_values[shop_stock_col_idx_t3]
                    safety_stock = raw_values[safety_stock_col_idx_t3]
                    shop_monthly_sold = raw_values[shop_monthly_sold_col_idx_t3]
                    problem_data_100.append({
                        "Buyer": buyer,
                        "SKU": sku,
                        "SKU Desc": sku_desc,
                        "Brand": brand,
                        "Supply Source": str(supply_source) if supply_source else "",
                        "Safety Stock Qty": safety_stock,
                        "Shop Monthly Sold Qty (P90D)": int(shop_monthly_sold) if shop_monthly_sold is not None else None,
                        "Safety/Monthly %": f"{ratio*100:.1f}%" if ratio is not None else "N/A",
                        "D001 Net Stock Qty (CM)": d001_net_stock,
                        "Shop Stock Qty (CM)": shop_stock
                    })

            if problem_data_100:
                problem_df_100 = pd.DataFrame(problem_data_100)

                tab_100_1, tab_100_2 = st.tabs(["All Problem SKUs", "By Buyer"])
                with tab_100_1:
                    st.dataframe(problem_df_100, width="stretch", hide_index=True, height=min(len(problem_df_100), 50) * 35 + 38)
                    st.info(f"**{len(problem_df_100)}** Aitem>100% & D001<100pcs problem SKUs found")

                with tab_100_2:
                    buyer_summary_100 = problem_df_100.groupby("Buyer").agg(
                        Problem_SKU_Count=("SKU", "count"),
                        Brands=("Brand", lambda x: ", ".join(sorted(set(x))))
                    ).reset_index()
                    buyer_summary_100 = buyer_summary_100.sort_values("Problem_SKU_Count", ascending=False)
                    st.dataframe(buyer_summary_100, width="stretch", hide_index=True, height=min(len(buyer_summary_100), 50) * 35 + 38)
            else:
                st.success("No Aitem>100% & D001<100pcs problem SKUs found!")

            st.markdown("---")

            if st.button("Generate Output Files", type="primary"):
                gen_progress = st.progress(0)
                gen_status = st.empty()
                gen_elapsed = st.empty()
                gen_start = time.time()

                gen_status.markdown("📝 Building intermediate workbook...")
                gen_progress.progress(0.2)
                wb_intermediate = build_intermediate_wb(new_headers, data_rows, raw_headers)

                gen_status.markdown("📊 Building final workbook with summary...")
                gen_progress.progress(0.5)
                wb_final = build_final_wb(new_headers, data_rows, raw_headers)

                gen_status.markdown("💾 Converting to bytes...")
                gen_progress.progress(0.8)

                intermediate_bytes = wb_to_bytes(wb_intermediate)

                today = datetime.date.today()
                date_str = today.strftime("%d%b%Y")
                final_filename = f"Check Safety A Item by SKU_To Buyer_{date_str}.xlsx"

                final_bytes = wb_to_bytes(wb_final)

                gen_progress.progress(1.0)
                gen_m, gen_s = divmod(int(time.time() - gen_start), 60)
                gen_status.markdown(f"✅ **Files generated!** (`{gen_m:02d}:{gen_s:02d}`)")
                gen_elapsed.empty()

                st.caption("下載任一檔案後系統會清除暫存資料，需重新上載檔案。")
                dl1, dl2 = st.columns(2)
                with dl1:
                    st.download_button(
                        label="Download By SKU.xlsx",
                        data=intermediate_bytes,
                        file_name="By SKU.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        on_click=_cleanup_after_download,
                    )
                with dl2:
                    st.download_button(
                        label=f"Download {final_filename}",
                        data=final_bytes,
                        file_name=final_filename,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        on_click=_cleanup_after_download,
                    )

    except Exception as e:
        st.error(f"Error: {e}")
        st.exception(e)

# ── 頁尾版本號（無論有無上載檔案都會顯示）──
st.markdown("---")
st.caption(f"版本 {APP_VERSION}（{APP_UPDATED}）｜如非最新版本，請重新載入頁面")
