# -*- coding: utf-8 -*-
"""GMROI 教學說明、營運影響與虛擬 SKU 範例（供 Streamlit 介面與 Excel 報表共用）。

所有範例均為 100% 虛擬產品與模擬數字，不包含任何真實 SKU、品牌或公司機密數據。
"""
from __future__ import annotations

from pathlib import Path

import pandas as pd

_PROJECT_ROOT = Path(__file__).resolve().parent.parent
ASSETS_DIR = _PROJECT_ROOT / "assets"

GMROI_IMAGE_CONCEPT = ASSETS_DIR / "gmroi_concept.png"
GMROI_IMAGE_EXAMPLES = ASSETS_DIR / "gmroi_virtual_examples.png"
GMROI_IMAGE_IMPACT = ASSETS_DIR / "gmroi_impact_matrix.png"
GMROI_IMAGE_PARAMS = ASSETS_DIR / "gmroi_params_guide.png"


def get_params_guide_df() -> pd.DataFrame:
    """回傳四大核心參數定義與調高／調低影響對照表。"""
    return pd.DataFrame([
        {
            "參數名稱": "🎯 核心線（Top %）",
            "預設值": "Top 80%（可選 70%–85%）",
            "是什麼（系統邏輯）": "在每個 MCH2 內，按銷售額及毛利由高至低累計，首次達到此比例的主力商品（二八法則）。金額或毛利任一入圍且全線 GMROI 達標即列為「核心保留」。",
            "調高設定的影響": "核心範圍變大 → 保留更多中段 SKU → 建議理想 SKU 上下限提高、建議精簡數減少（較寬鬆）。",
            "調低設定的影響": "僅保留最頂尖主力 → 更多 SKU 移入「觀察優化」→ 理想下限收緊、篩選更嚴格。",
            "直接影響項目": "「核心保留」SKU 數、建議理想 SKU 下限",
        },
        {
            "參數名稱": "📉 效率轉折點（Top %）",
            "預設值": "Top 95%（最後 5% 為長尾）",
            "是什麼（系統邏輯）": "在每個 MCH2 內，累計貢獻曲線明顯趨平的邊際效率分界線。金額與毛利「皆跌出」此線（預設最後 5%）的成熟 SKU，直接列為「長尾精簡候選」。",
            "調高設定的影響": "長尾縮窄（例 90%→95%，只清最後 5%）→ 精簡較溫和、保留品項較齊全。",
            "調低設定的影響": "長尾擴大（例 95%→90%，清最後 10%）→ 長尾精簡候選大增、釋放更多存貨現金與貨架位。",
            "直接影響項目": "「長尾精簡候選」SKU 數、釋放之長尾存貨成本",
        },
        {
            "參數名稱": "⚖️ 店均月銷門檻（件／店／月）",
            "預設值": "1.0 件／店／月",
            "是什麼（系統邏輯）": "每間鋪貨店平均每月銷量（月銷 ÷ 鋪貨店數）。決定「觀察優化」過渡品是否具穩定銷售流轉（店均月銷 ≥ 門檻或周轉 ≤ 120 日）而納入上限；亦用於 Private Label 策略保護（開啟保護時門檻折讓至 50%）。",
            "調高設定的影響": "單店銷售流轉要求變嚴 → 較少過渡品達標、較少 PL 品獲放寬保護 → 建議理想上限下降、精簡數上升。",
            "調低設定的影響": "容忍較慢單店銷量（如高單價專櫃品）→ 更多過渡品計入上限、理想區間變寬。",
            "直接影響項目": "達標過渡品數（理想上限）、PL 策略保護門檻",
        },
        {
            "參數名稱": "💰 最低全線 GMROI（含倉庫）",
            "預設值": "1.00",
            "是什麼（系統邏輯）": "單品全線資金回報底線（年化 GP$ ÷ 全線存貨成本）。核心保留審核標準：即使打入核心線，未達標亦降格為「觀察優化」；非 PL 高毛利保護須達 1.2 倍（PL 開啟保護時折讓至 50%）。",
            "調高設定的影響": "資金回報要求變嚴 → 倉庫囤貨過重或薄利的「虛高主力」被降格 → 理想下限收緊、找出積壓存貨問題。",
            "調低設定的影響": "容許較多薄利引流品或高存貨品留在核心 → 保留數較多，但整體存貨資金回報偏低。",
            "直接影響項目": "「核心保留」審核、高毛利保護線、報表紅綠標色",
        },
    ])


def get_virtual_gmroi_examples_df() -> pd.DataFrame:
    """回傳 4 款虛擬美妝 SKU 對比表（100% 虛擬示範數據）。"""
    return pd.DataFrame([
        {
            "虛擬 SKU": "SKU-A",
            "虛擬產品名稱": "自家品牌水感保濕面膜 5片裝",
            "商品類型": "Private Label（自家品牌）",
            "年化銷售額 (HK$)": "$500,000",
            "毛利率 GP%": "70.0%",
            "年化毛利 GP$": "$350,000",
            "店舖庫存成本": "$30,000",
            "倉庫庫存成本": "$20,000",
            "全線庫存成本": "$50,000",
            "全線 GMROI": 7.00,
            "店舖 GMROI": 11.67,
            "保留建議與解讀": "🌟 重點保護：每 $1 庫存年賺 $7.00 毛利，高毛利放大資金回報",
        },
        {
            "虛擬 SKU": "SKU-B",
            "虛擬產品名稱": "人氣修護精華 50ml",
            "商品類型": "皇牌核心護膚",
            "年化銷售額 (HK$)": "$800,000",
            "毛利率 GP%": "45.0%",
            "年化毛利 GP$": "$360,000",
            "店舖庫存成本": "$60,000",
            "倉庫庫存成本": "$40,000",
            "全線庫存成本": "$100,000",
            "全線 GMROI": 3.60,
            "店舖 GMROI": 6.00,
            "保留建議與解讀": "✅ 核心保留：周轉快（約 83 日）且毛利健康，資金效率優良",
        },
        {
            "虛擬 SKU": "SKU-C",
            "虛擬產品名稱": "熱門話題粉底液 30ml",
            "商品類型": "薄利話題彩妝",
            "年化銷售額 (HK$)": "$900,000",
            "毛利率 GP%": "22.0%",
            "年化毛利 GP$": "$198,000",
            "店舖庫存成本": "$100,000",
            "倉庫庫存成本": "$150,000",
            "全線庫存成本": "$250,000",
            "全線 GMROI": 0.79,
            "店舖 GMROI": 1.98,
            "保留建議與解讀": "⚠️ 觀察優化（<1.0）：雖營業額最高，但毛利薄＋倉庫囤貨 $15 萬拖垮回報，急需減倉",
        },
        {
            "虛擬 SKU": "SKU-D",
            "虛擬產品名稱": "限定四色眼影盤 #09",
            "商品類型": "冷門色號長尾",
            "年化銷售額 (HK$)": "$40,000",
            "毛利率 GP%": "40.0%",
            "年化毛利 GP$": "$16,000",
            "店舖庫存成本": "$30,000",
            "倉庫庫存成本": "$10,000",
            "全線庫存成本": "$40,000",
            "全線 GMROI": 0.40,
            "店舖 GMROI": 0.53,
            "保留建議與解讀": "🔴 長尾精簡候選：雖有 40% 毛利率，但周轉逾 600 日，長期佔用貨架與現金",
        },
    ])


def render_gmroi_guide_streamlit(
    st_module,
    *,
    core_pct: float = 0.80,
    knee_pct: float = 0.95,
    min_monthly_qty_per_shop: float = 1.0,
    min_gmroi: float = 1.0,
) -> None:
    """在 Streamlit 畫面中渲染圖文並茂的 GMROI 說明、影響分析、虛擬 SKU 範例與四大核心參數解讀。"""
    st_module.markdown(
        """
### 1️⃣ 什麼是 GMROI？（毛利投資回報率）
**GMROI**（Gross Margin Return on Inventory Investment）以淺白方式理解即為：
> **「每投入 HK$1 採購並存放在店舖及倉庫的存貨，一年可為公司賺取多少 HK$ 毛利？」**

- **主指標｜全線 GMROI（含倉庫）** ＝ `年化 GP$ ÷ 全線存貨成本 Total Stock Value`（S27 模式採用完整 12 個月實績；By SKU 模式採用 `GP$ (P90D) × 365 ÷ 90`）
- **對照指標｜店舖 GMROI（不含倉庫）** ＝ `年化 GP$ ÷ 店舖存貨成本 Shop Stock Value`
- **核心原理**：`GMROI ≈ 毛利率 (GP%) × 存貨周轉效率` —— 同時兼顧**「盈利能力」**與**「周轉速度」**，避免單憑營業額或單憑毛利率判斷而產生盲點。
        """
    )

    if GMROI_IMAGE_CONCEPT.exists():
        st_module.image(
            str(GMROI_IMAGE_CONCEPT),
            caption="圖 1：GMROI 核心概念、本報表計算準則與健康區間參考",
            width="stretch",
        )

    st_module.markdown("---")
    st_module.markdown(
        """
### 2️⃣ 實戰範例：4 款虛擬美妝 SKU 對比（不涉及真實 SKU 數據）
以下為模擬常見美妝零售結構設計的 **4 款虛擬產品**，說明為何「銷售額最高」或「毛利率看似不錯」亦未必代表資金回報高：
        """
    )

    if GMROI_IMAGE_EXAMPLES.exists():
        st_module.image(
            str(GMROI_IMAGE_EXAMPLES),
            caption="圖 2：4 款虛擬美妝 SKU（SKU-A 至 SKU-D）全線 GMROI 與店舖／倉庫結構對比",
            width="stretch",
        )

    examples_df = get_virtual_gmroi_examples_df()
    st_module.dataframe(
        examples_df,
        width="stretch",
        hide_index=True,
        column_config={
            "全線 GMROI": st_module.column_config.NumberColumn(format="%.2f"),
            "店舖 GMROI": st_module.column_config.NumberColumn(format="%.2f"),
        },
    )
    st_module.caption("⚠️ 以上 SKU-A 至 SKU-D 均為 100% 虛擬產品與教學示範數字，並不代表任何真實 SKU 或公司機密數據。")

    st_module.markdown("---")
    st_module.markdown(
        f"""
### 3️⃣ GMROI 對公司有何影響？如何套用至本系統？
GMROI 直接反映**存貨資金的獲利能力**，並對以下 4 大營運層面產生實質影響：
1. **現金流與資金效率**：同樣 HK$1,000,000 存貨預算，投於平均 GMROI `0.80` 的積壓品一年只賺回 `$80 萬` 毛利；投於 GMROI `3.50` 的健康主力一年可賺回 `$350 萬`（相差 **4.4 倍**）。
2. **找出倉庫隱性囤貨**：如一款貨品的「店舖 GMROI」正常但「全線 GMROI」偏低（例如虛擬 **SKU-C**：店舖 `1.98` vs 全線 `0.79`），即代表**倉庫囤貨過重**。若把 SKU-C 倉庫存貨減半（節省 `$75,000`），其全線 GMROI 即由 `0.79` 提升至 `1.13`。
3. **貨架空間與理想 SKU 總量**：清理低 GMROI 長尾品（如虛擬 **SKU-D**），能騰出有限的店舖陳列位與採購預算，執行「一進一出」引入高回報新品。
4. **品牌組合與 Private Label 策略**：自家品牌（PL）通常毛利率顯著較高，即使周轉速度屬中等，其全線 GMROI 依然遠勝薄利品（如虛擬 **SKU-A** 達 `7.00`），因此本系統提供 Private Label 優先對比與門檻保護。

📌 **與本頁面參數的連動**：您目前設定的「最低全線 GMROI（含倉庫）」門檻為 **`{min_gmroi:.2f}`**。單品即使進入銷售／毛利核心區，若全線 GMROI 低於門檻，系統仍會標示為「觀察優化」，提醒採購檢討倉庫水位、鋪貨店數或毛利結構。
        """
    )

    if GMROI_IMAGE_IMPACT.exists():
        st_module.image(
            str(GMROI_IMAGE_IMPACT),
            caption="圖 3：GMROI 決策四象限、四大營運影響與 HK$100 萬資金效率對比",
            width="stretch",
        )

    core_int = int(round(core_pct * 100))
    knee_int = int(round(knee_pct * 100))
    tail_int = max(1, 100 - knee_int)

    st_module.markdown("---")
    st_module.markdown(
        f"""
### 4️⃣ 四大核心參數說明與設定影響（目前設定連動）
您在上方調整的四個核心參數，會直接決定每個 `MCH2` 內如何劃分「核心保留／觀察優化／長尾精簡候選」以及最終的「建議理想 SKU 區間」：

- **🎯 核心線（Top %）**（目前：**`Top {core_int}%`**）：決定每個 `MCH2` 內貢獻前 `{core_int}%` 銷售額或毛利的主力商品範圍。調高會令理想 SKU 下限及上限變寬（保留較多）；調低則僅保留最頂尖主力。
- **📉 效率轉折點（Top %）**（目前：**`Top {knee_int}%`**，最後 **`{tail_int}%`** 為長尾）：當累計貢獻超過此轉折點後，曲線明顯趨平——往後增加大量 SKU 只帶來最後 `{tail_int}%` 業績。跌出此線的成熟 SKU 會列為「長尾精簡候選」；**調低轉折點（如 95% → 90%）會明顯加大精簡力度與釋放存貨資金**。
- **⚖️ 店均月銷門檻（件／店／月）**（目前：**`{min_monthly_qty_per_shop:.1f}` 件／店／月**）：衡量每間鋪貨店平均每月銷售流轉速度，用以審核過渡區（`觀察優化`）SKU 是否具穩定銷量而獲納入「建議理想上限」，並作為 Private Label 策略保護門檻（開啟 PL 保護時自動折讓）。
- **💰 最低全線 GMROI（含倉庫）**（目前：**`{min_gmroi:.2f}`**）：單品全線資金回報審核標準。即使 SKU 銷售額打入 `Top {core_int}%`，只要全線 GMROI 低於 `{min_gmroi:.2f}` 仍會被降格為「觀察優化」，提醒採購減倉或重議成本；調高此值可強制找出「高營業額但倉庫囤貨過重」的隱性積壓品。
        """
    )

    if GMROI_IMAGE_PARAMS.exists():
        st_module.image(
            str(GMROI_IMAGE_PARAMS),
            caption="圖 4：Pareto 累計貢獻曲線示意圖與四大核心參數調高／調低設定影響",
            width="stretch",
        )

    st_module.dataframe(
        get_params_guide_df(),
        width="stretch",
        hide_index=True,
    )
