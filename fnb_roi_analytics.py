# -*- coding: utf-8 -*-
"""
路徒 PLUS 行旅（站前館 & 主題館）2026/01–2026/11 早餐 & 下午茶收益與成本 ROI 分析專案模組
=======================================================================================
設計準則：
1. 獨立模組，不膨脹 app.py；同時支援區網即時刷新金旭與 Streamlit Cloud 快照零報錯載入。
2. 站前館與主題館嚴格分開標註並提供雙館合計。
3. 雙軌營收 100% 可回溯驗證：
   - 軌一（行政貴賓廳 & 共享辦公室專案）：不看是否到餐，依金旭 HTHP 人次認定 早餐 $250 + 下午茶 $250 / 人 / 晚。
   - 軌二（站前館獨立含早專案）：依 SiteMinder 平台含早差價 × 金旭 PMS 同日同房型同通路實收差價交叉比對。
4. 完整納入 The Peak (37F) 與 4FHH (餐廳4F) 採購成本，提供 The Peak 專屬 ROI、全餐飲含 4FHH 整合 ROI 與雙館分開攤提 ROI。
5. 一鍵匯出 9 分頁業主稽核版 Excel（含「00_導覽與口徑說明」與完整動態 SUM / ROI 公式）。
"""

import os
import io
import json
import datetime
import pandas as pd
import numpy as np
import plotly.graph_objects as go
import plotly.express as px
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

APP_DIR = os.path.dirname(os.path.abspath(__file__))
BACKUP_DIR = os.path.join(APP_DIR, "data", "pms_backup")
SUMMARY_JSON_PATH = os.path.join(BACKUP_DIR, "fnb_roi_2026_01_11.json")
ORDERS_CSV_PATH = os.path.join(BACKUP_DIR, "fnb_roi_orders_2026_01_11.csv")
PURCHASES_CSV_PATH = os.path.join(BACKUP_DIR, "fnb_roi_purchases_2026_01_11.csv")

TARGET_MONTHS = [f"2026-{m:02d}" for m in range(1, 12)]


@st.cache_data(ttl=600)
def load_fnb_roi_snapshot():
    """載入本地已對帳驗證之 2026/01–2026/11 快照檔（零延遲、雲端相容）。"""
    if not os.path.exists(SUMMARY_JSON_PATH) or not os.path.exists(ORDERS_CSV_PATH):
        return None, pd.DataFrame(), pd.DataFrame()
    with open(SUMMARY_JSON_PATH, "r", encoding="utf-8") as f:
        meta = json.load(f)
    df_ord = pd.read_csv(ORDERS_CSV_PATH, dtype={"rv01": str, "stay_date": str, "book_date": str, "ci_date": str, "co_date": str})
    df_pur = pd.read_csv(PURCHASES_CSV_PATH) if os.path.exists(PURCHASES_CSV_PATH) else pd.DataFrame()
    return meta, df_ord, df_pur


def compute_monthly_tables(
    meta: dict,
    df_ord: pd.DataFrame,
    lounge_bf_price: float = 250.0,
    lounge_at_price: float = 250.0,
    standalone_mode: str = "sm_rule",
    include_walkin_fnb: bool = False,
    k_af_weight: float = 0.6,
):
    """
    依選擇之參數即時重算 2026/01–2026/11：
    - df_station: 站前館逐月完整統計
    - df_theme:   主題館逐月完整統計
    - df_total:   雙館合計逐月統計與 ROI 總表
    - df_ord_calc: 附帶當下口徑計算金額之逐筆訂單明細
    """
    df = df_ord.copy()
    for col in ["bf_pax", "at_pax", "meal_rn", "ac_rooms", "room_rev",
                "bf_rev_sm_rule", "bf_rev_sm_400", "bf_rev_pms_cal", "bf_rev_pms_raw", "at_rev_rule"]:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0.0)

    # 依參數計算每筆房晚之「認定早餐營收」與「認定下午茶營收」
    is_lounge = df["track"] == "LOUNGE_PKG"
    is_standalone = df["track"] == "STANDALONE_BF"
    is_at_only = df["track"] == "AT_ONLY"

    mode_col_map = {
        "sm_rule": "bf_rev_sm_rule",
        "sm_400": "bf_rev_sm_400",
        "pms_cal": "bf_rev_pms_cal",
        "pms_raw": "bf_rev_pms_raw",
    }
    standalone_col = mode_col_map.get(standalone_mode, "bf_rev_sm_rule")

    df["calc_bf_lounge_rev"] = np.where(is_lounge, df["bf_pax"] * lounge_bf_price, 0.0)
    df["calc_bf_standalone_rev"] = np.where(is_standalone, df[standalone_col], 0.0)
    df["calc_bf_rev"] = df["calc_bf_lounge_rev"] + df["calc_bf_standalone_rev"]
    df["calc_at_rev"] = np.where(is_lounge | is_at_only, df["at_pax"] * lounge_at_price, 0.0)
    df["calc_total_fnb_rev"] = df["calc_bf_rev"] + df["calc_at_rev"]

    eis_all = meta.get("eis_monthly", {})
    htac_all = meta.get("htac_monthly", {})
    guests_all = meta.get("guests_monthly", {})
    costs_all = meta.get("monthly_costs", {})

    rows_st = []
    rows_th = []
    rows_tot = []

    for ym in TARGET_MONTHS:
        g_m = guests_all.get(ym, {})
        c_m = costs_all.get(ym, {})
        peak_cost = float(c_m.get("peak_cost", 0.0))
        hh_cost = float(c_m.get("hh_cost", 0.0))
        tot_cost = peak_cost + hh_cost

        # 雙館實際來客（用於 The Peak 加權成本攤提）
        b_st = int(g_m.get("st_bf_act", 0))
        b_th = int(g_m.get("th_bf_act", 0))
        a_st = int(g_m.get("st_af_act", 0))
        a_th = int(g_m.get("th_af_act", 0))
        hh_act = int(g_m.get("hh_act", 0))

        b_tot = b_st + b_th
        a_tot = a_st + a_th
        denom_k = b_tot + k_af_weight * a_tot
        if denom_k > 0:
            cb = peak_cost / denom_k
            ca = k_af_weight * cb
            peak_cost_st = cb * b_st + ca * a_st
            peak_cost_th = cb * b_th + ca * a_th
        else:
            cb, ca = 0.0, 0.0
            peak_cost_st = peak_cost * 0.5
            peak_cost_th = peak_cost * 0.5

        hh_cost_st = hh_cost * 0.5
        hh_cost_th = hh_cost * 0.5

        per_hotel_row = {}
        for h_name, bf_est, bf_act, af_est, af_act, pk_alloc, hh_alloc in [
            ("站前館", int(g_m.get("st_bf_est", 0)), b_st, int(g_m.get("st_af_est", 0)), a_st, peak_cost_st, hh_cost_st),
            ("主題館", int(g_m.get("th_bf_est", 0)), b_th, int(g_m.get("th_af_est", 0)), a_th, peak_cost_th, hh_cost_th),
        ]:
            sub = df[(df["hotel"] == h_name) & (df["ym"] == ym)]
            sub_bf = sub[sub["bf_pax"] > 0]
            sub_at = sub[sub["at_pax"] > 0]
            sub_lounge = sub[sub["track"] == "LOUNGE_PKG"]
            sub_std = sub[sub["track"] == "STANDALONE_BF"]

            bf_orders = int(sub_bf["rv01"].nunique())
            bf_rn = int(round(sub_bf["meal_rn"].sum()))
            bf_pax = int(round(sub_bf["bf_pax"].sum()))

            at_orders = int(sub_at["rv01"].nunique())
            at_rn = int(round(sub_at["meal_rn"].sum()))
            at_pax = int(round(sub_at["at_pax"].sum()))

            lounge_orders = int(sub_lounge["rv01"].nunique())
            lounge_rn = int(round(sub_lounge["meal_rn"].sum()))
            std_orders = int(sub_std["rv01"].nunique())
            std_rn = int(round(sub_std["meal_rn"].sum()))
            std_pax = int(round(sub_std["bf_pax"].sum()))

            bf_lounge_rev = round(float(sub["calc_bf_lounge_rev"].sum()), 0)
            bf_std_rev = round(float(sub["calc_bf_standalone_rev"].sum()), 0)
            bf_rev = bf_lounge_rev + bf_std_rev
            at_rev = round(float(sub["calc_at_rev"].sum()), 0)

            eis_h = eis_all.get(h_name, {}).get(ym, {})
            htac_h = htac_all.get(h_name, {}).get(ym, {})
            eis_room_rev = float(eis_h.get("room_rev", htac_h.get("total_room_rev", 0.0)))
            eis_total_rev = float(eis_h.get("total_rev", eis_room_rev))
            walkin_fnb = float(eis_h.get("walkin_fnb_rev", 0.0))

            meal_orders_room_rev = round(float(sub["room_rev"].sum()), 0)
            fnb_core_rev = bf_rev + at_rev
            fnb_total_rev = fnb_core_rev + (walkin_fnb if include_walkin_fnb else 0.0)

            alloc_tot_cost = round(pk_alloc + hh_alloc, 0)
            pk_alloc_r = round(pk_alloc, 0)
            hh_alloc_r = round(hh_alloc, 0)

            gross_profit_peak = fnb_total_rev - pk_alloc_r
            net_profit_all = fnb_total_rev - alloc_tot_cost

            row = {
                "月份": ym,
                "館別": h_name,
                # 1. 訂單數（筆 & 房晚）
                "含早餐訂單數(筆)": bf_orders,
                "含早餐房晚數(間夜)": bf_rn,
                "早餐預估人次(金旭)": bf_pax,
                "含下午茶訂單數(筆)": at_orders,
                "含下午茶房晚數(間夜)": at_rn,
                "下午茶預估人次(金旭)": at_pax,
                # 拆軌筆數/房晚
                "軌一_行政貴賓廳筆數": lounge_orders,
                "軌一_行政貴賓廳房晚": lounge_rn,
                "軌二_獨立含早筆數": std_orders,
                "軌二_獨立含早房晚": std_rn,
                "軌二_獨立含早人次": std_pax,
                # 2. 實際來客數（f&b_report）
                "早餐預估來客(現場表)": bf_est,
                "早餐實際來客數": bf_act,
                "早餐到餐率(%)": round(bf_act / bf_est * 100, 1) if bf_est > 0 else 0.0,
                "下午茶預估來客(現場表)": af_est,
                "下午茶實際來客數": af_act,
                "下午茶到餐率(%)": round(af_act / af_est * 100, 1) if af_est > 0 else 0.0,
                "ThePeak實際總來客": bf_act + af_act,
                # 3. 營收（雙軌透明）
                "軌一_行政廳早餐營收": bf_lounge_rev,
                "軌二_獨立含早差價營收": bf_std_rev,
                "早餐總營收": bf_rev,
                "下午茶總營收": at_rev,
                "現場加購餐飲費(EIS)": walkin_fnb,
                "餐飲認定總營收": fnb_total_rev,
                # 4. 全館營收與收益比效益
                "全館月房租費(EIS)": eis_room_rev,
                "全館月總營收(EIS)": eis_total_rev,
                "含餐訂單帶動總房租": meal_orders_room_rev,
                "早餐營收佔月總營收(%)": round(bf_rev / eis_total_rev * 100, 2) if eis_total_rev > 0 else 0.0,
                "下午茶營收佔月總營收(%)": round(at_rev / eis_total_rev * 100, 2) if eis_total_rev > 0 else 0.0,
                "餐飲總營收佔月總營收(%)": round(fnb_total_rev / eis_total_rev * 100, 2) if eis_total_rev > 0 else 0.0,
                "含餐訂單撬動客房營收佔比(%)": round(meal_orders_room_rev / eis_room_rev * 100, 2) if eis_room_rev > 0 else 0.0,
                # 5. 成本與 ROI（雙館分攤）
                "ThePeak攤提成本": pk_alloc_r,
                "4FHH攤提成本(50%)": hh_alloc_r,
                "餐飲總攤提成本": alloc_tot_cost,
                "ThePeak專屬毛利": gross_profit_peak,
                "ThePeak專屬ROI(%)": round(gross_profit_peak / pk_alloc_r * 100, 1) if pk_alloc_r > 0 else 0.0,
                "含4FHH整體淨利": net_profit_all,
                "含4FHH整體ROI(%)": round(net_profit_all / alloc_tot_cost * 100, 1) if alloc_tot_cost > 0 else 0.0,
            }
            per_hotel_row[h_name] = row

        rs = per_hotel_row["站前館"]
        rt = per_hotel_row["主題館"]
        rows_st.append(rs)
        rows_th.append(rt)

        # 雙館合計
        tot_bf_rev = rs["早餐總營收"] + rt["早餐總營收"]
        tot_at_rev = rs["下午茶總營收"] + rt["下午茶總營收"]
        tot_walkin = rs["現場加購餐飲費(EIS)"] + rt["現場加購餐飲費(EIS)"]
        tot_fnb_rev = rs["餐飲認定總營收"] + rt["餐飲認定總營收"]
        tot_eis_room = rs["全館月房租費(EIS)"] + rt["全館月房租費(EIS)"]
        tot_eis_rev = rs["全館月總營收(EIS)"] + rt["全館月總營收(EIS)"]
        tot_meal_room_rev = rs["含餐訂單帶動總房租"] + rt["含餐訂單帶動總房租"]
        tot_bf_est = rs["早餐預估來客(現場表)"] + rt["早餐預估來客(現場表)"]
        tot_af_est = rs["下午茶預估來客(現場表)"] + rt["下午茶預估來客(現場表)"]
        tot_bf_act = rs["早餐實際來客數"] + rt["早餐實際來客數"]
        tot_af_act = rs["下午茶實際來客數"] + rt["下午茶實際來客數"]
        tot_peak_guests = tot_bf_act + tot_af_act

        peak_profit = tot_fnb_rev - peak_cost
        all_profit = tot_fnb_rev - tot_cost

        rows_tot.append({
            "月份": ym,
            # 1. 訂單數（雙館加總）
            "站前_含早訂單(筆)": rs["含早餐訂單數(筆)"],
            "主題_含早訂單(筆)": rt["含早餐訂單數(筆)"],
            "合計_含早訂單(筆)": rs["含早餐訂單數(筆)"] + rt["含早餐訂單數(筆)"],
            "合計_含早房晚(間夜)": rs["含早餐房晚數(間夜)"] + rt["含早餐房晚數(間夜)"],
            "站前_含午茶訂單(筆)": rs["含下午茶訂單數(筆)"],
            "主題_含午茶訂單(筆)": rt["含下午茶訂單數(筆)"],
            "合計_含午茶訂單(筆)": rs["含下午茶訂單數(筆)"] + rt["含下午茶訂單數(筆)"],
            "合計_含午茶房晚(間夜)": rs["含下午茶房晚數(間夜)"] + rt["含下午茶房晚數(間夜)"],
            # 2. 實際來客數
            "站前_早餐實際來客": rs["早餐實際來客數"],
            "主題_早餐實際來客": rt["早餐實際來客數"],
            "合計_早餐實際來客": tot_bf_act,
            "早餐到餐率(%)": round(tot_bf_act / tot_bf_est * 100, 1) if tot_bf_est > 0 else 0.0,
            "站前_午茶實際來客": rs["下午茶實際來客數"],
            "主題_午茶實際來客": rt["下午茶實際來客數"],
            "合計_午茶實際來客": tot_af_act,
            "午茶到餐率(%)": round(tot_af_act / tot_af_est * 100, 1) if tot_af_est > 0 else 0.0,
            "4FHH實際來客": hh_act,
            # 3. 營收
            "站前_早餐營收": rs["早餐總營收"],
            "主題_早餐營收": rt["早餐總營收"],
            "合計_早餐營收": tot_bf_rev,
            "站前_午茶營收": rs["下午茶總營收"],
            "主題_午茶營收": rt["下午茶總營收"],
            "合計_午茶營收": tot_at_rev,
            "現場加購餐飲費(EIS)": tot_walkin,
            "雙館餐飲認定總營收": tot_fnb_rev,
            # 4. 收益比效益
            "雙館月房租費(EIS)": tot_eis_room,
            "雙館月總營收(EIS)": tot_eis_rev,
            "含餐訂單帶動總房租": tot_meal_room_rev,
            "早餐佔總營收(%)": round(tot_bf_rev / tot_eis_rev * 100, 2) if tot_eis_rev > 0 else 0.0,
            "午茶佔總營收(%)": round(tot_at_rev / tot_eis_rev * 100, 2) if tot_eis_rev > 0 else 0.0,
            "餐飲合計佔總營收(%)": round(tot_fnb_rev / tot_eis_rev * 100, 2) if tot_eis_rev > 0 else 0.0,
            "含餐撬動客房營收(%)": round(tot_meal_room_rev / tot_eis_room * 100, 2) if tot_eis_room > 0 else 0.0,
            # 5. 成本與 ROI（The Peak + 4FHH）
            "ThePeak採購成本": peak_cost,
            "4FHH採購成本": hh_cost,
            "全餐飲總採購成本": tot_cost,
            "ThePeak食材成本率(%)": round(peak_cost / tot_fnb_rev * 100, 1) if tot_fnb_rev > 0 else 0.0,
            "ThePeak專屬毛利": peak_profit,
            "ThePeak專屬ROI(%)": round(peak_profit / peak_cost * 100, 1) if peak_cost > 0 else 0.0,
            "含4FHH整體毛利": all_profit,
            "含4FHH整體成本率(%)": round(tot_cost / tot_fnb_rev * 100, 1) if tot_fnb_rev > 0 else 0.0,
            "含4FHH整體ROI(%)": round(all_profit / tot_cost * 100, 1) if tot_cost > 0 else 0.0,
            "單客平均食材成本(Peak)": round(peak_cost / tot_peak_guests, 1) if tot_peak_guests > 0 else 0.0,
            "成本資料來源": c_m.get("peak_src", ""),
        })

    return pd.DataFrame(rows_st), pd.DataFrame(rows_th), pd.DataFrame(rows_tot), df


def build_owner_excel_bytes(
    meta: dict,
    df_st: pd.DataFrame,
    df_th: pd.DataFrame,
    df_tot: pd.DataFrame,
    df_ord_calc: pd.DataFrame,
    df_pur: pd.DataFrame,
    params_desc: dict,
) -> bytes:
    """
    產出 9 分頁業主稽核級 Excel 工作簿（openpyxl，記憶體輸出）：
    - 00_導覽與口徑說明（業主閱讀指南 + 總結論 KPI）
    - 01_雙館月度總表與ROI（內建 Excel SUM / 比率 / ROI 動態公式）
    - 02_站前館月度統計（站前專屬，內建公式）
    - 03_主題館月度統計（主題專屬，內建公式）
    - 04_站前獨立含早SM對照（SiteMinder × PMS 交叉比對）
    - 05_站前館含餐訂單明細（逐筆 RV01 可稽核底稿）
    - 06_主題館含餐訂單明細（逐筆 RV01 可稽核底稿）
    - 07_每日實際來客明細（f&b_report 334天逐日核對）
    - 08_採購成本與異常稽核（The Peak + 4FHH 月度成本來源、前30大品項、11筆金旭漏掛提醒）
    """
    wb = Workbook()
    # 共用樣式
    font_title = Font(name="微軟正黑體", size=14, bold=True, color="FFFFFF")
    font_sub = Font(name="微軟正黑體", size=10, italic=True, color="E2E8F0")
    font_sec = Font(name="微軟正黑體", size=11, bold=True, color="1E293B")
    font_hdr = Font(name="微軟正黑體", size=10, bold=True, color="FFFFFF")
    font_body = Font(name="微軟正黑體", size=10, color="0F172A")
    font_bold = Font(name="微軟正黑體", size=10, bold=True, color="0F172A")
    font_tot = Font(name="微軟正黑體", size=10, bold=True, color="1E3A8A")
    font_note = Font(name="微軟正黑體", size=9, color="475569")

    fill_navy = PatternFill("solid", fgColor="0F172A")
    fill_hdr_blue = PatternFill("solid", fgColor="1E3A8A")
    fill_hdr_teal = PatternFill("solid", fgColor="0F766E")
    fill_hdr_amber = PatternFill("solid", fgColor="B45309")
    fill_hdr_purple = PatternFill("solid", fgColor="5B21B6")
    fill_hdr_slate = PatternFill("solid", fgColor="334155")
    fill_hdr_red = PatternFill("solid", fgColor="991B1B")
    fill_zebra = PatternFill("solid", fgColor="F8FAFC")
    fill_tot = PatternFill("solid", fgColor="DBEAFE")
    fill_warn = PatternFill("solid", fgColor="FEF3C7")
    fill_ok = PatternFill("solid", fgColor="DCFCE7")

    thin_side = Side(style="thin", color="CBD5E1")
    med_top = Side(style="medium", color="1E3A8A")
    border_cell = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    border_tot = Border(left=thin_side, right=thin_side, top=med_top, bottom=med_top)

    FMT_INT = "#,##0"
    FMT_MONEY = "$#,##0"
    FMT_PCT1 = "0.0%"
    FMT_PCT2 = "0.00%"

    def style_banner(ws, max_col, title_text, sub_text):
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
        c1 = ws.cell(1, 1, title_text)
        c1.font = font_title
        c1.fill = fill_navy
        c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        c2 = ws.cell(2, 1, sub_text)
        c2.font = font_sub
        c2.fill = fill_navy
        c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[1].height = 28
        ws.row_dimensions[2].height = 20

    def auto_width(ws, min_w=10, max_w=40):
        for col_cells in ws.columns:
            col_idx = col_cells[0].column
            max_len = 0
            for cell in col_cells[2:]:  # 跳過標題合併列
                val = cell.value
                if val is None or (isinstance(val, str) and val.startswith("=")):
                    continue
                s = str(val)
                # 中文字元估寬 2
                w = sum(2 if ord(ch) > 127 else 1 for ch in s)
                if w > max_len:
                    max_len = w
            ws.column_dimensions[get_column_letter(col_idx)].width = max(min_w, min(max_w, max_len + 3))

    # =========================================================================
    # Sheet 0: 00_導覽與口徑說明 (業主閱讀指南)
    # =========================================================================
    ws0 = wb.active
    ws0.title = "00_導覽與口徑說明"
    ws0.sheet_properties.tabColor = "1E3A8A"
    style_banner(
        ws0, 5,
        "路徒 PLUS 行旅（站前館 & 主題館）2026/01–2026/11 早餐 & 下午茶收益與 ROI 稽核報告",
        f"資料基準日：{meta.get('as_of', '')} ｜ 資料來源：雙館金旭 PMS (HT2000 唯讀) + SiteMinder 含早規則 + 金旭 EIS03 月結 + 現場 f&b_report + 官方採購總帳"
    )

    # 一、業主核心總結論 KPI 摘要（全部以公式直連 01_雙館月度總表與ROI，保證 100% 連動零誤差）
    ws0.cell(4, 1, "一、2026/01–2026/11 雙館核心經營結論（自動連動總表公式）").font = font_sec
    kpi_headers = ["核心經營指標", "站前館", "主題館", "雙館合計", "說明 / 決策意涵"]
    for j, h in enumerate(kpi_headers, 1):
        c = ws0.cell(5, j, h)
        c.font = font_hdr
        c.fill = fill_hdr_blue
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border_cell
    ws0.row_dimensions[5].height = 24

    # 預先對應各分頁合計列位置：11個月在第 5..15 列，合計列在第 16 列！
    tot_r = 16
    kpi_rows = [
        ("含早餐房晚數 (間夜)", f"='02_站前館月度統計'!C{tot_r}", f"='03_主題館月度統計'!C{tot_r}", f"='01_雙館月度總表與ROI'!E{tot_r}", "金旭有效訂單 (ACTV) 含早餐房晚總計", FMT_INT),
        ("含下午茶房晚數 (間夜)", f"='02_站前館月度統計'!F{tot_r}", f"='03_主題館月度統計'!F{tot_r}", f"='01_雙館月度總表與ROI'!I{tot_r}", "行政貴賓廳專案含下午茶房晚總計", FMT_INT),
        ("早餐實際來客數 (人次)", f"='02_站前館月度統計'!I{tot_r}", f"='03_主題館月度統計'!I{tot_r}", f"='01_雙館月度總表與ROI'!L{tot_r}", "現場 f&b_report 實際入場核銷總人次", FMT_INT),
        ("下午茶實際來客數 (人次)", f"='02_站前館月度統計'!L{tot_r}", f"='03_主題館月度統計'!L{tot_r}", f"='01_雙館月度總表與ROI'!P{tot_r}", "現場 f&b_report 37F The Peak 午茶實際人次", FMT_INT),
        ("早餐認定總營收 (NT$)", f"='02_站前館月度統計'!P{tot_r}", f"='03_主題館月度統計'!N{tot_r}", f"='01_雙館月度總表與ROI'!U{tot_r}", "軌一行政廳 + 軌二站前獨立含早差價合計", FMT_MONEY),
        ("下午茶認定總營收 (NT$)", f"='02_站前館月度統計'!Q{tot_r}", f"='03_主題館月度統計'!O{tot_r}", f"='01_雙館月度總表與ROI'!X{tot_r}", "軌一行政貴賓廳下午茶認定收入合計", FMT_MONEY),
        ("餐飲認定總營收 (NT$)", f"='02_站前館月度統計'!S{tot_r}", f"='03_主題館月度統計'!Q{tot_r}", f"='01_雙館月度總表與ROI'!Z{tot_r}", "早+午茶" + ("+現場加購EIS餐飲費" if params_desc.get("include_walkin") else "（不含現場零星加購）"), FMT_MONEY),
        ("全館月結總營收 EIS03 (NT$)", f"='02_站前館月度統計'!U{tot_r}", f"='03_主題館月度統計'!S{tot_r}", f"='01_雙館月度總表與ROI'!AB{tot_r}", "金旭官方 EIS03 1–11 月全館總收入", FMT_MONEY),
        ("餐飲收益佔全館總營收比 (%)", f"=B12/B13", f"=C12/C13", f"=D12/D13", "餐飲認定總營收 ÷ 全館總營收", FMT_PCT2),
        ("The Peak 37F 採購成本 (NT$)", f"='02_站前館月度統計'!Z{tot_r}", f"='03_主題館月度統計'!X{tot_r}", f"='01_雙館月度總表與ROI'!AH{tot_r}", "1-10月會計總帳 + 11月採購日報（雙館依來客加權攤提）", FMT_MONEY),
        ("4F HH 歡飲時刻採購成本 (NT$)", f"='02_站前館月度統計'!AA{tot_r}", f"='03_主題館月度統計'!Y{tot_r}", f"='01_雙館月度總表與ROI'!AI{tot_r}", "1-10月會計總帳 + 11月採購日報（雙館 50/50 均分）", FMT_MONEY),
        ("全餐飲合計採購成本 (NT$)", f"=B15+B16", f"=C15+C16", f"=D15+D16", "The Peak + 4FHH 全部食材耗材採購總支出", FMT_MONEY),
        ("The Peak 專屬毛利 (NT$)", f"=B12-B15", f"=C12-C15", f"=D12-D15", "餐飲認定總營收 − The Peak 採購成本", FMT_MONEY),
        ("The Peak 專屬 ROI (%)", f"=IF(B15>0,(B12-B15)/B15,0)", f"=IF(C15>0,(C12-C15)/C15,0)", f"=IF(D15>0,(D12-D15)/D15,0)", "(餐飲總營收 − Peak成本) ÷ Peak成本", FMT_PCT1),
        ("含 4FHH 整體淨利 (NT$)", f"=B12-B17", f"=C12-C17", f"=D12-D17", "餐飲認定總營收 − (Peak + 4FHH 總成本)", FMT_MONEY),
        ("含 4FHH 整體 ROI (%)", f"=IF(B17>0,(B12-B17)/B17,0)", f"=IF(C17>0,(C12-C17)/C17,0)", f"=IF(D17>0,(D12-D17)/D17,0)", "納入免費 4FHH 成本後之全餐飲真實投報率", FMT_PCT1),
    ]
    for idx, (lbl, f_st, f_th, f_tot, desc, num_fmt) in enumerate(kpi_rows, start=6):
        ws0.cell(idx, 1, lbl).font = font_bold if "總營收" in lbl or "ROI" in lbl or "毛利" in lbl or "淨利" in lbl else font_body
        for ci, val in [(2, f_st), (3, f_th), (4, f_tot)]:
            cc = ws0.cell(idx, ci, val)
            cc.font = font_tot if ci == 4 else font_body
            cc.number_format = num_fmt
            cc.alignment = Alignment(horizontal="right", vertical="center")
        ws0.cell(idx, 5, desc).font = font_note
        bg = fill_ok if "ROI" in lbl else (fill_zebra if idx % 2 == 1 else None)
        for ci in range(1, 6):
            ws0.cell(idx, ci).border = border_cell
            if bg:
                ws0.cell(idx, ci).fill = bg
        ws0.row_dimensions[idx].height = 20

    # 二、各分頁導覽表（讓業主一眼知道每一頁看什麼）
    nav_start = 24
    ws0.cell(nav_start, 1, "二、本 Excel 工作簿分頁導覽（業主閱讀指南）").font = font_sec
    for j, h in enumerate(["分頁順序", "分頁名稱", "頁籤顏色", "這頁代表什麼？", "適合閱讀對象 / 用途"], 1):
        c = ws0.cell(nav_start + 1, j, h)
        c.font = font_hdr
        c.fill = fill_hdr_teal
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border_cell
    ws0.row_dimensions[nav_start + 1].height = 24

    nav_items = [
        ("主封面", "00_導覽與口徑說明", "深藍色", "全期核心 KPI 結論、各分頁導覽地圖與計算口徑說明", "業主 / 總經理：1 分鐘掌握全貌"),
        ("核心總表", "01_雙館月度總表與ROI", "翠綠色", "2026/01–11 雙館合併之訂單數、來客數、營收、收益比、Peak+4FHH 成本與 ROI", "業主 / 經營會議簡報主表"),
        ("分館報表", "02_站前館月度統計", "靛藍色", "站前館獨立月表：拆分「軌一行政廳」與「軌二獨立含早」、對齊站前 EIS 營收與分攤 ROI", "站前館營運檢討與分館績效"),
        ("分館報表", "03_主題館月度統計", "琥珀色", "主題館獨立月表：行政貴賓廳訂單、來客、對齊主題館 EIS 營收與分攤 ROI", "主題館營運檢討與分館績效"),
        ("價差稽核", "04_站前獨立含早SM對照", "紫羅蘭", "站前館 7–11 月獨立含早訂單：按通路×房型與逐筆比對 SiteMinder 差價 vs 金旭實收差價", "業主 / 收益部核驗含早定價效益"),
        ("查帳底稿", "05_站前館含餐訂單明細", "鐵灰色", "站前館每一筆含早/午茶房晚之金旭原始單號 (RV01)、日期、房型、通路、人次與金額", "會計 / 稽核：100% 反查金旭原單"),
        ("查帳底稿", "06_主題館含餐訂單明細", "鐵灰色", "主題館每一筆含早/午茶房晚之金旭原始單號 (RV01)、日期、房型、通路、人次與金額", "會計 / 稽核：100% 反查金旭原單"),
        ("現場底稿", "07_每日實際來客明細", "金黃色", "2026/01/01–11/30 共 334 天，雙館每日早餐/下午茶預估 vs 實際來客數與 4FHH 來客", "餐飲主管 / 核對到餐率與備料"),
        ("成本底稿", "08_採購成本與異常稽核", "珊瑚紅", "The Peak & 4FHH 各月採購來源、前 30 大採購品項彙整、金旭 11 筆漏掛 HTHP 提醒", "採購 / 財務核帳與內控改善"),
    ]
    for i, row_vals in enumerate(nav_items, start=nav_start + 2):
        for j, v in enumerate(row_vals, 1):
            c = ws0.cell(i, j, v)
            c.font = font_bold if j == 2 else font_body
            c.border = border_cell
            if i % 2 == 1:
                c.fill = fill_zebra
            c.alignment = Alignment(horizontal="center" if j in (1, 3) else "left", vertical="center")
        ws0.row_dimensions[i].height = 21

    # 三、本份報表鎖定之計算口徑與防呆說明
    rule_start = nav_start + 2 + len(nav_items) + 1
    ws0.cell(rule_start, 1, "三、本次匯出採用之認定口徑與稽核聲明").font = font_sec
    rules_text = [
        f"1. 軌一（行政貴賓廳 & 共享辦公室方案）：凡金旭 HTHP 同時掛載 BF+AT 之有效訂單，不計實際到餐與否，按金旭人次認定 早餐 NT${params_desc['lounge_bf']:,.0f}/人/晚 + 下午茶 NT${params_desc['lounge_at']:,.0f}/人/晚（雙人房 = NT${(params_desc['lounge_bf']+params_desc['lounge_at'])*2:,.0f}/晚）。",
        f"2. 軌二（站前館獨立含早加價方案，7–9月家庭/三人房 + 10–11月全房型）：本次選用【{params_desc['standalone_label']}】，並於分頁 04 與 05 完整並列金旭同日同房型同通路不含早均價 (RO) 與 SiteMinder 標準差價供交叉驗算。",
        f"3. 訂單數口徑：月度表同時列出「當月含餐訂房單數（筆）」與「含餐房晚數（間夜）」；跨月入住單於各所屬月份皆計入該月筆數，11 個月全期不重複訂房單號數：站前館含早 {meta['unique_order_totals']['站前館']['bf_orders_unique']:,} 筆 / 含午茶 {meta['unique_order_totals']['站前館']['at_orders_unique']:,} 筆；主題館含早 {meta['unique_order_totals']['主題館']['bf_orders_unique']:,} 筆 / 含午茶 {meta['unique_order_totals']['主題館']['at_orders_unique']:,} 筆。",
        f"4. 採購成本來源：2026/01–2026/10 採用官方會計總帳（Google Sheets purchase_data）；2026/11 尚待會計關帳，暫以現場每日採購日報表（thepeak_daily_purchase_report & 4FHH_daily_purchase_report）計入。雙館攤提規則：The Peak 依實際來客數加權（午茶權重 k={params_desc['k_val']}），4FHH 採 50/50 均分。",
        f"5. 現場加購餐飲費（EIS 餐飲費）：{'本次已併入餐飲認定總營收' if params_desc.get('include_walkin') else '本次僅於總表獨立欄位呈現，未併入餐飲認定總營收（保持雙軌純粹性）'}。",
    ]
    for i, txt in enumerate(rules_text, start=rule_start + 1):
        ws0.merge_cells(start_row=i, start_column=1, end_row=i, end_column=5)
        c = ws0.cell(i, 1, txt)
        c.font = font_note
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws0.row_dimensions[i].height = 28

    ws0.column_dimensions["A"].width = 30
    ws0.column_dimensions["B"].width = 24
    ws0.column_dimensions["C"].width = 20
    ws0.column_dimensions["D"].width = 38
    ws0.column_dimensions["E"].width = 48

    # =========================================================================
    # Helper: 寫入月度表（附動態 Excel SUM 與百分比/ROI 公式）
    # =========================================================================
    def write_monthly_sheet(title, tab_color, banner_title, banner_sub, hdr_fill, cols_spec, df_src):
        """
        cols_spec: list of (header, df_key_or_None, fmt, tot_mode)
        tot_mode: 'sum', 'pct_formula', 'roi_formula', 'label', 'text'
        """
        ws = wb.create_sheet(title)
        ws.sheet_properties.tabColor = tab_color
        style_banner(ws, len(cols_spec), banner_title, banner_sub)

        hdr_row = 4
        for j, (h, _, _, _) in enumerate(cols_spec, 1):
            c = ws.cell(hdr_row, j, h)
            c.font = font_hdr
            c.fill = hdr_fill
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = border_cell
        ws.row_dimensions[hdr_row].height = 30

        start_r = 5
        for idx, (_, rdata) in enumerate(df_src.iterrows()):
            r_num = start_r + idx
            for j, (h, key, fmt, _) in enumerate(cols_spec, 1):
                val = rdata[key] if callable(key) is False else key(r_num)
                if isinstance(val, (float, np.floating)) and fmt in (FMT_PCT1, FMT_PCT2):
                    val = val / 100.0
                c = ws.cell(r_num, j, val)
                c.font = font_bold if j == 1 else font_body
                if fmt:
                    c.number_format = fmt
                c.alignment = Alignment(horizontal="center" if j == 1 or fmt is None else "right", vertical="center")
                c.border = border_cell
                if idx % 2 == 1:
                    c.fill = fill_zebra
            ws.row_dimensions[r_num].height = 20

        end_r = start_r + len(df_src) - 1
        t_row = end_r + 1
        for j, (h, key, fmt, tot_mode) in enumerate(cols_spec, 1):
            col_l = get_column_letter(j)
            if tot_mode == "label":
                val = "1-11月合計"
            elif tot_mode == "sum":
                val = f"=SUM({col_l}{start_r}:{col_l}{end_r})"
            elif callable(tot_mode):
                val = tot_mode(t_row, start_r, end_r)
            else:
                val = ""
            c = ws.cell(t_row, j, val)
            c.font = font_tot
            c.fill = fill_tot
            if fmt:
                c.number_format = fmt
            c.alignment = Alignment(horizontal="center" if j == 1 or fmt is None else "right", vertical="center")
            c.border = border_tot
        ws.row_dimensions[t_row].height = 24
        ws.freeze_panes = "B5"
        auto_width(ws, min_w=11, max_w=24)
        return ws

    # =========================================================================
    # Sheet 1: 01_雙館月度總表與ROI (42 欄結構精煉至 40 欄，A=月份 .. AN=來源)
    # 欄位索引對應（供 Sheet 0 精準參照！）：
    # A:月份 B:站前含早筆 C:主題含早筆 D:合計含早筆 E:合計含早房晚
    # F:站前午茶筆 G:主題午茶筆 H:合計午茶筆 I:合計午茶房晚
    # J:站前早客 K:主題早客 L:合計早客 M:早到餐率
    # N:站前午客 O:主題午客 P:合計午客 Q:午到餐率 R:4FHH來客
    # S:站前早收 T:主題早收 U:合計早收 V:站前午收 W:主題午收 X:合計午收 Y:現場加購 Z:餐飲認定總營收
    # AA:雙館房租費 AB:雙館總營收 AC:含餐訂單房租 AD:早佔總收 AE:午佔總收 AF:餐飲佔總收 AG:含餐撬動客房%
    # AH:Peak成本 AI:4FHH成本 AJ:總成本 AK:Peak成本率 AL:Peak毛利 AM:PeakROI AN:含4FHH淨利 AO:含4FHHROI AP:成本來源
    # =========================================================================
    tot_cols_spec = [
        ("月份", "月份", None, "label"),                                                           # A
        ("站前含早訂單(筆)", "站前_含早訂單(筆)", FMT_INT, "sum"),                                   # B
        ("主題含早訂單(筆)", "主題_含早訂單(筆)", FMT_INT, "sum"),                                   # C
        ("合計含早訂單(筆)", lambda r: f"=B{r}+C{r}", FMT_INT, "sum"),                               # D
        ("合計含早房晚(間夜)", "合計_含早房晚(間夜)", FMT_INT, "sum"),                                # E
        ("站前含午茶訂單(筆)", "站前_含午茶訂單(筆)", FMT_INT, "sum"),                                # F
        ("主題含午茶訂單(筆)", "主題_含午茶訂單(筆)", FMT_INT, "sum"),                                # G
        ("合計含午茶訂單(筆)", lambda r: f"=F{r}+G{r}", FMT_INT, "sum"),                             # H
        ("合計含午茶房晚(間夜)", "合計_含午茶房晚(間夜)", FMT_INT, "sum"),                            # I
        ("站前早餐實際來客", "站前_早餐實際來客", FMT_INT, "sum"),                                    # J
        ("主題早餐實際來客", "主題_早餐實際來客", FMT_INT, "sum"),                                    # K
        ("合計早餐實際來客", lambda r: f"=J{r}+K{r}", FMT_INT, "sum"),                                # L
        ("早餐到餐率(%)", "早餐到餐率(%)", FMT_PCT1, lambda tr, sr, er: f"=AVERAGE(M{sr}:M{er})"),     # M
        ("站前午茶實際來客", "站前_午茶實際來客", FMT_INT, "sum"),                                    # N
        ("主題午茶實際來客", "主題_午茶實際來客", FMT_INT, "sum"),                                    # O
        ("合計午茶實際來客", lambda r: f"=N{r}+O{r}", FMT_INT, "sum"),                                # P
        ("午茶到餐率(%)", "午茶到餐率(%)", FMT_PCT1, lambda tr, sr, er: f"=AVERAGE(Q{sr}:Q{er})"),     # Q
        ("4FHH實際來客", "4FHH實際來客", FMT_INT, "sum"),                                             # R
        ("站前早餐營收", "站前_早餐營收", FMT_MONEY, "sum"),                                          # S
        ("主題早餐營收", "主題_早餐營收", FMT_MONEY, "sum"),                                          # T
        ("合計早餐營收", lambda r: f"=S{r}+T{r}", FMT_MONEY, "sum"),                                  # U
        ("站前午茶營收", "站前_午茶營收", FMT_MONEY, "sum"),                                          # V
        ("主題午茶營收", "主題_午茶營收", FMT_MONEY, "sum"),                                          # W
        ("合計午茶營收", lambda r: f"=V{r}+W{r}", FMT_MONEY, "sum"),                                  # X
        ("現場加購餐飲費(EIS)", "現場加購餐飲費(EIS)", FMT_MONEY, "sum"),                             # Y
        ("雙館餐飲認定總營收", lambda r: f"=U{r}+X{r}" + (f"+Y{r}" if params_desc.get("include_walkin") else ""), FMT_MONEY, "sum"), # Z
        ("雙館月房租費(EIS)", "雙館月房租費(EIS)", FMT_MONEY, "sum"),                                 # AA
        ("雙館月總營收(EIS)", "雙館月總營收(EIS)", FMT_MONEY, "sum"),                                 # AB
        ("含餐訂單帶動總房租", "含餐訂單帶動總房租", FMT_MONEY, "sum"),                               # AC
        ("早餐佔月總營收(%)", lambda r: f"=IF(AB{r}>0,U{r}/AB{r},0)", FMT_PCT2, lambda tr, sr, er: f"=IF(AB{tr}>0,U{tr}/AB{tr},0)"),  # AD
        ("午茶佔月總營收(%)", lambda r: f"=IF(AB{r}>0,X{r}/AB{r},0)", FMT_PCT2, lambda tr, sr, er: f"=IF(AB{tr}>0,X{tr}/AB{tr},0)"),  # AE
        ("餐飲佔月總營收(%)", lambda r: f"=IF(AB{r}>0,Z{r}/AB{r},0)", FMT_PCT2, lambda tr, sr, er: f"=IF(AB{tr}>0,Z{tr}/AB{tr},0)"),  # AF
        ("含餐撬動客房營收(%)", lambda r: f"=IF(AA{r}>0,AC{r}/AA{r},0)", FMT_PCT2, lambda tr, sr, er: f"=IF(AA{tr}>0,AC{tr}/AA{tr},0)"), # AG
        ("ThePeak採購成本", "ThePeak採購成本", FMT_MONEY, "sum"),                                     # AH
        ("4FHH採購成本", "4FHH採購成本", FMT_MONEY, "sum"),                                           # AI
        ("全餐飲總採購成本", lambda r: f"=AH{r}+AI{r}", FMT_MONEY, "sum"),                            # AJ
        ("ThePeak食材成本率(%)", lambda r: f"=IF(Z{r}>0,AH{r}/Z{r},0)", FMT_PCT1, lambda tr, sr, er: f"=IF(Z{tr}>0,AH{tr}/Z{tr},0)"),  # AK
        ("ThePeak專屬毛利", lambda r: f"=Z{r}-AH{r}", FMT_MONEY, "sum"),                              # AL
        ("ThePeak專屬ROI(%)", lambda r: f"=IF(AH{r}>0,AL{r}/AH{r},0)", FMT_PCT1, lambda tr, sr, er: f"=IF(AH{tr}>0,AL{tr}/AH{tr},0)"), # AM
        ("含4FHH整體淨利", lambda r: f"=Z{r}-AJ{r}", FMT_MONEY, "sum"),                               # AN
        ("含4FHH整體ROI(%)", lambda r: f"=IF(AJ{r}>0,AN{r}/AJ{r},0)", FMT_PCT1, lambda tr, sr, er: f"=IF(AJ{tr}>0,AN{tr}/AJ{tr},0)"),  # AO
        ("成本資料來源", "成本資料來源", None, lambda tr, sr, er: "1-10月會計總帳 + 11月日報暫結"),     # AP
    ]
    write_monthly_sheet(
        "01_雙館月度總表與ROI", "0F766E",
        "2026/01–2026/11 雙館餐飲收益、收益比與 ROI 總表（站前館 + 主題館）",
        f"口徑：{params_desc['standalone_label']} ｜ 行政廳早${params_desc['lounge_bf']:.0f}/午${params_desc['lounge_at']:.0f} ｜ 所有合計與 ROI 皆為 Excel 動態公式",
        fill_hdr_teal, tot_cols_spec, df_tot
    )

    # =========================================================================
    # Sheet 2: 02_站前館月度統計
    # A:月份 B:含早筆 C:含早房晚 D:金旭早人次 E:含午茶筆 F:含午茶房晚 G:金旭午人次
    # H:早預估(現場) I:早實際來客 J:早到餐率 K:午預估(現場) L:午實際來客 M:午到餐率
    # N:軌一行政廳早收 O:軌二獨立含早收 P:早餐總營收 Q:下午茶總營收 R:現場加購 S:餐飲認定總營收
    # T:站前房租費 U:站前總營收 V:含餐訂單房租 W:早佔總收 X:餐飲佔總收 Y:含餐撬動%
    # Z:Peak攤提 AA:4FHH攤提 AB:總攤提 AC:Peak毛利 AD:PeakROI AE:含4FHH淨利 AF:含4FHHROI
    # =========================================================================
    st_cols_spec = [
        ("月份", "月份", None, "label"),                                                           # A
        ("含早餐訂單(筆)", "含早餐訂單數(筆)", FMT_INT, "sum"),                                      # B
        ("含早餐房晚(間夜)", "含早餐房晚數(間夜)", FMT_INT, "sum"),                                  # C
        ("金旭早餐人次", "早餐預估人次(金旭)", FMT_INT, "sum"),                                      # D
        ("含午茶訂單(筆)", "含下午茶訂單數(筆)", FMT_INT, "sum"),                                    # E
        ("含午茶房晚(間夜)", "含下午茶房晚數(間夜)", FMT_INT, "sum"),                                # F
        ("金旭午茶人次", "下午茶預估人次(金旭)", FMT_INT, "sum"),                                    # G
        ("早餐預估(現場表)", "早餐預估來客(現場表)", FMT_INT, "sum"),                                # H
        ("早餐實際來客數", "早餐實際來客數", FMT_INT, "sum"),                                        # I
        ("早餐到餐率(%)", lambda r: f"=IF(H{r}>0,I{r}/H{r},0)", FMT_PCT1, lambda tr, sr, er: f"=IF(H{tr}>0,I{tr}/H{tr},0)"),  # J
        ("午茶預估(現場表)", "下午茶預估來客(現場表)", FMT_INT, "sum"),                              # K
        ("午茶實際來客數", "下午茶實際來客數", FMT_INT, "sum"),                                      # L
        ("午茶到餐率(%)", lambda r: f"=IF(K{r}>0,L{r}/K{r},0)", FMT_PCT1, lambda tr, sr, er: f"=IF(K{tr}>0,L{tr}/K{tr},0)"),  # M
        ("軌一_行政廳早餐營收", "軌一_行政廳早餐營收", FMT_MONEY, "sum"),                            # N
        ("軌二_獨立含早差價", "軌二_獨立含早差價營收", FMT_MONEY, "sum"),                            # O
        ("站前早餐總營收", lambda r: f"=N{r}+O{r}", FMT_MONEY, "sum"),                               # P
        ("站前下午茶總營收", "下午茶總營收", FMT_MONEY, "sum"),                                      # Q
        ("現場加購餐飲費(EIS)", "現場加購餐飲費(EIS)", FMT_MONEY, "sum"),                            # R
        ("站前餐飲認定總營收", lambda r: f"=P{r}+Q{r}" + (f"+R{r}" if params_desc.get("include_walkin") else ""), FMT_MONEY, "sum"), # S
        ("站前月房租費(EIS)", "全館月房租費(EIS)", FMT_MONEY, "sum"),                                # T
        ("站前月總營收(EIS)", "全館月總營收(EIS)", FMT_MONEY, "sum"),                                # U
        ("含餐訂單帶動總房租", "含餐訂單帶動總房租", FMT_MONEY, "sum"),                              # V
        ("早餐佔站前總營收(%)", lambda r: f"=IF(U{r}>0,P{r}/U{r},0)", FMT_PCT2, lambda tr, sr, er: f"=IF(U{tr}>0,P{tr}/U{tr},0)"), # W
        ("餐飲佔站前總營收(%)", lambda r: f"=IF(U{r}>0,S{r}/U{r},0)", FMT_PCT2, lambda tr, sr, er: f"=IF(U{tr}>0,S{tr}/U{tr},0)"), # X
        ("含餐撬動客房營收(%)", lambda r: f"=IF(T{r}>0,V{r}/T{r},0)", FMT_PCT2, lambda tr, sr, er: f"=IF(T{tr}>0,V{tr}/T{tr},0)"), # Y
        ("站前Peak攤提成本", "ThePeak攤提成本", FMT_MONEY, "sum"),                                   # Z
        ("站前4FHH攤提(50%)", "4FHH攤提成本(50%)", FMT_MONEY, "sum"),                                # AA
        ("站前總攤提成本", lambda r: f"=Z{r}+AA{r}", FMT_MONEY, "sum"),                              # AB
        ("站前Peak毛利", lambda r: f"=S{r}-Z{r}", FMT_MONEY, "sum"),                                 # AC
        ("站前PeakROI(%)", lambda r: f"=IF(Z{r}>0,AC{r}/Z{r},0)", FMT_PCT1, lambda tr, sr, er: f"=IF(Z{tr}>0,AC{tr}/Z{tr},0)"),    # AD
        ("站前含4FHH淨利", lambda r: f"=S{r}-AB{r}", FMT_MONEY, "sum"),                              # AE
        ("站前含4FHHROI(%)", lambda r: f"=IF(AB{r}>0,AE{r}/AB{r},0)", FMT_PCT1, lambda tr, sr, er: f"=IF(AB{tr}>0,AE{tr}/AB{tr},0)"), # AF
    ]
    write_monthly_sheet(
        "02_站前館月度統計", "1E3A8A",
        "【站前館】2026/01–2026/11 早餐 & 下午茶月度收益、收益比與攤提 ROI",
        f"獨立呈現站前館數據：明確拆分「軌一：行政貴賓廳」與「軌二：獨立含早加價（7-9月家庭/三人房 + 10-11月全房型）」",
        fill_hdr_blue, st_cols_spec, df_st
    )

    # =========================================================================
    # Sheet 3: 03_主題館月度統計
    # A:月份 B:含早筆 C:含早房晚 D:金旭早人次 E:含午茶筆 F:含午茶房晚 G:金旭午人次
    # H:早預估 I:早實際來客 J:早到餐率 K:午預估 L:午實際來客 M:午到餐率
    # N:主題早餐總營收 O:主題午茶總營收 P:現場加購 Q:主題餐飲認定總營收
    # R:主題房租費 S:主題總營收 T:含餐訂單房租 U:早佔總收 V:餐飲佔總收 W:含餐撬動%
    # X:Peak攤提 Y:4FHH攤提 Z:總攤提 AA:Peak毛利 AB:PeakROI AC:含4FHH淨利 AD:含4FHHROI
    # =========================================================================
    th_cols_spec = [
        ("月份", "月份", None, "label"),                                                           # A
        ("含早餐訂單(筆)", "含早餐訂單數(筆)", FMT_INT, "sum"),                                      # B
        ("含早餐房晚(間夜)", "含早餐房晚數(間夜)", FMT_INT, "sum"),                                  # C
        ("金旭早餐人次", "早餐預估人次(金旭)", FMT_INT, "sum"),                                      # D
        ("含午茶訂單(筆)", "含下午茶訂單數(筆)", FMT_INT, "sum"),                                    # E
        ("含午茶房晚(間夜)", "含下午茶房晚數(間夜)", FMT_INT, "sum"),                                # F
        ("金旭午茶人次", "下午茶預估人次(金旭)", FMT_INT, "sum"),                                    # G
        ("早餐預估(現場表)", "早餐預估來客(現場表)", FMT_INT, "sum"),                                # H
        ("早餐實際來客數", "早餐實際來客數", FMT_INT, "sum"),                                        # I
        ("早餐到餐率(%)", lambda r: f"=IF(H{r}>0,I{r}/H{r},0)", FMT_PCT1, lambda tr, sr, er: f"=IF(H{tr}>0,I{tr}/H{tr},0)"),  # J
        ("午茶預估(現場表)", "下午茶預估來客(現場表)", FMT_INT, "sum"),                              # K
        ("午茶實際來客數", "下午茶實際來客數", FMT_INT, "sum"),                                      # L
        ("午茶到餐率(%)", lambda r: f"=IF(K{r}>0,L{r}/K{r},0)", FMT_PCT1, lambda tr, sr, er: f"=IF(K{tr}>0,L{tr}/K{tr},0)"),  # M
        ("主題早餐總營收", "早餐總營收", FMT_MONEY, "sum"),                                          # N
        ("主題下午茶總營收", "下午茶總營收", FMT_MONEY, "sum"),                                      # O
        ("現場加購餐飲費(EIS)", "現場加購餐飲費(EIS)", FMT_MONEY, "sum"),                            # P
        ("主題餐飲認定總營收", lambda r: f"=N{r}+O{r}" + (f"+P{r}" if params_desc.get("include_walkin") else ""), FMT_MONEY, "sum"), # Q
        ("主題月房租費(EIS)", "全館月房租費(EIS)", FMT_MONEY, "sum"),                                # R
        ("主題月總營收(EIS)", "全館月總營收(EIS)", FMT_MONEY, "sum"),                                # S
        ("含餐訂單帶動總房租", "含餐訂單帶動總房租", FMT_MONEY, "sum"),                              # T
        ("早餐佔主題總營收(%)", lambda r: f"=IF(S{r}>0,N{r}/S{r},0)", FMT_PCT2, lambda tr, sr, er: f"=IF(S{tr}>0,N{tr}/S{tr},0)"), # U
        ("餐飲佔主題總營收(%)", lambda r: f"=IF(S{r}>0,Q{r}/S{r},0)", FMT_PCT2, lambda tr, sr, er: f"=IF(S{tr}>0,Q{tr}/S{tr},0)"), # V
        ("含餐撬動客房營收(%)", lambda r: f"=IF(R{r}>0,T{r}/R{r},0)", FMT_PCT2, lambda tr, sr, er: f"=IF(R{tr}>0,T{tr}/R{tr},0)"), # W
        ("主題Peak攤提成本", "ThePeak攤提成本", FMT_MONEY, "sum"),                                   # X
        ("主題4FHH攤提(50%)", "4FHH攤提成本(50%)", FMT_MONEY, "sum"),                                # Y
        ("主題總攤提成本", lambda r: f"=X{r}+Y{r}", FMT_MONEY, "sum"),                               # Z
        ("主題Peak毛利", lambda r: f"=Q{r}-X{r}", FMT_MONEY, "sum"),                                 # AA
        ("主題PeakROI(%)", lambda r: f"=IF(X{r}>0,AA{r}/X{r},0)", FMT_PCT1, lambda tr, sr, er: f"=IF(X{tr}>0,AA{tr}/X{tr},0)"),    # AB
        ("主題含4FHH淨利", lambda r: f"=Q{r}-Z{r}", FMT_MONEY, "sum"),                               # AC
        ("主題含4FHHROI(%)", lambda r: f"=IF(Z{r}>0,AC{r}/Z{r},0)", FMT_PCT1, lambda tr, sr, er: f"=IF(Z{tr}>0,AC{tr}/Z{tr},0)"),  # AD
    ]
    write_monthly_sheet(
        "03_主題館月度統計", "B45309",
        "【主題館】2026/01–2026/11 早餐 & 下午茶月度收益、收益比與攤提 ROI",
        "獨立呈現主題館數據：主體為行政貴賓廳專案（IDT / IE 為主），對齊主題館 EIS03 月總營收與雙館攤提成本",
        fill_hdr_amber, th_cols_spec, df_th
    )

    # =========================================================================
    # Sheet 4: 04_站前獨立含早SM對照 (SiteMinder × PMS 交叉比對)
    # =========================================================================
    ws4 = wb.create_sheet("04_站前獨立含早SM對照")
    ws4.sheet_properties.tabColor = "5B21B6"
    df_std = df_ord_calc[(df_ord_calc["hotel"] == "站前館") & (df_ord_calc["track"] == "STANDALONE_BF")].copy()
    style_banner(
        ws4, 15,
        "【站前館獨立含早方案】SiteMinder 平台差價 × 金旭 PMS 同日同房型實收差價交叉比對",
        f"共 {df_std['rv01'].nunique() if not df_std.empty else 0} 筆獨立含早訂單 / {int(df_std['meal_rn'].sum()) if not df_std.empty else 0} 房晚（涵蓋 7-9 月家庭/三人房與 10-11 月全房型上線）"
    )
    if not df_std.empty:
        # 區塊 A：按「通路 × 毛淨口徑 × 原始房型」彙總對照
        ws4.cell(4, 1, "一、按「銷售平台 × 計價口徑 × 原始房型」交叉比對彙總").font = font_sec
        agg_hdrs = [
            "銷售平台(通路)", "金旭房價口徑", "原始房型", "訂單筆數", "含早房晚", "早餐總人次",
            "含早平均房價", "同日不含早均價(RO)", "PMS實收平均差價/晚", "PMS實收中位數/人",
            "SiteMinder標準差價合計", "PMS校準差價合計", "本次採用認定早餐營收"
        ]
        for j, h in enumerate(agg_hdrs, 1):
            c = ws4.cell(5, j, h)
            c.font = font_hdr
            c.fill = fill_hdr_purple
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = border_cell
        ws4.row_dimensions[5].height = 28

        df_std["ro_num"] = pd.to_numeric(df_std["ro_benchmark_adr"], errors="coerce")
        df_std["raw_diff_num"] = pd.to_numeric(df_std["pms_raw_diff"], errors="coerce")
        df_std["raw_per_pax"] = np.where(df_std["bf_pax"] > 0, df_std["raw_diff_num"] / df_std["bf_pax"], np.nan)

        r_cur = 6
        for (ch, basis, rt), g in df_std.groupby(["ch_group", "rate_basis", "orig_rt"]):
            basis_zh = {"gross_pay_at_hotel": "OTA到付(毛價)", "net_prepaid": "OTA預付(淨價)", "direct": "官網直訂", "corporate": "企業/票券"}.get(basis, basis)
            vals = [
                ch, basis_zh, rt,
                int(g["rv01"].nunique()),
                int(round(g["meal_rn"].sum())),
                int(round(g["bf_pax"].sum())),
                round(float(g["bf_adr_unit"].mean()), 0),
                round(float(g["ro_num"].mean()), 0) if g["ro_num"].notna().any() else None,
                round(float(g["raw_diff_num"].mean()), 0) if g["raw_diff_num"].notna().any() else None,
                round(float(g["raw_per_pax"].median()), 0) if g["raw_per_pax"].notna().any() else None,
                round(float(g["bf_rev_sm_rule"].sum()), 0),
                round(float(g["bf_rev_pms_cal"].sum()), 0),
                round(float(g["calc_bf_standalone_rev"].sum()), 0),
            ]
            for j, v in enumerate(vals, 1):
                c = ws4.cell(r_cur, j, v)
                c.font = font_body
                c.border = border_cell
                if j in (4, 5, 6):
                    c.number_format = FMT_INT
                elif j >= 7:
                    c.number_format = FMT_MONEY
                if r_cur % 2 == 1:
                    c.fill = fill_zebra
            r_cur += 1

        # 彙總合計列
        ws4.cell(r_cur, 1, "站前獨立含早合計").font = font_tot
        for j in (4, 5, 6, 11, 12, 13):
            cl = get_column_letter(j)
            c = ws4.cell(r_cur, j, f"=SUM({cl}6:{cl}{r_cur-1})")
            c.font = font_tot
            c.number_format = FMT_INT if j <= 6 else FMT_MONEY
        for j in range(1, 14):
            ws4.cell(r_cur, j).fill = fill_tot
            ws4.cell(r_cur, j).border = border_tot

        # 區塊 B：逐筆獨立含早房晚明細
        det_start = r_cur + 2
        ws4.cell(det_start, 1, "二、站前館獨立含早逐筆房晚交叉比對明細（每筆皆可對應金旭單號 RV01 驗算）").font = font_sec
        det_hdrs = [
            "月份", "入住日", "金旭單號(RV01)", "下訂日", "原始房型", "通路平台", "毛淨口徑",
            "房晚", "早餐人次", "含早房租/晚", "同日不含早均價(RO)", "RO配對等級",
            "PMS原始差額", "SiteMinder標準差價", "本次認定早餐營收"
        ]
        for j, h in enumerate(det_hdrs, 1):
            c = ws4.cell(det_start + 1, j, h)
            c.font = font_hdr
            c.fill = fill_hdr_slate
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = border_cell
        ws4.row_dimensions[det_start + 1].height = 26

        dr = det_start + 2
        for _, r in df_std.iterrows():
            row_vals = [
                r["ym"], r["stay_date"], str(r["rv01"]), r["book_date"], r["orig_rt"], r["ch_group"], r["rate_basis"],
                int(r["meal_rn"]), int(r["bf_pax"]), float(r["bf_adr_unit"]),
                float(r["ro_num"]) if pd.notna(r["ro_num"]) else None,
                r["match_level"],
                float(r["raw_diff_num"]) if pd.notna(r["raw_diff_num"]) else None,
                float(r["bf_rev_sm_rule"]), float(r["calc_bf_standalone_rev"]),
            ]
            for j, v in enumerate(row_vals, 1):
                c = ws4.cell(dr, j, v)
                c.font = font_body
                c.border = border_cell
                if j in (8, 9):
                    c.number_format = FMT_INT
                elif j in (10, 11, 13, 14, 15):
                    c.number_format = FMT_MONEY
            dr += 1
        ws4.freeze_panes = "A6"
        auto_width(ws4, min_w=10, max_w=26)

    # =========================================================================
    # Sheet 5 & 6: 雙館含餐訂單明細（100% 金旭 RV01 可稽核底稿）
    # =========================================================================
    def write_order_detail_sheet(sheet_name, hotel_name):
        ws = wb.create_sheet(sheet_name)
        ws.sheet_properties.tabColor = "475569"
        sub = df_ord_calc[df_ord_calc["hotel"] == hotel_name].copy()
        style_banner(
            ws, 17,
            f"【{hotel_name}】2026/01–2026/11 含早餐 & 含下午茶逐筆訂單稽核底稿（金旭 HT2000 原單）",
            f"共 {len(sub):,} 筆房晚明細 / {sub['rv01'].nunique() if not sub.empty else 0:,} 張不重複訂房單號 ｜ 欄位加總與月度統計表 100% 吻合"
        )
        hdrs = [
            "月份", "入住日", "金旭單號(RV01)", "入住(CI)", "退房(CO)", "狀態", "旅客姓名",
            "原始房型", "實際房型", "金旭專案(AC11)", "通路平台", "方案軌別",
            "含餐房晚", "早餐人次", "午茶人次", "當晚總房租", "認定早餐營收", "認定午茶營收"
        ]
        # 補banner寬度到 18 欄
        ws.unmerge_cells("A1:Q1")
        ws.unmerge_cells("A2:Q2")
        ws.merge_cells("A1:R1")
        ws.merge_cells("A2:R2")

        for j, h in enumerate(hdrs, 1):
            c = ws.cell(4, j, h)
            c.font = font_hdr
            c.fill = fill_hdr_slate
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = border_cell
        ws.row_dimensions[4].height = 24

        r_num = 5
        for rec in sub.itertuples(index=False):
            vals = [
                rec.ym, rec.stay_date, str(rec.rv01), rec.ci_date, rec.co_date, rec.rv_status, rec.guest_name,
                rec.orig_rt, rec.cur_rt, rec.ac11, rec.ch_group, rec.track_label,
                int(rec.meal_rn), int(rec.bf_pax), int(rec.at_pax), float(rec.room_rev),
                float(rec.calc_bf_rev), float(rec.calc_at_rev)
            ]
            for j, v in enumerate(vals, 1):
                c = ws.cell(r_num, j, v)
                c.font = font_body
                if j in (13, 14, 15):
                    c.number_format = FMT_INT
                elif j in (16, 17, 18):
                    c.number_format = FMT_MONEY
            r_num += 1

        # 底部合計公式列（便於會計直接對照月表！）
        ws.cell(r_num, 1, f"{hotel_name} 明細合計").font = font_tot
        for j in (13, 14, 15, 16, 17, 18):
            cl = get_column_letter(j)
            c = ws.cell(r_num, j, f"=SUM({cl}5:{cl}{r_num-1})" if r_num > 5 else 0)
            c.font = font_tot
            c.number_format = FMT_INT if j <= 15 else FMT_MONEY
        for j in range(1, 19):
            ws.cell(r_num, j).fill = fill_tot
            ws.cell(r_num, j).border = border_tot
        ws.freeze_panes = "D5"
        ws.auto_filter.ref = f"A4:R{max(4, r_num-1)}"
        widths = [10, 12, 13, 12, 12, 7, 18, 10, 10, 26, 16, 24, 10, 10, 10, 13, 14, 14]
        for idx_w, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(idx_w)].width = w

    write_order_detail_sheet("05_站前館含餐訂單明細", "站前館")
    write_order_detail_sheet("06_主題館含餐訂單明細", "主題館")

    # =========================================================================
    # Sheet 7: 07_每日實際來客明細 (f&b_report 334 天)
    # =========================================================================
    ws7 = wb.create_sheet("07_每日實際來客明細")
    ws7.sheet_properties.tabColor = "CA8A04"
    dg_list = meta.get("daily_guests", [])
    style_banner(
        ws7, 13,
        "2026/01/01–2026/11/30 現場每日實際來客數核對底稿（Google Sheets f&b_report）",
        f"共 {len(dg_list)} 天完整紀錄（雙館早餐、雙館下午茶預估 vs 實際來客與 4F Happy Hour 實際來客）"
    )
    g_hdrs = [
        "日期", "月份", "站前早預估", "站前早實際", "主題早預估", "主題早實際", "合計早實際",
        "站前午預估", "站前午實際", "主題午預估", "主題午實際", "合計午實際", "4FHH實際來客"
    ]
    for j, h in enumerate(g_hdrs, 1):
        c = ws7.cell(4, j, h)
        c.font = font_hdr
        c.fill = fill_hdr_amber
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border_cell
    ws7.row_dimensions[4].height = 24

    r7 = 5
    for d in dg_list:
        vals = [
            d["date"], d["ym"],
            d["st_bf_est"], d["st_bf_act"], d["th_bf_est"], d["th_bf_act"], f"=D{r7}+F{r7}",
            d["st_af_est"], d["st_af_act"], d["th_af_est"], d["th_af_act"], f"=I{r7}+K{r7}",
            d["hh_act"]
        ]
        for j, v in enumerate(vals, 1):
            c = ws7.cell(r7, j, v)
            c.font = font_body
            if j >= 3:
                c.number_format = FMT_INT
        r7 += 1

    ws7.cell(r7, 1, "全期合計").font = font_tot
    for j in range(3, 14):
        cl = get_column_letter(j)
        c = ws7.cell(r7, j, f"=SUM({cl}5:{cl}{r7-1})")
        c.font = font_tot
        c.number_format = FMT_INT
    for j in range(1, 14):
        ws7.cell(r7, j).fill = fill_tot
        ws7.cell(r7, j).border = border_tot
    ws7.freeze_panes = "C5"
    auto_width(ws7, min_w=11, max_w=16)

    # =========================================================================
    # Sheet 8: 08_採購成本與異常稽核 (The Peak & 4FHH 成本 + Top 品項 + 11 筆漏掛單)
    # =========================================================================
    ws8 = wb.create_sheet("08_採購成本與異常稽核")
    ws8.sheet_properties.tabColor = "991B1B"
    style_banner(
        ws8, 9,
        "2026/01–2026/11 餐飲採購成本明細（The Peak + 4FHH）與金旭內控稽核提醒",
        "1-10 月採購金額取自會計官方總帳 (purchase_data)，11 月取自現場每日採購日報表暫結；另列 11 筆金旭漏掛 HTHP 提醒單"
    )
    ws8.cell(4, 1, "一、2026/01–2026/11 每月採購成本彙總與資料來源").font = font_sec
    c_hdrs = ["月份", "The Peak (37F) 成本", "The Peak 單據筆數", "4FHH (餐廳4F) 成本", "4FHH 單據筆數", "合計餐飲採購成本", "資料來源"]
    for j, h in enumerate(c_hdrs, 1):
        c = ws8.cell(5, j, h)
        c.font = font_hdr
        c.fill = fill_hdr_red
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border_cell

    r8 = 6
    mc = meta.get("monthly_costs", {})
    for ym in TARGET_MONTHS:
        cm = mc.get(ym, {})
        vals = [ym, cm.get("peak_cost", 0), cm.get("peak_rows", 0), cm.get("hh_cost", 0), cm.get("hh_rows", 0), f"=B{r8}+D{r8}", cm.get("peak_src", "")]
        for j, v in enumerate(vals, 1):
            c = ws8.cell(r8, j, v)
            c.font = font_body
            c.border = border_cell
            if j in (2, 4, 6):
                c.number_format = FMT_MONEY
            elif j in (3, 5):
                c.number_format = FMT_INT
        r8 += 1
    ws8.cell(r8, 1, "1-11月採購合計").font = font_tot
    for j in (2, 3, 4, 5, 6):
        cl = get_column_letter(j)
        c = ws8.cell(r8, j, f"=SUM({cl}6:{cl}{r8-1})")
        c.font = font_tot
        c.number_format = FMT_MONEY if j in (2, 4, 6) else FMT_INT
    for j in range(1, 8):
        ws8.cell(r8, j).fill = fill_tot
        ws8.cell(r8, j).border = border_tot

    # 區塊二：前 30 大採購品項彙整（分 The Peak 與 4FHH）
    r8 += 2
    ws8.cell(r8, 1, "二、2026/01–2026/11 前 30 大餐飲採購品項支出排行（The Peak & 4FHH）").font = font_sec
    r8 += 1
    p_hdrs = ["部門單位", "品項名稱", "主要供應商", "採購次數", "合計採購金額(NT$)", "佔該單位總支出(%)"]
    for j, h in enumerate(p_hdrs, 1):
        c = ws8.cell(r8, j, h)
        c.font = font_hdr
        c.fill = fill_hdr_slate
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border_cell
    r8 += 1
    if df_pur is not None and not df_pur.empty:
        df_p2 = df_pur.copy()
        df_p2["amount"] = pd.to_numeric(df_p2["amount"], errors="coerce").fillna(0.0)
        unit_totals = df_p2.groupby("unit")["amount"].sum().to_dict()
        top_items = (
            df_p2.groupby(["unit", "item_name"], as_index=False)
            .agg(supplier=("supplier", lambda s: s.replace("", np.nan).dropna().mode().iloc[0] if not s.replace("", np.nan).dropna().empty else "—"),
                 cnt=("amount", "count"),
                 amt=("amount", "sum"))
            .sort_values("amt", ascending=False)
            .head(30)
        )
        for it in top_items.itertuples(index=False):
            utot = unit_totals.get(it.unit, 1.0)
            vals = ["The Peak 37F" if it.unit == "THE_PEAK" else "4F HH", it.item_name, it.supplier, int(it.cnt), round(float(it.amt), 0), float(it.amt) / utot if utot > 0 else 0.0]
            for j, v in enumerate(vals, 1):
                c = ws8.cell(r8, j, v)
                c.font = font_body
                c.border = border_cell
                if j == 4:
                    c.number_format = FMT_INT
                elif j == 5:
                    c.number_format = FMT_MONEY
                elif j == 6:
                    c.number_format = FMT_PCT1
            r8 += 1

    # 區塊三：金旭內控稽核提醒（專案寫含行政貴賓廳但 HTHP 未掛載 BF/AT 之 11 筆訂單）
    r8 += 2
    alerts = meta.get("missing_hthp_alerts", [])
    ws8.cell(r8, 1, f"三、金旭內控紅隊提醒：專案寫「含行政貴賓廳」但 HTHP 未掛載 BF/AT 之異常訂單（共 {len(alerts)} 筆，未計入主表）").font = font_sec
    r8 += 1
    a_hdrs = ["館別", "金旭單號(RV01)", "入住日", "退房日", "房型", "專案名稱(AC11)", "房晚", "房租金額", "旅客姓名"]
    for j, h in enumerate(a_hdrs, 1):
        c = ws8.cell(r8, j, h)
        c.font = font_hdr
        c.fill = fill_hdr_amber
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border_cell
    r8 += 1
    for al in alerts:
        vals = [al["hotel"], str(al["rv01"]), al["ci_date"], al["co_date"], al["rt"], al["ac11"], int(al["rn"]), float(al["room_rev"]), al["guest_name"]]
        for j, v in enumerate(vals, 1):
            c = ws8.cell(r8, j, v)
            c.font = font_body
            c.fill = fill_warn
            c.border = border_cell
            if j == 7:
                c.number_format = FMT_INT
            elif j == 8:
                c.number_format = FMT_MONEY
        r8 += 1
    auto_width(ws8, min_w=12, max_w=34)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _kpi_card_html(title, value, sub_html, accent_color):
    return f"""
    <div style="background:#ffffff; border-radius:12px; padding:16px 18px;
                border-top:4px solid {accent_color}; box-shadow:0 2px 8px rgba(15,23,42,0.08);
                border-left:1px solid #e2e8f0; border-right:1px solid #e2e8f0; border-bottom:1px solid #e2e8f0;
                height:100%;">
        <div style="font-size:13px; color:#64748b; font-weight:600; margin-bottom:6px;">{title}</div>
        <div style="font-size:24px; color:#0f172a; font-weight:800; line-height:1.2; margin-bottom:8px;">{value}</div>
        <div style="font-size:12px; color:#475569; line-height:1.5;">{sub_html}</div>
    </div>
    """


def render_fnb_roi_analytics():
    """主入口：渲染 2026/01–2026/11 雙館早餐 & 下午茶收益與 ROI 分析專案頁面。"""
    meta, df_ord, df_pur = load_fnb_roi_snapshot()

    # 頂部 Hero Banner
    as_of_str = meta.get("as_of", "尚未建立快照") if meta else "尚未建立快照"
    st.markdown(f"""
    <div style="background:linear-gradient(135deg, #1e293b 0%, #0f172a 100%);
                border-left:6px solid #f59e0b; border-radius:12px; padding:20px 24px;
                margin-bottom:16px; color:#f8fafc;">
        <div style="font-size:22px; font-weight:800; letter-spacing:0.3px;">
            🥐 專案：2026/01–2026/11 雙館早餐 & 下午茶收益與 ROI 稽核分析
        </div>
        <div style="font-size:13px; color:#cbd5e1; margin-top:6px;">
            <b>站前館 × 主題館 雙館獨立分列＋合計</b> ｜ 100% 金旭 PMS (HT2000) 原單可驗證 ｜ SiteMinder 獨立含早差價交叉比對 ｜ 整合 The Peak (37F) + 4FHH 成本 ROI ｜ 快照時間：{as_of_str}
        </div>
    </div>
    """, unsafe_allow_html=True)

    if meta is None or df_ord.empty:
        st.error("⚠️ 尚未找到 `data/pms_backup/fnb_roi_2026_01_11.json` 驗證快照。")
        if st.button("🔄 立即從金旭 PMS 與 Google Sheets 建立快照（區網專用）", type="primary"):
            with st.spinner("正在唯讀抽取雙館金旭與 Google Sheets 數據..."):
                try:
                    import fnb_roi_extractor
                    fnb_roi_extractor.run_fnb_roi_extraction(save_files=True)
                    load_fnb_roi_snapshot.clear()
                    st.success("✅ 快照建立完成！正在重新載入...")
                    st.rerun()
                except Exception as e:
                    st.error(f"抽取失敗（請確認位於飯店區網環境）：{e}")
        return

    # 全域參數與稽核口徑控制台
    with st.expander("⚙️ 稽核口徑與模擬參數設定（所有圖表、表格與 Excel 匯出即時連動）", expanded=False):
        c_p1, c_p2, c_p3 = st.columns([1.3, 1.8, 1.1])
        with c_p1:
            st.markdown("**軌一：行政貴賓廳專案認定單價**")
            lounge_bf = st.number_input("早餐認定單價 (NT$/人/晚)", min_value=0, max_value=1000, value=250, step=10, key="fnb_roi_lbf")
            lounge_at = st.number_input("下午茶認定單價 (NT$/人/晚)", min_value=0, max_value=1000, value=250, step=10, key="fnb_roi_lat")
            st.caption(f"💡 雙人房每晚認定：早餐 ${lounge_bf*2:,} + 午茶 ${lounge_at*2:,} = **${(lounge_bf+lounge_at)*2:,}/晚**")
        with c_p2:
            st.markdown("**軌二：站前館獨立「含早訂單」差價計算口徑**")
            mode_options = {
                "sm_rule": "SiteMinder 平台差價規則（到付$444.44 / 官網$400 / 預付淨$377.78）★推薦",
                "sm_400": "SiteMinder 統一 9 折淨加價（全通路每人 NT$400）",
                "pms_cal": "金旭 PMS 同日同房型實收差價（浮動房價異常值以 SM 防呆校準）",
                "pms_raw": "金旭 PMS 同日同房型原始實收差額（含浮動房價溢價，僅供內參）",
            }
            standalone_mode = st.selectbox(
                "選擇軌二含早差價口徑",
                options=list(mode_options.keys()),
                format_func=lambda k: mode_options[k],
                index=0,
                key="fnb_roi_sm_mode",
            )
            include_walkin = st.checkbox(
                "將金旭 EIS 現場加購「餐飲費」併入餐飲認定總營收（雙館 1-11月合計 $100,010）",
                value=False,
                key="fnb_roi_walkin",
            )
        with c_p3:
            st.markdown("**成本攤提與快照更新**")
            k_val = st.slider("午茶相對早餐單客成本權重 (k)", min_value=0.2, max_value=1.0, value=0.6, step=0.05, key="fnb_roi_k",
                              help="與「雙館餐飲成本攤提」頁面一致：預設下午茶單客食材成本約為早餐的 0.6 倍；4FHH 固定 50/50 均分。")
            if st.button("🔄 區網重拉金旭 & Sheets 快照", use_container_width=True, key="fnb_roi_refresh"):
                with st.spinner("唯讀重拉雙館金旭 HT2000 與 Google Sheets 中..."):
                    try:
                        import fnb_roi_extractor
                        fnb_roi_extractor.run_fnb_roi_extraction(save_files=True)
                        load_fnb_roi_snapshot.clear()
                        st.success("✅ 已成功更新至最新驗證快照！")
                        st.rerun()
                    except Exception as e:
                        st.warning(f"⚠️ 目前無法直連飯店區網 SQL Server，續用最新驗證快照 ({as_of_str})。原因：{e}")

    df_st, df_th, df_tot, df_ord_calc = compute_monthly_tables(
        meta=meta,
        df_ord=df_ord,
        lounge_bf_price=float(lounge_bf),
        lounge_at_price=float(lounge_at),
        standalone_mode=standalone_mode,
        include_walkin_fnb=include_walkin,
        k_af_weight=float(k_val),
    )

    params_desc = {
        "lounge_bf": float(lounge_bf),
        "lounge_at": float(lounge_at),
        "standalone_mode": standalone_mode,
        "standalone_label": mode_options[standalone_mode],
        "include_walkin": include_walkin,
        "k_val": float(k_val),
    }

    # 計算全期 1-11 月 KPI 指標
    tot_fnb_rev = df_tot["雙館餐飲認定總營收"].sum()
    tot_bf_rev = df_tot["合計_早餐營收"].sum()
    tot_at_rev = df_tot["合計_午茶營收"].sum()
    st_fnb_rev = df_st["餐飲認定總營收"].sum()
    th_fnb_rev = df_th["餐飲認定總營收"].sum()

    tot_bf_rn = int(df_tot["合計_含早房晚(間夜)"].sum())
    tot_at_rn = int(df_tot["合計_含午茶房晚(間夜)"].sum())
    u_st_bf = meta["unique_order_totals"]["站前館"]["bf_orders_unique"]
    u_th_bf = meta["unique_order_totals"]["主題館"]["bf_orders_unique"]
    tot_bf_act = int(df_tot["合計_早餐實際來客"].sum())
    tot_af_act = int(df_tot["合計_午茶實際來客"].sum())
    tot_hh_act = int(df_tot["4FHH實際來客"].sum())

    tot_eis_rev = df_tot["雙館月總營收(EIS)"].sum()
    tot_eis_room = df_tot["雙館月房租費(EIS)"].sum()
    tot_meal_room_rev = df_tot["含餐訂單帶動總房租"].sum()
    fnb_rev_share = (tot_fnb_rev / tot_eis_rev * 100) if tot_eis_rev > 0 else 0.0
    room_pull_share = (tot_meal_room_rev / tot_eis_room * 100) if tot_eis_room > 0 else 0.0

    tot_peak_cost = df_tot["ThePeak採購成本"].sum()
    tot_hh_cost = df_tot["4FHH採購成本"].sum()
    tot_all_cost = tot_peak_cost + tot_hh_cost
    peak_profit = tot_fnb_rev - tot_peak_cost
    all_profit = tot_fnb_rev - tot_all_cost
    peak_roi = (peak_profit / tot_peak_cost * 100) if tot_peak_cost > 0 else 0.0
    all_roi = (all_profit / tot_all_cost * 100) if tot_all_cost > 0 else 0.0

    # 4 欄 Executive KPI 卡
    k1, k2, k3, k4 = st.columns(4)
    k1.markdown(_kpi_card_html(
        "💰 雙館 1–11 月餐飲認定總營收",
        f"NT$ {tot_fnb_rev:,.0f}",
        f"🥐 早餐 <b>${tot_bf_rev:,.0f}</b> ｜ 🍰 午茶 <b>${tot_at_rev:,.0f}</b><br>"
        f"🏢 站前 <b>${st_fnb_rev:,.0f}</b> ｜ 🎪 主題 <b>${th_fnb_rev:,.0f}</b>",
        "#2563eb"
    ), unsafe_allow_html=True)
    k2.markdown(_kpi_card_html(
        "🧾 含餐訂單規模 & 實際來客",
        f"{tot_bf_rn:,} 含早房晚",
        f"不重複含早單：站前 <b>{u_st_bf:,}</b> + 主題 <b>{u_th_bf:,}</b> 筆<br>"
        f"實際入場：早 <b>{tot_bf_act:,}</b> ｜ 午 <b>{tot_af_act:,}</b> ｜ HH <b>{tot_hh_act:,}</b> 人",
        "#f59e0b"
    ), unsafe_allow_html=True)
    k3.markdown(_kpi_card_html(
        "📈 全館營收收益比效益",
        f"{fnb_rev_share:.2f}%",
        f"對比雙館 EIS 總營收 <b>NT$ {tot_eis_rev/1e8:.2f} 億</b><br>"
        f"含餐訂單撬動客房營收佔比：<b>{room_pull_share:.1f}%</b>",
        "#10b981"
    ), unsafe_allow_html=True)
    roi_color = "#10b981" if all_roi >= 100 else ("#f59e0b" if all_roi >= 0 else "#ef4444")
    k4.markdown(_kpi_card_html(
        "🎯 餐飲 ROI（The Peak vs 含4FHH）",
        f"Peak {peak_roi:+.1f}%",
        f"Peak 成本 <b>${tot_peak_cost:,.0f}</b> (毛利 ${peak_profit:,.0f})<br>"
        f"+4FHH <b>${tot_hh_cost:,.0f}</b> → 整體 ROI <b style='color:{roi_color};'>{all_roi:+.1f}%</b> (淨利 ${all_profit:,.0f})",
        "#7c3aed"
    ), unsafe_allow_html=True)

    st.markdown("<div style='height:14px'></div>", unsafe_allow_html=True)

    # 5 大互動分頁
    tab1, tab2, tab3, tab4, tab5 = st.tabs([
        "📊 雙館總覽與月度 ROI",
        "🏢 站前館 vs 🎪 主題館（分館獨立）",
        "🔍 站前獨立含早 × SiteMinder 比對",
        "🍽️ 實際來客、成本與原單查核",
        "📥 一鍵下載業主 Excel (9分頁)",
    ])

    # =========================================================================
    # TAB 1: 雙館總覽與月度 ROI
    # =========================================================================
    with tab1:
        st.subheader("📊 2026/01–2026/11 雙館餐飲營收、採購成本與 ROI 走勢")
        c_ch1, c_ch2 = st.columns(2)
        with c_ch1:
            fig1 = go.Figure()
            fig1.add_trace(go.Bar(name="站前早餐營收", x=df_tot["月份"], y=df_tot["站前_早餐營收"], marker_color="#2563eb"))
            fig1.add_trace(go.Bar(name="主題早餐營收", x=df_tot["月份"], y=df_tot["主題_早餐營收"], marker_color="#60a5fa"))
            fig1.add_trace(go.Bar(name="站前午茶營收", x=df_tot["月份"], y=df_tot["站前_午茶營收"], marker_color="#f59e0b"))
            fig1.add_trace(go.Bar(name="主題午茶營收", x=df_tot["月份"], y=df_tot["主題_午茶營收"], marker_color="#fcd34d"))
            fig1.add_trace(go.Scatter(name="The Peak 採購成本", x=df_tot["月份"], y=df_tot["ThePeak採購成本"],
                                      mode="lines+markers", line=dict(color="#ef4444", width=3)))
            fig1.add_trace(go.Scatter(name="Peak + 4FHH 總成本", x=df_tot["月份"], y=df_tot["全餐飲總採購成本"],
                                      mode="lines+markers", line=dict(color="#7c3aed", width=3, dash="dot")))
            fig1.update_layout(
                barmode="stack", title="月度餐飲認定營收（分館分餐期）vs 採購總成本",
                yaxis_title="金額 (NT$)", height=400, hovermode="x unified",
                legend=dict(orientation="h", yanchor="bottom", y=-0.35, x=0)
            )
            st.plotly_chart(fig1, use_container_width=True)

        with c_ch2:
            fig2 = go.Figure()
            fig2.add_trace(go.Scatter(name="The Peak 專屬 ROI (%)", x=df_tot["月份"], y=df_tot["ThePeak專屬ROI(%)"],
                                      mode="lines+markers+text", text=[f"{v:.0f}%" for v in df_tot["ThePeak專屬ROI(%)"]],
                                      textposition="top center", line=dict(color="#10b981", width=3)))
            fig2.add_trace(go.Scatter(name="含 4FHH 整體 ROI (%)", x=df_tot["月份"], y=df_tot["含4FHH整體ROI(%)"],
                                      mode="lines+markers+text", text=[f"{v:.0f}%" for v in df_tot["含4FHH整體ROI(%)"]],
                                      textposition="bottom center", line=dict(color="#8b5cf6", width=3)))
            fig2.add_trace(go.Bar(name="餐飲佔全館總營收比 (%)", x=df_tot["月份"], y=df_tot["餐飲合計佔總營收(%)"],
                                  yaxis="y2", marker_color="rgba(37, 99, 235, 0.22)"))
            fig2.update_layout(
                title="月度 ROI (%) 與餐飲營收收益比 (%) 趨勢",
                yaxis=dict(title="ROI (%)"),
                yaxis2=dict(title="佔全館總營收 (%)", overlaying="y", side="right", range=[0, max(5.0, df_tot["餐飲合計佔總營收(%)"].max() * 1.4)]),
                height=400, hovermode="x unified",
                legend=dict(orientation="h", yanchor="bottom", y=-0.35, x=0)
            )
            st.plotly_chart(fig2, use_container_width=True)

        st.markdown("#### 📋 雙館合計月度經營總表（2026/01–2026/11）")
        disp_cols_tot = [
            "月份", "合計_含早訂單(筆)", "合計_含早房晚(間夜)", "合計_含午茶訂單(筆)", "合計_含午茶房晚(間夜)",
            "合計_早餐實際來客", "合計_午茶實際來客", "4FHH實際來客",
            "合計_早餐營收", "合計_午茶營收", "現場加購餐飲費(EIS)", "雙館餐飲認定總營收",
            "雙館月總營收(EIS)", "餐飲合計佔總營收(%)", "含餐撬動客房營收(%)",
            "ThePeak採購成本", "4FHH採購成本", "全餐飲總採購成本",
            "ThePeak專屬ROI(%)", "含4FHH整體ROI(%)", "成本資料來源"
        ]
        df_tot_show = df_tot[disp_cols_tot].copy()
        # 附加合計列
        sum_row = {c: "" for c in disp_cols_tot}
        sum_row["月份"] = "1-11月合計"
        for c in ["合計_含早訂單(筆)", "合計_含早房晚(間夜)", "合計_含午茶訂單(筆)", "合計_含午茶房晚(間夜)",
                  "合計_早餐實際來客", "合計_午茶實際來客", "4FHH實際來客",
                  "合計_早餐營收", "合計_午茶營收", "現場加購餐飲費(EIS)", "雙館餐飲認定總營收",
                  "雙館月總營收(EIS)", "ThePeak採購成本", "4FHH採購成本", "全餐飲總採購成本"]:
            sum_row[c] = df_tot[c].sum()
        sum_row["餐飲合計佔總營收(%)"] = round(fnb_rev_share, 2)
        sum_row["含餐撬動客房營收(%)"] = round(room_pull_share, 2)
        sum_row["ThePeak專屬ROI(%)"] = round(peak_roi, 1)
        sum_row["含4FHH整體ROI(%)"] = round(all_roi, 1)
        sum_row["成本資料來源"] = "1-10月會計總帳 + 11月日報暫結"
        df_tot_show = pd.concat([df_tot_show, pd.DataFrame([sum_row])], ignore_index=True)

        fmt_tot = {
            c: "{:,.0f}" for c in disp_cols_tot
            if c not in ("月份", "成本資料來源")
            and any(k in c for k in ["訂單", "房晚", "來客", "營收", "餐飲費", "成本"])
            and "(%)" not in c
        }
        fmt_tot.update({
            "餐飲合計佔總營收(%)": "{:.2f}%",
            "含餐撬動客房營收(%)": "{:.2f}%",
            "ThePeak專屬ROI(%)": "{:+.1f}%",
            "含4FHH整體ROI(%)": "{:+.1f}%",
        })
        st.dataframe(df_tot_show.style.format(fmt_tot), use_container_width=True, hide_index=True)
        st.caption(
            f"📌 跨月訂單附註：上表「訂單(筆)」合計為各月筆數加總；若剔除跨月入住重複單號，全期 1-11 月不重複訂單數為："
            f"站前館含早 **{u_st_bf:,} 筆** / 含午茶 **{meta['unique_order_totals']['站前館']['at_orders_unique']:,} 筆**；"
            f"主題館含早 **{u_th_bf:,} 筆** / 含午茶 **{meta['unique_order_totals']['主題館']['at_orders_unique']:,} 筆**。"
        )

    # =========================================================================
    # TAB 2: 站前館 vs 主題館（分館獨立）
    # =========================================================================
    with tab2:
        st.subheader("🏢 站前館 vs 🎪 主題館 雙館獨立績效對比")
        # 雙館對比柱狀圖
        fig_cmp = go.Figure()
        fig_cmp.add_trace(go.Bar(name="🏢 站前館餐飲認定營收", x=df_st["月份"], y=df_st["餐飲認定總營收"], marker_color="#2563eb"))
        fig_cmp.add_trace(go.Bar(name="🎪 主題館餐飲認定營收", x=df_th["月份"], y=df_th["餐飲認定總營收"], marker_color="#f59e0b"))
        fig_cmp.update_layout(barmode="group", title="各月雙館餐飲認定總營收比較（NT$）", yaxis_title="NT$", height=340, hovermode="x unified")
        st.plotly_chart(fig_cmp, use_container_width=True)

        def _render_hotel_table(df_h, h_title, is_station):
            st.markdown(f"#### {h_title}")
            cols = [
                "月份", "含早餐訂單數(筆)", "含早餐房晚數(間夜)", "含下午茶訂單數(筆)", "含下午茶房晚數(間夜)",
                "早餐實際來客數", "早餐到餐率(%)", "下午茶實際來客數", "下午茶到餐率(%)",
            ]
            if is_station:
                cols += ["軌一_行政廳早餐營收", "軌二_獨立含早差價營收"]
            cols += [
                "早餐總營收", "下午茶總營收", "現場加購餐飲費(EIS)", "餐飲認定總營收",
                "全館月總營收(EIS)", "餐飲總營收佔月總營收(%)", "含餐訂單撬動客房營收佔比(%)",
                "ThePeak攤提成本", "4FHH攤提成本(50%)", "ThePeak專屬ROI(%)", "含4FHH整體ROI(%)"
            ]
            dshow = df_h[cols].copy()
            sr = {c: "" for c in cols}
            sr["月份"] = "1-11月合計"
            for c in cols:
                if c != "月份" and "(%)" not in c:
                    sr[c] = df_h[c].sum()
            bf_e = df_h["早餐預估來客(現場表)"].sum()
            af_e = df_h["下午茶預估來客(現場表)"].sum()
            sr["早餐到餐率(%)"] = round(df_h["早餐實際來客數"].sum() / bf_e * 100, 1) if bf_e > 0 else 0.0
            sr["下午茶到餐率(%)"] = round(df_h["下午茶實際來客數"].sum() / af_e * 100, 1) if af_e > 0 else 0.0
            sr["餐飲總營收佔月總營收(%)"] = round(df_h["餐飲認定總營收"].sum() / df_h["全館月總營收(EIS)"].sum() * 100, 2) if df_h["全館月總營收(EIS)"].sum() > 0 else 0.0
            sr["含餐訂單撬動客房營收佔比(%)"] = round(df_h["含餐訂單帶動總房租"].sum() / df_h["全館月房租費(EIS)"].sum() * 100, 2) if df_h["全館月房租費(EIS)"].sum() > 0 else 0.0
            pk_c = df_h["ThePeak攤提成本"].sum()
            tot_c = pk_c + df_h["4FHH攤提成本(50%)"].sum()
            f_rev = df_h["餐飲認定總營收"].sum()
            sr["ThePeak專屬ROI(%)"] = round((f_rev - pk_c) / pk_c * 100, 1) if pk_c > 0 else 0.0
            sr["含4FHH整體ROI(%)"] = round((f_rev - tot_c) / tot_c * 100, 1) if tot_c > 0 else 0.0
            dshow = pd.concat([dshow, pd.DataFrame([sr])], ignore_index=True)

            fm = {c: "{:,.0f}" for c in cols if c != "月份" and "(%)" not in c}
            fm.update({
                "早餐到餐率(%)": "{:.1f}%", "下午茶到餐率(%)": "{:.1f}%",
                "餐飲總營收佔月總營收(%)": "{:.2f}%", "含餐訂單撬動客房營收佔比(%)": "{:.2f}%",
                "ThePeak專屬ROI(%)": "{:+.1f}%", "含4FHH整體ROI(%)": "{:+.1f}%",
            })
            st.dataframe(dshow.style.format(fm), use_container_width=True, hide_index=True)

        _render_hotel_table(df_st, "🏢 站前館 2026/01–2026/11 獨立月度統計（含雙軌拆分）", True)
        st.divider()
        _render_hotel_table(df_th, "🎪 主題館 2026/01–2026/11 獨立月度統計", False)

    # =========================================================================
    # TAB 3: 站前館獨立含早 × SiteMinder 交叉比對
    # =========================================================================
    with tab3:
        st.subheader("🔍 站前館獨立「含早住宿專案」× SiteMinder 平台差價交叉比對")
        st.info(
            "💡 **稽核發現**：站前館獨立含早方案（僅含早餐、不含下午茶）實際自 **2026/07** 起已針對家庭房/三人房 (`DF`, `F`, `DTP`) 試售，"
            "並於 **2026/10 中旬** 全面擴展至雙人房 (`DT`, `PD`, `PT`, `E`, `LDT`)。下表逐筆交叉比對 **SiteMinder 平台含早加價規則** 與 **金旭同日×同原始房型(HTACL)×同通路不含早(RO)實收差價**。"
        )
        df_std = df_ord_calc[(df_ord_calc["hotel"] == "站前館") & (df_ord_calc["track"] == "STANDALONE_BF")].copy()
        if df_std.empty:
            st.warning("查無獨立含早訂單。")
        else:
            df_std["ro_num"] = pd.to_numeric(df_std["ro_benchmark_adr"], errors="coerce")
            df_std["raw_diff_num"] = pd.to_numeric(df_std["pms_raw_diff"], errors="coerce")
            df_std["raw_per_pax"] = np.where(df_std["bf_pax"] > 0, df_std["raw_diff_num"] / df_std["bf_pax"], np.nan)

            # 月度四種口徑比較表
            m_cmp = df_std.groupby("ym", as_index=False).agg(
                訂單筆數=("rv01", "nunique"),
                含早房晚=("meal_rn", "sum"),
                早餐人次=("bf_pax", "sum"),
                SM平台口徑差價=("bf_rev_sm_rule", "sum"),
                SM統一400元=("bf_rev_sm_400", "sum"),
                PMS同日校準差價=("bf_rev_pms_cal", "sum"),
                PMS原始實收差額=("bf_rev_pms_raw", "sum"),
            ).rename(columns={"ym": "月份"})
            st.markdown("#### 1️⃣ 站前館獨立含早：各月四種稽核口徑金額對照")
            st.dataframe(
                m_cmp.style.format({c: "{:,.0f}" for c in m_cmp.columns if c != "月份"}),
                use_container_width=True, hide_index=True
            )

            # 通路 × 房型交叉彙總
            st.markdown("#### 2️⃣ 按「銷售通路 × 毛淨口徑 × 原始房型」實收差價 vs SiteMinder 規則核對")
            ch_agg = df_std.groupby(["ch_group", "rate_basis", "orig_rt"], as_index=False).agg(
                筆數=("rv01", "nunique"),
                房晚=("meal_rn", "sum"),
                人次=("bf_pax", "sum"),
                含早均價=("bf_adr_unit", "mean"),
                同日不含早均價=("ro_num", "mean"),
                PMS實收中位數_每人=("raw_per_pax", "median"),
                SM平台差價合計=("bf_rev_sm_rule", "sum"),
                PMS校準差價合計=("bf_rev_pms_cal", "sum"),
            ).rename(columns={"ch_group": "銷售通路", "rate_basis": "計價口徑", "orig_rt": "原始房型"})
            st.dataframe(
                ch_agg.style.format({
                    "筆數": "{:,.0f}", "房晚": "{:,.0f}", "人次": "{:,.0f}",
                    "含早均價": "${:,.0f}", "同日不含早均價": "${:,.0f}",
                    "PMS實收中位數_每人": "${:,.0f}/人",
                    "SM平台差價合計": "${:,.0f}", "PMS校準差價合計": "${:,.0f}",
                }, na_rep="—"),
                use_container_width=True, hide_index=True
            )

            # 逐筆篩選器
            with st.expander(f"🔎 展開全部 {len(df_std):,} 筆站前獨立含早房晚逐筆對帳底稿（可依月份／通路篩選）", expanded=False):
                f_c1, f_c2 = st.columns(2)
                sel_m = f_c1.multiselect("篩選月份", sorted(df_std["ym"].unique()), default=sorted(df_std["ym"].unique()), key="std_m_flt")
                sel_ch = f_c2.multiselect("篩選通路", sorted(df_std["ch_group"].unique()), default=sorted(df_std["ch_group"].unique()), key="std_ch_flt")
                sub_s = df_std[df_std["ym"].isin(sel_m) & df_std["ch_group"].isin(sel_ch)]
                st.dataframe(
                    sub_s[["ym", "stay_date", "rv01", "book_date", "orig_rt", "ch_group", "rate_basis", "meal_rn", "bf_pax",
                           "bf_adr_unit", "ro_benchmark_adr", "match_level", "pms_raw_diff", "bf_rev_sm_rule", "calc_bf_standalone_rev"]]
                    .rename(columns={
                        "ym": "月份", "stay_date": "入住日", "rv01": "金旭單號", "book_date": "下訂日",
                        "orig_rt": "原始房型", "ch_group": "通路", "rate_basis": "毛淨口徑",
                        "meal_rn": "房晚", "bf_pax": "人數", "bf_adr_unit": "含早房價",
                        "ro_benchmark_adr": "同日不含早均價", "match_level": "RO配對層級",
                        "pms_raw_diff": "PMS原始差額", "bf_rev_sm_rule": "SM標準差價", "calc_bf_standalone_rev": "本次認定營收"
                    }),
                    use_container_width=True, hide_index=True
                )

    # =========================================================================
    # TAB 4: 實際來客、成本明細與金旭原單查核
    # =========================================================================
    with tab4:
        st.subheader("🍽️ 現場實際來客趨勢、採購成本拆解與金旭原單反查")
        c_g1, c_g2 = st.columns(2)
        with c_g1:
            fig_g = go.Figure()
            fig_g.add_trace(go.Bar(name="站前早餐實際", x=df_tot["月份"], y=df_tot["站前_早餐實際來客"], marker_color="#2563eb"))
            fig_g.add_trace(go.Bar(name="主題早餐實際", x=df_tot["月份"], y=df_tot["主題_早餐實際來客"], marker_color="#93c5fd"))
            fig_g.add_trace(go.Bar(name="站前午茶實際", x=df_tot["月份"], y=df_tot["站前_午茶實際來客"], marker_color="#f59e0b"))
            fig_g.add_trace(go.Bar(name="主題午茶實際", x=df_tot["月份"], y=df_tot["主題_午茶實際來客"], marker_color="#fde68a"))
            fig_g.add_trace(go.Scatter(name="4FHH 實際來客", x=df_tot["月份"], y=df_tot["4FHH實際來客"],
                                       mode="lines+markers", line=dict(color="#10b981", width=3)))
            fig_g.update_layout(barmode="stack", title="各月雙館實際來客數（早餐 + 下午茶 + 4FHH）", yaxis_title="人次", height=360, hovermode="x unified")
            st.plotly_chart(fig_g, use_container_width=True)

        with c_g2:
            fig_c = go.Figure()
            fig_c.add_trace(go.Bar(name="The Peak (37F) 採購成本", x=df_tot["月份"], y=df_tot["ThePeak採購成本"], marker_color="#ef4444"))
            fig_c.add_trace(go.Bar(name="4FHH (餐廳4F) 採購成本", x=df_tot["月份"], y=df_tot["4FHH採購成本"], marker_color="#8b5cf6"))
            fig_c.update_layout(barmode="stack", title="各月 The Peak & 4FHH 採購成本結構（NT$）", yaxis_title="NT$", height=360, hovermode="x unified")
            st.plotly_chart(fig_c, use_container_width=True)

        # 原單查詢器（業主/會計隨手驗證任一筆單號）
        st.markdown("#### 🔎 金旭原始含餐訂單即時反查（輸入訂房單號 RV01 或旅客姓名）")
        sc1, sc2, sc3 = st.columns([1.2, 1.0, 1.5])
        q_hotel = sc1.selectbox("館別", ["全部", "站前館", "主題館"], key="fnb_q_h")
        q_ym = sc2.selectbox("月份", ["全部"] + TARGET_MONTHS, key="fnb_q_m")
        q_kw = sc3.text_input("搜尋單號 (RV01) / 旅客姓名 / 房型", placeholder="例如：94133 或 LDT", key="fnb_q_kw").strip()
        q_df = df_ord_calc.copy()
        if q_hotel != "全部":
            q_df = q_df[q_df["hotel"] == q_hotel]
        if q_ym != "全部":
            q_df = q_df[q_df["ym"] == q_ym]
        if q_kw:
            mask = (
                q_df["rv01"].astype(str).str.contains(q_kw, case=False, na=False) |
                q_df["guest_name"].astype(str).str.contains(q_kw, case=False, na=False) |
                q_df["cur_rt"].astype(str).str.contains(q_kw, case=False, na=False) |
                q_df["orig_rt"].astype(str).str.contains(q_kw, case=False, na=False)
            )
            q_df = q_df[mask]
        st.caption(f"符合條件共 **{len(q_df):,}** 筆房晚（不重複單號 **{q_df['rv01'].nunique():,}** 筆），認定早餐合計 **NT$ {q_df['calc_bf_rev'].sum():,.0f}**、認定午茶合計 **NT$ {q_df['calc_at_rev'].sum():,.0f}**（最多顯示前 200 筆，完整清單請下載 Excel）。")
        st.dataframe(
            q_df.head(200)[["hotel", "stay_date", "rv01", "guest_name", "orig_rt", "ac11", "ch_group", "track_label", "meal_rn", "bf_pax", "at_pax", "room_rev", "calc_bf_rev", "calc_at_rev"]]
            .rename(columns={
                "hotel": "館別", "stay_date": "入住日", "rv01": "金旭單號", "guest_name": "旅客",
                "orig_rt": "房型", "ac11": "金旭專案", "ch_group": "通路", "track_label": "軌別",
                "meal_rn": "房晚", "bf_pax": "早人", "at_pax": "午人", "room_rev": "當晚房租",
                "calc_bf_rev": "認定早收", "calc_at_rev": "認定午收"
            }),
            use_container_width=True, hide_index=True
        )

        # 紅隊內控提醒
        alerts = meta.get("missing_hthp_alerts", [])
        if alerts:
            with st.expander(f"⚠️ 紅隊內控稽核提醒：{len(alerts)} 筆「專案寫含行政貴賓廳但金旭 HTHP 未掛載 BF/AT」訂單", expanded=False):
                st.warning("下列訂單之金旭專案名稱 (`AC11`) 為「含行政貴賓廳&共享辦公室專案」，但櫃台/訂房未在附加服務 (`HTHP`) 掛載 `BF`/`AT`。為維持與金旭 `HTHP` 及現場預估表 100% 吻合，主表未強行灌入，特此獨立揭露供主管複查。")
                st.dataframe(pd.DataFrame(alerts), use_container_width=True, hide_index=True)

    # =========================================================================
    # TAB 5: 一鍵下載業主稽核版 Excel (9 分頁)
    # =========================================================================
    with tab5:
        st.subheader("📥 一鍵下載業主專用 Excel 報表（9 分頁完整可驗證工作簿）")
        st.success(
            "✅ **業主友善設計**：第一頁 `00_導覽與口徑說明` 即自動帶出雙館總結論 KPI 與每個分頁的白話導覽；"
            "所有月度表與明細表底部均內建真實 Excel `=SUM(...)` 與動態比率/ROI 公式，寄給業主或會計打開即可直接核帳、100% 零誤差！"
        )

        preview_guide = pd.DataFrame([
            {"分頁": "00_導覽與口徑說明", "頁籤色": "🟦 深藍", "內容定位": "封面總結論 KPI（公式連動總表）＋ 9 個分頁白話說明 ＋ 雙軌計價口徑聲明"},
            {"分頁": "01_雙館月度總表與ROI", "頁籤色": "🟩 翠綠", "內容定位": "2026/01–11 雙館合併主表：含早/午訂單筆數與房晚、實際來客、營收、收益比、Peak+4FHH成本、毛利與 ROI"},
            {"分頁": "02_站前館月度統計", "頁籤色": "🟦 靛藍", "內容定位": "站前館獨立月表：明確拆出軌一(行政廳) vs 軌二(獨立含早)、站前 EIS 收益比與分攤 ROI"},
            {"分頁": "03_主題館月度統計", "頁籤色": "🟧 琥珀", "內容定位": "主題館獨立月表：行政廳訂單、來客、主題館 EIS 收益比與分攤 ROI"},
            {"分頁": "04_站前獨立含早SM對照", "頁籤色": "🟪 紫羅蘭", "內容定位": "站前館 7–11 月獨立含早：按通路×房型與逐筆比對 SiteMinder 標準差價 vs 金旭同日不含早均價"},
            {"分頁": "05_站前館含餐訂單明細", "頁籤色": "⬜ 鐵灰", "內容定位": f"站前館全部 {int((df_ord_calc['hotel']=='站前館').sum()):,} 筆含餐房晚金旭原單 (RV01)，底部 SUM 與總表 100% 吻合"},
            {"分頁": "06_主題館含餐訂單明細", "頁籤色": "⬜ 鐵灰", "內容定位": f"主題館全部 {int((df_ord_calc['hotel']=='主題館').sum()):,} 筆含餐房晚金旭原單 (RV01)，底部 SUM 與總表 100% 吻合"},
            {"分頁": "07_每日實際來客明細", "頁籤色": "🟨 金黃", "內容定位": f"f&b_report 2026/01/01–11/30 共 {len(meta.get('daily_guests', []))} 天雙館預估 vs 實際來客與 4FHH 來客"},
            {"分頁": "08_採購成本與異常稽核", "頁籤色": "🟥 珊瑚紅", "內容定位": "The Peak + 4FHH 各月採購來源、前 30 大採購品項排行、金旭 11 筆漏掛 HTHP 內控提醒"},
        ])
        st.dataframe(preview_guide, use_container_width=True, hide_index=True)

        # 以參數組合為鍵值快取 Excel bytes，避免切換 Tab 1-4 時重複產生大型工作簿拖慢互動速度
        cache_key = (
            f"{meta.get('as_of','')}_{lounge_bf}_{lounge_at}_{standalone_mode}_{include_walkin}_{k_val}"
        )
        if st.session_state.get("_fnb_roi_excel_key") != cache_key:
            st.session_state["_fnb_roi_excel_bytes"] = None

        col_dl1, col_dl2 = st.columns([1, 2])
        if col_dl1.button("⚙️ 產生業主稽核版 Excel", type="primary", use_container_width=True, key="fnb_roi_gen_xl"):
            with st.spinner("正在編寫 9 分頁動態公式工作簿（含雙館 7,273 筆原單底稿）..."):
                st.session_state["_fnb_roi_excel_bytes"] = build_owner_excel_bytes(
                    meta=meta,
                    df_st=df_st,
                    df_th=df_th,
                    df_tot=df_tot,
                    df_ord_calc=df_ord_calc,
                    df_pur=df_pur,
                    params_desc=params_desc,
                )
                st.session_state["_fnb_roi_excel_key"] = cache_key

        fname = f"路徒PLUS_2026_01-11_雙館餐飲收益與ROI分析_業主稽核版_{datetime.date.today().strftime('%Y%m%d')}.xlsx"
        if st.session_state.get("_fnb_roi_excel_bytes"):
            col_dl2.download_button(
                label="📥 立即下載業主稽核版 Excel（9 分頁完整動態公式 .xlsx）",
                data=st.session_state["_fnb_roi_excel_bytes"],
                file_name=fname,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
            )
            st.caption(f"✅ 已就緒：`{fname}`（約 {len(st.session_state['_fnb_roi_excel_bytes'])/1024:.0f} KB，變更上方口徑參數時請再按一次產生按鈕即可同步更新）。")
        else:
            col_dl2.info("👈 請先點左側「⚙️ 產生業主稽核版 Excel」，數秒內即可一鍵下載完整 9 分頁報表。")
