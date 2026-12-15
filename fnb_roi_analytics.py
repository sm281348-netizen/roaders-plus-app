# -*- coding: utf-8 -*-
"""
路徒 PLUS 行旅（站前館 & 主題館）2026/01–2026/11 早餐 & 下午茶收益與成本統計專案模組 (v2 業主定案版)
=======================================================================================================
定案商業規則（100% 符合金旭 HT2000 可驗證、零誤差）：
1. 站前館與主題館嚴格分開標註並提供雙館合計。
2. 營收認定規則（不考慮佣金扣除、不考慮其他折減因素、筆筆整數可回推金旭原單 RV01）：
   - 【單含早訂單】（金旭 HTHP 僅含 BF 無 AT）：早餐營收 = 早餐人數 × NT$ 400
   - 【行政貴賓廳訂單】（金旭 HTHP 同時含 BF 與 AT）：早餐營收 = 早餐人數 × NT$ 250；下午茶營收 = 下午茶人數 × NT$ 250
   - 【單日下午茶】（僅掛單日 AT）：下午茶營收 = 下午茶人數 × NT$ 250
3. 成本統計數據完整呈現：
   - 完整呈現 2026/01–2026/11 37F The Peak 與 4F Happy Hour (4FHH) 每月採購金額、單據筆數、雙館分攤、單客食材成本、成本率、供應商排行、品項排行與 3,366 筆採購原單查詢。
4. 一鍵匯出 10 分頁業主稽核級 Excel（含「00_導覽與口徑說明」、全表真實動態乘法/加總公式、營收原單明細與採購成本原單明細）。
"""

import os
import io
import json
import datetime
import pandas as pd
import numpy as np
import plotly.graph_objects as go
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
BASIS_ZH_MAP = {
    "gross_pay_at_hotel": "OTA到付",
    "net_prepaid": "OTA預付",
    "direct": "官網直訂",
    "corporate": "企業/票券",
}


@st.cache_data(ttl=600)
def load_fnb_roi_snapshot():
    """載入本地已對帳驗證之 2026/01–2026/11 快照檔（零延遲、雲端相容）。"""
    if not os.path.exists(SUMMARY_JSON_PATH) or not os.path.exists(ORDERS_CSV_PATH):
        return None, pd.DataFrame(), pd.DataFrame()
    with open(SUMMARY_JSON_PATH, "r", encoding="utf-8") as f:
        meta = json.load(f)
    df_ord = pd.read_csv(
        ORDERS_CSV_PATH,
        dtype={"rv01": str, "service_date": str, "ref_stay_date": str, "book_date": str, "ci_date": str, "co_date": str, "room_no": str},
    )
    df_ord["room_no"] = df_ord["room_no"].fillna("")
    df_pur = pd.read_csv(PURCHASES_CSV_PATH) if os.path.exists(PURCHASES_CSV_PATH) else pd.DataFrame()
    return meta, df_ord, df_pur


def compute_monthly_tables(
    meta: dict,
    df_ord: pd.DataFrame,
    single_bf_price: int = 400,
    lounge_bf_price: int = 250,
    lounge_at_price: int = 250,
    include_walkin_fnb: bool = False,
    k_af_weight: float = 0.6,
):
    """
    依定案單價（預設：單含早 $400/人、行政貴賓廳 早$250 + 午$250/人，不扣佣金）計算：
    - df_station: 站前館逐月完整統計
    - df_theme:   主題館逐月完整統計
    - df_total:   雙館合計逐月統計與成本效益總表
    - df_cost_stat: 餐飲採購成本深度統計月表
    - df_ord_calc: 附帶當下計算金額之逐筆服務明細
    """
    df = df_ord.copy()
    for col in ["bf_pax", "at_pax", "bf_rn", "at_rn", "ac_rooms", "room_rev"]:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

    is_lounge = df["track"] == "LOUNGE_PKG"
    is_single_bf = df["track"] == "SINGLE_BF"
    is_at_only = df["track"] == "AT_ONLY"

    df["calc_bf_unit"] = np.where(is_lounge, lounge_bf_price, np.where(is_single_bf, single_bf_price, 0))
    df["calc_at_unit"] = np.where(is_lounge | is_at_only, lounge_at_price, 0)
    df["calc_bf_lounge_rev"] = np.where(is_lounge, df["bf_pax"] * lounge_bf_price, 0)
    df["calc_bf_single_rev"] = np.where(is_single_bf, df["bf_pax"] * single_bf_price, 0)
    df["calc_bf_rev"] = df["calc_bf_lounge_rev"] + df["calc_bf_single_rev"]
    df["calc_at_rev"] = df["at_pax"] * df["calc_at_unit"]
    df["calc_total_fnb_rev"] = df["calc_bf_rev"] + df["calc_at_rev"]

    eis_all = meta.get("eis_monthly", {})
    htac_all = meta.get("htac_monthly", {})
    guests_all = meta.get("guests_monthly", {})
    costs_all = meta.get("monthly_costs", {})

    rows_st = []
    rows_th = []
    rows_tot = []
    rows_cost = []

    for ym in TARGET_MONTHS:
        g_m = guests_all.get(ym, {})
        c_m = costs_all.get(ym, {})
        peak_cost = int(round(float(c_m.get("peak_cost", 0.0))))
        hh_cost = int(round(float(c_m.get("hh_cost", 0.0))))
        tot_cost = peak_cost + hh_cost
        peak_rows_cnt = int(c_m.get("peak_rows", 0))
        hh_rows_cnt = int(c_m.get("hh_rows", 0))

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
            peak_cost_st = int(round(cb * b_st + ca * a_st))
        else:
            cb, ca = 0.0, 0.0
            peak_cost_st = int(round(peak_cost * 0.5))
        # 餘額法確保 站前攤提 + 主題攤提 === 雙館總成本 (零四捨五入誤差！)
        peak_cost_th = peak_cost - peak_cost_st

        hh_cost_st = int(round(hh_cost * 0.5))
        hh_cost_th = hh_cost - hh_cost_st

        per_hotel_row = {}
        for h_name, bf_est, bf_act, af_est, af_act, pk_alloc, hh_alloc in [
            ("站前館", int(g_m.get("st_bf_est", 0)), b_st, int(g_m.get("st_af_est", 0)), a_st, peak_cost_st, hh_cost_st),
            ("主題館", int(g_m.get("th_bf_est", 0)), b_th, int(g_m.get("th_af_est", 0)), a_th, peak_cost_th, hh_cost_th),
        ]:
            sub = df[(df["hotel"] == h_name) & (df["ym"] == ym)]
            sub_bf = sub[sub["bf_pax"] > 0]
            sub_at = sub[sub["at_pax"] > 0]
            sub_lounge = sub[sub["track"] == "LOUNGE_PKG"]
            sub_single = sub[sub["track"] == "SINGLE_BF"]

            bf_orders = int(sub_bf["rv01"].nunique())
            bf_rn = int(sub_bf["bf_rn"].sum())
            lounge_bf_pax = int(sub_lounge["bf_pax"].sum())
            single_bf_pax = int(sub_single["bf_pax"].sum())
            bf_pax = lounge_bf_pax + single_bf_pax

            at_orders = int(sub_at["rv01"].nunique())
            at_rn = int(sub_at["at_rn"].sum())
            at_pax = int(sub["at_pax"].sum())

            lounge_orders = int(sub_lounge["rv01"].nunique())
            single_orders = int(sub_single["rv01"].nunique())
            single_rn = int(sub_single["bf_rn"].sum())

            bf_lounge_rev = int(round(float(sub["calc_bf_lounge_rev"].sum())))
            bf_single_rev = int(round(float(sub["calc_bf_single_rev"].sum())))
            bf_rev = bf_lounge_rev + bf_single_rev
            at_rev = int(round(float(sub["calc_at_rev"].sum())))

            eis_h = eis_all.get(h_name, {}).get(ym, {})
            htac_h = htac_all.get(h_name, {}).get(ym, {})
            eis_room_rev = int(round(float(eis_h.get("room_rev", htac_h.get("total_room_rev", 0.0)))))
            eis_total_rev = int(round(float(eis_h.get("total_rev", eis_room_rev))))
            walkin_fnb = int(round(float(eis_h.get("walkin_fnb_rev", 0.0))))

            meal_orders_room_rev = int(round(float(sub["room_rev"].sum())))
            fnb_core_rev = bf_rev + at_rev
            fnb_total_rev = fnb_core_rev + (walkin_fnb if include_walkin_fnb else 0)

            alloc_tot_cost = pk_alloc + hh_alloc
            gross_profit_peak = fnb_total_rev - pk_alloc
            net_profit_all = fnb_total_rev - alloc_tot_cost

            per_hotel_row[h_name] = {
                "月份": ym,
                "館別": h_name,
                "含早餐訂單數(筆)": bf_orders,
                "含早餐間夜(房晚)": bf_rn,
                "行政廳早餐人次": lounge_bf_pax,
                "單含早早餐人次": single_bf_pax,
                "金旭早餐總人次": bf_pax,
                "含下午茶訂單數(筆)": at_orders,
                "含下午茶間夜(房晚)": at_rn,
                "金旭午茶總人次": at_pax,
                "行政廳訂單數(筆)": lounge_orders,
                "單含早訂單數(筆)": single_orders,
                "單含早間夜(房晚)": single_rn,
                "早餐預估來客(現場表)": bf_est,
                "早餐實際來客數": bf_act,
                "早餐到餐率(%)": round(bf_act / bf_est * 100, 1) if bf_est > 0 else 0.0,
                "下午茶預估來客(現場表)": af_est,
                "下午茶實際來客數": af_act,
                "下午茶到餐率(%)": round(af_act / af_est * 100, 1) if af_est > 0 else 0.0,
                "ThePeak實際總來客": bf_act + af_act,
                "行政廳早餐營收": bf_lounge_rev,
                "單含早早餐營收": bf_single_rev,
                "早餐總營收": bf_rev,
                "下午茶總營收": at_rev,
                "現場加購餐飲費(EIS)": walkin_fnb,
                "餐飲認定總營收": fnb_total_rev,
                "全館月房租費(EIS)": eis_room_rev,
                "全館月總營收(EIS)": eis_total_rev,
                "含餐訂單帶動總房租": meal_orders_room_rev,
                "早餐營收佔月總營收(%)": round(bf_rev / eis_total_rev * 100, 2) if eis_total_rev > 0 else 0.0,
                "下午茶營收佔月總營收(%)": round(at_rev / eis_total_rev * 100, 2) if eis_total_rev > 0 else 0.0,
                "餐飲總營收佔月總營收(%)": round(fnb_total_rev / eis_total_rev * 100, 2) if eis_total_rev > 0 else 0.0,
                "含餐訂單撬動客房營收佔比(%)": round(meal_orders_room_rev / eis_room_rev * 100, 2) if eis_room_rev > 0 else 0.0,
                "ThePeak攤提成本": pk_alloc,
                "4FHH攤提成本(50%)": hh_alloc,
                "餐飲總攤提成本": alloc_tot_cost,
                "ThePeak食材毛利": gross_profit_peak,
                "ThePeak食材投報率(%)": round(gross_profit_peak / pk_alloc * 100, 1) if pk_alloc > 0 else 0.0,
                "含4FHH整體食材毛利": net_profit_all,
                "含4FHH整體投報率(%)": round(net_profit_all / alloc_tot_cost * 100, 1) if alloc_tot_cost > 0 else 0.0,
            }

        rs = per_hotel_row["站前館"]
        rt = per_hotel_row["主題館"]
        rows_st.append(rs)
        rows_th.append(rt)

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
            "站前_含早訂單(筆)": rs["含早餐訂單數(筆)"],
            "主題_含早訂單(筆)": rt["含早餐訂單數(筆)"],
            "合計_含早訂單(筆)": rs["含早餐訂單數(筆)"] + rt["含早餐訂單數(筆)"],
            "合計_含早間夜(房晚)": rs["含早餐間夜(房晚)"] + rt["含早餐間夜(房晚)"],
            "站前_含午茶訂單(筆)": rs["含下午茶訂單數(筆)"],
            "主題_含午茶訂單(筆)": rt["含下午茶訂單數(筆)"],
            "合計_含午茶訂單(筆)": rs["含下午茶訂單數(筆)"] + rt["含下午茶訂單數(筆)"],
            "合計_含午茶間夜(房晚)": rs["含下午茶間夜(房晚)"] + rt["含下午茶間夜(房晚)"],
            "雙館_早餐預估(現場表)": tot_bf_est,
            "站前_早餐實際來客": rs["早餐實際來客數"],
            "主題_早餐實際來客": rt["早餐實際來客數"],
            "合計_早餐實際來客": tot_bf_act,
            "早餐到餐率(%)": round(tot_bf_act / tot_bf_est * 100, 1) if tot_bf_est > 0 else 0.0,
            "雙館_午茶預估(現場表)": tot_af_est,
            "站前_午茶實際來客": rs["下午茶實際來客數"],
            "主題_午茶實際來客": rt["下午茶實際來客數"],
            "合計_午茶實際來客": tot_af_act,
            "午茶到餐率(%)": round(tot_af_act / tot_af_est * 100, 1) if tot_af_est > 0 else 0.0,
            "4FHH實際來客": hh_act,
            "站前_早餐營收": rs["早餐總營收"],
            "主題_早餐營收": rt["早餐總營收"],
            "合計_早餐營收": tot_bf_rev,
            "站前_午茶營收": rs["下午茶總營收"],
            "主題_午茶營收": rt["下午茶總營收"],
            "合計_午茶營收": tot_at_rev,
            "現場加購餐飲費(EIS)": tot_walkin,
            "雙館餐飲認定總營收": tot_fnb_rev,
            "雙館月房租費(EIS)": tot_eis_room,
            "雙館月總營收(EIS)": tot_eis_rev,
            "含餐訂單帶動總房租": tot_meal_room_rev,
            "早餐佔總營收(%)": round(tot_bf_rev / tot_eis_rev * 100, 2) if tot_eis_rev > 0 else 0.0,
            "午茶佔總營收(%)": round(tot_at_rev / tot_eis_rev * 100, 2) if tot_eis_rev > 0 else 0.0,
            "餐飲合計佔總營收(%)": round(tot_fnb_rev / tot_eis_rev * 100, 2) if tot_eis_rev > 0 else 0.0,
            "含餐撬動客房營收(%)": round(tot_meal_room_rev / tot_eis_room * 100, 2) if tot_eis_room > 0 else 0.0,
            "ThePeak採購成本": peak_cost,
            "4FHH採購成本": hh_cost,
            "全餐飲總採購成本": tot_cost,
            "ThePeak食材成本率(%)": round(peak_cost / tot_fnb_rev * 100, 1) if tot_fnb_rev > 0 else 0.0,
            "ThePeak食材毛利": peak_profit,
            "ThePeak食材投報率(%)": round(peak_profit / peak_cost * 100, 1) if peak_cost > 0 else 0.0,
            "含4FHH整體食材毛利": all_profit,
            "含4FHH整體成本率(%)": round(tot_cost / tot_fnb_rev * 100, 1) if tot_fnb_rev > 0 else 0.0,
            "含4FHH整體投報率(%)": round(all_profit / tot_cost * 100, 1) if tot_cost > 0 else 0.0,
            "成本資料來源": c_m.get("peak_src", ""),
        })

        rows_cost.append({
            "月份": ym,
            "ThePeak採購成本": peak_cost,
            "ThePeak單據筆數": peak_rows_cnt,
            "4FHH採購成本": hh_cost,
            "4FHH單據筆數": hh_rows_cnt,
            "全餐飲總採購成本": tot_cost,
            "站前_Peak攤提": peak_cost_st,
            "主題_Peak攤提": peak_cost_th,
            "站前_4FHH攤提": hh_cost_st,
            "主題_4FHH攤提": hh_cost_th,
            "站前_總攤提成本": peak_cost_st + hh_cost_st,
            "主題_總攤提成本": peak_cost_th + hh_cost_th,
            "早餐單客食材成本(CB)": round(cb, 1),
            "午茶單客食材成本(CA)": round(ca, 1),
            "Peak綜合單客成本": round(peak_cost / tot_peak_guests, 1) if tot_peak_guests > 0 else 0.0,
            "4FHH單客平均成本": round(hh_cost / hh_act, 1) if hh_act > 0 else 0.0,
            "ThePeak食材成本率(%)": round(peak_cost / tot_fnb_rev * 100, 1) if tot_fnb_rev > 0 else 0.0,
            "全餐飲總成本率(%)": round(tot_cost / tot_fnb_rev * 100, 1) if tot_fnb_rev > 0 else 0.0,
            "成本資料來源": c_m.get("peak_src", ""),
        })

    return pd.DataFrame(rows_st), pd.DataFrame(rows_th), pd.DataFrame(rows_tot), pd.DataFrame(rows_cost), df


def build_owner_excel_bytes(
    meta: dict,
    df_st: pd.DataFrame,
    df_th: pd.DataFrame,
    df_tot: pd.DataFrame,
    df_cost: pd.DataFrame,
    df_ord_calc: pd.DataFrame,
    df_pur: pd.DataFrame,
    params_desc: dict,
) -> bytes:
    """
    產出 10 分頁業主稽核級 Excel 工作簿（openpyxl，記憶體輸出，營收與成本 100% 原單雙向可驗證）：
    - 00_導覽與口徑說明
    - 01_雙館月度總表與成本效益
    - 02_站前館月度統計
    - 03_主題館月度統計
    - 04_單含早400元專項核對
    - 05_站前館含餐訂單明細（每列內建 =人數×單價 公式）
    - 06_主題館含餐訂單明細（每列內建 =人數×單價 公式）
    - 07_每日實際來客明細
    - 08_餐飲成本統計分析（月度分攤、單客成本、供應商排行、前25大品項、金旭內控提醒）
    - 09_採購成本逐筆明細（3,366筆 The Peak + 4FHH 原始採購單據，底部 =SUM 對齊總表）
    """
    wb = Workbook()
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
    FMT_MONEY1 = "$#,##0.0"
    FMT_PCT1 = "0.0%"
    FMT_PCT2 = "0.00%"

    s_bf_p = int(params_desc["single_bf"])
    l_bf_p = int(params_desc["lounge_bf"])
    l_at_p = int(params_desc["lounge_at"])
    u_st = meta["unique_order_totals"]["站前館"]
    u_th = meta["unique_order_totals"]["主題館"]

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
            for cell in col_cells[2:]:
                val = cell.value
                if val is None or (isinstance(val, str) and val.startswith("=")):
                    continue
                s = str(val)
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
        "路徒 PLUS 行旅（站前館 & 主題館）2026/01–2026/11 早餐 & 下午茶收益與成本統計報告",
        f"資料基準日：{meta.get('as_of', '')} ｜ 定案口徑：單含早 NT${s_bf_p}/人、行政貴賓廳 早餐 NT${l_bf_p}/人 + 下午茶 NT${l_at_p}/人（不扣佣金，100% 金旭原單可驗證）"
    )

    ws0.cell(4, 1, "一、2026/01–2026/11 雙館核心收益與成本總覽（自動連動分頁公式）").font = font_sec
    for j, h in enumerate(["核心經營指標", "🏢 站前館", "🎪 主題館", "🏨 雙館合計", "計算公式 / 資料來源說明"], 1):
        c = ws0.cell(5, j, h)
        c.font = font_hdr
        c.fill = fill_hdr_blue
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border_cell
    ws0.row_dimensions[5].height = 24

    tot_r = 16
    # 嚴格對齊 Sheet 01 / Sheet 02 / Sheet 03 之欄位座標：
    # Sheet 02 & 03 共用座標：
    #   B:含早筆 C:含早間夜 D:行政廳早人次 E:單含早人次 F:金旭早總人次 G:含午筆 H:含午間夜 I:金旭午總人次
    #   K:早實際來客 N:午實際來客 R:早餐總營收 S:下午茶總營收 U:餐飲認定總營收 W:全館月總營收(EIS) AC:Peak攤提 AD:4FHH攤提
    # Sheet 01 座標：
    #   D:合計含早筆 E:合計含早間夜 H:合計含午筆 I:合計含午間夜 M:合計早實際來客 R:合計午實際來客 T:4FHH實際來客
    #   W:合計早餐營收 Z:合計午茶營收 AB:雙館餐飲認定總營收 AD:雙館月總營收(EIS) AJ:ThePeak採購成本 AK:4FHH採購成本
    kpi_rows = [
        ("含早餐不重複訂單數 (筆)", f"='02_站前館月度統計'!B{tot_r}", f"='03_主題館月度統計'!B{tot_r}", f"='01_雙館月度總表與成本效益'!D{tot_r}", "金旭有效訂單 (ACTV) 全期不重複訂房單號數", FMT_INT),
        ("含早餐間夜數 (房晚)", f"='02_站前館月度統計'!C{tot_r}", f"='03_主題館月度統計'!C{tot_r}", f"='01_雙館月度總表與成本效益'!E{tot_r}", "金旭含早餐服務房晚總計", FMT_INT),
        ("含下午茶不重複訂單數 (筆)", f"='02_站前館月度統計'!G{tot_r}", f"='03_主題館月度統計'!G{tot_r}", f"='01_雙館月度總表與成本效益'!H{tot_r}", "行政貴賓廳含下午茶全期不重複訂房單號數", FMT_INT),
        ("含下午茶間夜數 (房晚)", f"='02_站前館月度統計'!H{tot_r}", f"='03_主題館月度統計'!H{tot_r}", f"='01_雙館月度總表與成本效益'!I{tot_r}", "金旭含下午茶服務房晚總計", FMT_INT),
        ("早餐實際來客數 (人次)", f"='02_站前館月度統計'!K{tot_r}", f"='03_主題館月度統計'!K{tot_r}", f"='01_雙館月度總表與成本效益'!M{tot_r}", "現場 f&b_report 實際入場核銷早餐總人次", FMT_INT),
        ("下午茶實際來客數 (人次)", f"='02_站前館月度統計'!N{tot_r}", f"='03_主題館月度統計'!N{tot_r}", f"='01_雙館月度總表與成本效益'!R{tot_r}", "現場 f&b_report 實際入場核銷午茶總人次", FMT_INT),
        ("早餐認定總營收 (NT$)", f"='02_站前館月度統計'!R{tot_r}", f"='03_主題館月度統計'!R{tot_r}", f"='01_雙館月度總表與成本效益'!W{tot_r}", f"行政廳早人次×${l_bf_p} + 單含早人次×${s_bf_p}（不扣佣金）", FMT_MONEY),
        ("下午茶認定總營收 (NT$)", f"='02_站前館月度統計'!S{tot_r}", f"='03_主題館月度統計'!S{tot_r}", f"='01_雙館月度總表與成本效益'!Z{tot_r}", f"下午茶總人次×${l_at_p}（不扣佣金）", FMT_MONEY),
        ("餐飲認定總營收 (NT$)", f"='02_站前館月度統計'!U{tot_r}", f"='03_主題館月度統計'!U{tot_r}", f"='01_雙館月度總表與成本效益'!AB{tot_r}", "早餐總營收 + 下午茶總營收" + (" + 現場加購" if params_desc.get("include_walkin") else ""), FMT_MONEY),
        ("全館月結總營收 EIS03 (NT$)", f"='02_站前館月度統計'!W{tot_r}", f"='03_主題館月度統計'!W{tot_r}", f"='01_雙館月度總表與成本效益'!AD{tot_r}", "金旭官方 EIS03 1–11 月全館總收入", FMT_MONEY),
        ("餐飲營收佔全館總營收比 (%)", "=B14/B15", "=C14/C15", "=D14/D15", "餐飲認定總營收 ÷ 全館月結總營收 (收益比效益)", FMT_PCT2),
        ("37F The Peak 採購成本 (NT$)", f"='02_站前館月度統計'!AC{tot_r}", f"='03_主題館月度統計'!AC{tot_r}", f"='01_雙館月度總表與成本效益'!AJ{tot_r}", "1-10月會計總帳 + 11月採購日報（雙館依來客加權攤提）", FMT_MONEY),
        ("4F HH 歡飲時刻採購成本 (NT$)", f"='02_站前館月度統計'!AD{tot_r}", f"='03_主題館月度統計'!AD{tot_r}", f"='01_雙館月度總表與成本效益'!AK{tot_r}", f"1-10月會計總帳 + 11月日報（雙館 50/50 均分，零營收認列；全期實際來客 {int(df_tot['4FHH實際來客'].sum()):,} 人次）", FMT_MONEY),
        ("全餐飲合計採購成本 (NT$)", "=B17+B18", "=C17+C18", "=D17+D18", "The Peak + 4FHH 全部食材耗材採購總支出", FMT_MONEY),
        ("The Peak 食材採購毛利 (NT$)", "=B14-B17", "=C14-C17", "=D14-D17", "餐飲認定總營收 − The Peak 採購成本（未含人事水電）", FMT_MONEY),
        ("The Peak 食材投報率 (%)", "=IF(B17>0,(B14-B17)/B17,0)", "=IF(C17>0,(C14-C17)/C17,0)", "=IF(D17>0,(D14-D17)/D17,0)", "The Peak 食材毛利 ÷ The Peak 採購成本", FMT_PCT1),
        ("含 4FHH 整體食材毛利 (NT$)", "=B14-B19", "=C14-C19", "=D14-D19", "餐飲認定總營收 − (The Peak + 4FHH 總採購成本)", FMT_MONEY),
        ("含 4FHH 整體食材投報率 (%)", "=IF(B19>0,(B14-B19)/B19,0)", "=IF(C19>0,(C14-C19)/C19,0)", "=IF(D19>0,(D14-D19)/D19,0)", "納入免費 4FHH 採購成本後之全餐飲食材投報率（未含人事水電）", FMT_PCT1),
    ]
    for idx, (lbl, f_st, f_th, f_tot, desc, num_fmt) in enumerate(kpi_rows, start=6):
        ws0.cell(idx, 1, lbl).font = font_bold if any(k in lbl for k in ["總營收", "投報率", "毛利", "合計採購"]) else font_body
        for ci, val in [(2, f_st), (3, f_th), (4, f_tot)]:
            cc = ws0.cell(idx, ci, val)
            cc.font = font_tot if ci == 4 else font_body
            cc.number_format = num_fmt
            cc.alignment = Alignment(horizontal="right", vertical="center")
        ws0.cell(idx, 5, desc).font = font_note
        bg = fill_ok if "投報率" in lbl else (fill_zebra if idx % 2 == 1 else None)
        for ci in range(1, 6):
            ws0.cell(idx, ci).border = border_cell
            if bg:
                ws0.cell(idx, ci).fill = bg
        ws0.row_dimensions[idx].height = 20

    nav_start = 26
    ws0.cell(nav_start, 1, "二、本 Excel 報表 10 個分頁白話導覽（業主閱讀指南）").font = font_sec
    for j, h in enumerate(["分頁順序", "分頁名稱", "頁籤顏色", "這頁代表什麼？（白話說明）", "如何驗算 / 用途"], 1):
        c = ws0.cell(nav_start + 1, j, h)
        c.font = font_hdr
        c.fill = fill_hdr_teal
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border_cell
    ws0.row_dimensions[nav_start + 1].height = 24

    nav_items = [
        ("封面導覽", "00_導覽與口徑說明", "深藍色", "全期雙館總結論 KPI、各分頁白話導覽地圖與定案計價規則", "業主打開第一頁 1 分鐘掌握全局"),
        ("核心總表", "01_雙館月度總表與成本效益", "翠綠色", "2026/01–11 雙館合併之訂單數、來客數、早/午茶營收、月總營收收益比、Peak+4FHH成本與毛利", "經營會議主表（全動態公式）"),
        ("分館月表", "02_站前館月度統計", "靛藍色", "站前館獨立月表：清楚拆出「行政廳早×$250」與「單含早×$400」、實際來客、站前收益比與攤提成本", "站前館獨立績效與公式驗算"),
        ("分館月表", "03_主題館月度統計", "琥珀色", "主題館獨立月表：行政貴賓廳訂單、實際來客、主題館收益比與攤提成本", "主題館獨立績效與公式驗算"),
        ("專項核對", "04_單含早400元專項核對", "紫羅蘭", "專門檢視全部「單含早訂單（每人$400）」之逐月、逐通路房型彙總與逐筆單號明細", "一秒驗算單含早人數 × $400"),
        ("營收底稿", "05_站前館含餐訂單明細", "鐵灰色", "站前館每一筆金旭原單 (RV01)、服務日期、房型、人數與 =人數×單價 公式", "會計反查金旭原單（加總100%吻合02表）"),
        ("營收底稿", "06_主題館含餐訂單明細", "鐵灰色", "主題館每一筆金旭原單 (RV01)、服務日期、房型、人數與 =人數×單價 公式", "會計反查金旭原單（加總100%吻合03表）"),
        ("來客底稿", "07_每日實際來客明細", "金黃色", "2026/01/01–11/30 共 334 天，雙館每日早餐/下午茶預估 vs 實際來客數與 4FHH 來客", "核對現場 f&b_report 到餐率"),
        ("成本統計", "08_餐飲成本統計分析", "珊瑚紅", "The Peak & 4FHH 每月採購統計、雙館分攤、單客食材成本、供應商與前 25 大品項排行", "業主檢視餐飲成本結構與單客耗用"),
        ("成本底稿", "09_採購成本逐筆明細", "深棕色", "2026/01–11 共 3,366 筆 The Peak + 4FHH 原始採購單據明細（供應商/品名/單價/小計）", "財務逐筆核對採購帳（加總100%吻合08表）"),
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

    rule_start = nav_start + 2 + len(nav_items) + 1
    ws0.cell(rule_start, 1, "三、定案計算規則與對帳驗證聲明").font = font_sec
    rules_text = [
        f"1. 營收定價規則（不扣除 OTA 佣金）：①【單含早訂單】（金旭 HTHP 僅掛 BF 無 AT）一律按 早餐人數 × NT${s_bf_p:,} 計算營收；②【行政貴賓廳訂單】（金旭 HTHP 同時掛 BF+AT）一律按 早餐人數 × NT${l_bf_p:,} + 下午茶人數 × NT${l_at_p:,} 計算營收。",
        "2. 100% 金旭原單對齊：所有訂單與人次直接取自雙館金旭 HT2000 有效訂單 (ACTV) 之附加服務檔 HTHP（完整支援 HP08 指定單日服務日期），與金旭內建「附加服務明細報表」及現場 f&b_report 日期軸 100% 對齊零誤差。",
        f"3. 訂單筆數說明：各月列顯示「當月有服務之不重複訂房單號數」，1-11月合計列直接顯示「全期不重複訂房單號總數」（站前含早 {u_st['bf_orders_unique']:,} 筆、主題含早 {u_th['bf_orders_unique']:,} 筆，剔除跨月住宿重複計數）。",
        f"4. 採購成本統計：2026/01–10 取自官方會計總帳 (purchase_data 含稅小計)，2026/11 尚待會計關帳故暫以現場每日採購日報表暫結（依 6–10 月會計帳與日報歷史比值約 1.24 倍，11 月正式關帳後總成本可能再增約 $4.5 萬）。4FHH 為全館免費服務，零營收認列、成本 50/50 雙館均分；The Peak 依實際來客加權 (午茶權重 k={params_desc['k_val']}) 雙館攤提。所有毛利與投報率均為「食材採購毛利 / 食材投報率（未含人事水電）」。",
    ]
    for i, txt in enumerate(rules_text, start=rule_start + 1):
        ws0.merge_cells(start_row=i, start_column=1, end_row=i, end_column=5)
        c = ws0.cell(i, 1, txt)
        c.font = font_note
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws0.row_dimensions[i].height = 28

    ws0.column_dimensions["A"].width = 30
    ws0.column_dimensions["B"].width = 24
    ws0.column_dimensions["C"].width = 22
    ws0.column_dimensions["D"].width = 38
    ws0.column_dimensions["E"].width = 50

    # =========================================================================
    # Helper: 月度表產生器
    # =========================================================================
    def write_monthly_sheet(title, tab_color, banner_title, banner_sub, hdr_fill, cols_spec, df_src):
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
                val = rdata[key] if not callable(key) else key(r_num)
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
                val = tot_mode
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
    # Sheet 1: 01_雙館月度總表與成本效益 (A..AS = 45 欄)
    # =========================================================================
    tot_cols_spec = [
        ("月份", "月份", None, "label"),                                                                 # A
        ("站前含早訂單(筆)", "站前_含早訂單(筆)", FMT_INT, u_st["bf_orders_unique"]),                      # B (不重複總筆數)
        ("主題含早訂單(筆)", "主題_含早訂單(筆)", FMT_INT, u_th["bf_orders_unique"]),                      # C
        ("合計含早訂單(筆)", lambda r: f"=B{r}+C{r}", FMT_INT, lambda tr, sr, er: f"=B{tr}+C{tr}"),       # D
        ("合計含早間夜(房晚)", "合計_含早間夜(房晚)", FMT_INT, "sum"),                                     # E
        ("站前含午茶訂單(筆)", "站前_含午茶訂單(筆)", FMT_INT, u_st["at_orders_unique"]),                  # F
        ("主題含午茶訂單(筆)", "主題_含午茶訂單(筆)", FMT_INT, u_th["at_orders_unique"]),                  # G
        ("合計含午茶訂單(筆)", lambda r: f"=F{r}+G{r}", FMT_INT, lambda tr, sr, er: f"=F{tr}+G{tr}"),     # H
        ("合計含午茶間夜(房晚)", "合計_含午茶間夜(房晚)", FMT_INT, "sum"),                                 # I
        ("雙館早餐預估(現場表)", "雙館_早餐預估(現場表)", FMT_INT, "sum"),                                 # J
        ("站前早餐實際來客", "站前_早餐實際來客", FMT_INT, "sum"),                                         # K
        ("主題早餐實際來客", "主題_早餐實際來客", FMT_INT, "sum"),                                         # L
        ("合計早餐實際來客", lambda r: f"=K{r}+L{r}", FMT_INT, "sum"),                                    # M
        ("早餐到餐率(%)", lambda r: f"=IF(J{r}>0,M{r}/J{r},0)", FMT_PCT1, lambda tr, sr, er: f"=IF(J{tr}>0,M{tr}/J{tr},0)"), # N (加權！)
        ("雙館午茶預估(現場表)", "雙館_午茶預估(現場表)", FMT_INT, "sum"),                                 # O
        ("站前午茶實際來客", "站前_午茶實際來客", FMT_INT, "sum"),                                         # P
        ("主題午茶實際來客", "主題_午茶實際來客", FMT_INT, "sum"),                                         # Q
        ("合計午茶實際來客", lambda r: f"=P{r}+Q{r}", FMT_INT, "sum"),                                    # R
        ("午茶到餐率(%)", lambda r: f"=IF(O{r}>0,R{r}/O{r},0)", FMT_PCT1, lambda tr, sr, er: f"=IF(O{tr}>0,R{tr}/O{tr},0)"), # S (加權！)
        ("4FHH實際來客", "4FHH實際來客", FMT_INT, "sum"),                                                 # T
        ("站前早餐營收", "站前_早餐營收", FMT_MONEY, "sum"),                                              # U
        ("主題早餐營收", "主題_早餐營收", FMT_MONEY, "sum"),                                              # V
        ("合計早餐營收", lambda r: f"=U{r}+V{r}", FMT_MONEY, "sum"),                                      # W
        ("站前午茶營收", "站前_午茶營收", FMT_MONEY, "sum"),                                              # X
        ("主題午茶營收", "主題_午茶營收", FMT_MONEY, "sum"),                                              # Y
        ("合計午茶營收", lambda r: f"=X{r}+Y{r}", FMT_MONEY, "sum"),                                      # Z
        ("現場加購餐飲費(EIS)", "現場加購餐飲費(EIS)", FMT_MONEY, "sum"),                                 # AA
        ("雙館餐飲認定總營收", lambda r: f"=W{r}+Z{r}" + (f"+AA{r}" if params_desc.get("include_walkin") else ""), FMT_MONEY, "sum"), # AB
        ("雙館月房租費(EIS)", "雙館月房租費(EIS)", FMT_MONEY, "sum"),                                     # AC
        ("雙館月總營收(EIS)", "雙館月總營收(EIS)", FMT_MONEY, "sum"),                                     # AD
        ("含餐訂單帶動總房租", "含餐訂單帶動總房租", FMT_MONEY, "sum"),                                   # AE
        ("早餐佔月總營收(%)", lambda r: f"=IF(AD{r}>0,W{r}/AD{r},0)", FMT_PCT2, lambda tr, sr, er: f"=IF(AD{tr}>0,W{tr}/AD{tr},0)"),  # AF
        ("午茶佔月總營收(%)", lambda r: f"=IF(AD{r}>0,Z{r}/AD{r},0)", FMT_PCT2, lambda tr, sr, er: f"=IF(AD{tr}>0,Z{tr}/AD{tr},0)"),  # AG
        ("餐飲佔月總營收(%)", lambda r: f"=IF(AD{r}>0,AB{r}/AD{r},0)", FMT_PCT2, lambda tr, sr, er: f"=IF(AD{tr}>0,AB{tr}/AD{tr},0)"), # AH
        ("含餐撬動客房營收(%)", lambda r: f"=IF(AC{r}>0,AE{r}/AC{r},0)", FMT_PCT2, lambda tr, sr, er: f"=IF(AC{tr}>0,AE{tr}/AC{tr},0)"), # AI
        ("ThePeak採購成本", "ThePeak採購成本", FMT_MONEY, "sum"),                                         # AJ
        ("4FHH採購成本", "4FHH採購成本", FMT_MONEY, "sum"),                                               # AK
        ("全餐飲總採購成本", lambda r: f"=AJ{r}+AK{r}", FMT_MONEY, "sum"),                                # AL
        ("ThePeak食材成本率(%)", lambda r: f"=IF(AB{r}>0,AJ{r}/AB{r},0)", FMT_PCT1, lambda tr, sr, er: f"=IF(AB{tr}>0,AJ{tr}/AB{tr},0)"), # AM
        ("ThePeak食材毛利", lambda r: f"=AB{r}-AJ{r}", FMT_MONEY, "sum"),                                 # AN
        ("ThePeak食材投報率(%)", lambda r: f"=IF(AJ{r}>0,AN{r}/AJ{r},0)", FMT_PCT1, lambda tr, sr, er: f"=IF(AJ{tr}>0,AN{tr}/AJ{tr},0)"), # AO
        ("含4FHH整體食材毛利", lambda r: f"=AB{r}-AL{r}", FMT_MONEY, "sum"),                              # AP
        ("含4FHH整體成本率(%)", lambda r: f"=IF(AB{r}>0,AL{r}/AB{r},0)", FMT_PCT1, lambda tr, sr, er: f"=IF(AB{tr}>0,AL{tr}/AB{tr},0)"), # AQ
        ("含4FHH整體投報率(%)", lambda r: f"=IF(AL{r}>0,AP{r}/AL{r},0)", FMT_PCT1, lambda tr, sr, er: f"=IF(AL{tr}>0,AP{tr}/AL{tr},0)"), # AR
        ("成本資料來源", "成本資料來源", None, "1-10月會計總帳 + 11月日報暫結"),                            # AS
    ]
    write_monthly_sheet(
        "01_雙館月度總表與成本效益", "0F766E",
        "2026/01–2026/11 雙館早餐 & 下午茶收益、收益比與採購成本效益總表（站前館 + 主題館）",
        f"單含早 ${s_bf_p}/人 ｜ 行政貴賓廳 早${l_bf_p}/人 + 午${l_at_p}/人（不扣佣金）｜ 訂單合計列為全期不重複單號 ｜ 全表採用動態 Excel 公式",
        fill_hdr_teal, tot_cols_spec, df_tot
    )

    # =========================================================================
    # Sheet 2 & Sheet 3: 02_站前館月度統計 & 03_主題館月度統計 (完全對稱 35 欄 A..AI，內建 =人次×單價 公式！)
    # =========================================================================
    def make_hotel_cols_spec(u_dict):
        return [
            ("月份", "月份", None, "label"),                                                                 # A
            ("含早餐訂單(筆)", "含早餐訂單數(筆)", FMT_INT, u_dict["bf_orders_unique"]),                       # B
            ("含早餐間夜(房晚)", "含早餐間夜(房晚)", FMT_INT, "sum"),                                         # C
            ("行政廳早餐人次", "行政廳早餐人次", FMT_INT, "sum"),                                             # D
            ("單含早早餐人次", "單含早早餐人次", FMT_INT, "sum"),                                             # E
            ("金旭早餐總人次", lambda r: f"=D{r}+E{r}", FMT_INT, "sum"),                                      # F
            ("含午茶訂單(筆)", "含下午茶訂單數(筆)", FMT_INT, u_dict["at_orders_unique"]),                     # G
            ("含午茶間夜(房晚)", "含下午茶間夜(房晚)", FMT_INT, "sum"),                                       # H
            ("金旭午茶總人次", "金旭午茶總人次", FMT_INT, "sum"),                                             # I
            ("早餐預估(現場表)", "早餐預估來客(現場表)", FMT_INT, "sum"),                                     # J
            ("早餐實際來客數", "早餐實際來客數", FMT_INT, "sum"),                                             # K
            ("早餐到餐率(%)", lambda r: f"=IF(J{r}>0,K{r}/J{r},0)", FMT_PCT1, lambda tr, sr, er: f"=IF(J{tr}>0,K{tr}/J{tr},0)"), # L
            ("午茶預估(現場表)", "下午茶預估來客(現場表)", FMT_INT, "sum"),                                   # M
            ("午茶實際來客數", "下午茶實際來客數", FMT_INT, "sum"),                                           # N
            ("午茶到餐率(%)", lambda r: f"=IF(M{r}>0,N{r}/M{r},0)", FMT_PCT1, lambda tr, sr, er: f"=IF(M{tr}>0,N{tr}/M{tr},0)"), # O
            (f"行政廳早餐營收(${l_bf_p}/人)", lambda r: f"=D{r}*{l_bf_p}", FMT_MONEY, "sum"),                  # P
            (f"單含早早餐營收(${s_bf_p}/人)", lambda r: f"=E{r}*{s_bf_p}", FMT_MONEY, "sum"),                  # Q
            ("早餐總營收", lambda r: f"=P{r}+Q{r}", FMT_MONEY, "sum"),                                        # R
            (f"下午茶總營收(${l_at_p}/人)", lambda r: f"=I{r}*{l_at_p}", FMT_MONEY, "sum"),                   # S
            ("現場加購餐飲費(EIS)", "現場加購餐飲費(EIS)", FMT_MONEY, "sum"),                                 # T
            ("餐飲認定總營收", lambda r: f"=R{r}+S{r}" + (f"+T{r}" if params_desc.get("include_walkin") else ""), FMT_MONEY, "sum"), # U
            ("全館月房租費(EIS)", "全館月房租費(EIS)", FMT_MONEY, "sum"),                                     # V
            ("全館月總營收(EIS)", "全館月總營收(EIS)", FMT_MONEY, "sum"),                                     # W
            ("含餐訂單帶動總房租", "含餐訂單帶動總房租", FMT_MONEY, "sum"),                                   # X
            ("早餐佔全館總營收(%)", lambda r: f"=IF(W{r}>0,R{r}/W{r},0)", FMT_PCT2, lambda tr, sr, er: f"=IF(W{tr}>0,R{tr}/W{tr},0)"), # Y
            ("午茶佔全館總營收(%)", lambda r: f"=IF(W{r}>0,S{r}/W{r},0)", FMT_PCT2, lambda tr, sr, er: f"=IF(W{tr}>0,S{tr}/W{tr},0)"), # Z
            ("餐飲佔全館總營收(%)", lambda r: f"=IF(W{r}>0,U{r}/W{r},0)", FMT_PCT2, lambda tr, sr, er: f"=IF(W{tr}>0,U{tr}/W{tr},0)"), # AA
            ("含餐撬動客房營收(%)", lambda r: f"=IF(V{r}>0,X{r}/V{r},0)", FMT_PCT2, lambda tr, sr, er: f"=IF(V{tr}>0,X{tr}/V{tr},0)"), # AB
            ("ThePeak攤提成本", "ThePeak攤提成本", FMT_MONEY, "sum"),                                         # AC
            ("4FHH攤提成本(50%)", "4FHH攤提成本(50%)", FMT_MONEY, "sum"),                                     # AD
            ("餐飲總攤提成本", lambda r: f"=AC{r}+AD{r}", FMT_MONEY, "sum"),                                  # AE
            ("ThePeak食材毛利", lambda r: f"=U{r}-AC{r}", FMT_MONEY, "sum"),                                  # AF
            ("ThePeak食材投報率(%)", lambda r: f"=IF(AC{r}>0,AF{r}/AC{r},0)", FMT_PCT1, lambda tr, sr, er: f"=IF(AC{tr}>0,AF{tr}/AC{tr},0)"), # AG
            ("含4FHH整體食材毛利", lambda r: f"=U{r}-AE{r}", FMT_MONEY, "sum"),                               # AH
            ("含4FHH整體投報率(%)", lambda r: f"=IF(AE{r}>0,AH{r}/AE{r},0)", FMT_PCT1, lambda tr, sr, er: f"=IF(AE{tr}>0,AH{tr}/AE{tr},0)"),  # AI
        ]

    write_monthly_sheet(
        "02_站前館月度統計", "1E3A8A",
        f"【站前館】2026/01–2026/11 早餐 & 下午茶月度收益、收益比與攤提成本（單含早 ${s_bf_p} / 行政廳 ${l_bf_p}+${l_at_p}）",
        "所有營收欄位直接以 Excel 乘法公式 (=人次×單價) 運算，與分頁 05 逐筆原單明細 100% 零誤差吻合",
        fill_hdr_blue, make_hotel_cols_spec(u_st), df_st
    )
    write_monthly_sheet(
        "03_主題館月度統計", "B45309",
        f"【主題館】2026/01–2026/11 早餐 & 下午茶月度收益、收益比與攤提成本（單含早 ${s_bf_p} / 行政廳 ${l_bf_p}+${l_at_p}）",
        "所有營收欄位直接以 Excel 乘法公式 (=人次×單價) 運算，與分頁 06 逐筆原單明細 100% 零誤差吻合",
        fill_hdr_amber, make_hotel_cols_spec(u_th), df_th
    )

    # =========================================================================
    # Sheet 4: 04_單含早400元專項核對 (雙館所有單含早訂單一覽 + 公式驗算)
    # =========================================================================
    ws4 = wb.create_sheet("04_單含早400元專項核對")
    ws4.sheet_properties.tabColor = "5B21B6"
    df_sbf = df_ord_calc[df_ord_calc["track"] == "SINGLE_BF"].copy()
    style_banner(
        ws4, 14,
        f"【單含早訂單專項核對】一律按每人 NT${s_bf_p:,} 計算早餐營收（不扣除 OTA 佣金，100% 金旭原單可驗證）",
        f"共 {df_sbf['rv01'].nunique() if not df_sbf.empty else 0:,} 張不重複單含早訂單 / {int(df_sbf['bf_rn'].sum()) if not df_sbf.empty else 0:,} 間夜 / {int(df_sbf['bf_pax'].sum()) if not df_sbf.empty else 0:,} 人次"
    )
    if not df_sbf.empty:
        ws4.cell(4, 1, f"一、按「館別 × 銷售通路 × 房型」單含早訂單彙總（每人固定 NT${s_bf_p:,}）").font = font_sec
        agg_hdrs = ["館別", "銷售平台(通路)", "通路計價類別", "原始房型", "不重複訂單(筆)", "含早間夜(房晚)", "早餐總人次", "認定單價(NT$)", "單含早總營收(公式)"]
        for j, h in enumerate(agg_hdrs, 1):
            c = ws4.cell(5, j, h)
            c.font = font_hdr
            c.fill = fill_hdr_purple
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = border_cell
        ws4.row_dimensions[5].height = 26

        r_cur = 6
        for (h_nm, ch, basis, rt), g in df_sbf.groupby(["hotel", "ch_group", "rate_basis", "orig_rt"]):
            vals = [
                h_nm, ch, BASIS_ZH_MAP.get(basis, basis), rt,
                int(g["rv01"].nunique()), int(g["bf_rn"].sum()), int(g["bf_pax"].sum()),
                s_bf_p, f"=G{r_cur}*H{r_cur}"
            ]
            for j, v in enumerate(vals, 1):
                c = ws4.cell(r_cur, j, v)
                c.font = font_body
                c.border = border_cell
                if j in (5, 6, 7):
                    c.number_format = FMT_INT
                elif j in (8, 9):
                    c.number_format = FMT_MONEY
                if r_cur % 2 == 1:
                    c.fill = fill_zebra
            r_cur += 1

        ws4.cell(r_cur, 1, "單含早彙總合計").font = font_tot
        ws4.cell(r_cur, 5, int(df_sbf["rv01"].nunique())).font = font_tot
        ws4.cell(r_cur, 5).number_format = FMT_INT
        for j in (6, 7, 9):
            cl = get_column_letter(j)
            c = ws4.cell(r_cur, j, f"=SUM({cl}6:{cl}{r_cur-1})")
            c.font = font_tot
            c.number_format = FMT_INT if j <= 7 else FMT_MONEY
        ws4.cell(r_cur, 8, s_bf_p).font = font_tot
        ws4.cell(r_cur, 8).number_format = FMT_MONEY
        for j in range(1, 10):
            ws4.cell(r_cur, j).fill = fill_tot
            ws4.cell(r_cur, j).border = border_tot

        # 區塊 B：逐筆單含早服務明細（附底部 SUM 合計列！）
        det_start = r_cur + 2
        ws4.cell(det_start, 1, "二、單含早逐筆服務明細（每一列皆對應金旭單號 RV01，營收欄為 =人數×單價 公式）").font = font_sec
        det_hdrs = [
            "館別", "月份", "服務日期(用餐日)", "金旭單號(RV01)", "入住日(CI)", "退房日(CO)", "旅客姓名",
            "原始房型", "金旭專案(AC11)", "銷售通路", "通路類別", "含早間夜", "早餐人數", "認定單價", "單含早早餐營收"
        ]
        # 調整標題橫幅為 15 欄
        ws4.unmerge_cells("A1:N1")
        ws4.unmerge_cells("A2:N2")
        ws4.merge_cells("A1:O1")
        ws4.merge_cells("A2:O2")

        for j, h in enumerate(det_hdrs, 1):
            c = ws4.cell(det_start + 1, j, h)
            c.font = font_hdr
            c.fill = fill_hdr_slate
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = border_cell
        ws4.row_dimensions[det_start + 1].height = 26

        dr_first = det_start + 2
        dr = dr_first
        for rec in df_sbf.itertuples(index=False):
            row_vals = [
                rec.hotel, rec.ym, rec.service_date, str(rec.rv01), rec.ci_date, rec.co_date, rec.guest_name,
                rec.orig_rt, rec.ac11, rec.ch_group, BASIS_ZH_MAP.get(rec.rate_basis, rec.rate_basis),
                int(rec.bf_rn), int(rec.bf_pax), s_bf_p, f"=M{dr}*N{dr}"
            ]
            for j, v in enumerate(row_vals, 1):
                c = ws4.cell(dr, j, v)
                c.font = font_body
                c.border = border_cell
                if j in (12, 13):
                    c.number_format = FMT_INT
                elif j in (14, 15):
                    c.number_format = FMT_MONEY
            dr += 1

        ws4.cell(dr, 1, "單含早明細合計").font = font_tot
        for j in (12, 13, 15):
            cl = get_column_letter(j)
            c = ws4.cell(dr, j, f"=SUM({cl}{dr_first}:{cl}{dr-1})")
            c.font = font_tot
            c.number_format = FMT_INT if j <= 13 else FMT_MONEY
        for j in range(1, 16):
            ws4.cell(dr, j).fill = fill_tot
            ws4.cell(dr, j).border = border_tot
        ws4.freeze_panes = "A6"
        auto_width(ws4, min_w=10, max_w=26)

    # =========================================================================
    # Sheet 5 & 6: 雙館含餐訂單明細（100% 金旭 RV01 原單 + 每列真實 =人數×單價 公式！）
    # =========================================================================
    def write_order_detail_sheet(sheet_name, hotel_name):
        ws = wb.create_sheet(sheet_name)
        ws.sheet_properties.tabColor = "475569"
        sub = df_ord_calc[df_ord_calc["hotel"] == hotel_name].copy()
        hdrs = [
            "月份", "服務日期(用餐日)", "金旭單號(RV01)", "入住(CI)", "退房(CO)", "狀態", "房號", "旅客姓名",
            "原始房型", "實際房型", "金旭專案(AC11)", "銷售通路", "訂單類別",
            "含早間夜", "含午間夜", "早餐人數", "早餐單價", "認定早餐營收", "午茶人數", "午茶單價", "認定午茶營收", "當日餐飲營收合計", "歸屬含餐房租"
        ]
        style_banner(
            ws, len(hdrs),
            f"【{hotel_name}】2026/01–2026/11 含早餐 & 含下午茶逐筆服務稽核底稿（100% 金旭 HT2000 HTHP 原單）",
            f"共 {len(sub):,} 筆服務明細 / {sub['rv01'].nunique() if not sub.empty else 0:,} 張不重複訂房單號 ｜ 每列內建 =人數×單價 公式，底部 SUM 與月度表 100% 零誤差吻合"
        )
        for j, h in enumerate(hdrs, 1):
            c = ws.cell(4, j, h)
            c.font = font_hdr
            c.fill = fill_hdr_slate
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = border_cell
        ws.row_dimensions[4].height = 26

        r_num = 5
        for rec in sub.itertuples(index=False):
            bf_u = int(rec.calc_bf_unit) if int(rec.bf_pax) > 0 else 0
            at_u = int(rec.calc_at_unit) if int(rec.at_pax) > 0 else 0
            vals = [
                rec.ym, rec.service_date, str(rec.rv01), rec.ci_date, rec.co_date, rec.rv_status, str(rec.room_no or ""), rec.guest_name,
                rec.orig_rt, rec.cur_rt, rec.ac11, rec.ch_group, rec.track_label,
                int(rec.bf_rn), int(rec.at_rn),
                int(rec.bf_pax), bf_u, f"=P{r_num}*Q{r_num}",
                int(rec.at_pax), at_u, f"=S{r_num}*T{r_num}",
                f"=R{r_num}+U{r_num}", float(rec.room_rev)
            ]
            for j, v in enumerate(vals, 1):
                c = ws.cell(r_num, j, v)
                c.font = font_body
                if j in (14, 15, 16, 19):
                    c.number_format = FMT_INT
                elif j in (17, 18, 20, 21, 22, 23):
                    c.number_format = FMT_MONEY
            r_num += 1

        ws.cell(r_num, 1, f"{hotel_name} 明細合計").font = font_tot
        ws.cell(r_num, 3, f"不重複 {sub['rv01'].nunique():,} 筆").font = font_tot
        for j in (14, 15, 16, 18, 19, 21, 22, 23):
            cl = get_column_letter(j)
            c = ws.cell(r_num, j, f"=SUM({cl}5:{cl}{r_num-1})" if r_num > 5 else 0)
            c.font = font_tot
            c.number_format = FMT_INT if j in (14, 15, 16, 19) else FMT_MONEY
        for j in range(1, len(hdrs) + 1):
            ws.cell(r_num, j).fill = fill_tot
            ws.cell(r_num, j).border = border_tot
        ws.freeze_panes = "D5"
        ws.auto_filter.ref = f"A4:{get_column_letter(len(hdrs))}{max(4, r_num-1)}"
        widths = [10, 14, 13, 12, 12, 7, 8, 18, 10, 10, 26, 15, 23, 10, 10, 10, 10, 14, 10, 10, 14, 15, 14]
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
    # Sheet 8: 08_餐飲成本統計分析 (The Peak & 4FHH 月度分攤、單客成本、供應商與品項排行)
    # =========================================================================
    ws8 = wb.create_sheet("08_餐飲成本統計分析")
    ws8.sheet_properties.tabColor = "991B1B"
    style_banner(
        ws8, 15,
        "2026/01–2026/11 餐飲採購成本統計總覽（37F The Peak & 4F Happy Hour）",
        "1-10 月取自官方會計總帳 (purchase_data 含稅小計)，11 月取自現場每日採購日報表暫結；逐筆 3,366 張原單見分頁 09"
    )
    ws8.cell(4, 1, "一、每月採購成本、雙館攤提與單客平均食材成本統計").font = font_sec
    c_hdrs = [
        "月份", "ThePeak採購成本", "Peak單據數", "4FHH採購成本", "4FHH單據數", "全餐飲總採購成本",
        "站前Peak攤提", "主題Peak攤提", "站前4FHH攤提", "主題4FHH攤提",
        "早餐單客成本(CB)", "午茶單客成本(CA)", "4FHH單客成本", "全餐飲總成本率(%)", "成本資料來源"
    ]
    for j, h in enumerate(c_hdrs, 1):
        c = ws8.cell(5, j, h)
        c.font = font_hdr
        c.fill = fill_hdr_red
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border_cell
    ws8.row_dimensions[5].height = 28

    r8 = 6
    for idx_c, (_, rc) in enumerate(df_cost.iterrows()):
        vals = [
            rc["月份"], rc["ThePeak採購成本"], rc["ThePeak單據筆數"], rc["4FHH採購成本"], rc["4FHH單據筆數"],
            f"=B{r8}+D{r8}",
            rc["站前_Peak攤提"], rc["主題_Peak攤提"], rc["站前_4FHH攤提"], rc["主題_4FHH攤提"],
            rc["早餐單客食材成本(CB)"], rc["午茶單客食材成本(CA)"], rc["4FHH單客平均成本"],
            rc["全餐飲總成本率(%)"] / 100.0, rc["成本資料來源"]
        ]
        for j, v in enumerate(vals, 1):
            c = ws8.cell(r8, j, v)
            c.font = font_body
            c.border = border_cell
            if j in (2, 4, 6, 7, 8, 9, 10):
                c.number_format = FMT_MONEY
            elif j in (3, 5):
                c.number_format = FMT_INT
            elif j in (11, 12, 13):
                c.number_format = FMT_MONEY1
            elif j == 14:
                c.number_format = FMT_PCT1
            if idx_c % 2 == 1:
                c.fill = fill_zebra
        r8 += 1

    ws8.cell(r8, 1, "1-11月成本合計").font = font_tot
    for j in (2, 3, 4, 5, 6, 7, 8, 9, 10):
        cl = get_column_letter(j)
        c = ws8.cell(r8, j, f"=SUM({cl}6:{cl}{r8-1})")
        c.font = font_tot
        c.number_format = FMT_INT if j in (3, 5) else FMT_MONEY
    k_w = float(params_desc.get("k_val", 0.6))
    c_cb_tot = ws8.cell(
        r8, 11,
        f"=IF(('01_雙館月度總表與成本效益'!M16+{k_w}*'01_雙館月度總表與成本效益'!R16)>0,"
        f"B{r8}/('01_雙館月度總表與成本效益'!M16+{k_w}*'01_雙館月度總表與成本效益'!R16),0)"
    )
    c_cb_tot.font = font_tot
    c_cb_tot.number_format = FMT_MONEY1
    c_ca_tot = ws8.cell(r8, 12, f"=K{r8}*{k_w}")
    c_ca_tot.font = font_tot
    c_ca_tot.number_format = FMT_MONEY1
    c_hh_tot = ws8.cell(r8, 13, f"=IF('01_雙館月度總表與成本效益'!T16>0,D{r8}/'01_雙館月度總表與成本效益'!T16,0)")
    c_hh_tot.font = font_tot
    c_hh_tot.number_format = FMT_MONEY1
    ws8.cell(r8, 14, "='01_雙館月度總表與成本效益'!AQ16").font = font_tot
    ws8.cell(r8, 14).number_format = FMT_PCT1
    ws8.cell(r8, 15, "1-10月會計總帳 + 11月日報暫結").font = font_tot
    for j in range(1, 16):
        ws8.cell(r8, j).fill = fill_tot
        ws8.cell(r8, j).border = border_tot

    if df_pur is not None and not df_pur.empty:
        df_p2 = df_pur.copy()
        df_p2["amount"] = pd.to_numeric(df_p2["amount"], errors="coerce").fillna(0.0)
        df_p2["supplier"] = df_p2["supplier"].fillna("—").replace("", "—")

        # 區塊二：供應商採購金額統計排行
        r8 += 2
        ws8.cell(r8, 1, "二、2026/01–2026/11 餐飲供應商採購金額統計排行（The Peak & 4FHH）").font = font_sec
        r8 += 1
        sup_hdrs = ["排名", "部門單位", "供應商名稱", "採購單據筆數", "合計採購金額(NT$)", "佔該單位總採購比(%)"]
        for j, h in enumerate(sup_hdrs, 1):
            c = ws8.cell(r8, j, h)
            c.font = font_hdr
            c.fill = fill_hdr_teal
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = border_cell
        r8 += 1
        unit_totals = df_p2.groupby("unit")["amount"].sum().to_dict()
        sup_agg = (
            df_p2.groupby(["unit", "supplier"], as_index=False)
            .agg(cnt=("amount", "count"), amt=("amount", "sum"))
            .sort_values(["unit", "amt"], ascending=[False, False])
        )
        sup_first_r = r8
        for rk, it in enumerate(sup_agg.itertuples(index=False), 1):
            utot = unit_totals.get(it.unit, 1.0)
            vals = [rk, "37F The Peak" if it.unit == "THE_PEAK" else "4F Happy Hour", it.supplier, int(it.cnt), round(float(it.amt), 0), float(it.amt) / utot if utot > 0 else 0.0]
            for j, v in enumerate(vals, 1):
                c = ws8.cell(r8, j, v)
                c.font = font_body
                c.border = border_cell
                if j in (1, 4):
                    c.number_format = FMT_INT
                elif j == 5:
                    c.number_format = FMT_MONEY
                elif j == 6:
                    c.number_format = FMT_PCT1
            r8 += 1
        if r8 > sup_first_r:
            ws8.cell(r8, 2, "供應商採購總計").font = font_tot
            c_scnt = ws8.cell(r8, 4, f"=SUM(D{sup_first_r}:D{r8-1})")
            c_scnt.font = font_tot
            c_scnt.number_format = FMT_INT
            c_samt = ws8.cell(r8, 5, f"=SUM(E{sup_first_r}:E{r8-1})")
            c_samt.font = font_tot
            c_samt.number_format = FMT_MONEY
            for j in range(1, 7):
                ws8.cell(r8, j).fill = fill_tot
                ws8.cell(r8, j).border = border_tot
            r8 += 1

        # 區塊三：各單位前 25 大採購品項統計
        for unit_code, unit_lbl in [("THE_PEAK", "37F The Peak"), ("4FHH", "4F Happy Hour")]:
            r8 += 2
            ws8.cell(r8, 1, f"三、【{unit_lbl}】前 25 大採購品項支出排行").font = font_sec
            r8 += 1
            p_hdrs = ["排名", "品項名稱", "主要供應商", "採購次數", "合計採購金額(NT$)", "佔該單位總支出(%)"]
            for j, h in enumerate(p_hdrs, 1):
                c = ws8.cell(r8, j, h)
                c.font = font_hdr
                c.fill = fill_hdr_slate
                c.alignment = Alignment(horizontal="center", vertical="center")
                c.border = border_cell
            r8 += 1
            sub_u = df_p2[df_p2["unit"] == unit_code]
            utot = unit_totals.get(unit_code, 1.0)
            top25 = (
                sub_u.groupby("item_name", as_index=False)
                .agg(supplier=("supplier", lambda s: s.mode().iloc[0] if not s.mode().empty else "—"),
                     cnt=("amount", "count"),
                     amt=("amount", "sum"))
                .sort_values("amt", ascending=False)
                .head(25)
            )
            for rk, it in enumerate(top25.itertuples(index=False), 1):
                vals = [rk, it.item_name, it.supplier, int(it.cnt), round(float(it.amt), 0), float(it.amt) / utot if utot > 0 else 0.0]
                for j, v in enumerate(vals, 1):
                    c = ws8.cell(r8, j, v)
                    c.font = font_body
                    c.border = border_cell
                    if j in (1, 4):
                        c.number_format = FMT_INT
                    elif j == 5:
                        c.number_format = FMT_MONEY
                    elif j == 6:
                        c.number_format = FMT_PCT1
                r8 += 1

    # 區塊四：金旭內控稽核備查（11 筆專案寫行政廳但 HTHP 未掛餐）
    alerts = meta.get("missing_hthp_alerts", [])
    if alerts:
        r8 += 2
        ws8.cell(r8, 1, f"四、金旭內控備查：專案名稱寫「含行政貴賓廳」但 HTHP 未掛載 BF/AT 之訂單（共 {len(alerts)} 筆，未計入主表以維持 100% 符合 HTHP）").font = font_sec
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

    # =========================================================================
    # Sheet 9: 09_採購成本逐筆明細 (3,366 筆原始採購單據，100% 可驗證！)
    # =========================================================================
    ws9 = wb.create_sheet("09_採購成本逐筆明細")
    ws9.sheet_properties.tabColor = "7C2D12"
    pur_hdrs = ["月份", "採購日期", "歸屬單位", "原始部門欄", "供應商", "品項名稱", "規格說明", "數量", "單位", "單價(含稅)", "小計金額(NT$)", "資料來源"]
    style_banner(
        ws9, len(pur_hdrs),
        "2026/01–2026/11 餐飲採購成本逐筆原始單據底稿（37F The Peak & 4F Happy Hour）",
        f"共 {len(df_pur) if df_pur is not None else 0:,} 筆採購明細 ｜ 底部 SUM 合計與分頁 01 及分頁 08 完全吻合"
    )
    for j, h in enumerate(pur_hdrs, 1):
        c = ws9.cell(4, j, h)
        c.font = font_hdr
        c.fill = fill_hdr_red
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border_cell
    ws9.row_dimensions[4].height = 24

    r9 = 5
    if df_pur is not None and not df_pur.empty:
        for rec in df_pur.itertuples(index=False):
            vals = [
                rec.ym, rec.date,
                "37F The Peak" if rec.unit == "THE_PEAK" else "4F Happy Hour",
                str(rec.dept_raw or ""), str(rec.supplier or "—"), str(rec.item_name or ""), str(rec.spec or ""),
                float(rec.qty or 0), str(rec.uom or ""), float(rec.unit_price or 0), float(rec.amount or 0), str(rec.source or "")
            ]
            for j, v in enumerate(vals, 1):
                c = ws9.cell(r9, j, v)
                c.font = font_body
                if j == 8:
                    c.number_format = "#,##0.##"
                elif j in (10, 11):
                    c.number_format = FMT_MONEY
            r9 += 1

    ws9.cell(r9, 1, "採購明細總計").font = font_tot
    c_tot9 = ws9.cell(r9, 11, f"=SUM(K5:K{r9-1})" if r9 > 5 else 0)
    c_tot9.font = font_tot
    c_tot9.number_format = FMT_MONEY
    for j in range(1, len(pur_hdrs) + 1):
        ws9.cell(r9, j).fill = fill_tot
        ws9.cell(r9, j).border = border_tot
    ws9.freeze_panes = "D5"
    ws9.auto_filter.ref = f"A4:L{max(4, r9-1)}"
    widths9 = [10, 13, 16, 18, 18, 28, 20, 10, 10, 13, 15, 28]
    for idx_w, w in enumerate(widths9, 1):
        ws9.column_dimensions[get_column_letter(idx_w)].width = w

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
    """主入口：渲染 2026/01–2026/11 雙館早餐 & 下午茶收益與成本統計專案頁面 (v2 定案版)。"""
    meta, df_ord, df_pur = load_fnb_roi_snapshot()

    as_of_str = meta.get("as_of", "尚未建立快照") if meta else "尚未建立快照"
    st.markdown(f"""
    <div style="background:linear-gradient(135deg, #1e293b 0%, #0f172a 100%);
                border-left:6px solid #f59e0b; border-radius:12px; padding:20px 24px;
                margin-bottom:16px; color:#f8fafc;">
        <div style="font-size:22px; font-weight:800; letter-spacing:0.3px;">
            🥐 專案：2026/01–2026/11 雙館早餐 & 下午茶收益與成本統計分析
        </div>
        <div style="font-size:13px; color:#cbd5e1; margin-top:6px;">
            <b>站前館 × 主題館 雙館獨立分列＋合計</b> ｜ 定案口徑：<b>單含早 $400/人、行政貴賓廳 早$250 + 午$250/人（不扣佣金）</b> ｜ 100% 金旭 HTHP 原單可驗證 ｜ 完整呈現 The Peak + 4FHH 採購成本 ｜ 快照時間：{as_of_str}
        </div>
    </div>
    """, unsafe_allow_html=True)

    if meta is None or df_ord.empty or "service_date" not in df_ord.columns:
        st.warning("⚠️ 尚未載入 v2 定案版快照，請點擊下方按鈕更新。")
        if st.button("🔄 立即從金旭 PMS 與 Google Sheets 建立驗證快照（區網專用）", type="primary"):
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

    with st.expander("⚙️ 計價參數與成本攤提設定（預設已鎖定：單含早 $400 / 行政廳 早$250+午$250，不扣佣金）", expanded=False):
        c_p1, c_p2, c_p3 = st.columns([1.2, 1.3, 1.3])
        with c_p1:
            st.markdown("**單含早訂單定價（不扣佣金）**")
            single_bf = st.number_input("單含早早餐單價 (NT$/人)", min_value=0, max_value=2000, value=400, step=10, key="fnb_v2_sbf")
            include_walkin = st.checkbox(
                "併入金旭 EIS 現場加購「餐飲費」（雙館 1-11月 $100,010）",
                value=False,
                key="fnb_v2_walkin",
            )
        with c_p2:
            st.markdown("**行政貴賓廳訂單定價（不扣佣金）**")
            lounge_bf = st.number_input("行政貴賓廳－早餐單價 (NT$/人)", min_value=0, max_value=2000, value=250, step=10, key="fnb_v2_lbf")
            lounge_at = st.number_input("行政貴賓廳－下午茶單價 (NT$/人)", min_value=0, max_value=2000, value=250, step=10, key="fnb_v2_lat")
            st.caption(f"💡 雙人房 1 天：早 ${lounge_bf*2:,} + 午 ${lounge_at*2:,} = **${(lounge_bf+lounge_at)*2:,}**")
        with c_p3:
            st.markdown("**雙館採購成本分攤與快照同步**")
            k_val = st.slider(
                "午茶相對早餐單客成本權重 (k)", min_value=0.2, max_value=1.0, value=0.6, step=0.05, key="fnb_v2_k",
                help="The Peak 採購成本按雙館實際來客加權分攤（預設午茶單客成本為早餐之 0.6 倍）；4FHH 固定 50/50 雙館均分。"
            )
            if st.button("🔄 區網重拉金旭 & Sheets 快照", use_container_width=True, key="fnb_v2_refresh"):
                with st.spinner("唯讀重拉雙館金旭 HT2000 與 Google Sheets 中..."):
                    try:
                        import fnb_roi_extractor
                        fnb_roi_extractor.run_fnb_roi_extraction(save_files=True)
                        load_fnb_roi_snapshot.clear()
                        st.success("✅ 已成功更新至最新驗證快照！")
                        st.rerun()
                    except Exception as e:
                        st.warning(f"⚠️ 目前無法直連飯店區網 SQL Server，續用最新驗證快照 ({as_of_str})。原因：{e}")

    df_st, df_th, df_tot, df_cost, df_ord_calc = compute_monthly_tables(
        meta=meta,
        df_ord=df_ord,
        single_bf_price=int(single_bf),
        lounge_bf_price=int(lounge_bf),
        lounge_at_price=int(lounge_at),
        include_walkin_fnb=include_walkin,
        k_af_weight=float(k_val),
    )

    params_desc = {
        "single_bf": int(single_bf),
        "lounge_bf": int(lounge_bf),
        "lounge_at": int(lounge_at),
        "include_walkin": include_walkin,
        "k_val": float(k_val),
    }

    # 全期 1-11 月核心彙總
    tot_fnb_rev = int(df_tot["雙館餐飲認定總營收"].sum())
    tot_bf_rev = int(df_tot["合計_早餐營收"].sum())
    tot_at_rev = int(df_tot["合計_午茶營收"].sum())
    st_fnb_rev = int(df_st["餐飲認定總營收"].sum())
    th_fnb_rev = int(df_th["餐飲認定總營收"].sum())

    tot_bf_rn = int(df_tot["合計_含早間夜(房晚)"].sum())
    tot_at_rn = int(df_tot["合計_含午茶間夜(房晚)"].sum())
    u_st_bf = meta["unique_order_totals"]["站前館"]["bf_orders_unique"]
    u_th_bf = meta["unique_order_totals"]["主題館"]["bf_orders_unique"]
    u_st_at = meta["unique_order_totals"]["站前館"]["at_orders_unique"]
    u_th_at = meta["unique_order_totals"]["主題館"]["at_orders_unique"]

    tot_bf_act = int(df_tot["合計_早餐實際來客"].sum())
    tot_af_act = int(df_tot["合計_午茶實際來客"].sum())
    tot_hh_act = int(df_tot["4FHH實際來客"].sum())

    tot_eis_rev = int(df_tot["雙館月總營收(EIS)"].sum())
    tot_eis_room = int(df_tot["雙館月房租費(EIS)"].sum())
    tot_meal_room_rev = int(df_tot["含餐訂單帶動總房租"].sum())
    fnb_rev_share = (tot_fnb_rev / tot_eis_rev * 100) if tot_eis_rev > 0 else 0.0
    room_pull_share = (tot_meal_room_rev / tot_eis_room * 100) if tot_eis_room > 0 else 0.0

    tot_peak_cost = int(df_tot["ThePeak採購成本"].sum())
    tot_hh_cost = int(df_tot["4FHH採購成本"].sum())
    tot_all_cost = tot_peak_cost + tot_hh_cost
    peak_profit = tot_fnb_rev - tot_peak_cost
    all_profit = tot_fnb_rev - tot_all_cost
    peak_roi = (peak_profit / tot_peak_cost * 100) if tot_peak_cost > 0 else 0.0
    all_roi = (all_profit / tot_all_cost * 100) if tot_all_cost > 0 else 0.0
    all_cost_rate = (tot_all_cost / tot_fnb_rev * 100) if tot_fnb_rev > 0 else 0.0

    # 4 欄 Executive KPI 卡
    k1, k2, k3, k4 = st.columns(4)
    k1.markdown(_kpi_card_html(
        "💰 雙館 1–11 月餐飲認定總營收",
        f"NT$ {tot_fnb_rev:,}",
        f"🥐 早餐 <b>${tot_bf_rev:,}</b> ｜ 🍰 午茶 <b>${tot_at_rev:,}</b><br>"
        f"🏢 站前 <b>${st_fnb_rev:,}</b> ｜ 🎪 主題 <b>${th_fnb_rev:,}</b>",
        "#2563eb"
    ), unsafe_allow_html=True)
    k2.markdown(_kpi_card_html(
        "🧾 含餐訂單數 & 實際來客數",
        f"{u_st_bf + u_th_bf:,} 筆 / {tot_bf_rn:,} 晚",
        f"站前 <b>{u_st_bf:,}</b> 筆 ｜ 主題 <b>{u_th_bf:,}</b> 筆（含午茶共 {tot_at_rn:,} 晚）<br>"
        f"實際來客：早 <b>{tot_bf_act:,}</b> ｜ 午 <b>{tot_af_act:,}</b> ｜ HH <b>{tot_hh_act:,}</b> 人",
        "#f59e0b"
    ), unsafe_allow_html=True)
    k3.markdown(_kpi_card_html(
        "📈 對應每月營收之收益比效益",
        f"{fnb_rev_share:.2f}%",
        f"對比雙館 EIS 總營收 <b>NT$ {tot_eis_rev/1e8:.2f} 億</b><br>"
        f"含餐訂單撬動全館房租佔比：<b>{room_pull_share:.1f}%</b>",
        "#10b981"
    ), unsafe_allow_html=True)
    k4.markdown(_kpi_card_html(
        "🛒 餐飲總採購成本 & 食材投報率",
        f"NT$ {tot_all_cost:,}",
        f"37F Peak <b>${tot_peak_cost:,}</b> ＋ 4FHH <b>${tot_hh_cost:,}</b> (總成本率 {all_cost_rate:.1f}%)<br>"
        f"食材毛利 <b>${all_profit:,}</b> ｜ Peak <b>{peak_roi:+.1f}%</b> / 含HH <b>{all_roi:+.1f}%</b>",
        "#7c3aed"
    ), unsafe_allow_html=True)

    st.markdown("<div style='height:14px'></div>", unsafe_allow_html=True)

    tab1, tab2, tab3, tab4, tab5 = st.tabs([
        "📊 雙館總覽與月度收益比",
        "🏢 站前館 vs 🎪 主題館（分館獨立）",
        "💰 餐飲採購成本深度統計 (Peak & 4FHH)",
        "🔎 單含早 $400 專項 & 金旭原單查核",
        "📥 一鍵下載業主 Excel (10分頁)",
    ])

    # =========================================================================
    # TAB 1: 雙館總覽與月度收益比
    # =========================================================================
    with tab1:
        st.subheader("📊 2026/01–2026/11 雙館餐飲營收、採購成本與收益比走勢")
        c_ch1, c_ch2 = st.columns(2)
        with c_ch1:
            fig1 = go.Figure()
            fig1.add_trace(go.Bar(name="站前早餐營收", x=df_tot["月份"], y=df_tot["站前_早餐營收"], marker_color="#2563eb"))
            fig1.add_trace(go.Bar(name="主題早餐營收", x=df_tot["月份"], y=df_tot["主題_早餐營收"], marker_color="#60a5fa"))
            fig1.add_trace(go.Bar(name="站前午茶營收", x=df_tot["月份"], y=df_tot["站前_午茶營收"], marker_color="#f59e0b"))
            fig1.add_trace(go.Bar(name="主題午茶營收", x=df_tot["月份"], y=df_tot["主題_午茶營收"], marker_color="#fcd34d"))
            fig1.add_trace(go.Scatter(name="37F The Peak 採購成本", x=df_tot["月份"], y=df_tot["ThePeak採購成本"],
                                      mode="lines+markers", line=dict(color="#ef4444", width=3)))
            fig1.add_trace(go.Scatter(name="Peak + 4FHH 總採購成本", x=df_tot["月份"], y=df_tot["全餐飲總採購成本"],
                                      mode="lines+markers", line=dict(color="#7c3aed", width=3, dash="dot")))
            fig1.update_layout(
                barmode="stack", title="月度餐飲認定營收（分館分餐期）vs 採購成本",
                yaxis_title="金額 (NT$)", height=400, hovermode="x unified",
                legend=dict(orientation="h", yanchor="bottom", y=-0.35, x=0)
            )
            st.plotly_chart(fig1, use_container_width=True)

        with c_ch2:
            fig2 = go.Figure()
            fig2.add_trace(go.Scatter(name="The Peak 食材投報率 (%)", x=df_tot["月份"], y=df_tot["ThePeak食材投報率(%)"],
                                      mode="lines+markers+text", text=[f"{v:.0f}%" for v in df_tot["ThePeak食材投報率(%)"]],
                                      textposition="top center", line=dict(color="#10b981", width=3)))
            fig2.add_trace(go.Scatter(name="含 4FHH 整體食材投報率 (%)", x=df_tot["月份"], y=df_tot["含4FHH整體投報率(%)"],
                                      mode="lines+markers+text", text=[f"{v:.0f}%" for v in df_tot["含4FHH整體投報率(%)"]],
                                      textposition="bottom center", line=dict(color="#8b5cf6", width=3)))
            fig2.add_trace(go.Bar(name="餐飲佔全館總營收收益比 (%)", x=df_tot["月份"], y=df_tot["餐飲合計佔總營收(%)"],
                                  yaxis="y2", marker_color="rgba(37, 99, 235, 0.22)"))
            fig2.update_layout(
                title="月度食材採購投報率 (%) 與全館營收收益比 (%) 趨勢",
                yaxis=dict(title="食材採購投報率 (%)"),
                yaxis2=dict(title="佔全館總營收 (%)", overlaying="y", side="right",
                            range=[0, max(5.0, float(df_tot["餐飲合計佔總營收(%)"].max()) * 1.4)]),
                height=400, hovermode="x unified",
                legend=dict(orientation="h", yanchor="bottom", y=-0.35, x=0)
            )
            st.plotly_chart(fig2, use_container_width=True)

        st.markdown("#### 📋 雙館合計月度經營與成本效益總表（2026/01–2026/11）")
        disp_cols_tot = [
            "月份", "合計_含早訂單(筆)", "合計_含早間夜(房晚)", "合計_含午茶訂單(筆)", "合計_含午茶間夜(房晚)",
            "合計_早餐實際來客", "早餐到餐率(%)", "合計_午茶實際來客", "午茶到餐率(%)", "4FHH實際來客",
            "合計_早餐營收", "合計_午茶營收", "雙館餐飲認定總營收",
            "雙館月總營收(EIS)", "餐飲合計佔總營收(%)", "含餐撬動客房營收(%)",
            "ThePeak採購成本", "4FHH採購成本", "全餐飲總採購成本",
            "含4FHH整體食材毛利", "ThePeak食材投報率(%)", "含4FHH整體投報率(%)", "成本資料來源"
        ]
        df_tot_show = df_tot[disp_cols_tot].copy()
        sum_row = {c: "" for c in disp_cols_tot}
        sum_row["月份"] = "1-11月合計"
        sum_row["合計_含早訂單(筆)"] = u_st_bf + u_th_bf
        sum_row["合計_含午茶訂單(筆)"] = u_st_at + u_th_at
        for c in ["合計_含早間夜(房晚)", "合計_含午茶間夜(房晚)", "合計_早餐實際來客", "合計_午茶實際來客", "4FHH實際來客",
                  "合計_早餐營收", "合計_午茶營收", "雙館餐飲認定總營收", "雙館月總營收(EIS)",
                  "ThePeak採購成本", "4FHH採購成本", "全餐飲總採購成本", "含4FHH整體食材毛利"]:
            sum_row[c] = int(df_tot[c].sum())
        tot_bf_e = int(df_tot["雙館_早餐預估(現場表)"].sum())
        tot_af_e = int(df_tot["雙館_午茶預估(現場表)"].sum())
        sum_row["早餐到餐率(%)"] = round(tot_bf_act / tot_bf_e * 100, 1) if tot_bf_e > 0 else 0.0
        sum_row["午茶到餐率(%)"] = round(tot_af_act / tot_af_e * 100, 1) if tot_af_e > 0 else 0.0
        sum_row["餐飲合計佔總營收(%)"] = round(fnb_rev_share, 2)
        sum_row["含餐撬動客房營收(%)"] = round(room_pull_share, 2)
        sum_row["ThePeak食材投報率(%)"] = round(peak_roi, 1)
        sum_row["含4FHH整體投報率(%)"] = round(all_roi, 1)
        sum_row["成本資料來源"] = "1-10月會計總帳 + 11月日報暫結"
        df_tot_show = pd.concat([df_tot_show, pd.DataFrame([sum_row])], ignore_index=True)

        fmt_tot = {
            c: "{:,.0f}" for c in disp_cols_tot
            if c not in ("月份", "成本資料來源") and "(%)" not in c
        }
        fmt_tot.update({
            "早餐到餐率(%)": "{:.1f}%",
            "午茶到餐率(%)": "{:.1f}%",
            "餐飲合計佔總營收(%)": "{:.2f}%",
            "含餐撬動客房營收(%)": "{:.2f}%",
            "ThePeak食材投報率(%)": "{:+.1f}%",
            "含4FHH整體投報率(%)": "{:+.1f}%",
        })
        st.dataframe(df_tot_show.style.format(fmt_tot), use_container_width=True, hide_index=True)
        st.caption(
            f"📌 註：合計列「訂單(筆)」為 1–11 月全期不重複訂房單號總數（站前含早 **{u_st_bf:,}** + 主題含早 **{u_th_bf:,}** = **{u_st_bf+u_th_bf:,} 筆**）；"
            f"所有毛利與投報率均為「食材與耗材採購毛利／投報率（未含人事薪資與水電）」。"
        )

    # =========================================================================
    # TAB 2: 站前館 vs 主題館（分館獨立）
    # =========================================================================
    with tab2:
        st.subheader("🏢 站前館 vs 🎪 主題館 雙館獨立統計與分攤成本對比")
        fig_cmp = go.Figure()
        fig_cmp.add_trace(go.Bar(name="🏢 站前館餐飲總營收", x=df_st["月份"], y=df_st["餐飲認定總營收"], marker_color="#2563eb"))
        fig_cmp.add_trace(go.Bar(name="🎪 主題館餐飲總營收", x=df_th["月份"], y=df_th["餐飲認定總營收"], marker_color="#f59e0b"))
        fig_cmp.add_trace(go.Scatter(name="🏢 站前總攤提成本", x=df_st["月份"], y=df_st["餐飲總攤提成本"], mode="lines+markers", line=dict(color="#1d4ed8", dash="dot")))
        fig_cmp.add_trace(go.Scatter(name="🎪 主題總攤提成本", x=df_th["月份"], y=df_th["餐飲總攤提成本"], mode="lines+markers", line=dict(color="#b45309", dash="dot")))
        fig_cmp.update_layout(barmode="group", title="各月雙館餐飲認定總營收 vs 攤提總成本（NT$）", yaxis_title="NT$", height=350, hovermode="x unified")
        st.plotly_chart(fig_cmp, use_container_width=True)

        def _render_hotel_table(df_h, h_title, u_dict):
            st.markdown(f"#### {h_title}")
            cols = [
                "月份", "含早餐訂單數(筆)", "含早餐間夜(房晚)", "行政廳早餐人次", "單含早早餐人次", "金旭早餐總人次",
                "含下午茶訂單數(筆)", "含下午茶間夜(房晚)", "金旭午茶總人次",
                "早餐實際來客數", "早餐到餐率(%)", "下午茶實際來客數", "下午茶到餐率(%)",
                "行政廳早餐營收", "單含早早餐營收", "早餐總營收", "下午茶總營收", "餐飲認定總營收",
                "全館月總營收(EIS)", "餐飲總營收佔月總營收(%)", "含餐訂單撬動客房營收佔比(%)",
                "ThePeak攤提成本", "4FHH攤提成本(50%)", "餐飲總攤提成本", "含4FHH整體食材毛利", "含4FHH整體投報率(%)"
            ]
            dshow = df_h[cols].copy()
            sr = {c: "" for c in cols}
            sr["月份"] = "1-11月合計"
            for c in cols:
                if c != "月份" and "(%)" not in c:
                    sr[c] = int(df_h[c].sum())
            sr["含早餐訂單數(筆)"] = u_dict["bf_orders_unique"]
            sr["含下午茶訂單數(筆)"] = u_dict["at_orders_unique"]
            bf_e = int(df_h["早餐預估來客(現場表)"].sum())
            af_e = int(df_h["下午茶預估來客(現場表)"].sum())
            sr["早餐到餐率(%)"] = round(df_h["早餐實際來客數"].sum() / bf_e * 100, 1) if bf_e > 0 else 0.0
            sr["下午茶到餐率(%)"] = round(df_h["下午茶實際來客數"].sum() / af_e * 100, 1) if af_e > 0 else 0.0
            sr["餐飲總營收佔月總營收(%)"] = round(df_h["餐飲認定總營收"].sum() / df_h["全館月總營收(EIS)"].sum() * 100, 2) if df_h["全館月總營收(EIS)"].sum() > 0 else 0.0
            sr["含餐訂單撬動客房營收佔比(%)"] = round(df_h["含餐訂單帶動總房租"].sum() / df_h["全館月房租費(EIS)"].sum() * 100, 2) if df_h["全館月房租費(EIS)"].sum() > 0 else 0.0
            tot_c = int(df_h["餐飲總攤提成本"].sum())
            f_rev = int(df_h["餐飲認定總營收"].sum())
            sr["含4FHH整體投報率(%)"] = round((f_rev - tot_c) / tot_c * 100, 1) if tot_c > 0 else 0.0
            dshow = pd.concat([dshow, pd.DataFrame([sr])], ignore_index=True)

            fm = {c: "{:,.0f}" for c in cols if c != "月份" and "(%)" not in c}
            fm.update({
                "早餐到餐率(%)": "{:.1f}%", "下午茶到餐率(%)": "{:.1f}%",
                "餐飲總營收佔月總營收(%)": "{:.2f}%", "含餐訂單撬動客房營收佔比(%)": "{:.2f}%",
                "含4FHH整體投報率(%)": "{:+.1f}%",
            })
            st.dataframe(dshow.style.format(fm), use_container_width=True, hide_index=True)

        _render_hotel_table(df_st, f"🏢 站前館 2026/01–2026/11 獨立月度統計（行政廳早 ${lounge_bf} / 單含早 ${single_bf} / 午茶 ${lounge_at}）", meta["unique_order_totals"]["站前館"])
        st.divider()
        _render_hotel_table(df_th, f"🎪 主題館 2026/01–2026/11 獨立月度統計（行政廳早 ${lounge_bf} / 單含早 ${single_bf} / 午茶 ${lounge_at}）", meta["unique_order_totals"]["主題館"])

    # =========================================================================
    # TAB 3: 餐飲採購成本深度統計 (37F The Peak & 4FHH)
    # =========================================================================
    with tab3:
        st.subheader("💰 2026/01–2026/11 餐飲採購成本深度統計（37F The Peak & 4F Happy Hour）")
        ck1, ck2, ck3, ck4 = st.columns(4)
        avg_pk_guest = tot_peak_cost / (tot_bf_act + tot_af_act) if (tot_bf_act + tot_af_act) > 0 else 0.0
        avg_hh_guest = tot_hh_cost / tot_hh_act if tot_hh_act > 0 else 0.0
        ck1.metric("37F The Peak 1–11月採購總額", f"NT$ {tot_peak_cost:,}", f"食材成本率 {tot_peak_cost/tot_fnb_rev*100:.1f}%", delta_color="off")
        ck2.metric("4F Happy Hour 1–11月採購總額", f"NT$ {tot_hh_cost:,}", "全館免費服務 (雙館 50/50 均分)", delta_color="off")
        ck3.metric("The Peak 實際來客平均食材成本", f"NT$ {avg_pk_guest:,.1f} / 人", f"服務早+午共 {tot_bf_act+tot_af_act:,} 實際人次", delta_color="off")
        ck4.metric("4FHH 實際來客平均食材成本", f"NT$ {avg_hh_guest:,.1f} / 人", f"服務共 {tot_hh_act:,} 實際人次", delta_color="off")

        cc1, cc2 = st.columns(2)
        with cc1:
            fig_c1 = go.Figure()
            fig_c1.add_trace(go.Bar(name="37F The Peak 採購成本", x=df_cost["月份"], y=df_cost["ThePeak採購成本"], marker_color="#ef4444"))
            fig_c1.add_trace(go.Bar(name="4FHH 採購成本", x=df_cost["月份"], y=df_cost["4FHH採購成本"], marker_color="#8b5cf6"))
            fig_c1.update_layout(barmode="stack", title="各月 The Peak & 4FHH 採購成本結構（NT$）", yaxis_title="NT$", height=350, hovermode="x unified")
            st.plotly_chart(fig_c1, use_container_width=True)
        with cc2:
            fig_c2 = go.Figure()
            fig_c2.add_trace(go.Scatter(name="早餐單客食材成本 (CB)", x=df_cost["月份"], y=df_cost["早餐單客食材成本(CB)"], mode="lines+markers", line=dict(color="#2563eb", width=3)))
            fig_c2.add_trace(go.Scatter(name="午茶單客食材成本 (CA)", x=df_cost["月份"], y=df_cost["午茶單客食材成本(CA)"], mode="lines+markers", line=dict(color="#f59e0b", width=3)))
            fig_c2.add_trace(go.Scatter(name="4FHH 單客平均成本", x=df_cost["月份"], y=df_cost["4FHH單客平均成本"], mode="lines+markers", line=dict(color="#10b981", width=3)))
            fig_c2.update_layout(title="各月單客實際食材耗用成本走勢（NT$/人）", yaxis_title="NT$ / 實際來客", height=350, hovermode="x unified")
            st.plotly_chart(fig_c2, use_container_width=True)

        st.markdown("#### 📋 每月採購成本、雙館攤提與單客成本統計表")
        c_cols = list(df_cost.columns)
        c_show = df_cost.copy()
        c_sum = {c: "" for c in c_cols}
        c_sum["月份"] = "1-11月合計"
        for c in ["ThePeak採購成本", "ThePeak單據筆數", "4FHH採購成本", "4FHH單據筆數", "全餐飲總採購成本",
                  "站前_Peak攤提", "主題_Peak攤提", "站前_4FHH攤提", "主題_4FHH攤提", "站前_總攤提成本", "主題_總攤提成本"]:
            c_sum[c] = int(df_cost[c].sum())
        c_sum["Peak綜合單客成本"] = round(avg_pk_guest, 1)
        c_sum["4FHH單客平均成本"] = round(avg_hh_guest, 1)
        d_k_all = tot_bf_act + float(k_val) * tot_af_act
        c_sum["早餐單客食材成本(CB)"] = round(tot_peak_cost / d_k_all, 1) if d_k_all > 0 else 0.0
        c_sum["午茶單客食材成本(CA)"] = round(float(k_val) * c_sum["早餐單客食材成本(CB)"], 1)
        c_sum["ThePeak食材成本率(%)"] = round(tot_peak_cost / tot_fnb_rev * 100, 1) if tot_fnb_rev > 0 else 0.0
        c_sum["全餐飲總成本率(%)"] = round(all_cost_rate, 1)
        c_sum["成本資料來源"] = "1-10月會計總帳 + 11月日報暫結"
        c_show = pd.concat([c_show, pd.DataFrame([c_sum])], ignore_index=True)

        fmt_c = {
            c: "{:,.0f}" for c in ["ThePeak採購成本", "ThePeak單據筆數", "4FHH採購成本", "4FHH單據筆數", "全餐飲總採購成本",
                                   "站前_Peak攤提", "主題_Peak攤提", "站前_4FHH攤提", "主題_4FHH攤提", "站前_總攤提成本", "主題_總攤提成本"]
        }
        fmt_c.update({
            "早餐單客食材成本(CB)": "${:,.1f}", "午茶單客食材成本(CA)": "${:,.1f}",
            "Peak綜合單客成本": "${:,.1f}", "4FHH單客平均成本": "${:,.1f}",
            "ThePeak食材成本率(%)": "{:.1f}%", "全餐飲總成本率(%)": "{:.1f}%",
        })
        st.dataframe(c_show.style.format(fmt_c), use_container_width=True, hide_index=True)
        st.caption("💡 註：2026/01–10 採購數據取自官方會計總帳 (`purchase_data` 含稅小計)；2026/11 因會計總帳尚未入帳，暫以現場每日採購日報表暫結呈現。")

        if df_pur is not None and not df_pur.empty:
            df_p_clean = df_pur.copy()
            df_p_clean["amount"] = pd.to_numeric(df_p_clean["amount"], errors="coerce").fillna(0.0)
            df_p_clean["supplier"] = df_p_clean["supplier"].fillna("—").replace("", "—")

            p_col1, p_col2 = st.columns(2)
            with p_col1:
                st.markdown("#### 🏢 供應商採購金額排行（The Peak & 4FHH）")
                sup_df = (
                    df_p_clean.groupby(["unit", "supplier"], as_index=False)
                    .agg(單據筆數=("amount", "count"), 採購總額=("amount", "sum"))
                    .sort_values("採購總額", ascending=False)
                )
                sup_df["單位"] = sup_df["unit"].map({"THE_PEAK": "37F The Peak", "4FHH": "4F Happy Hour"})
                st.dataframe(
                    sup_df[["單位", "supplier", "單據筆數", "採購總額"]].rename(columns={"supplier": "供應商"})
                    .style.format({"單據筆數": "{:,.0f}", "採購總額": "NT$ {:,.0f}"}),
                    use_container_width=True, hide_index=True, height=340
                )
            with p_col2:
                st.markdown("#### 🥩 前 25 大採購品項支出排行")
                u_filter = st.radio("選擇單位", ["全部", "37F The Peak", "4F Happy Hour"], horizontal=True, key="fnb_pur_u_rad")
                sub_p = df_p_clean if u_filter == "全部" else df_p_clean[df_p_clean["unit"] == ("THE_PEAK" if "Peak" in u_filter else "4FHH")]
                item_df = (
                    sub_p.groupby("item_name", as_index=False)
                    .agg(採購次數=("amount", "count"), 採購總額=("amount", "sum"))
                    .sort_values("採購總額", ascending=False)
                    .head(25)
                )
                st.dataframe(
                    item_df.rename(columns={"item_name": "品項名稱"})
                    .style.format({"採購次數": "{:,.0f}", "採購總額": "NT$ {:,.0f}"}),
                    use_container_width=True, hide_index=True, height=295
                )

            with st.expander(f"🔎 查詢全部 {len(df_p_clean):,} 筆原始採購單據明細（可按月份／單位／品名搜尋）", expanded=False):
                pc1, pc2, pc3 = st.columns(3)
                p_ym = pc1.selectbox("月份", ["全部"] + TARGET_MONTHS, key="pur_q_ym")
                p_un = pc2.selectbox("單位", ["全部", "THE_PEAK", "4FHH"], key="pur_q_un")
                p_kw = pc3.text_input("搜尋供應商或品名", placeholder="例如：鮮盈蔬果、開元、牛乳", key="pur_q_kw").strip()
                qp = df_p_clean
                if p_ym != "全部":
                    qp = qp[qp["ym"] == p_ym]
                if p_un != "全部":
                    qp = qp[qp["unit"] == p_un]
                if p_kw:
                    qp = qp[qp["item_name"].astype(str).str.contains(p_kw, case=False, na=False) | qp["supplier"].astype(str).str.contains(p_kw, case=False, na=False)]
                st.caption(f"符合共 **{len(qp):,}** 筆單據，合計 **NT$ {qp['amount'].sum():,.0f}**（前 300 筆預覽，全量 3,366 筆已收錄於 Excel 分頁 09）。")
                st.dataframe(qp.head(300), use_container_width=True, hide_index=True)

    # =========================================================================
    # TAB 4: 單含早 $400 專項核對 & 金旭原單即時反查
    # =========================================================================
    with tab4:
        st.subheader(f"🔎 單含早訂單（每人 NT${single_bf:,}）專項統計 & 金旭原單 RV01 即時反查")
        df_sbf = df_ord_calc[df_ord_calc["track"] == "SINGLE_BF"].copy()
        if not df_sbf.empty:
            s_agg = df_sbf.groupby(["hotel", "ym"], as_index=False).agg(
                不重複訂單筆數=("rv01", "nunique"),
                含早間夜數=("bf_rn", "sum"),
                單含早總人次=("bf_pax", "sum"),
                單含早早餐營收=("calc_bf_single_rev", "sum"),
            ).rename(columns={"hotel": "館別", "ym": "月份"})
            st.markdown(f"#### 1️⃣ 單含早訂單逐月統計（驗證公式：`單含早總人次 × ${single_bf:,} = 單含早早餐營收`）")
            st.dataframe(
                s_agg.style.format({
                    "不重複訂單筆數": "{:,.0f}", "含早間夜數": "{:,.0f}",
                    "單含早總人次": "{:,.0f}", "單含早早餐營收": "NT$ {:,.0f}",
                }),
                use_container_width=True, hide_index=True
            )

        st.divider()
        st.markdown("#### 2️⃣ 雙館金旭全部含餐訂單即時反查（輸入訂房單號 RV01 / 旅客姓名 / 房型）")
        sc1, sc2, sc3, sc4 = st.columns([1.0, 1.0, 1.2, 1.5])
        q_hotel = sc1.selectbox("館別", ["全部", "站前館", "主題館"], key="fnb_q_h")
        q_ym = sc2.selectbox("服務月份", ["全部"] + TARGET_MONTHS, key="fnb_q_m")
        q_tr = sc3.selectbox("訂單類別", ["全部", "行政貴賓廳(早$250+午$250)", "單含早訂單(早$400)"], key="fnb_q_tr")
        q_kw = sc4.text_input("搜尋單號 (RV01) / 旅客姓名 / 房型", placeholder="例如：99524 或 DF", key="fnb_q_kw").strip()

        q_df = df_ord_calc.copy()
        if q_hotel != "全部":
            q_df = q_df[q_df["hotel"] == q_hotel]
        if q_ym != "全部":
            q_df = q_df[q_df["ym"] == q_ym]
        if "行政貴賓廳" in q_tr:
            q_df = q_df[q_df["track"] == "LOUNGE_PKG"]
        elif "單含早" in q_tr:
            q_df = q_df[q_df["track"] == "SINGLE_BF"]
        if q_kw:
            mask = (
                q_df["rv01"].astype(str).str.contains(q_kw, case=False, na=False) |
                q_df["guest_name"].astype(str).str.contains(q_kw, case=False, na=False) |
                q_df["cur_rt"].astype(str).str.contains(q_kw, case=False, na=False) |
                q_df["orig_rt"].astype(str).str.contains(q_kw, case=False, na=False)
            )
            q_df = q_df[mask]

        st.caption(
            f"符合條件共 **{len(q_df):,}** 筆服務明細（不重複單號 **{q_df['rv01'].nunique():,}** 筆）｜ "
            f"早餐人次 **{int(q_df['bf_pax'].sum()):,}** → 早餐營收 **NT$ {int(q_df['calc_bf_rev'].sum()):,}** ｜ "
            f"午茶人次 **{int(q_df['at_pax'].sum()):,}** → 午茶營收 **NT$ {int(q_df['calc_at_rev'].sum()):,}**"
        )
        st.dataframe(
            q_df.head(250)[[
                "hotel", "service_date", "rv01", "ci_date", "co_date", "guest_name", "orig_rt", "ac11",
                "ch_group", "track_label", "bf_pax", "calc_bf_unit", "calc_bf_rev", "at_pax", "calc_at_unit", "calc_at_rev"
            ]].rename(columns={
                "hotel": "館別", "service_date": "服務日期", "rv01": "金旭單號", "ci_date": "入住日", "co_date": "退房日",
                "guest_name": "旅客", "orig_rt": "房型", "ac11": "金旭專案", "ch_group": "通路", "track_label": "訂單類別",
                "bf_pax": "早餐人數", "calc_bf_unit": "早單價", "calc_bf_rev": "早餐營收",
                "at_pax": "午茶人數", "calc_at_unit": "午單價", "calc_at_rev": "午茶營收",
            }),
            use_container_width=True, hide_index=True
        )

    # =========================================================================
    # TAB 5: 一鍵下載業主稽核版 Excel (10 分頁)
    # =========================================================================
    with tab5:
        st.subheader("📥 一鍵下載業主專用 Excel 報表（10 分頁營收＋成本雙向可驗證工作簿）")
        st.success(
            f"✅ **100% 透明公式、零黑箱**：第一頁 `00_導覽與口徑說明` 白話說明每個分頁用途；"
            f"所有月度表與原單明細（站前 {int((df_ord_calc['hotel']=='站前館').sum()):,} 筆、主題 {int((df_ord_calc['hotel']=='主題館').sum()):,} 筆、採購 {len(df_pur):,} 筆）"
            f"全部內建 Excel `=人數×單價` 與 `=SUM(...)` 公式，業主或會計隨便點任一格都能直接驗算！"
        )

        preview_guide = pd.DataFrame([
            {"分頁": "00_導覽與口徑說明", "頁籤色": "🟦 深藍", "內容定位": "封面總結論 KPI（公式連動總表）＋ 10 個分頁白話指南 ＋ 定案計價規則"},
            {"分頁": "01_雙館月度總表與成本效益", "頁籤色": "🟩 翠綠", "內容定位": "2026/01–11 雙館合併主表：訂單筆數/房晚、實際來客、早/午營收、月營收收益比、Peak+4FHH成本與毛利"},
            {"分頁": "02_站前館月度統計", "頁籤色": "🟦 靛藍", "內容定位": f"站前館獨立月表：內建 =行政廳早人次×${lounge_bf}、=單含早人次×${single_bf}、站前收益比與攤提成本"},
            {"分頁": "03_主題館月度統計", "頁籤色": "🟧 琥珀", "內容定位": f"主題館獨立月表：內建 =人數×單價 公式、主題館收益比與攤提成本"},
            {"分頁": "04_單含早400元專項核對", "頁籤色": "🟪 紫羅蘭", "內容定位": f"全部單含早訂單（每人 ${single_bf}）按通路×房型彙總與逐筆單號 =人數×${single_bf} 驗算"},
            {"分頁": "05_站前館含餐訂單明細", "頁籤色": "⬜ 鐵灰", "內容定位": f"站前館全部 {int((df_ord_calc['hotel']=='站前館').sum()):,} 筆金旭服務原單 (RV01)，每列內建乘法公式，底部 SUM 100% 吻合 02 表"},
            {"分頁": "06_主題館含餐訂單明細", "頁籤色": "⬜ 鐵灰", "內容定位": f"主題館全部 {int((df_ord_calc['hotel']=='主題館').sum()):,} 筆金旭服務原單 (RV01)，每列內建乘法公式，底部 SUM 100% 吻合 03 表"},
            {"分頁": "07_每日實際來客明細", "頁籤色": "🟨 金黃", "內容定位": f"f&b_report 2026/01/01–11/30 共 {len(meta.get('daily_guests', []))} 天雙館預估 vs 實際來客與 4FHH 來客"},
            {"分頁": "08_餐飲成本統計分析", "頁籤色": "🟥 珊瑚紅", "內容定位": "The Peak + 4FHH 每月採購與雙館分攤、單客食材成本、供應商排行、前 25 大品項排行"},
            {"分頁": "09_採購成本逐筆明細", "頁籤色": "🟫 深棕", "內容定位": f"2026/01–11 共 {len(df_pur):,} 筆 The Peak + 4FHH 原始採購單據明細，底部 SUM 100% 吻合 01/08 表"},
        ])
        st.dataframe(preview_guide, use_container_width=True, hide_index=True)

        cache_key = f"v2_{meta.get('as_of','')}_{single_bf}_{lounge_bf}_{lounge_at}_{include_walkin}_{k_val}"
        if st.session_state.get("_fnb_roi_excel_key") != cache_key:
            st.session_state["_fnb_roi_excel_bytes"] = None

        col_dl1, col_dl2 = st.columns([1, 2])
        if col_dl1.button("⚙️ 產生業主稽核版 Excel (10分頁)", type="primary", use_container_width=True, key="fnb_v2_gen_xl"):
            with st.spinner("正在編寫 10 分頁動態公式工作簿（含雙館訂單原單與 3,366 筆採購原單）..."):
                st.session_state["_fnb_roi_excel_bytes"] = build_owner_excel_bytes(
                    meta=meta,
                    df_st=df_st,
                    df_th=df_th,
                    df_tot=df_tot,
                    df_cost=df_cost,
                    df_ord_calc=df_ord_calc,
                    df_pur=df_pur,
                    params_desc=params_desc,
                )
                st.session_state["_fnb_roi_excel_key"] = cache_key

        fname = f"路徒PLUS_2026_01-11_雙館餐飲收益與成本分析_業主稽核版_{datetime.date.today().strftime('%Y%m%d')}.xlsx"
        if st.session_state.get("_fnb_roi_excel_bytes"):
            col_dl2.download_button(
                label="📥 立即下載業主稽核版 Excel（10 分頁完整動態公式 .xlsx）",
                data=st.session_state["_fnb_roi_excel_bytes"],
                file_name=fname,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
            )
            st.caption(f"✅ 已就緒：`{fname}`（約 {len(st.session_state['_fnb_roi_excel_bytes'])/1024:.0f} KB）。")
        else:
            col_dl2.info("👈 請先點左側「⚙️ 產生業主稽核版 Excel (10分頁)」，數秒內即可一鍵下載。")
