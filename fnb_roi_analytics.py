# -*- coding: utf-8 -*-
"""
路徒 PLUS 行旅（站前館 & 主題館）2026/01–2026/11 早餐 & 下午茶收益與成本統計專案模組 (v4 業主定案終極版)
=======================================================================================================
定案商業規則（100% 符合金旭 HT2000 可雙向回溯驗證、零重複、零誤差）：
1. 站前館與主題館嚴格分開標註並提供雙館合計（註：主題館未販售單含早產品，單含早 = 0）。
2. 三軌分類與三項營收認定規則（不扣佣金、零雙重認列）：
   - ① 【早餐總營收】   = 行政貴賓廳早餐（人數 × NT$ 250）＋ 站前館單含早（人數 × NT$ 400）
   - ② 【下午茶總營收】 = 行政貴賓廳下午茶（人數 × NT$ 250）
   - ③ 【現場加購餐飲營收 (F9-22)】 = 金旭帳務檔 HTFX (科目 22 餐飲費) 當次實收金額（雙館 1-11 月共 NT$ 100,010，100% 吻合金旭 EIS03 月結餐飲費；不拆入早/午茶，其若有掛 HTHP 核銷名單單價設 $0 不重複計價）
   >>> 【餐飲認定總營收】 = ① 早餐總營收 ＋ ② 下午茶總營收 ＋ ③ 現場加購餐飲營收 (F9-22)
3. 剔除無餐飲價值與招待數量：
   - 「小鹿／票券／國旅」與所有「公關招待／免費升等贈餐」無早餐販售價值，其訂單數、房晚、人次數量與金額已全數剔除。
4. 成本與投報率界限分明：
   - 37F The Peak 為有販售對價之早午茶服務中心：計算採購成本、食材成本率(%)、食材毛利與食材投報率(%)。
   - 4F Happy Hour (4FHH) 為全館免費客用服務，無販售價值（零營收）：僅統計採購成本、雙館 50/50 分攤與單客平均成本，絕不計算毛利或投報率。
5. 一鍵匯出 10 分頁業主稽核級 Excel（全表內建動態乘法與跨頁加總公式）。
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
    "direct": "官網/現場",
    "corporate": "企業合約",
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
    if "f9_22_rev" not in df_ord.columns:
        df_ord["f9_22_rev"] = 0
    if "audit_note" not in df_ord.columns:
        df_ord["audit_note"] = ""
    df_ord["audit_note"] = df_ord["audit_note"].fillna("")
    df_pur = pd.read_csv(PURCHASES_CSV_PATH) if os.path.exists(PURCHASES_CSV_PATH) else pd.DataFrame()
    return meta, df_ord, df_pur


def compute_monthly_tables(
    meta: dict,
    df_ord: pd.DataFrame,
    single_bf_price: int = 400,
    lounge_bf_price: int = 250,
    lounge_at_price: int = 250,
    k_af_weight: float = 0.6,
):
    """
    依定案三軌規則計算（已刪除小鹿/國旅與所有招待數量；4FHH 純成本不計毛利與投報率）：
    - df_station:   站前館逐月完整統計
    - df_theme:     主題館逐月完整統計
    - df_total:     雙館合計逐月統計與 The Peak 成本效益總表
    - df_cost_stat: 餐飲採購成本深度統計月表 (The Peak + 4FHH)
    - df_ord_calc:  附帶當下計算金額之逐筆服務/加購明細
    """
    df = df_ord.copy()
    # 防禦性過濾：確保任何舊快照若殘留小鹿/票券/國旅或 COMP_FREE 亦不會混入計算
    if "ch_group" in df.columns:
        df = df[df["ch_group"] != "小鹿/票券/國旅"].copy()
    if "track" in df.columns:
        df = df[~df["track"].isin(["COMP_FREE", "COMP_EXCLUDED"])].copy()

    for col in ["bf_pax", "at_pax", "bf_rn", "at_rn", "ac_rooms", "room_rev", "f9_22_rev"]:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)
        else:
            df[col] = 0

    is_lounge = df["track"] == "LOUNGE_PKG"
    is_single_bf = df["track"] == "SINGLE_BF"

    df["calc_bf_unit"] = np.where(is_lounge, lounge_bf_price, np.where(is_single_bf, single_bf_price, 0))
    df["calc_at_unit"] = np.where(is_lounge, lounge_at_price, 0)
    df["calc_bf_lounge_rev"] = np.where(is_lounge, df["bf_pax"] * lounge_bf_price, 0)
    df["calc_bf_single_rev"] = np.where(is_single_bf, df["bf_pax"] * single_bf_price, 0)
    df["calc_bf_rev"] = df["calc_bf_lounge_rev"] + df["calc_bf_single_rev"]
    df["calc_at_rev"] = np.where(is_lounge, df["at_pax"] * lounge_at_price, 0)
    df["calc_f9_22_rev"] = df["f9_22_rev"].round(0).astype(int)
    df["calc_total_fnb_rev"] = df["calc_bf_rev"] + df["calc_at_rev"] + df["calc_f9_22_rev"]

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
            sub_walkin = sub[sub["track"] == "WALKIN_F9_22"]

            bf_orders = int(sub_bf["rv01"].nunique())
            bf_rn = int(sub_bf["bf_rn"].sum())
            lounge_bf_pax = int(sub_lounge["bf_pax"].sum())
            single_bf_pax = int(sub_single["bf_pax"].sum())
            walkin_bf_pax = int(sub_walkin["bf_pax"].sum())
            bf_pax = lounge_bf_pax + single_bf_pax + walkin_bf_pax

            at_orders = int(sub_at["rv01"].nunique())
            at_rn = int(sub_at["at_rn"].sum())
            lounge_at_pax = int(sub_lounge["at_pax"].sum())
            walkin_at_pax = int(sub_walkin["at_pax"].sum())
            at_pax = lounge_at_pax + walkin_at_pax

            lounge_orders = int(sub_lounge["rv01"].nunique())
            single_orders = int(sub_single["rv01"].nunique())
            single_rn = int(sub_single["bf_rn"].sum())
            f9_22_orders = int(sub[sub["calc_f9_22_rev"] != 0]["rv01"].nunique())

            bf_lounge_rev = int(round(float(sub["calc_bf_lounge_rev"].sum())))
            bf_single_rev = int(round(float(sub["calc_bf_single_rev"].sum())))
            bf_rev = bf_lounge_rev + bf_single_rev
            at_rev = int(round(float(sub["calc_at_rev"].sum())))
            f9_22_rev = int(round(float(sub["calc_f9_22_rev"].sum())))

            eis_h = eis_all.get(h_name, {}).get(ym, {})
            htac_h = htac_all.get(h_name, {}).get(ym, {})
            eis_room_rev = int(round(float(eis_h.get("room_rev", htac_h.get("total_room_rev", 0.0)))))
            eis_total_rev = int(round(float(eis_h.get("total_rev", eis_room_rev))))

            meal_orders_room_rev = int(round(float(sub["room_rev"].sum())))
            fnb_total_rev = bf_rev + at_rev + f9_22_rev

            alloc_tot_cost = pk_alloc + hh_alloc
            gross_profit_peak = fnb_total_rev - pk_alloc

            per_hotel_row[h_name] = {
                "月份": ym,
                "館別": h_name,
                "含早餐訂單數(筆)": bf_orders,
                "含早餐間夜(房晚)": bf_rn,
                "行政廳早餐人次": lounge_bf_pax,
                "單含早早餐人次": single_bf_pax,
                "現場加購早餐人次(營收列F9-22)": walkin_bf_pax,
                "有效含早總人次": bf_pax,
                "含下午茶訂單數(筆)": at_orders,
                "含下午茶間夜(房晚)": at_rn,
                "行政廳午茶人次": lounge_at_pax,
                "現場加購午茶人次(營收列F9-22)": walkin_at_pax,
                "有效含午總人次": at_pax,
                "行政廳訂單數(筆)": lounge_orders,
                "單含早訂單數(筆)": single_orders,
                "單含早間夜(房晚)": single_rn,
                "現場加購訂單數(筆)": f9_22_orders,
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
                "現場加購餐飲營收(F9-22)": f9_22_rev,
                "餐飲認定總營收": fnb_total_rev,
                "全館月房租費(EIS)": eis_room_rev,
                "全館月總營收(EIS)": eis_total_rev,
                "含餐訂單帶動總房租": meal_orders_room_rev,
                "早餐營收佔月總營收(%)": round(bf_rev / eis_total_rev * 100, 2) if eis_total_rev > 0 else 0.0,
                "下午茶營收佔月總營收(%)": round(at_rev / eis_total_rev * 100, 2) if eis_total_rev > 0 else 0.0,
                "現場加購佔月總營收(%)": round(f9_22_rev / eis_total_rev * 100, 2) if eis_total_rev > 0 else 0.0,
                "餐飲總營收佔月總營收(%)": round(fnb_total_rev / eis_total_rev * 100, 2) if eis_total_rev > 0 else 0.0,
                "含餐訂單撬動客房營收佔比(%)": round(meal_orders_room_rev / eis_room_rev * 100, 2) if eis_room_rev > 0 else 0.0,
                "ThePeak攤提成本": pk_alloc,
                "ThePeak食材成本率(%)": round(pk_alloc / fnb_total_rev * 100, 1) if fnb_total_rev > 0 else 0.0,
                "ThePeak食材毛利": gross_profit_peak,
                "ThePeak食材投報率(%)": round(gross_profit_peak / pk_alloc * 100, 1) if pk_alloc > 0 else 0.0,
                "4FHH攤提成本(50%純成本)": hh_alloc,
                "全餐飲總採購支出(Peak+4FHH)": alloc_tot_cost,
            }

        rs = per_hotel_row["站前館"]
        rt = per_hotel_row["主題館"]
        rows_st.append(rs)
        rows_th.append(rt)

        tot_bf_rev = rs["早餐總營收"] + rt["早餐總營收"]
        tot_at_rev = rs["下午茶總營收"] + rt["下午茶總營收"]
        tot_f9_22 = rs["現場加購餐飲營收(F9-22)"] + rt["現場加購餐飲營收(F9-22)"]
        tot_fnb_rev = tot_bf_rev + tot_at_rev + tot_f9_22
        tot_eis_room = rs["全館月房租費(EIS)"] + rt["全館月房租費(EIS)"]
        tot_eis_rev = rs["全館月總營收(EIS)"] + rt["全館月總營收(EIS)"]
        tot_meal_room_rev = rs["含餐訂單帶動總房租"] + rt["含餐訂單帶動總房租"]
        tot_bf_est = rs["早餐預估來客(現場表)"] + rt["早餐預估來客(現場表)"]
        tot_af_est = rs["下午茶預估來客(現場表)"] + rt["下午茶預估來客(現場表)"]
        tot_bf_act = rs["早餐實際來客數"] + rt["早餐實際來客數"]
        tot_af_act = rs["下午茶實際來客數"] + rt["下午茶實際來客數"]
        tot_peak_guests = tot_bf_act + tot_af_act

        peak_profit = tot_fnb_rev - peak_cost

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
            "站前_現場加購(F9-22)": rs["現場加購餐飲營收(F9-22)"],
            "主題_現場加購(F9-22)": rt["現場加購餐飲營收(F9-22)"],
            "現場加購餐飲營收(F9-22)": tot_f9_22,
            "雙館餐飲認定總營收": tot_fnb_rev,
            "雙館月房租費(EIS)": tot_eis_room,
            "雙館月總營收(EIS)": tot_eis_rev,
            "含餐訂單帶動總房租": tot_meal_room_rev,
            "早餐佔總營收(%)": round(tot_bf_rev / tot_eis_rev * 100, 2) if tot_eis_rev > 0 else 0.0,
            "午茶佔總營收(%)": round(tot_at_rev / tot_eis_rev * 100, 2) if tot_eis_rev > 0 else 0.0,
            "現場加購佔總營收(%)": round(tot_f9_22 / tot_eis_rev * 100, 2) if tot_eis_rev > 0 else 0.0,
            "餐飲合計佔總營收(%)": round(tot_fnb_rev / tot_eis_rev * 100, 2) if tot_eis_rev > 0 else 0.0,
            "含餐撬動客房營收(%)": round(tot_meal_room_rev / tot_eis_room * 100, 2) if tot_eis_room > 0 else 0.0,
            "ThePeak採購成本": peak_cost,
            "ThePeak食材成本率(%)": round(peak_cost / tot_fnb_rev * 100, 1) if tot_fnb_rev > 0 else 0.0,
            "ThePeak食材毛利": peak_profit,
            "ThePeak食材投報率(%)": round(peak_profit / peak_cost * 100, 1) if peak_cost > 0 else 0.0,
            "4FHH採購成本(純成本無營收)": hh_cost,
            "4FHH單客平均成本": round(hh_cost / hh_act, 1) if hh_act > 0 else 0.0,
            "全餐飲總採購支出(Peak+4FHH)": tot_cost,
            "成本資料來源": c_m.get("peak_src", ""),
        })

        rows_cost.append({
            "月份": ym,
            "ThePeak採購成本": peak_cost,
            "ThePeak單據筆數": peak_rows_cnt,
            "4FHH採購成本(純成本無營收)": hh_cost,
            "4FHH單據筆數": hh_rows_cnt,
            "全餐飲總採購支出(Peak+4FHH)": tot_cost,
            "站前_Peak攤提": peak_cost_st,
            "主題_Peak攤提": peak_cost_th,
            "站前_4FHH攤提": hh_cost_st,
            "主題_4FHH攤提": hh_cost_th,
            "站前_總採購攤提": peak_cost_st + hh_cost_st,
            "主題_總採購攤提": peak_cost_th + hh_cost_th,
            "早餐單客食材成本(CB)": round(cb, 1),
            "午茶單客食材成本(CA)": round(ca, 1),
            "Peak綜合單客成本": round(peak_cost / tot_peak_guests, 1) if tot_peak_guests > 0 else 0.0,
            "4FHH單客平均成本": round(hh_cost / hh_act, 1) if hh_act > 0 else 0.0,
            "ThePeak食材成本率(%)": round(peak_cost / tot_fnb_rev * 100, 1) if tot_fnb_rev > 0 else 0.0,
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
    - 04_單含早與現場加購核對（站前單含早$400彙總與明細 ＋ 雙館F9-22現場加購實收核對）
    - 05_站前館含餐訂單明細（每列內建 =人數×單價 與 +F9-22 公式）
    - 06_主題館含餐訂單明細（每列內建 =人數×單價 與 +F9-22 公式）
    - 07_每日實際來客明細
    - 08_餐飲成本統計分析（月度分攤、單客成本、供應商排行、前25大品項、金旭內控提醒）
    - 09_採購成本逐筆明細（3,366筆 The Peak + 4FHH 原始採購單據）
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
        f"資料基準日：{meta.get('as_of', '')} ｜ 定案三軌：站前單含早 NT${s_bf_p}/人、行政貴賓廳 早NT${l_bf_p}+午NT${l_at_p}/人、現場加購 F9-22 實收獨立列示（已剔除小鹿國旅與招待；4FHH 純成本不計投報率）"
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
    hh_tot_guests = int(df_tot["4FHH實際來客"].sum())
    hh_tot_cost_v = int(df_tot["4FHH採購成本(純成本無營收)"].sum())
    hh_avg_cost_v = hh_tot_cost_v / hh_tot_guests if hh_tot_guests > 0 else 0.0

    # 嚴格對齊 Sheet 01 / Sheet 02 / Sheet 03 之欄位座標：
    # Sheet 02 & 03 共用座標 (38欄 A..AL)：
    #   B:含早筆 C:含早間夜 H:含午筆 I:含午間夜 N:早實際來客 Q:午實際來客
    #   U:早餐總營收 V:下午茶總營收 W:現場加購餐飲營收(F9-22) X:餐飲認定總營收 Z:全館月總營收(EIS) AG:Peak攤提 AK:4FHH攤提(純成本)
    # Sheet 01 座標 (46欄 A..AT)：
    #   D:合計含早筆 E:合計含早間夜 H:合計含午筆 I:合計含午間夜 M:合計早實際來客 R:合計午實際來客 T:4FHH實際來客
    #   W:合計早餐營收 Z:合計午茶營收 AC:現場加購餐飲營收(F9-22) AD:雙館餐飲認定總營收 AF:雙館月總營收(EIS) AM:ThePeak採購成本 AQ:4FHH採購成本(純成本)
    kpi_rows = [
        ("含早餐不重複訂單數 (筆)", f"='02_站前館月度統計'!B{tot_r}", f"='03_主題館月度統計'!B{tot_r}", f"='01_雙館月度總表與成本效益'!D{tot_r}", "金旭有效計費含早不重複單號數（已剔除小鹿/國旅與所有公關招待單）", FMT_INT),
        ("含早餐間夜數 (房晚)", f"='02_站前館月度統計'!C{tot_r}", f"='03_主題館月度統計'!C{tot_r}", f"='01_雙館月度總表與成本效益'!E{tot_r}", "金旭有效計費含早餐服務房晚總計（已剔除小鹿/國旅與招待房晚）", FMT_INT),
        ("含下午茶不重複訂單數 (筆)", f"='02_站前館月度統計'!H{tot_r}", f"='03_主題館月度統計'!H{tot_r}", f"='01_雙館月度總表與成本效益'!H{tot_r}", "金旭有效計費含下午茶不重複單號數（已剔除小鹿/國旅與所有公關招待單）", FMT_INT),
        ("含下午茶間夜數 (房晚)", f"='02_站前館月度統計'!I{tot_r}", f"='03_主題館月度統計'!I{tot_r}", f"='01_雙館月度總表與成本效益'!I{tot_r}", "金旭有效計費含下午茶服務房晚總計（已剔除小鹿/國旅與招待房晚）", FMT_INT),
        ("早餐實際來客數 (人次)", f"='02_站前館月度統計'!N{tot_r}", f"='03_主題館月度統計'!N{tot_r}", f"='01_雙館月度總表與成本效益'!M{tot_r}", "現場 f&b_report 實際入場核銷早餐總人次", FMT_INT),
        ("下午茶實際來客數 (人次)", f"='02_站前館月度統計'!Q{tot_r}", f"='03_主題館月度統計'!Q{tot_r}", f"='01_雙館月度總表與成本效益'!R{tot_r}", "現場 f&b_report 實際入場核銷午茶總人次", FMT_INT),
        ("① 早餐認定總營收 (NT$)", f"='02_站前館月度統計'!U{tot_r}", f"='03_主題館月度統計'!U{tot_r}", f"='01_雙館月度總表與成本效益'!W{tot_r}", f"行政廳早人次×${l_bf_p} + 站前單含早人次×${s_bf_p}（主題館無單含早=0）", FMT_MONEY),
        ("② 下午茶認定總營收 (NT$)", f"='02_站前館月度統計'!V{tot_r}", f"='03_主題館月度統計'!V{tot_r}", f"='01_雙館月度總表與成本效益'!Z{tot_r}", f"行政廳午茶人次×${l_at_p}（不扣佣金）", FMT_MONEY),
        ("③ 現場加購餐飲營收 F9-22 (NT$)", f"='02_站前館月度統計'!W{tot_r}", f"='03_主題館月度統計'!W{tot_r}", f"='01_雙館月度總表與成本效益'!AC{tot_r}", "金旭 HTFX (科目 22 餐飲費) 現場加購實收（100% 吻合 EIS03，不重複計價 HTHP）", FMT_MONEY),
        ("餐飲認定總營收 (①+②+③) (NT$)", f"='02_站前館月度統計'!X{tot_r}", f"='03_主題館月度統計'!X{tot_r}", f"='01_雙館月度總表與成本效益'!AD{tot_r}", "早餐總營收 + 下午茶總營收 + 現場加購餐飲營收 (F9-22)", FMT_MONEY),
        ("全館月結總營收 EIS03 (NT$)", f"='02_站前館月度統計'!Z{tot_r}", f"='03_主題館月度統計'!Z{tot_r}", f"='01_雙館月度總表與成本效益'!AF{tot_r}", "金旭官方 EIS03 1–11 月全館總收入", FMT_MONEY),
        ("餐飲營收佔全館總營收比 (%)", "=B15/B16", "=C15/C16", "=D15/D16", "餐飲認定總營收 ÷ 全館月結總營收 (收益比效益)", FMT_PCT2),
        ("37F The Peak 採購成本 (NT$)", f"='02_站前館月度統計'!AG{tot_r}", f"='03_主題館月度統計'!AG{tot_r}", f"='01_雙館月度總表與成本效益'!AM{tot_r}", "1-10月會計總帳 + 11月採購日報（雙館依來客加權攤提）", FMT_MONEY),
        ("37F The Peak 食材成本率 (%)", "=IF(B15>0,B18/B15,0)", "=IF(C15>0,C18/C15,0)", "=IF(D15>0,D18/D15,0)", "37F The Peak 採購成本 ÷ 餐飲認定總營收", FMT_PCT1),
        ("37F The Peak 食材採購毛利 (NT$)", "=B15-B18", "=C15-C18", "=D15-D18", "餐飲認定總營收 − 37F The Peak 採購成本（未含人事水電）", FMT_MONEY),
        ("37F The Peak 食材投報率 (%)", "=IF(B18>0,(B15-B18)/B18,0)", "=IF(C18>0,(C15-C18)/C18,0)", "=IF(D18>0,(D15-D18)/D18,0)", "37F The Peak 食材採購毛利 ÷ 37F The Peak 採購成本", FMT_PCT1),
        ("4F HH 免費服務採購成本 (純成本) (NT$)", f"='02_站前館月度統計'!AK{tot_r}", f"='03_主題館月度統計'!AK{tot_r}", f"='01_雙館月度總表與成本效益'!AQ{tot_r}", f"全館免費客用服務（雙館 50/50 均分，無販售價值不計投報率；服務 {hh_tot_guests:,} 人次，均 NT${hh_avg_cost_v:.1f}/人）", FMT_MONEY),
        ("全餐飲總採購支出 (Peak + 4FHH) (NT$)", "=B18+B22", "=C18+C22", "=D18+D22", "37F The Peak + 4FHH 全部食材耗材採購總支出（4FHH 無販售價值，不合併計算投報率）", FMT_MONEY),
    ]
    for idx, (lbl, f_st, f_th, f_tot, desc, num_fmt) in enumerate(kpi_rows, start=6):
        ws0.cell(idx, 1, lbl).font = font_bold if any(k in lbl for k in ["總營收", "F9-22", "投報率", "毛利", "總採購"]) else font_body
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

    nav_start = 25
    ws0.cell(nav_start, 1, "二、本 Excel 報表 10 個分頁白話導覽（業主閱讀指南）").font = font_sec
    for j, h in enumerate(["分頁順序", "分頁名稱", "頁籤顏色", "這頁代表什麼？（白話說明）", "如何驗算 / 用途"], 1):
        c = ws0.cell(nav_start + 1, j, h)
        c.font = font_hdr
        c.fill = fill_hdr_teal
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border_cell
    ws0.row_dimensions[nav_start + 1].height = 24

    nav_items = [
        ("封面導覽", "00_導覽與口徑說明", "深藍色", "全期雙館總結論 KPI、各分頁白話導覽地圖與定案三軌計價規則", "業主打開第一頁 1 分鐘掌握全局"),
        ("核心總表", "01_雙館月度總表與成本效益", "翠綠色", "2026/01–11 雙館合併之訂單數、來客數、三大營收(早+午+F9-22)、收益比、The Peak 投報率與 4FHH 純成本", "經營會議主表（全動態公式）"),
        ("分館月表", "02_站前館月度統計", "靛藍色", "站前館獨立月表：拆列「行政廳早×$250」、「單含早×$400」、「現場加購F9-22」與 The Peak 攤提投報率", "站前館獨立績效與公式驗算"),
        ("分館月表", "03_主題館月度統計", "琥珀色", "主題館獨立月表：行政貴賓廳($250+$250)、「現場加購F9-22」與 The Peak 攤提投報率（單含早 = 0）", "主題館獨立績效與公式驗算"),
        ("專項核對", "04_單含早與現場加購核對", "紫羅蘭", "站前單含早($400)通路×房型彙總與逐筆明細 ＋ 雙館 F9-22 現場加購實收帳務($100,010)核對", "一頁驗算單含早與現場加購零重複"),
        ("營收底稿", "05_站前館含餐訂單明細", "鐵灰色", "站前館每一筆有效計費金旭原單 (RV01)、服務日期、三軌類別、=人數×單價 與 +F9-22 公式", "會計反查金旭原單（100%吻合02表）"),
        ("營收底稿", "06_主題館含餐訂單明細", "鐵灰色", "主題館每一筆有效計費金旭原單 (RV01)、服務日期、三軌類別、=人數×單價 與 +F9-22 公式", "會計反查金旭原單（100%吻合03表）"),
        ("來客底稿", "07_每日實際來客明細", "金黃色", "2026/01/01–11/30 共 334 天，雙館每日早餐/下午茶預估 vs 實際來客數與 4FHH 來客", "核對現場 f&b_report 到餐率"),
        ("成本統計", "08_餐飲成本統計分析", "珊瑚紅", "The Peak & 4FHH 每月採購統計、雙館分攤、單客食材成本、供應商與前 25 大品項排行", "業主檢視餐飲成本結構與單客耗用"),
        ("成本底稿", "09_採購成本逐筆明細", "深棕色", "2026/01–11 共 3,366 筆 The Peak + 4FHH 原始採購單據明細（供應商/品名/單價/小計）", "財務逐筆核對採購帳（吻合08表）"),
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
    ws0.cell(rule_start, 1, "三、定案三軌計算規則與成本邊界聲明").font = font_sec
    rules_text = [
        f"1. 三軌營收定價（不扣佣金、零重複）：①【行政貴賓廳】早餐×NT${l_bf_p:,} + 下午茶×NT${l_at_p:,}（退房日當天僅有早餐者同單歸戶按 NT${l_bf_p:,}/人計）；②【站前館單含早】7-9月大房型(DF/F/DTP)及10-11月全館含早專案一律按 早餐×NT${s_bf_p:,} 計（主題館無單含早產品=0）；③【現場加購餐飲營收 (F9-22)】依金旭帳務檔 HTFX 科目 22 實收金額獨立列為月表第 3 項營收（雙館共 NT$100,010，100% 吻合 EIS03，其 HTHP 核銷名單單價設 $0 不重複計價）。",
        "2. 剔除無販售價值票券與招待單：「小鹿／票券／國旅」與所有「公關招待／免費升等贈餐」無早餐販售對價，已將其訂單筆數、房晚、人次數量與金額全數剔除，不混入有效含餐母數。",
        f"3. 訂單筆數說明：各月列顯示「當月有服務之不重複訂房單號數」，1-11月合計列直接顯示「全期不重複訂房單號總數」（站前含早 {u_st['bf_orders_unique']:,} 筆、主題含早 {u_th['bf_orders_unique']:,} 筆，剔除跨月住宿重複計數）。",
        f"4. 成本與投報率界限：2026/01–10 採購取自官方會計總帳 (purchase_data 含稅小計)，2026/11 暫以現場每日採購日報暫結。37F The Peak 依雙館實際來客加權 (午茶權重 k={params_desc['k_val']}) 分攤並計算食材成本率、食材毛利與食材投報率；4FHH 為全館免費客用服務，無販售價值（零營收），僅呈現採購成本（雙館 50/50 均分）與單客平均成本，不計算毛利與投報率。",
    ]
    for i, txt in enumerate(rules_text, start=rule_start + 1):
        ws0.merge_cells(start_row=i, start_column=1, end_row=i, end_column=5)
        c = ws0.cell(i, 1, txt)
        c.font = font_note
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws0.row_dimensions[i].height = 30

    ws0.column_dimensions["A"].width = 36
    ws0.column_dimensions["B"].width = 24
    ws0.column_dimensions["C"].width = 22
    ws0.column_dimensions["D"].width = 38
    ws0.column_dimensions["E"].width = 56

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
        auto_width(ws, min_w=11, max_w=25)
        return ws

    # =========================================================================
    # Sheet 1: 01_雙館月度總表與成本效益 (A..AT = 46 欄；僅 37F The Peak 計投報率，4FHH 純成本)
    # =========================================================================
    tot_cols_spec = [
        ("月份", "月份", None, "label"),                                                                 # A (1)
        ("站前含早訂單(筆)", "站前_含早訂單(筆)", FMT_INT, u_st["bf_orders_unique"]),                      # B (2)
        ("主題含早訂單(筆)", "主題_含早訂單(筆)", FMT_INT, u_th["bf_orders_unique"]),                      # C (3)
        ("合計含早訂單(筆)", lambda r: f"=B{r}+C{r}", FMT_INT, lambda tr, sr, er: f"=B{tr}+C{tr}"),       # D (4)
        ("合計含早間夜(房晚)", "合計_含早間夜(房晚)", FMT_INT, "sum"),                                     # E (5)
        ("站前含午茶訂單(筆)", "站前_含午茶訂單(筆)", FMT_INT, u_st["at_orders_unique"]),                  # F (6)
        ("主題含午茶訂單(筆)", "主題_含午茶訂單(筆)", FMT_INT, u_th["at_orders_unique"]),                  # G (7)
        ("合計含午茶訂單(筆)", lambda r: f"=F{r}+G{r}", FMT_INT, lambda tr, sr, er: f"=F{tr}+G{tr}"),     # H (8)
        ("合計含午茶間夜(房晚)", "合計_含午茶間夜(房晚)", FMT_INT, "sum"),                                 # I (9)
        ("雙館早餐預估(現場表)", "雙館_早餐預估(現場表)", FMT_INT, "sum"),                                 # J (10)
        ("站前早餐實際來客", "站前_早餐實際來客", FMT_INT, "sum"),                                         # K (11)
        ("主題早餐實際來客", "主題_早餐實際來客", FMT_INT, "sum"),                                         # L (12)
        ("合計早餐實際來客", lambda r: f"=K{r}+L{r}", FMT_INT, "sum"),                                    # M (13)
        ("早餐到餐率(%)", lambda r: f"=IF(J{r}>0,M{r}/J{r},0)", FMT_PCT1, lambda tr, sr, er: f"=IF(J{tr}>0,M{tr}/J{tr},0)"), # N (14)
        ("雙館午茶預估(現場表)", "雙館_午茶預估(現場表)", FMT_INT, "sum"),                                 # O (15)
        ("站前午茶實際來客", "站前_午茶實際來客", FMT_INT, "sum"),                                         # P (16)
        ("主題午茶實際來客", "主題_午茶實際來客", FMT_INT, "sum"),                                         # Q (17)
        ("合計午茶實際來客", lambda r: f"=P{r}+Q{r}", FMT_INT, "sum"),                                    # R (18)
        ("午茶到餐率(%)", lambda r: f"=IF(O{r}>0,R{r}/O{r},0)", FMT_PCT1, lambda tr, sr, er: f"=IF(O{tr}>0,R{tr}/O{tr},0)"), # S (19)
        ("4FHH實際來客", "4FHH實際來客", FMT_INT, "sum"),                                                 # T (20)
        ("站前早餐營收", "站前_早餐營收", FMT_MONEY, "sum"),                                              # U (21)
        ("主題早餐營收", "主題_早餐營收", FMT_MONEY, "sum"),                                              # V (22)
        ("①合計早餐營收", lambda r: f"=U{r}+V{r}", FMT_MONEY, "sum"),                                     # W (23)
        ("站前午茶營收", "站前_午茶營收", FMT_MONEY, "sum"),                                              # X (24)
        ("主題午茶營收", "主題_午茶營收", FMT_MONEY, "sum"),                                              # Y (25)
        ("②合計午茶營收", lambda r: f"=X{r}+Y{r}", FMT_MONEY, "sum"),                                     # Z (26)
        ("站前現場加購(F9-22)", "站前_現場加購(F9-22)", FMT_MONEY, "sum"),                                # AA (27)
        ("主題現場加購(F9-22)", "主題_現場加購(F9-22)", FMT_MONEY, "sum"),                                # AB (28)
        ("③現場加購餐飲營收(F9-22)", lambda r: f"=AA{r}+AB{r}", FMT_MONEY, "sum"),                        # AC (29)
        ("雙館餐飲認定總營收(①+②+③)", lambda r: f"=W{r}+Z{r}+AC{r}", FMT_MONEY, "sum"),                   # AD (30)
        ("雙館月房租費(EIS)", "雙館月房租費(EIS)", FMT_MONEY, "sum"),                                     # AE (31)
        ("雙館月總營收(EIS)", "雙館月總營收(EIS)", FMT_MONEY, "sum"),                                     # AF (32)
        ("含餐訂單帶動總房租", "含餐訂單帶動總房租", FMT_MONEY, "sum"),                                   # AG (33)
        ("早餐佔月總營收(%)", lambda r: f"=IF(AF{r}>0,W{r}/AF{r},0)", FMT_PCT2, lambda tr, sr, er: f"=IF(AF{tr}>0,W{tr}/AF{tr},0)"),   # AH (34)
        ("午茶佔月總營收(%)", lambda r: f"=IF(AF{r}>0,Z{r}/AF{r},0)", FMT_PCT2, lambda tr, sr, er: f"=IF(AF{tr}>0,Z{tr}/AF{tr},0)"),   # AI (35)
        ("現場加購佔月總營收(%)", lambda r: f"=IF(AF{r}>0,AC{r}/AF{r},0)", FMT_PCT2, lambda tr, sr, er: f"=IF(AF{tr}>0,AC{tr}/AF{tr},0)"), # AJ (36)
        ("餐飲佔月總營收(%)", lambda r: f"=IF(AF{r}>0,AD{r}/AF{r},0)", FMT_PCT2, lambda tr, sr, er: f"=IF(AF{tr}>0,AD{tr}/AF{tr},0)"), # AK (37)
        ("含餐撬動客房營收(%)", lambda r: f"=IF(AE{r}>0,AG{r}/AE{r},0)", FMT_PCT2, lambda tr, sr, er: f"=IF(AE{tr}>0,AG{tr}/AE{tr},0)"), # AL (38)
        ("ThePeak採購成本", "ThePeak採購成本", FMT_MONEY, "sum"),                                         # AM (39)
        ("ThePeak食材成本率(%)", lambda r: f"=IF(AD{r}>0,AM{r}/AD{r},0)", FMT_PCT1, lambda tr, sr, er: f"=IF(AD{tr}>0,AM{tr}/AD{tr},0)"), # AN (40)
        ("ThePeak食材毛利", lambda r: f"=AD{r}-AM{r}", FMT_MONEY, "sum"),                                 # AO (41)
        ("ThePeak食材投報率(%)", lambda r: f"=IF(AM{r}>0,AO{r}/AM{r},0)", FMT_PCT1, lambda tr, sr, er: f"=IF(AM{tr}>0,AO{tr}/AM{tr},0)"), # AP (42)
        ("4FHH採購成本(純成本無營收)", "4FHH採購成本(純成本無營收)", FMT_MONEY, "sum"),                     # AQ (43)
        ("4FHH單客平均成本", lambda r: f"=IF(T{r}>0,AQ{r}/T{r},0)", FMT_MONEY1, lambda tr, sr, er: f"=IF(T{tr}>0,AQ{tr}/T{tr},0)"),      # AR (44)
        ("全餐飲總採購支出(Peak+4FHH)", lambda r: f"=AM{r}+AQ{r}", FMT_MONEY, "sum"),                     # AS (45)
        ("成本資料來源", "成本資料來源", None, "1-10月會計總帳 + 11月日報暫結"),                            # AT (46)
    ]
    write_monthly_sheet(
        "01_雙館月度總表與成本效益", "0F766E",
        "2026/01–2026/11 雙館早餐 & 下午茶 & 現場加購收益、收益比與採購成本效益總表（站前館 + 主題館）",
        f"站前單含早 ${s_bf_p}/人 ｜ 行政貴賓廳 早${l_bf_p}+午${l_at_p}/人 ｜ 第 3 項「現場加購餐飲營收 (F9-22)」｜ 僅 37F The Peak 計投報率，4FHH 為無販售價值純成本",
        fill_hdr_teal, tot_cols_spec, df_tot
    )

    # =========================================================================
    # Sheet 2 & Sheet 3: 02_站前館月度統計 & 03_主題館月度統計 (完全對稱 38 欄 A..AL)
    # =========================================================================
    def make_hotel_cols_spec(u_dict):
        return [
            ("月份", "月份", None, "label"),                                                                 # A (1)
            ("含早餐訂單(筆)", "含早餐訂單數(筆)", FMT_INT, u_dict["bf_orders_unique"]),                       # B (2)
            ("含早餐間夜(房晚)", "含早餐間夜(房晚)", FMT_INT, "sum"),                                         # C (3)
            ("行政廳早餐人次", "行政廳早餐人次", FMT_INT, "sum"),                                             # D (4)
            ("單含早早餐人次", "單含早早餐人次", FMT_INT, "sum"),                                             # E (5)
            ("現場加購早人次(營收列F9-22)", "現場加購早餐人次(營收列F9-22)", FMT_INT, "sum"),                  # F (6)
            ("有效含早總人次", lambda r: f"=D{r}+E{r}+F{r}", FMT_INT, "sum"),                                 # G (7)
            ("含午茶訂單(筆)", "含下午茶訂單數(筆)", FMT_INT, u_dict["at_orders_unique"]),                     # H (8)
            ("含午茶間夜(房晚)", "含下午茶間夜(房晚)", FMT_INT, "sum"),                                       # I (9)
            ("行政廳午茶人次", "行政廳午茶人次", FMT_INT, "sum"),                                             # J (10)
            ("現場加購午人次(營收列F9-22)", "現場加購午茶人次(營收列F9-22)", FMT_INT, "sum"),                  # K (11)
            ("有效含午總人次", lambda r: f"=J{r}+K{r}", FMT_INT, "sum"),                                      # L (12)
            ("早餐預估(現場表)", "早餐預估來客(現場表)", FMT_INT, "sum"),                                     # M (13)
            ("早餐實際來客數", "早餐實際來客數", FMT_INT, "sum"),                                             # N (14)
            ("早餐到餐率(%)", lambda r: f"=IF(M{r}>0,N{r}/M{r},0)", FMT_PCT1, lambda tr, sr, er: f"=IF(M{tr}>0,N{tr}/M{tr},0)"), # O (15)
            ("午茶預估(現場表)", "下午茶預估來客(現場表)", FMT_INT, "sum"),                                   # P (16)
            ("午茶實際來客數", "下午茶實際來客數", FMT_INT, "sum"),                                           # Q (17)
            ("午茶到餐率(%)", lambda r: f"=IF(P{r}>0,Q{r}/P{r},0)", FMT_PCT1, lambda tr, sr, er: f"=IF(P{tr}>0,Q{tr}/P{tr},0)"), # R (18)
            (f"行政廳早餐營收(${l_bf_p}/人)", lambda r: f"=D{r}*{l_bf_p}", FMT_MONEY, "sum"),                  # S (19)
            (f"單含早早餐營收(${s_bf_p}/人)", lambda r: f"=E{r}*{s_bf_p}", FMT_MONEY, "sum"),                  # T (20)
            ("①早餐總營收", lambda r: f"=S{r}+T{r}", FMT_MONEY, "sum"),                                       # U (21)
            (f"②下午茶總營收(${l_at_p}/人)", lambda r: f"=J{r}*{l_at_p}", FMT_MONEY, "sum"),                  # V (22)
            ("③現場加購餐飲營收(F9-22)", "現場加購餐飲營收(F9-22)", FMT_MONEY, "sum"),                        # W (23)
            ("餐飲認定總營收(①+②+③)", lambda r: f"=U{r}+V{r}+W{r}", FMT_MONEY, "sum"),                        # X (24)
            ("全館月房租費(EIS)", "全館月房租費(EIS)", FMT_MONEY, "sum"),                                     # Y (25)
            ("全館月總營收(EIS)", "全館月總營收(EIS)", FMT_MONEY, "sum"),                                     # Z (26)
            ("含餐訂單帶動總房租", "含餐訂單帶動總房租", FMT_MONEY, "sum"),                                   # AA (27)
            ("早餐佔全館總營收(%)", lambda r: f"=IF(Z{r}>0,U{r}/Z{r},0)", FMT_PCT2, lambda tr, sr, er: f"=IF(Z{tr}>0,U{tr}/Z{tr},0)"), # AB (28)
            ("午茶佔全館總營收(%)", lambda r: f"=IF(Z{r}>0,V{r}/Z{r},0)", FMT_PCT2, lambda tr, sr, er: f"=IF(Z{tr}>0,V{tr}/Z{tr},0)"), # AC (29)
            ("現場加購佔全館總營收(%)", lambda r: f"=IF(Z{r}>0,W{r}/Z{r},0)", FMT_PCT2, lambda tr, sr, er: f"=IF(Z{tr}>0,W{tr}/Z{tr},0)"), # AD (30)
            ("餐飲佔全館總營收(%)", lambda r: f"=IF(Z{r}>0,X{r}/Z{r},0)", FMT_PCT2, lambda tr, sr, er: f"=IF(Z{tr}>0,X{tr}/Z{tr},0)"), # AE (31)
            ("含餐撬動客房營收(%)", lambda r: f"=IF(Y{r}>0,AA{r}/Y{r},0)", FMT_PCT2, lambda tr, sr, er: f"=IF(Y{tr}>0,AA{tr}/Y{tr},0)"), # AF (32)
            ("ThePeak攤提成本", "ThePeak攤提成本", FMT_MONEY, "sum"),                                         # AG (33)
            ("ThePeak食材成本率(%)", lambda r: f"=IF(X{r}>0,AG{r}/X{r},0)", FMT_PCT1, lambda tr, sr, er: f"=IF(X{tr}>0,AG{tr}/X{tr},0)"), # AH (34)
            ("ThePeak食材毛利", lambda r: f"=X{r}-AG{r}", FMT_MONEY, "sum"),                                  # AI (35)
            ("ThePeak食材投報率(%)", lambda r: f"=IF(AG{r}>0,AI{r}/AG{r},0)", FMT_PCT1, lambda tr, sr, er: f"=IF(AG{tr}>0,AI{tr}/AG{tr},0)"), # AJ (36)
            ("4FHH攤提成本(50%純成本)", "4FHH攤提成本(50%純成本)", FMT_MONEY, "sum"),                          # AK (37)
            ("全餐飲總採購支出(Peak+4FHH)", lambda r: f"=AG{r}+AK{r}", FMT_MONEY, "sum"),                      # AL (38)
        ]

    write_monthly_sheet(
        "02_站前館月度統計", "1E3A8A",
        f"【站前館】2026/01–2026/11 早餐 & 下午茶 & 現場加購月度統計（單含早 ${s_bf_p} / 行政廳 ${l_bf_p}+${l_at_p} / F9-22 實收）",
        "已剔除小鹿/國旅與所有招待單；所有營收欄位以 Excel 公式運算 (=U+V+W)，僅 37F The Peak 計投報率，與分頁 05 原單明細 0 元誤差",
        fill_hdr_blue, make_hotel_cols_spec(u_st), df_st
    )
    write_monthly_sheet(
        "03_主題館月度統計", "B45309",
        f"【主題館】2026/01–2026/11 早餐 & 下午茶 & 現場加購月度統計（行政廳 ${l_bf_p}+${l_at_p} / F9-22 實收；單含早 = 0）",
        "已剔除小鹿/國旅與所有招待單；主題館未販售單含早（單含早 = 0）；僅 37F The Peak 計投報率，與分頁 06 原單明細 0 元誤差",
        fill_hdr_amber, make_hotel_cols_spec(u_th), df_th
    )

    # =========================================================================
    # Sheet 4: 04_單含早與現場加購核對 (站前單含早$400 + 雙館F9-22現場加購實收)
    # =========================================================================
    ws4 = wb.create_sheet("04_單含早與現場加購核對")
    ws4.sheet_properties.tabColor = "5B21B6"
    df_sbf = df_ord_calc[df_ord_calc["track"] == "SINGLE_BF"].copy()
    df_f22 = df_ord_calc[df_ord_calc["calc_f9_22_rev"] != 0].copy()

    style_banner(
        ws4, 15,
        f"【專項軌道核對】站前館單含早（NT${s_bf_p:,}/人）＋ 雙館現場加價購（F9-22 實收）",
        f"站前單含早 {df_sbf['rv01'].nunique() if not df_sbf.empty else 0:,} 筆 ({int(df_sbf['bf_pax'].sum()) if not df_sbf.empty else 0:,} 人次；主題館 0 筆) ｜ 雙館 F9-22 現場加購實收 NT${int(df_f22['calc_f9_22_rev'].sum()):,}（已剔除小鹿/國旅與所有招待單）"
    )

    r_cur = 4
    if not df_sbf.empty:
        ws4.cell(r_cur, 1, f"一、【站前館單含早訂單】按「銷售通路 × 房型」彙總（每人固定 NT${s_bf_p:,}；主題館無單含早產品 = 0 筆）").font = font_sec
        r_cur += 1
        agg_hdrs = ["館別", "銷售平台(通路)", "通路計價類別", "原始房型", "不重複訂單(筆)", "含早間夜(房晚)", "早餐總人次", "認定單價(NT$)", "單含早總營收(公式)"]
        for j, h in enumerate(agg_hdrs, 1):
            c = ws4.cell(r_cur, j, h)
            c.font = font_hdr
            c.fill = fill_hdr_purple
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = border_cell
        ws4.row_dimensions[r_cur].height = 26
        r_cur += 1
        agg_first = r_cur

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
            c = ws4.cell(r_cur, j, f"=SUM({cl}{agg_first}:{cl}{r_cur-1})")
            c.font = font_tot
            c.number_format = FMT_INT if j <= 7 else FMT_MONEY
        ws4.cell(r_cur, 8, s_bf_p).font = font_tot
        ws4.cell(r_cur, 8).number_format = FMT_MONEY
        for j in range(1, 10):
            ws4.cell(r_cur, j).fill = fill_tot
            ws4.cell(r_cur, j).border = border_tot
        r_cur += 2

    # 區塊二：雙館 F9-22 現場加價購逐筆實收核對
    if not df_f22.empty:
        ws4.cell(r_cur, 1, "二、【現場加購餐飲營收 (F9 登錄 >> 22 餐飲費)】逐筆實收帳務核對（100% 吻合金旭 EIS03 餐飲費，不重複計價 HTHP）").font = font_sec
        r_cur += 1
        f22_hdrs = ["館別", "月份", "入帳日期(FX02)", "金旭單號(RV01)", "入住日", "退房日", "房號", "旅客姓名", "房型", "原訂專案(AC11)", "F9-22實收金額(NT$)"]
        for j, h in enumerate(f22_hdrs, 1):
            c = ws4.cell(r_cur, j, h)
            c.font = font_hdr
            c.fill = fill_hdr_teal
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = border_cell
        ws4.row_dimensions[r_cur].height = 25
        r_cur += 1
        f22_first = r_cur
        for rec in df_f22.itertuples(index=False):
            vals = [
                rec.hotel, rec.ym, rec.service_date, str(rec.rv01), rec.ci_date, rec.co_date,
                str(rec.room_no or ""), rec.guest_name, rec.cur_rt or rec.orig_rt, rec.ac11, int(rec.calc_f9_22_rev)
            ]
            for j, v in enumerate(vals, 1):
                c = ws4.cell(r_cur, j, v)
                c.font = font_body
                c.border = border_cell
                if j == 11:
                    c.number_format = FMT_MONEY
            r_cur += 1
        ws4.cell(r_cur, 1, "現場加購 (F9-22) 實收總計").font = font_tot
        c_f22_sum = ws4.cell(r_cur, 11, f"=SUM(K{f22_first}:K{r_cur-1})")
        c_f22_sum.font = font_tot
        c_f22_sum.number_format = FMT_MONEY
        for j in range(1, 12):
            ws4.cell(r_cur, j).fill = fill_tot
            ws4.cell(r_cur, j).border = border_tot
        r_cur += 2

    # 區塊三：站前館單含早逐筆服務明細
    if not df_sbf.empty:
        ws4.cell(r_cur, 1, f"三、【站前館單含早訂單】逐筆服務明細（每一列對應金旭單號 RV01，營收欄為 =人數×${s_bf_p} 公式）").font = font_sec
        r_cur += 1
        det_hdrs = [
            "館別", "月份", "服務日期(用餐日)", "金旭單號(RV01)", "入住日(CI)", "退房日(CO)", "旅客姓名",
            "原始房型", "金旭專案(AC11)", "銷售通路", "通路類別", "含早間夜", "早餐人數", "認定單價", "單含早早餐營收"
        ]
        for j, h in enumerate(det_hdrs, 1):
            c = ws4.cell(r_cur, j, h)
            c.font = font_hdr
            c.fill = fill_hdr_slate
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = border_cell
        ws4.row_dimensions[r_cur].height = 26
        r_cur += 1
        dr_first = r_cur
        for rec in df_sbf.itertuples(index=False):
            row_vals = [
                rec.hotel, rec.ym, rec.service_date, str(rec.rv01), rec.ci_date, rec.co_date, rec.guest_name,
                rec.orig_rt, rec.ac11, rec.ch_group, BASIS_ZH_MAP.get(rec.rate_basis, rec.rate_basis),
                int(rec.bf_rn), int(rec.bf_pax), s_bf_p, f"=M{r_cur}*N{r_cur}"
            ]
            for j, v in enumerate(row_vals, 1):
                c = ws4.cell(r_cur, j, v)
                c.font = font_body
                c.border = border_cell
                if j in (12, 13):
                    c.number_format = FMT_INT
                elif j in (14, 15):
                    c.number_format = FMT_MONEY
            r_cur += 1

        ws4.cell(r_cur, 1, "單含早明細合計").font = font_tot
        for j in (12, 13, 15):
            cl = get_column_letter(j)
            c = ws4.cell(r_cur, j, f"=SUM({cl}{dr_first}:{cl}{r_cur-1})")
            c.font = font_tot
            c.number_format = FMT_INT if j <= 13 else FMT_MONEY
        for j in range(1, 16):
            ws4.cell(r_cur, j).fill = fill_tot
            ws4.cell(r_cur, j).border = border_tot

    auto_width(ws4, min_w=10, max_w=28)

    # =========================================================================
    # Sheet 5 & 6: 雙館含餐訂單明細 (24 欄 A..X，每列 =人數×單價 + F9-22 公式！)
    # =========================================================================
    def write_order_detail_sheet(sheet_name, hotel_name):
        ws = wb.create_sheet(sheet_name)
        ws.sheet_properties.tabColor = "475569"
        sub = df_ord_calc[df_ord_calc["hotel"] == hotel_name].copy()
        hdrs = [
            "月份", "服務/入帳日", "金旭單號(RV01)", "入住(CI)", "退房(CO)", "狀態", "房號", "旅客姓名",
            "原始房型", "實際房型", "金旭專案(AC11)", "銷售通路", "三軌訂單類別",
            "含早間夜", "含午間夜", "早餐人數", "早餐單價", "①認定早餐營收",
            "午茶人數", "午茶單價", "②認定午茶營收", "③現場加購(F9-22)", "當日餐飲營收合計", "歸屬含餐房租"
        ]
        style_banner(
            ws, len(hdrs),
            f"【{hotel_name}】2026/01–2026/11 含早餐 & 含下午茶 & F9-22 現場加購逐筆稽核底稿（100% 金旭有效計費原單）",
            f"共 {len(sub):,} 筆明細 / {sub['rv01'].nunique() if not sub.empty else 0:,} 張不重複單號（已剔除小鹿/國旅與所有招待單）｜ 每列內建 =人數×單價 與 =①+②+③ 公式，底部 SUM 與月度表 100% 零誤差吻合"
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
            f22_v = int(rec.calc_f9_22_rev)
            vals = [
                rec.ym, rec.service_date, str(rec.rv01), rec.ci_date, rec.co_date, rec.rv_status, str(rec.room_no or ""), rec.guest_name,
                rec.orig_rt, rec.cur_rt, rec.ac11, rec.ch_group, rec.track_label,
                int(rec.bf_rn), int(rec.at_rn),
                int(rec.bf_pax), bf_u, f"=P{r_num}*Q{r_num}",
                int(rec.at_pax), at_u, f"=S{r_num}*T{r_num}",
                f22_v, f"=R{r_num}+U{r_num}+V{r_num}", float(rec.room_rev)
            ]
            for j, v in enumerate(vals, 1):
                c = ws.cell(r_num, j, v)
                c.font = font_body
                if j in (14, 15, 16, 19):
                    c.number_format = FMT_INT
                elif j in (17, 18, 20, 21, 22, 23, 24):
                    c.number_format = FMT_MONEY
            r_num += 1

        ws.cell(r_num, 1, f"{hotel_name} 明細合計").font = font_tot
        ws.cell(r_num, 3, f"不重複 {sub['rv01'].nunique():,} 筆").font = font_tot
        for j in (14, 15, 16, 18, 19, 21, 22, 23, 24):
            cl = get_column_letter(j)
            c = ws.cell(r_num, j, f"=SUM({cl}5:{cl}{r_num-1})" if r_num > 5 else 0)
            c.font = font_tot
            c.number_format = FMT_INT if j in (14, 15, 16, 19) else FMT_MONEY
        for j in range(1, len(hdrs) + 1):
            ws.cell(r_num, j).fill = fill_tot
            ws.cell(r_num, j).border = border_tot
        ws.freeze_panes = "D5"
        ws.auto_filter.ref = f"A4:{get_column_letter(len(hdrs))}{max(4, r_num-1)}"
        widths = [10, 14, 13, 12, 12, 7, 8, 18, 10, 10, 26, 15, 24, 10, 10, 10, 10, 14, 10, 10, 14, 15, 16, 14]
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
        "1-10 月取自官方會計總帳 (purchase_data 含稅小計)，11 月取自現場每日採購日報表暫結；4FHH 無販售價值故僅統計採購與單客成本；逐筆 3,366 張原單見分頁 09"
    )
    ws8.cell(4, 1, "一、每月採購成本、雙館攤提與單客平均食材成本統計").font = font_sec
    c_hdrs = [
        "月份", "ThePeak採購成本", "Peak單據數", "4FHH採購成本(純成本)", "4FHH單據數", "全餐飲總採購支出",
        "站前Peak攤提", "主題Peak攤提", "站前4FHH攤提", "主題4FHH攤提",
        "早餐單客成本(CB)", "午茶單客成本(CA)", "4FHH單客平均成本", "ThePeak食材成本率(%)", "成本資料來源"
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
            rc["月份"], rc["ThePeak採購成本"], rc["ThePeak單據筆數"], rc["4FHH採購成本(純成本無營收)"], rc["4FHH單據筆數"],
            f"=B{r8}+D{r8}",
            rc["站前_Peak攤提"], rc["主題_Peak攤提"], rc["站前_4FHH攤提"], rc["主題_4FHH攤提"],
            rc["早餐單客食材成本(CB)"], rc["午茶單客食材成本(CA)"], rc["4FHH單客平均成本"],
            rc["ThePeak食材成本率(%)"] / 100.0, rc["成本資料來源"]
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
    ws8.cell(r8, 14, "='01_雙館月度總表與成本效益'!AN16").font = font_tot
    ws8.cell(r8, 14).number_format = FMT_PCT1
    ws8.cell(r8, 15, "1-10月會計總帳 + 11月日報暫結").font = font_tot
    for j in range(1, 16):
        ws8.cell(r8, j).fill = fill_tot
        ws8.cell(r8, j).border = border_tot

    if df_pur is not None and not df_pur.empty:
        df_p2 = df_pur.copy()
        df_p2["amount"] = pd.to_numeric(df_p2["amount"], errors="coerce").fillna(0.0)
        df_p2["supplier"] = df_p2["supplier"].fillna("—").replace("", "—")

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
    # Sheet 9: 09_採購成本逐筆明細 (3,366 筆原始採購單據)
    # =========================================================================
    ws9 = wb.create_sheet("09_採購成本逐筆明細")
    ws9.sheet_properties.tabColor = "7C2D12"
    pur_hdrs = ["月份", "採購日期", "歸屬單位", "原始部門欄", "供應商", "品項名稱", "規格說明", "數量", "單位", "單價(含稅)", "小計金額(NT$)", "資料來源"]
    style_banner(
        ws9, len(pur_hdrs),
        "2026/01–2026/11 餐飲採購成本逐筆原始單據底稿（37F The Peak & 4F Happy Hour）",
        f"共 {len(df_pur) if df_pur is not None else 0:,} 筆採購明細 ｜ 底部 SUM 合計對齊分頁 01 及分頁 08"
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


def build_owner_slim_excel_bytes(
    meta: dict,
    df_tot: pd.DataFrame,
    df_cost: pd.DataFrame,
    df_ord_calc: pd.DataFrame,
    df_pur: pd.DataFrame,
    params_desc: dict,
) -> bytes:
    """
    產出「業主精簡底稿版」5 分頁 Excel 工作簿（僅保留原 05、06、07、08 四大核心分頁 ＋ 全新規劃專屬封面）：
    - 00_封面與分頁導覽（專為此 4 大分頁重新規劃之白話導覽、全期核心數據動態公式總覽與口徑說明）
    - 01_站前館含餐訂單明細（原 05 分頁：站前館全部金旭有效計費原單 RV01 與公式）
    - 02_主題館含餐訂單明細（原 06 分頁：主題館全部金旭有效計費原單 RV01 與公式）
    - 03_每日實際來客明細（原 07 分頁：334 天雙館早/午茶預估 vs 實際來客與 4FHH 來客）
    - 04_餐飲成本統計分析（原 08 分頁：The Peak & 4FHH 月度分攤、單客成本、供應商與前 25 大品項排行）
    所有跨分頁公式 100% 自洽連動（無任何外部或已刪除分頁參照）。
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

    s_bf_p = int(params_desc["single_bf"])
    l_bf_p = int(params_desc["lounge_bf"])
    l_at_p = int(params_desc["lounge_at"])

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

    # 先保留第一個工作表作為封面，待 01~04 分頁寫入取得精準合計列號後回填封面公式
    ws0 = wb.active
    ws0.title = "00_封面與分頁導覽"
    ws0.sheet_properties.tabColor = "1E3A8A"

    # =========================================================================
    # 分頁 01 & 02：雙館含餐訂單明細（原 05、06 分頁）
    # =========================================================================
    def write_slim_order_sheet(sheet_name, hotel_name):
        ws = wb.create_sheet(sheet_name)
        ws.sheet_properties.tabColor = "475569"
        sub = df_ord_calc[df_ord_calc["hotel"] == hotel_name].copy()
        hdrs = [
            "月份", "服務/入帳日", "金旭單號(RV01)", "入住(CI)", "退房(CO)", "狀態", "房號", "旅客姓名",
            "原始房型", "實際房型", "金旭專案(AC11)", "銷售通路", "三軌訂單類別",
            "含早間夜", "含午間夜", "早餐人數", "早餐單價", "①認定早餐營收",
            "午茶人數", "午茶單價", "②認定午茶營收", "③現場加購(F9-22)", "當日餐飲營收合計", "歸屬含餐房租"
        ]
        style_banner(
            ws, len(hdrs),
            f"【{hotel_name}】2026/01–2026/11 含早餐 & 含下午茶 & F9-22 現場加購逐筆稽核底稿（100% 金旭有效計費原單）",
            f"共 {len(sub):,} 筆明細 / {sub['rv01'].nunique() if not sub.empty else 0:,} 張不重複單號（已剔除小鹿/國旅與所有招待單）｜ 每列內建 =人數×單價 與 =①+②+③ 公式，底部 SUM 自動連動至封面總覽表"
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
            f22_v = int(rec.calc_f9_22_rev)
            vals = [
                rec.ym, rec.service_date, str(rec.rv01), rec.ci_date, rec.co_date, rec.rv_status, str(rec.room_no or ""), rec.guest_name,
                rec.orig_rt, rec.cur_rt, rec.ac11, rec.ch_group, rec.track_label,
                int(rec.bf_rn), int(rec.at_rn),
                int(rec.bf_pax), bf_u, f"=P{r_num}*Q{r_num}",
                int(rec.at_pax), at_u, f"=S{r_num}*T{r_num}",
                f22_v, f"=R{r_num}+U{r_num}+V{r_num}", float(rec.room_rev)
            ]
            for j, v in enumerate(vals, 1):
                c = ws.cell(r_num, j, v)
                c.font = font_body
                if j in (14, 15, 16, 19):
                    c.number_format = FMT_INT
                elif j in (17, 18, 20, 21, 22, 23, 24):
                    c.number_format = FMT_MONEY
            r_num += 1

        ws.cell(r_num, 1, f"{hotel_name} 明細合計").font = font_tot
        ws.cell(r_num, 3, f"不重複 {sub['rv01'].nunique():,} 筆").font = font_tot
        for j in (14, 15, 16, 18, 19, 21, 22, 23, 24):
            cl = get_column_letter(j)
            c = ws.cell(r_num, j, f"=SUM({cl}5:{cl}{r_num-1})" if r_num > 5 else 0)
            c.font = font_tot
            c.number_format = FMT_INT if j in (14, 15, 16, 19) else FMT_MONEY
        for j in range(1, len(hdrs) + 1):
            ws.cell(r_num, j).fill = fill_tot
            ws.cell(r_num, j).border = border_tot
        ws.freeze_panes = "D5"
        ws.auto_filter.ref = f"A4:{get_column_letter(len(hdrs))}{max(4, r_num-1)}"
        widths = [10, 14, 13, 12, 12, 7, 8, 18, 10, 10, 26, 15, 24, 10, 10, 10, 10, 14, 10, 10, 14, 15, 16, 14]
        for idx_w, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(idx_w)].width = w

        u_bf = int(sub[sub["bf_pax"] > 0]["rv01"].nunique()) if not sub.empty else 0
        u_at = int(sub[sub["at_pax"] > 0]["rv01"].nunique()) if not sub.empty else 0
        return r_num, len(sub), u_bf, u_at

    r_st_tot, len_st, u_st_bf, u_st_at = write_slim_order_sheet("01_站前館含餐訂單明細", "站前館")
    r_th_tot, len_th, u_th_bf, u_th_at = write_slim_order_sheet("02_主題館含餐訂單明細", "主題館")

    # =========================================================================
    # 分頁 03：每日實際來客明細（原 07 分頁）
    # =========================================================================
    ws_dg = wb.create_sheet("03_每日實際來客明細")
    ws_dg.sheet_properties.tabColor = "CA8A04"
    dg_list = meta.get("daily_guests", [])
    style_banner(
        ws_dg, 13,
        "2026/01/01–2026/11/30 現場每日實際來客數核對底稿（Google Sheets f&b_report）",
        f"共 {len(dg_list)} 天完整紀錄（雙館早餐、雙館下午茶預估 vs 實際來客與 4F Happy Hour 實際來客）"
    )
    g_hdrs = [
        "日期", "月份", "站前早預估", "站前早實際", "主題早預估", "主題早實際", "合計早實際",
        "站前午預估", "站前午實際", "主題午預估", "主題午實際", "合計午實際", "4FHH實際來客"
    ]
    for j, h in enumerate(g_hdrs, 1):
        c = ws_dg.cell(4, j, h)
        c.font = font_hdr
        c.fill = fill_hdr_amber
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border_cell
    ws_dg.row_dimensions[4].height = 24

    r_dg = 5
    for d in dg_list:
        vals = [
            d["date"], d["ym"],
            d["st_bf_est"], d["st_bf_act"], d["th_bf_est"], d["th_bf_act"], f"=D{r_dg}+F{r_dg}",
            d["st_af_est"], d["st_af_act"], d["th_af_est"], d["th_af_act"], f"=I{r_dg}+K{r_dg}",
            d["hh_act"]
        ]
        for j, v in enumerate(vals, 1):
            c = ws_dg.cell(r_dg, j, v)
            c.font = font_body
            if j >= 3:
                c.number_format = FMT_INT
        r_dg += 1

    r_dg_tot = r_dg
    ws_dg.cell(r_dg_tot, 1, "全期合計").font = font_tot
    for j in range(3, 14):
        cl = get_column_letter(j)
        c = ws_dg.cell(r_dg_tot, j, f"=SUM({cl}5:{cl}{r_dg_tot-1})" if r_dg_tot > 5 else 0)
        c.font = font_tot
        c.number_format = FMT_INT
    for j in range(1, 14):
        ws_dg.cell(r_dg_tot, j).fill = fill_tot
        ws_dg.cell(r_dg_tot, j).border = border_tot
    ws_dg.freeze_panes = "C5"
    auto_width(ws_dg, min_w=11, max_w=16)

    # =========================================================================
    # 分頁 04：餐飲成本統計分析（原 08 分頁；公式 100% 自洽連動分頁 01、02、03）
    # =========================================================================
    ws_c = wb.create_sheet("04_餐飲成本統計分析")
    ws_c.sheet_properties.tabColor = "991B1B"
    pur_cnt = len(df_pur) if df_pur is not None else 0
    style_banner(
        ws_c, 15,
        "2026/01–2026/11 餐飲採購成本統計總覽（37F The Peak & 4F Happy Hour）",
        f"1-10 月取自官方會計總帳 (purchase_data 含稅小計)，11 月取自現場每日採購日報暫結（共彙總 {pur_cnt:,} 筆採購單據）；4FHH 無販售價值故僅統計採購與單客成本"
    )
    ws_c.cell(4, 1, "一、每月採購成本、雙館攤提與單客平均食材成本統計").font = font_sec
    c_hdrs = [
        "月份", "ThePeak採購成本", "Peak單據數", "4FHH採購成本(純成本)", "4FHH單據數", "全餐飲總採購支出",
        "站前Peak攤提", "主題Peak攤提", "站前4FHH攤提", "主題4FHH攤提",
        "早餐單客成本(CB)", "午茶單客成本(CA)", "4FHH單客平均成本", "ThePeak食材成本率(%)", "成本資料來源"
    ]
    for j, h in enumerate(c_hdrs, 1):
        c = ws_c.cell(5, j, h)
        c.font = font_hdr
        c.fill = fill_hdr_red
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border_cell
    ws_c.row_dimensions[5].height = 28

    rc_row = 6
    for idx_c, (_, rc) in enumerate(df_cost.iterrows()):
        vals = [
            rc["月份"], rc["ThePeak採購成本"], rc["ThePeak單據筆數"], rc["4FHH採購成本(純成本無營收)"], rc["4FHH單據筆數"],
            f"=B{rc_row}+D{rc_row}",
            rc["站前_Peak攤提"], rc["主題_Peak攤提"], rc["站前_4FHH攤提"], rc["主題_4FHH攤提"],
            rc["早餐單客食材成本(CB)"], rc["午茶單客食材成本(CA)"], rc["4FHH單客平均成本"],
            rc["ThePeak食材成本率(%)"] / 100.0, rc["成本資料來源"]
        ]
        for j, v in enumerate(vals, 1):
            c = ws_c.cell(rc_row, j, v)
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
        rc_row += 1

    r_c_tot = rc_row
    ws_c.cell(r_c_tot, 1, "1-11月成本合計").font = font_tot
    for j in (2, 3, 4, 5, 6, 7, 8, 9, 10):
        cl = get_column_letter(j)
        c = ws_c.cell(r_c_tot, j, f"=SUM({cl}6:{cl}{r_c_tot-1})")
        c.font = font_tot
        c.number_format = FMT_INT if j in (3, 5) else FMT_MONEY
    k_w = float(params_desc.get("k_val", 0.6))
    c_cb_tot = ws_c.cell(
        r_c_tot, 11,
        f"=IF(('03_每日實際來客明細'!G{r_dg_tot}+{k_w}*'03_每日實際來客明細'!L{r_dg_tot})>0,"
        f"B{r_c_tot}/('03_每日實際來客明細'!G{r_dg_tot}+{k_w}*'03_每日實際來客明細'!L{r_dg_tot}),0)"
    )
    c_cb_tot.font = font_tot
    c_cb_tot.number_format = FMT_MONEY1
    c_ca_tot = ws_c.cell(r_c_tot, 12, f"=K{r_c_tot}*{k_w}")
    c_ca_tot.font = font_tot
    c_ca_tot.number_format = FMT_MONEY1
    c_hh_tot = ws_c.cell(r_c_tot, 13, f"=IF('03_每日實際來客明細'!M{r_dg_tot}>0,D{r_c_tot}/'03_每日實際來客明細'!M{r_dg_tot},0)")
    c_hh_tot.font = font_tot
    c_hh_tot.number_format = FMT_MONEY1
    c_cr_tot = ws_c.cell(
        r_c_tot, 14,
        f"=IF(('01_站前館含餐訂單明細'!W{r_st_tot}+'02_主題館含餐訂單明細'!W{r_th_tot})>0,"
        f"B{r_c_tot}/('01_站前館含餐訂單明細'!W{r_st_tot}+'02_主題館含餐訂單明細'!W{r_th_tot}),0)"
    )
    c_cr_tot.font = font_tot
    c_cr_tot.number_format = FMT_PCT1
    ws_c.cell(r_c_tot, 15, "1-10月會計總帳 + 11月日報暫結").font = font_tot
    for j in range(1, 16):
        ws_c.cell(r_c_tot, j).fill = fill_tot
        ws_c.cell(r_c_tot, j).border = border_tot

    if df_pur is not None and not df_pur.empty:
        df_p2 = df_pur.copy()
        df_p2["amount"] = pd.to_numeric(df_p2["amount"], errors="coerce").fillna(0.0)
        df_p2["supplier"] = df_p2["supplier"].fillna("—").replace("", "—")

        rc_row += 2
        ws_c.cell(rc_row, 1, "二、2026/01–2026/11 餐飲供應商採購金額統計排行（The Peak & 4FHH）").font = font_sec
        rc_row += 1
        sup_hdrs = ["排名", "部門單位", "供應商名稱", "採購單據筆數", "合計採購金額(NT$)", "佔該單位總採購比(%)"]
        for j, h in enumerate(sup_hdrs, 1):
            c = ws_c.cell(rc_row, j, h)
            c.font = font_hdr
            c.fill = fill_hdr_teal
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = border_cell
        rc_row += 1
        unit_totals = df_p2.groupby("unit")["amount"].sum().to_dict()
        sup_agg = (
            df_p2.groupby(["unit", "supplier"], as_index=False)
            .agg(cnt=("amount", "count"), amt=("amount", "sum"))
            .sort_values(["unit", "amt"], ascending=[False, False])
        )
        sup_first_r = rc_row
        for rk, it in enumerate(sup_agg.itertuples(index=False), 1):
            utot = unit_totals.get(it.unit, 1.0)
            vals = [rk, "37F The Peak" if it.unit == "THE_PEAK" else "4F Happy Hour", it.supplier, int(it.cnt), round(float(it.amt), 0), float(it.amt) / utot if utot > 0 else 0.0]
            for j, v in enumerate(vals, 1):
                c = ws_c.cell(rc_row, j, v)
                c.font = font_body
                c.border = border_cell
                if j in (1, 4):
                    c.number_format = FMT_INT
                elif j == 5:
                    c.number_format = FMT_MONEY
                elif j == 6:
                    c.number_format = FMT_PCT1
            rc_row += 1
        if rc_row > sup_first_r:
            ws_c.cell(rc_row, 2, "供應商採購總計").font = font_tot
            c_scnt = ws_c.cell(rc_row, 4, f"=SUM(D{sup_first_r}:D{rc_row-1})")
            c_scnt.font = font_tot
            c_scnt.number_format = FMT_INT
            c_samt = ws_c.cell(rc_row, 5, f"=SUM(E{sup_first_r}:E{rc_row-1})")
            c_samt.font = font_tot
            c_samt.number_format = FMT_MONEY
            for j in range(1, 7):
                ws_c.cell(rc_row, j).fill = fill_tot
                ws_c.cell(rc_row, j).border = border_tot
            rc_row += 1

        for unit_code, unit_lbl in [("THE_PEAK", "37F The Peak"), ("4FHH", "4F Happy Hour")]:
            rc_row += 2
            ws_c.cell(rc_row, 1, f"三、【{unit_lbl}】前 25 大採購品項支出排行").font = font_sec
            rc_row += 1
            p_hdrs = ["排名", "品項名稱", "主要供應商", "採購次數", "合計採購金額(NT$)", "佔該單位總支出(%)"]
            for j, h in enumerate(p_hdrs, 1):
                c = ws_c.cell(rc_row, j, h)
                c.font = font_hdr
                c.fill = fill_hdr_slate
                c.alignment = Alignment(horizontal="center", vertical="center")
                c.border = border_cell
            rc_row += 1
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
                    c = ws_c.cell(rc_row, j, v)
                    c.font = font_body
                    c.border = border_cell
                    if j in (1, 4):
                        c.number_format = FMT_INT
                    elif j == 5:
                        c.number_format = FMT_MONEY
                    elif j == 6:
                        c.number_format = FMT_PCT1
                rc_row += 1

    alerts = meta.get("missing_hthp_alerts", [])
    if alerts:
        rc_row += 2
        ws_c.cell(rc_row, 1, f"四、金旭內控備查：專案名稱寫「含行政貴賓廳」但 HTHP 未掛載 BF/AT 之訂單（共 {len(alerts)} 筆，未計入主表以維持 100% 符合 HTHP）").font = font_sec
        rc_row += 1
        a_hdrs = ["館別", "金旭單號(RV01)", "入住日", "退房日", "房型", "專案名稱(AC11)", "房晚", "房租金額", "旅客姓名"]
        for j, h in enumerate(a_hdrs, 1):
            c = ws_c.cell(rc_row, j, h)
            c.font = font_hdr
            c.fill = fill_hdr_amber
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = border_cell
        rc_row += 1
        for al in alerts:
            vals = [al["hotel"], str(al["rv01"]), al["ci_date"], al["co_date"], al["rt"], al["ac11"], int(al["rn"]), float(al["room_rev"]), al["guest_name"]]
            for j, v in enumerate(vals, 1):
                c = ws_c.cell(rc_row, j, v)
                c.font = font_body
                c.fill = fill_warn
                c.border = border_cell
                if j == 7:
                    c.number_format = FMT_INT
                elif j == 8:
                    c.number_format = FMT_MONEY
            rc_row += 1
    auto_width(ws_c, min_w=12, max_w=34)

    # =========================================================================
    # 回填封面分頁 00_封面與分頁導覽（專為 01～04 四大底稿量身設計）
    # =========================================================================
    style_banner(
        ws0, 5,
        "路徒 PLUS 行旅（站前館 & 主題館）2026/01–2026/11 餐飲訂單明細、實際來客與成本統計報告",
        f"資料基準日：{meta.get('as_of', '')} ｜ 業主精簡底稿版（共 5 分頁：本封面導覽 ＋ 雙館有效計費原單明細 ＋ 334天每日實際來客 ＋ 餐飲採購成本統計）"
    )

    ws0.cell(4, 1, "一、本工作簿各分頁內容導覽（業主閱讀指南 — 一眼看懂每個分頁代表什麼）").font = font_sec
    for j, h in enumerate(["分頁順序", "分頁頁籤名稱", "頁籤顏色", "這頁代表什麼？（具體內容白話說明）", "業主如何查閱與驗算？"], 1):
        c = ws0.cell(5, j, h)
        c.font = font_hdr
        c.fill = fill_hdr_teal
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border_cell
    ws0.row_dimensions[5].height = 25

    slim_nav_items = [
        (
            "封面總覽", "00_封面與分頁導覽", "深藍色",
            "本頁：後方 4 大數據分頁之白話導覽地圖、2026/01–11 雙館餐飲營收與成本總結 KPI 表，以及營收計價與成本統計口徑說明。",
            "打開第一頁 1 分鐘掌握各分頁用途與雙館全期總數（全自動連動公式）"
        ),
        (
            "營收底稿 ①", "01_站前館含餐訂單明細", "鐵灰色",
            f"站前館 2026/01–11 全部 {len_st:,} 筆金旭有效計費原單 (RV01)：含入住/退房日、房號、房型、專案、銷售通路、三軌類別、早/午人數與單價及 F9-22 現場加購實收。",
            "每列皆內建 =人數×單價 與 =早+午+加購 公式，可按月份、通路或單號篩選反查金旭"
        ),
        (
            "營收底稿 ②", "02_主題館含餐訂單明細", "鐵灰色",
            f"主題館 2026/01–11 全部 {len_th:,} 筆金旭有效計費原單 (RV01)：行政貴賓廳早/午茶 ($250+$250) 與 F9-22 現場加購逐筆明細（主題館未販售單含早產品）。",
            "欄位結構與站前館完全一致，底部 SUM 合計自動連動回本封面總覽表"
        ),
        (
            "來客底稿 ③", "03_每日實際來客明細", "金黃色",
            f"2026/01/01–11/30 共 {len(dg_list)} 天，雙館每日早餐、下午茶「預估人數 vs 實際入場人數」以及 4F Happy Hour 實際入場人數逐日紀錄。",
            "逐日對應現場餐廳登記表 (f&b_report)，作為計算到餐率與單客食材成本之實際來客母數"
        ),
        (
            "成本分析 ④", "04_餐飲成本統計分析", "珊瑚紅",
            "37F The Peak 與 4F Happy Hour 每月採購成本、單據筆數、雙館分攤、單客平均食材耗用成本（早/午/4FHH）、全部供應商排行與前 25 大品項排行。",
            "1–10 月對齊官方會計總帳 (purchase_data 含稅小計)，11 月為現場採購日報暫結"
        ),
    ]
    for i, row_vals in enumerate(slim_nav_items, start=6):
        for j, v in enumerate(row_vals, 1):
            c = ws0.cell(i, j, v)
            c.font = font_bold if j == 2 else font_body
            c.border = border_cell
            if i % 2 == 1:
                c.fill = fill_zebra
            c.alignment = Alignment(horizontal="center" if j in (1, 3) else "left", vertical="center", wrap_text=(j >= 4))
        ws0.row_dimensions[i].height = 32

    kpi_sec_r = 12
    ws0.cell(kpi_sec_r, 1, "二、2026/01–2026/11 雙館核心收益、實際來客與成本總覽（100% 自動連動 01～04 分頁公式）").font = font_sec
    for j, h in enumerate(["核心經營指標", "🏢 站前館", "🎪 主題館", "🏨 雙館合計", "連動分頁來源 / 計算公式說明"], 1):
        c = ws0.cell(kpi_sec_r + 1, j, h)
        c.font = font_hdr
        c.fill = fill_hdr_blue
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border_cell
    ws0.row_dimensions[kpi_sec_r + 1].height = 24

    hh_tot_guests = int(df_tot["4FHH實際來客"].sum())
    hh_tot_cost_v = int(df_tot["4FHH採購成本(純成本無營收)"].sum())
    hh_avg_cost_v = hh_tot_cost_v / hh_tot_guests if hh_tot_guests > 0 else 0.0

    # 列號自第 14 列起算 (14..31)：
    # 22:①早餐營收  23:②午茶營收  24:③F9-22加購  25:餐飲認定總營收
    # 26:37F Peak採購成本  27:Peak食材成本率  28:Peak食材毛利  29:Peak食材投報率  30:4FHH純成本  31:全餐飲總採購支出
    slim_kpi_rows = [
        ("有效含早不重複訂單數 (筆)", u_st_bf, u_th_bf, "=B14+C14", "分頁 01 / 02 全期有掛早餐之不重複金旭單號數（已剔除小鹿/國旅與招待單）", FMT_INT),
        ("有效含早餐間夜數 (房晚)", f"='01_站前館含餐訂單明細'!N{r_st_tot}", f"='02_主題館含餐訂單明細'!N{r_th_tot}", "=B15+C15", "連動分頁 01 / 02 底部「含早間夜」合計", FMT_INT),
        ("有效含午不重複訂單數 (筆)", u_st_at, u_th_at, "=B16+C16", "分頁 01 / 02 全期有掛下午茶之不重複金旭單號數（已剔除小鹿/國旅與招待單）", FMT_INT),
        ("有效含下午茶間夜數 (房晚)", f"='01_站前館含餐訂單明細'!O{r_st_tot}", f"='02_主題館含餐訂單明細'!O{r_th_tot}", "=B17+C17", "連動分頁 01 / 02 底部「含午間夜」合計", FMT_INT),
        ("有效計費含早總人次 (訂單面)", f"='01_站前館含餐訂單明細'!P{r_st_tot}", f"='02_主題館含餐訂單明細'!P{r_th_tot}", "=B18+C18", "連動分頁 01 / 02 底部「早餐人數」合計", FMT_INT),
        ("有效計費含午總人次 (訂單面)", f"='01_站前館含餐訂單明細'!S{r_st_tot}", f"='02_主題館含餐訂單明細'!S{r_th_tot}", "=B19+C19", "連動分頁 01 / 02 底部「午茶人數」合計", FMT_INT),
        ("現場早餐實際入場來客數 (人次)", f"='03_每日實際來客明細'!D{r_dg_tot}", f"='03_每日實際來客明細'!F{r_dg_tot}", f"='03_每日實際來客明細'!G{r_dg_tot}", "連動分頁 03 底部「早實際來客」334 天合計", FMT_INT),
        ("現場下午茶實際入場來客數 (人次)", f"='03_每日實際來客明細'!I{r_dg_tot}", f"='03_每日實際來客明細'!K{r_dg_tot}", f"='03_每日實際來客明細'!L{r_dg_tot}", "連動分頁 03 底部「午實際來客」334 天合計", FMT_INT),
        ("① 早餐認定總營收 (NT$)", f"='01_站前館含餐訂單明細'!R{r_st_tot}", f"='02_主題館含餐訂單明細'!R{r_th_tot}", "=B22+C22", f"連動分頁 01 / 02：行政廳早×${l_bf_p} + 站前單含早×${s_bf_p}（主題館無單含早=0）", FMT_MONEY),
        ("② 下午茶認定總營收 (NT$)", f"='01_站前館含餐訂單明細'!U{r_st_tot}", f"='02_主題館含餐訂單明細'!U{r_th_tot}", "=B23+C23", f"連動分頁 01 / 02：行政廳午茶×${l_at_p}（不扣佣金）", FMT_MONEY),
        ("③ 現場加購餐飲營收 F9-22 (NT$)", f"='01_站前館含餐訂單明細'!V{r_st_tot}", f"='02_主題館含餐訂單明細'!V{r_th_tot}", "=B24+C24", "連動分頁 01 / 02：金旭 F9 科目 22 餐飲費實收（100% 吻合 EIS03）", FMT_MONEY),
        ("餐飲認定總營收 (①+②+③) (NT$)", f"='01_站前館含餐訂單明細'!W{r_st_tot}", f"='02_主題館含餐訂單明細'!W{r_th_tot}", "=B25+C25", "連動分頁 01 / 02 底部「當日餐飲營收合計」", FMT_MONEY),
        ("37F The Peak 採購成本 (NT$)", f"='04_餐飲成本統計分析'!G{r_c_tot}", f"='04_餐飲成本統計分析'!H{r_c_tot}", f"='04_餐飲成本統計分析'!B{r_c_tot}", "連動分頁 04 底部「ThePeak採購成本」與雙館實際來客加權攤提", FMT_MONEY),
        ("37F The Peak 食材成本率 (%)", "=IF(B25>0,B26/B25,0)", "=IF(C25>0,C26/C25,0)", "=IF(D25>0,D26/D25,0)", "37F The Peak 採購成本 ÷ 餐飲認定總營收", FMT_PCT1),
        ("37F The Peak 食材採購毛利 (NT$)", "=B25-B26", "=C25-C26", "=D25-D26", "餐飲認定總營收 − 37F The Peak 採購成本（未含人事水電）", FMT_MONEY),
        ("37F The Peak 食材投報率 (%)", "=IF(B26>0,(B25-B26)/B26,0)", "=IF(C26>0,(C25-C26)/C26,0)", "=IF(D26>0,(D25-D26)/D26,0)", "37F The Peak 食材採購毛利 ÷ 37F The Peak 採購成本", FMT_PCT1),
        ("4F HH 免費服務採購成本 (純成本) (NT$)", f"='04_餐飲成本統計分析'!I{r_c_tot}", f"='04_餐飲成本統計分析'!J{r_c_tot}", f"='04_餐飲成本統計分析'!D{r_c_tot}", f"連動分頁 04：全館免費服務無販售價值不計投報率（服務 {hh_tot_guests:,} 人次，均 NT${hh_avg_cost_v:.1f}/人）", FMT_MONEY),
        ("全餐飲總採購支出 (Peak + 4FHH) (NT$)", "=B26+B30", "=C26+C30", f"='04_餐飲成本統計分析'!F{r_c_tot}", "連動分頁 04：37F The Peak + 4FHH 全部食材耗材採購總支出", FMT_MONEY),
    ]
    for idx, (lbl, f_st, f_th, f_tot, desc, num_fmt) in enumerate(slim_kpi_rows, start=kpi_sec_r + 2):
        ws0.cell(idx, 1, lbl).font = font_bold if any(k in lbl for k in ["總營收", "F9-22", "投報率", "毛利", "總採購"]) else font_body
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

    rule_r = kpi_sec_r + 2 + len(slim_kpi_rows) + 1
    ws0.cell(rule_r, 1, "三、營收計價與成本統計口徑說明").font = font_sec
    slim_rules = [
        f"1. 三軌營收定價（不扣佣金、零重複）：①【行政貴賓廳】早餐×NT${l_bf_p:,} + 下午茶×NT${l_at_p:,}（退房日當天僅有早餐者同單歸戶按 NT${l_bf_p:,}/人計）；②【站前館單含早】7–9月大房型(DF/F/DTP)及10–11月全館單含早專案按 早餐×NT${s_bf_p:,} 計（主題館無單含早產品=0）；③【現場加購餐飲營收 (F9-22)】依金旭帳務檔 HTFX 科目 22 實收認列（雙館共 NT$100,010，100% 吻合 EIS03，其 HTHP 核銷名單單價設 $0 不重複計價）。",
        "2. 淨化有效母數：「小鹿／票券／國旅」與所有「公關招待／免費升等贈餐」無早餐販售價值，其訂單筆數、房晚、人次數量與金額已全數剔除，不混入分頁 01 與分頁 02 底稿。",
        f"3. 成本與投報率界限：37F The Peak 依雙館實際來客加權 (午茶權重 k={params_desc['k_val']}) 分攤並計算食材成本率、食材毛利與食材投報率；4FHH 為全館免費客用服務，無販售價值（零營收），僅於分頁 04 統計採購成本（雙館 50/50 均分）與單客平均成本，不計算毛利與投報率。",
    ]
    for i, txt in enumerate(slim_rules, start=rule_r + 1):
        ws0.merge_cells(start_row=i, start_column=1, end_row=i, end_column=5)
        c = ws0.cell(i, 1, txt)
        c.font = font_note
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws0.row_dimensions[i].height = 30

    ws0.column_dimensions["A"].width = 34
    ws0.column_dimensions["B"].width = 25
    ws0.column_dimensions["C"].width = 22
    ws0.column_dimensions["D"].width = 44
    ws0.column_dimensions["E"].width = 56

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
    """主入口：渲染 2026/01–2026/11 雙館早餐 & 下午茶收益與成本統計專案頁面 (v4 三軌定案終極版)。"""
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
            <b>站前館 × 主題館 雙館獨立分列＋合計</b> ｜ 定案三軌：<b>站前單含早 $400/人、行政貴賓廳 早$250+午$250/人、現場加購 F9-22 實收獨立列示</b>（已剔除小鹿國旅與所有招待數量）｜ <b>僅 37F The Peak 計投報率，4FHH 無販售價值僅列純成本</b> ｜ 快照時間：{as_of_str}
        </div>
    </div>
    """, unsafe_allow_html=True)

    if meta is None or df_ord.empty or "f9_22_rev" not in df_ord.columns:
        st.warning("⚠️ 尚未載入 v4 定案版快照，請點擊下方按鈕更新。")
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

    with st.expander("⚙️ 計價參數與成本攤提設定（預設已鎖定：站前單含早 $400 / 行政廳 早$250+午$250 / 現場加購 F9-22 獨立列示）", expanded=False):
        c_p1, c_p2, c_p3 = st.columns([1.2, 1.3, 1.3])
        with c_p1:
            st.markdown("**站前館單含早定價（不扣佣金；主題館無此產品=0）**")
            single_bf = st.number_input("站前單含早單價 (NT$/人)", min_value=0, max_value=2000, value=400, step=10, key="fnb_v4_sbf")
            st.caption("💡 現場加購（`F9>>22 餐飲費`）獨立列為月表第 3 項營收；小鹿/國旅與公關招待已連同數量全數剔除。")
        with c_p2:
            st.markdown("**行政貴賓廳訂單定價（不扣佣金）**")
            lounge_bf = st.number_input("行政貴賓廳－早餐單價 (NT$/人)", min_value=0, max_value=2000, value=250, step=10, key="fnb_v4_lbf")
            lounge_at = st.number_input("行政貴賓廳－下午茶單價 (NT$/人)", min_value=0, max_value=2000, value=250, step=10, key="fnb_v4_lat")
            st.caption(f"💡 退房日僅有早餐同單歸戶按 ${lounge_bf:,}/人計算。")
        with c_p3:
            st.markdown("**37F The Peak 成本分攤與快照同步**")
            k_val = st.slider(
                "午茶相對早餐單客成本權重 (k)", min_value=0.2, max_value=1.0, value=0.6, step=0.05, key="fnb_v4_k",
                help="37F The Peak 採購成本按雙館實際來客加權分攤（預設午茶單客成本為早餐之 0.6 倍）；4FHH 為無販售價值免費服務，雙館 50/50 均分且不計投報率。"
            )
            if st.button("🔄 區網重拉金旭 & Sheets 快照", use_container_width=True, key="fnb_v4_refresh"):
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
        k_af_weight=float(k_val),
    )

    params_desc = {
        "single_bf": int(single_bf),
        "lounge_bf": int(lounge_bf),
        "lounge_at": int(lounge_at),
        "k_val": float(k_val),
    }

    # 全期 1-11 月核心彙總
    tot_fnb_rev = int(df_tot["雙館餐飲認定總營收"].sum())
    tot_bf_rev = int(df_tot["合計_早餐營收"].sum())
    tot_at_rev = int(df_tot["合計_午茶營收"].sum())
    tot_f9_22_rev = int(df_tot["現場加購餐飲營收(F9-22)"].sum())
    st_fnb_rev = int(df_st["餐飲認定總營收"].sum())
    th_fnb_rev = int(df_th["餐飲認定總營收"].sum())

    tot_bf_rn = int(df_tot["合計_含早間夜(房晚)"].sum())
    tot_at_rn = int(df_tot["合計_含午茶間夜(房晚)"].sum())
    u_st_bf = int(df_ord_calc[(df_ord_calc["hotel"] == "站前館") & (df_ord_calc["bf_pax"] > 0)]["rv01"].nunique())
    u_th_bf = int(df_ord_calc[(df_ord_calc["hotel"] == "主題館") & (df_ord_calc["bf_pax"] > 0)]["rv01"].nunique())
    u_st_at = int(df_ord_calc[(df_ord_calc["hotel"] == "站前館") & (df_ord_calc["at_pax"] > 0)]["rv01"].nunique())
    u_th_at = int(df_ord_calc[(df_ord_calc["hotel"] == "主題館") & (df_ord_calc["at_pax"] > 0)]["rv01"].nunique())

    tot_bf_act = int(df_tot["合計_早餐實際來客"].sum())
    tot_af_act = int(df_tot["合計_午茶實際來客"].sum())
    tot_hh_act = int(df_tot["4FHH實際來客"].sum())

    tot_eis_rev = int(df_tot["雙館月總營收(EIS)"].sum())
    tot_eis_room = int(df_tot["雙館月房租費(EIS)"].sum())
    tot_meal_room_rev = int(df_tot["含餐訂單帶動總房租"].sum())
    fnb_rev_share = (tot_fnb_rev / tot_eis_rev * 100) if tot_eis_rev > 0 else 0.0
    room_pull_share = (tot_meal_room_rev / tot_eis_room * 100) if tot_eis_room > 0 else 0.0

    tot_peak_cost = int(df_tot["ThePeak採購成本"].sum())
    tot_hh_cost = int(df_tot["4FHH採購成本(純成本無營收)"].sum())
    tot_all_cost = tot_peak_cost + tot_hh_cost
    peak_profit = tot_fnb_rev - tot_peak_cost
    peak_roi = (peak_profit / tot_peak_cost * 100) if tot_peak_cost > 0 else 0.0
    peak_cost_rate = (tot_peak_cost / tot_fnb_rev * 100) if tot_fnb_rev > 0 else 0.0
    avg_pk_guest = tot_peak_cost / (tot_bf_act + tot_af_act) if (tot_bf_act + tot_af_act) > 0 else 0.0
    avg_hh_guest = tot_hh_cost / tot_hh_act if tot_hh_act > 0 else 0.0

    # 4 欄 Executive KPI 卡（嚴格區隔 37F Peak 投報率 vs 4FHH 純成本）
    k1, k2, k3, k4 = st.columns(4)
    k1.markdown(_kpi_card_html(
        "💰 雙館 1–11 月餐飲認定總營收",
        f"NT$ {tot_fnb_rev:,}",
        f"① 早 <b>${tot_bf_rev:,}</b> ＋ ② 午 <b>${tot_at_rev:,}</b> ＋ ③ 加購 <b>${tot_f9_22_rev:,}</b><br>"
        f"🏢 站前 <b>${st_fnb_rev:,}</b> ｜ 🎪 主題 <b>${th_fnb_rev:,}</b>",
        "#2563eb"
    ), unsafe_allow_html=True)
    k2.markdown(_kpi_card_html(
        "🧾 有效含餐訂單數 & 實際來客",
        f"{u_st_bf + u_th_bf:,} 筆 / {tot_bf_rn:,} 晚",
        f"站前 <b>{u_st_bf:,}</b> 筆 ｜ 主題 <b>{u_th_bf:,}</b> 筆（含午茶共 {tot_at_rn:,} 晚）<br>"
        f"實際入場：早 <b>{tot_bf_act:,}</b> ｜ 午 <b>{tot_af_act:,}</b> ｜ HH <b>{tot_hh_act:,}</b> 人",
        "#f59e0b"
    ), unsafe_allow_html=True)
    k3.markdown(_kpi_card_html(
        "📈 對應每月營收之收益比效益",
        f"{fnb_rev_share:.2f}%",
        f"對比雙館 EIS 總營收 <b>NT$ {tot_eis_rev/1e8:.2f} 億</b><br>"
        f"有效含餐單撬動全館房租佔比：<b>{room_pull_share:.1f}%</b>",
        "#10b981"
    ), unsafe_allow_html=True)
    k4.markdown(_kpi_card_html(
        "🛒 37F Peak 投報率 & 4FHH 採購成本",
        f"Peak {peak_roi:+.1f}%",
        f"37F Peak 成本 <b>${tot_peak_cost:,}</b>（成本率 {peak_cost_rate:.1f}% / 毛利 <b>${peak_profit:,}</b>）<br>"
        f"4FHH 純成本 <b>${tot_hh_cost:,}</b>（均 <b>${avg_hh_guest:.1f}/人</b>，無販售價值不計ROI）",
        "#7c3aed"
    ), unsafe_allow_html=True)

    st.markdown("<div style='height:14px'></div>", unsafe_allow_html=True)

    tab1, tab2, tab3, tab4, tab5 = st.tabs([
        "📊 雙館總覽與月度收益比",
        "🏢 站前館 vs 🎪 主題館（分館獨立）",
        "💰 餐飲採購成本深度統計 (Peak & 4FHH)",
        "🔎 單含早 $400 / F9-22 加購 / 原單查核",
        "📥 一鍵下載業主 Excel (雙版本)",
    ])

    # =========================================================================
    # TAB 1: 雙館總覽與月度收益比
    # =========================================================================
    with tab1:
        st.subheader("📊 2026/01–2026/11 雙館三大餐飲營收（早＋午＋現場加購）、37F Peak 投報率與成本走勢")
        c_ch1, c_ch2 = st.columns(2)
        with c_ch1:
            fig1 = go.Figure()
            fig1.add_trace(go.Bar(name="站前早餐營收", x=df_tot["月份"], y=df_tot["站前_早餐營收"], marker_color="#2563eb"))
            fig1.add_trace(go.Bar(name="主題早餐營收", x=df_tot["月份"], y=df_tot["主題_早餐營收"], marker_color="#60a5fa"))
            fig1.add_trace(go.Bar(name="站前午茶營收", x=df_tot["月份"], y=df_tot["站前_午茶營收"], marker_color="#f59e0b"))
            fig1.add_trace(go.Bar(name="主題午茶營收", x=df_tot["月份"], y=df_tot["主題_午茶營收"], marker_color="#fcd34d"))
            fig1.add_trace(go.Bar(name="雙館現場加購 (F9-22)", x=df_tot["月份"], y=df_tot["現場加購餐飲營收(F9-22)"], marker_color="#10b981"))
            fig1.add_trace(go.Scatter(name="37F The Peak 採購成本", x=df_tot["月份"], y=df_tot["ThePeak採購成本"],
                                      mode="lines+markers", line=dict(color="#ef4444", width=3)))
            fig1.add_trace(go.Scatter(name="4FHH 純成本支出 (無營收)", x=df_tot["月份"], y=df_tot["4FHH採購成本(純成本無營收)"],
                                      mode="lines+markers", line=dict(color="#7c3aed", width=2, dash="dot")))
            fig1.update_layout(
                barmode="stack", title="月度餐飲認定營收（早＋午＋F9-22加購）vs 採購成本",
                yaxis_title="金額 (NT$)", height=400, hovermode="x unified",
                legend=dict(orientation="h", yanchor="bottom", y=-0.38, x=0)
            )
            st.plotly_chart(fig1, use_container_width=True)

        with c_ch2:
            fig2 = go.Figure()
            fig2.add_trace(go.Scatter(name="37F The Peak 食材投報率 (%)", x=df_tot["月份"], y=df_tot["ThePeak食材投報率(%)"],
                                      mode="lines+markers+text", text=[f"{v:.0f}%" for v in df_tot["ThePeak食材投報率(%)"]],
                                      textposition="top center", line=dict(color="#10b981", width=3)))
            fig2.add_trace(go.Bar(name="餐飲佔全館總營收收益比 (%)", x=df_tot["月份"], y=df_tot["餐飲合計佔總營收(%)"],
                                  yaxis="y2", marker_color="rgba(37, 99, 235, 0.22)"))
            fig2.update_layout(
                title="月度 37F The Peak 食材投報率 (%) 與全館營收收益比 (%) 趨勢",
                yaxis=dict(title="37F The Peak 食材投報率 (%)"),
                yaxis2=dict(title="佔全館總營收 (%)", overlaying="y", side="right",
                            range=[0, max(5.0, float(df_tot["餐飲合計佔總營收(%)"].max()) * 1.4)]),
                height=400, hovermode="x unified",
                legend=dict(orientation="h", yanchor="bottom", y=-0.38, x=0)
            )
            st.plotly_chart(fig2, use_container_width=True)

        st.markdown("#### 📋 雙館合計月度經營、37F The Peak 投報率與 4FHH 純成本總表（2026/01–2026/11）")
        disp_cols_tot = [
            "月份", "合計_含早訂單(筆)", "合計_含早間夜(房晚)", "合計_含午茶訂單(筆)", "合計_含午茶間夜(房晚)",
            "合計_早餐實際來客", "早餐到餐率(%)", "合計_午茶實際來客", "午茶到餐率(%)", "4FHH實際來客",
            "合計_早餐營收", "合計_午茶營收", "現場加購餐飲營收(F9-22)", "雙館餐飲認定總營收",
            "雙館月總營收(EIS)", "餐飲合計佔總營收(%)", "含餐撬動客房營收(%)",
            "ThePeak採購成本", "ThePeak食材成本率(%)", "ThePeak食材毛利", "ThePeak食材投報率(%)",
            "4FHH採購成本(純成本無營收)", "4FHH單客平均成本", "全餐飲總採購支出(Peak+4FHH)", "成本資料來源"
        ]
        df_tot_show = df_tot[disp_cols_tot].copy()
        sum_row = {c: "" for c in disp_cols_tot}
        sum_row["月份"] = "1-11月合計"
        sum_row["合計_含早訂單(筆)"] = u_st_bf + u_th_bf
        sum_row["合計_含午茶訂單(筆)"] = u_st_at + u_th_at
        for c in ["合計_含早間夜(房晚)", "合計_含午茶間夜(房晚)", "合計_早餐實際來客", "合計_午茶實際來客", "4FHH實際來客",
                  "合計_早餐營收", "合計_午茶營收", "現場加購餐飲營收(F9-22)", "雙館餐飲認定總營收", "雙館月總營收(EIS)",
                  "ThePeak採購成本", "ThePeak食材毛利", "4FHH採購成本(純成本無營收)", "全餐飲總採購支出(Peak+4FHH)"]:
            sum_row[c] = int(df_tot[c].sum())
        tot_bf_e = int(df_tot["雙館_早餐預估(現場表)"].sum())
        tot_af_e = int(df_tot["雙館_午茶預估(現場表)"].sum())
        sum_row["早餐到餐率(%)"] = round(tot_bf_act / tot_bf_e * 100, 1) if tot_bf_e > 0 else 0.0
        sum_row["午茶到餐率(%)"] = round(tot_af_act / tot_af_e * 100, 1) if tot_af_e > 0 else 0.0
        sum_row["餐飲合計佔總營收(%)"] = round(fnb_rev_share, 2)
        sum_row["含餐撬動客房營收(%)"] = round(room_pull_share, 2)
        sum_row["ThePeak食材成本率(%)"] = round(peak_cost_rate, 1)
        sum_row["ThePeak食材投報率(%)"] = round(peak_roi, 1)
        sum_row["4FHH單客平均成本"] = round(avg_hh_guest, 1)
        sum_row["成本資料來源"] = "1-10月會計總帳 + 11月日報暫結"
        df_tot_show = pd.concat([df_tot_show, pd.DataFrame([sum_row])], ignore_index=True)

        fmt_tot = {
            c: "{:,.0f}" for c in disp_cols_tot
            if c not in ("月份", "成本資料來源", "4FHH單客平均成本") and "(%)" not in c
        }
        fmt_tot.update({
            "早餐到餐率(%)": "{:.1f}%",
            "午茶到餐率(%)": "{:.1f}%",
            "餐飲合計佔總營收(%)": "{:.2f}%",
            "含餐撬動客房營收(%)": "{:.2f}%",
            "ThePeak食材成本率(%)": "{:.1f}%",
            "ThePeak食材投報率(%)": "{:+.1f}%",
            "4FHH單客平均成本": "${:,.1f}",
        })
        st.dataframe(df_tot_show.style.format(fmt_tot), use_container_width=True, hide_index=True)
        st.caption(
            f"📌 註：`雙館餐飲認定總營收 = 合計_早餐營收 + 合計_午茶營收 + 現場加購餐飲營收(F9-22)`；"
            f"合計列「訂單(筆)」為 1–11 月全期有效計費不重複單號（站前 **{u_st_bf:,}** + 主題 **{u_th_bf:,}** = **{u_st_bf+u_th_bf:,} 筆**，已剔除小鹿/國旅與所有招待單）。"
            f"4FHH 為無販售價值之全館免費服務，僅呈現採購成本與單客成本，不計算投報率。"
        )

    # =========================================================================
    # TAB 2: 站前館 vs 主題館（分館獨立）
    # =========================================================================
    with tab2:
        st.subheader("🏢 站前館 vs 🎪 主題館 雙館獨立統計與 37F The Peak 攤提效益對比")
        fig_cmp = go.Figure()
        fig_cmp.add_trace(go.Bar(name="🏢 站前館餐飲總營收", x=df_st["月份"], y=df_st["餐飲認定總營收"], marker_color="#2563eb"))
        fig_cmp.add_trace(go.Bar(name="🎪 主題館餐飲總營收", x=df_th["月份"], y=df_th["餐飲認定總營收"], marker_color="#f59e0b"))
        fig_cmp.add_trace(go.Scatter(name="🏢 站前 37F Peak 攤提成本", x=df_st["月份"], y=df_st["ThePeak攤提成本"], mode="lines+markers", line=dict(color="#1d4ed8", dash="dot")))
        fig_cmp.add_trace(go.Scatter(name="🎪 主題 37F Peak 攤提成本", x=df_th["月份"], y=df_th["ThePeak攤提成本"], mode="lines+markers", line=dict(color="#b45309", dash="dot")))
        fig_cmp.update_layout(barmode="group", title="各月雙館餐飲認定總營收 vs 37F The Peak 攤提成本（NT$）", yaxis_title="NT$", height=350, hovermode="x unified")
        st.plotly_chart(fig_cmp, use_container_width=True)

        def _render_hotel_table(df_h, h_title, u_bf_cnt, u_at_cnt):
            st.markdown(f"#### {h_title}")
            cols = [
                "月份", "含早餐訂單數(筆)", "含早餐間夜(房晚)", "行政廳早餐人次", "單含早早餐人次", "現場加購早餐人次(營收列F9-22)", "有效含早總人次",
                "含下午茶訂單數(筆)", "含下午茶間夜(房晚)", "行政廳午茶人次", "現場加購午茶人次(營收列F9-22)", "有效含午總人次",
                "早餐實際來客數", "早餐到餐率(%)", "下午茶實際來客數", "下午茶到餐率(%)",
                "行政廳早餐營收", "單含早早餐營收", "早餐總營收", "下午茶總營收", "現場加購餐飲營收(F9-22)", "餐飲認定總營收",
                "全館月總營收(EIS)", "餐飲總營收佔月總營收(%)", "含餐訂單撬動客房營收佔比(%)",
                "ThePeak攤提成本", "ThePeak食材成本率(%)", "ThePeak食材毛利", "ThePeak食材投報率(%)",
                "4FHH攤提成本(50%純成本)", "全餐飲總採購支出(Peak+4FHH)"
            ]
            dshow = df_h[cols].copy()
            sr = {c: "" for c in cols}
            sr["月份"] = "1-11月合計"
            for c in cols:
                if c != "月份" and "(%)" not in c:
                    sr[c] = int(df_h[c].sum())
            sr["含早餐訂單數(筆)"] = u_bf_cnt
            sr["含下午茶訂單數(筆)"] = u_at_cnt
            bf_e = int(df_h["早餐預估來客(現場表)"].sum())
            af_e = int(df_h["下午茶預估來客(現場表)"].sum())
            sr["早餐到餐率(%)"] = round(df_h["早餐實際來客數"].sum() / bf_e * 100, 1) if bf_e > 0 else 0.0
            sr["下午茶到餐率(%)"] = round(df_h["下午茶實際來客數"].sum() / af_e * 100, 1) if af_e > 0 else 0.0
            sr["餐飲總營收佔月總營收(%)"] = round(df_h["餐飲認定總營收"].sum() / df_h["全館月總營收(EIS)"].sum() * 100, 2) if df_h["全館月總營收(EIS)"].sum() > 0 else 0.0
            sr["含餐訂單撬動客房營收佔比(%)"] = round(df_h["含餐訂單帶動總房租"].sum() / df_h["全館月房租費(EIS)"].sum() * 100, 2) if df_h["全館月房租費(EIS)"].sum() > 0 else 0.0
            pk_c = int(df_h["ThePeak攤提成本"].sum())
            f_rev = int(df_h["餐飲認定總營收"].sum())
            sr["ThePeak食材成本率(%)"] = round(pk_c / f_rev * 100, 1) if f_rev > 0 else 0.0
            sr["ThePeak食材投報率(%)"] = round((f_rev - pk_c) / pk_c * 100, 1) if pk_c > 0 else 0.0
            dshow = pd.concat([dshow, pd.DataFrame([sr])], ignore_index=True)

            fm = {c: "{:,.0f}" for c in cols if c != "月份" and "(%)" not in c}
            fm.update({
                "早餐到餐率(%)": "{:.1f}%", "下午茶到餐率(%)": "{:.1f}%",
                "餐飲總營收佔月總營收(%)": "{:.2f}%", "含餐訂單撬動客房營收佔比(%)": "{:.2f}%",
                "ThePeak食材成本率(%)": "{:.1f}%", "ThePeak食材投報率(%)": "{:+.1f}%",
            })
            st.dataframe(dshow.style.format(fm), use_container_width=True, hide_index=True)

        _render_hotel_table(df_st, f"🏢 站前館 2026/01–2026/11 獨立月度統計（行政廳早 ${lounge_bf} / 單含早 ${single_bf} / 午茶 ${lounge_at} / F9-22 實收）", u_st_bf, u_st_at)
        st.divider()
        _render_hotel_table(df_th, f"🎪 主題館 2026/01–2026/11 獨立月度統計（行政廳早 ${lounge_bf} / 午茶 ${lounge_at} / F9-22 實收；單含早 = 0）", u_th_bf, u_th_at)

    # =========================================================================
    # TAB 3: 餐飲採購成本深度統計 (37F The Peak & 4FHH)
    # =========================================================================
    with tab3:
        st.subheader("💰 2026/01–2026/11 餐飲採購成本深度統計（37F The Peak & 4F Happy Hour）")
        ck1, ck2, ck3, ck4 = st.columns(4)
        ck1.metric("37F The Peak 1–11月採購總額", f"NT$ {tot_peak_cost:,}", f"The Peak 食材成本率 {peak_cost_rate:.1f}%", delta_color="off")
        ck2.metric("4F Happy Hour 1–11月採購總額", f"NT$ {tot_hh_cost:,}", "全館免費服務 (無販售價值，不計投報率)", delta_color="off")
        ck3.metric("The Peak 實際來客平均食材成本", f"NT$ {avg_pk_guest:,.1f} / 人", f"服務早+午共 {tot_bf_act+tot_af_act:,} 實際人次", delta_color="off")
        ck4.metric("4FHH 實際來客平均食材成本", f"NT$ {avg_hh_guest:,.1f} / 人", f"服務共 {tot_hh_act:,} 實際人次", delta_color="off")

        cc1, cc2 = st.columns(2)
        with cc1:
            fig_c1 = go.Figure()
            fig_c1.add_trace(go.Bar(name="37F The Peak 採購成本", x=df_cost["月份"], y=df_cost["ThePeak採購成本"], marker_color="#ef4444"))
            fig_c1.add_trace(go.Bar(name="4FHH 純成本支出 (無營收)", x=df_cost["月份"], y=df_cost["4FHH採購成本(純成本無營收)"], marker_color="#8b5cf6"))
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
        for c in ["ThePeak採購成本", "ThePeak單據筆數", "4FHH採購成本(純成本無營收)", "4FHH單據筆數", "全餐飲總採購支出(Peak+4FHH)",
                  "站前_Peak攤提", "主題_Peak攤提", "站前_4FHH攤提", "主題_4FHH攤提", "站前_總採購攤提", "主題_總採購攤提"]:
            c_sum[c] = int(df_cost[c].sum())
        c_sum["Peak綜合單客成本"] = round(avg_pk_guest, 1)
        c_sum["4FHH單客平均成本"] = round(avg_hh_guest, 1)
        d_k_all = tot_bf_act + float(k_val) * tot_af_act
        c_sum["早餐單客食材成本(CB)"] = round(tot_peak_cost / d_k_all, 1) if d_k_all > 0 else 0.0
        c_sum["午茶單客食材成本(CA)"] = round(float(k_val) * c_sum["早餐單客食材成本(CB)"], 1)
        c_sum["ThePeak食材成本率(%)"] = round(peak_cost_rate, 1)
        c_sum["成本資料來源"] = "1-10月會計總帳 + 11月日報暫結"
        c_show = pd.concat([c_show, pd.DataFrame([c_sum])], ignore_index=True)

        fmt_c = {
            c: "{:,.0f}" for c in ["ThePeak採購成本", "ThePeak單據筆數", "4FHH採購成本(純成本無營收)", "4FHH單據筆數", "全餐飲總採購支出(Peak+4FHH)",
                                   "站前_Peak攤提", "主題_Peak攤提", "站前_4FHH攤提", "主題_4FHH攤提", "站前_總採購攤提", "主題_總採購攤提"]
        }
        fmt_c.update({
            "早餐單客食材成本(CB)": "${:,.1f}", "午茶單客食材成本(CA)": "${:,.1f}",
            "Peak綜合單客成本": "${:,.1f}", "4FHH單客平均成本": "${:,.1f}",
            "ThePeak食材成本率(%)": "{:.1f}%",
        })
        st.dataframe(c_show.style.format(fmt_c), use_container_width=True, hide_index=True)
        st.caption("💡 註：2026/01–10 採購數據取自官方會計總帳 (`purchase_data` 含稅小計)；2026/11 因會計總帳尚未入帳，暫以現場每日採購日報表暫結呈現。4FHH 無販售對價，故不計算成本率或投報率。")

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
    # TAB 4: 單含早 $400 / F9-22 現場加購 & 金旭原單查核
    # =========================================================================
    with tab4:
        st.subheader(f"🔎 三軌專項統計（站前單含早 ${single_bf:,} ／ F9-22 現場加購）& 金旭有效計費原單即時反查")
        ex_cnt = meta.get("excluded_counts", {})
        if ex_cnt:
            st.info(
                f"🧹 **母數淨化稽核紀錄**：已依定案口徑連同數量與金額全數剔除無早餐販售價值之「小鹿／票券／國旅」"
                f"（站前 {ex_cnt.get('station_voucher_rvs', 0)} 單、主題 {ex_cnt.get('theme_voucher_rvs', 0)} 單）"
                f"與所有「公關招待／免費升等贈餐」（站前 {ex_cnt.get('station_comp_rvs', 0)} 單、主題 {ex_cnt.get('theme_comp_rvs', 0)} 單）。"
            )

        col_sp1, col_sp2 = st.columns(2)
        df_sbf = df_ord_calc[df_ord_calc["track"] == "SINGLE_BF"].copy()
        with col_sp1:
            st.markdown(f"#### 1️⃣ 站前館單含早逐月統計（`人次 × ${single_bf:,}`；主題館 = 0）")
            if not df_sbf.empty:
                s_agg = df_sbf.groupby(["hotel", "ym"], as_index=False).agg(
                    不重複訂單筆數=("rv01", "nunique"),
                    含早間夜數=("bf_rn", "sum"),
                    單含早總人次=("bf_pax", "sum"),
                    單含早早餐營收=("calc_bf_single_rev", "sum"),
                ).rename(columns={"hotel": "館別", "ym": "月份"})
                st.dataframe(
                    s_agg.style.format({
                        "不重複訂單筆數": "{:,.0f}", "含早間夜數": "{:,.0f}",
                        "單含早總人次": "{:,.0f}", "單含早早餐營收": "NT$ {:,.0f}",
                    }),
                    use_container_width=True, hide_index=True
                )

        with col_sp2:
            st.markdown("#### 2️⃣ 雙館現場加購 (F9-22) 逐月實收對帳（100% 吻合 EIS03）")
            df_f22 = df_ord_calc[df_ord_calc["calc_f9_22_rev"] != 0].copy()
            if not df_f22.empty:
                f22_agg = df_f22.groupby(["hotel", "ym"], as_index=False).agg(
                    加購單號數=("rv01", "nunique"),
                    現場加購實收=("calc_f9_22_rev", "sum"),
                ).rename(columns={"hotel": "館別", "ym": "月份"})
                st.dataframe(
                    f22_agg.style.format({"加購單號數": "{:,.0f}", "現場加購實收": "NT$ {:,.0f}"}),
                    use_container_width=True, hide_index=True
                )

        st.divider()
        st.markdown("#### 3️⃣ 雙館金旭有效計費含餐／加購訂單即時反查（輸入訂房單號 RV01 / 旅客姓名 / 房型）")
        sc1, sc2, sc3, sc4 = st.columns([0.9, 0.9, 1.4, 1.5])
        q_hotel = sc1.selectbox("館別", ["全部", "站前館", "主題館"], key="fnb_q_h")
        q_ym = sc2.selectbox("服務月份", ["全部"] + TARGET_MONTHS, key="fnb_q_m")
        q_tr = sc3.selectbox("三軌訂單類別", ["全部", "行政貴賓廳(早$250+午$250)", "單含早訂單(早$400)", "現場加價購(F9-22實收)"], key="fnb_q_tr")
        q_kw = sc4.text_input("搜尋單號 (RV01) / 旅客姓名 / 房型", placeholder="例如：71981、69186、95827", key="fnb_q_kw").strip()

        q_df = df_ord_calc.copy()
        if q_hotel != "全部":
            q_df = q_df[q_df["hotel"] == q_hotel]
        if q_ym != "全部":
            q_df = q_df[q_df["ym"] == q_ym]
        if "行政貴賓廳" in q_tr:
            q_df = q_df[q_df["track"] == "LOUNGE_PKG"]
        elif "單含早" in q_tr:
            q_df = q_df[q_df["track"] == "SINGLE_BF"]
        elif "現場加價購" in q_tr:
            q_df = q_df[(q_df["track"] == "WALKIN_F9_22") | (q_df["calc_f9_22_rev"] != 0)]
        if q_kw:
            mask = (
                q_df["rv01"].astype(str).str.contains(q_kw, case=False, na=False) |
                q_df["guest_name"].astype(str).str.contains(q_kw, case=False, na=False) |
                q_df["cur_rt"].astype(str).str.contains(q_kw, case=False, na=False) |
                q_df["orig_rt"].astype(str).str.contains(q_kw, case=False, na=False)
            )
            q_df = q_df[mask]

        st.caption(
            f"符合共 **{len(q_df):,}** 筆明細（不重複單號 **{q_df['rv01'].nunique():,}** 筆）｜ "
            f"早 **{int(q_df['bf_pax'].sum()):,}** 人次 → **NT$ {int(q_df['calc_bf_rev'].sum()):,}** ｜ "
            f"午 **{int(q_df['at_pax'].sum()):,}** 人次 → **NT$ {int(q_df['calc_at_rev'].sum()):,}** ｜ "
            f"F9-22 加購 **NT$ {int(q_df['calc_f9_22_rev'].sum()):,}**"
        )
        st.dataframe(
            q_df.head(250)[[
                "hotel", "service_date", "rv01", "ci_date", "co_date", "guest_name", "orig_rt", "ac11",
                "ch_group", "track_label", "bf_pax", "calc_bf_unit", "calc_bf_rev",
                "at_pax", "calc_at_unit", "calc_at_rev", "calc_f9_22_rev"
            ]].rename(columns={
                "hotel": "館別", "service_date": "服務/入帳日", "rv01": "金旭單號", "ci_date": "入住日", "co_date": "退房日",
                "guest_name": "旅客", "orig_rt": "房型", "ac11": "金旭專案", "ch_group": "通路", "track_label": "三軌類別",
                "bf_pax": "早餐人數", "calc_bf_unit": "早單價", "calc_bf_rev": "早餐營收",
                "at_pax": "午茶人數", "calc_at_unit": "午單價", "calc_at_rev": "午茶營收",
                "calc_f9_22_rev": "F9-22現場加購",
            }),
            use_container_width=True, hide_index=True
        )

    # =========================================================================
    # TAB 5: 一鍵下載業主 Excel（雙版本：5 分頁業主精簡底稿版 & 10 分頁完整稽核全本版）
    # =========================================================================
    with tab5:
        st.subheader("📥 一鍵下載業主專用 Excel 報表（提供「5 分頁精簡底稿版」與「10 分頁完整全本版」雙版本）")
        st.success(
            f"✅ **100% 透明動態公式、零黑箱、零雙重認列**：已剔除小鹿／國旅與所有招待單數量；"
            f"僅 `37F The Peak` 計算投報率，`4FHH` 無販售價值僅列純成本。您可依呈報對象選擇下載 **5 分頁精簡底稿版** 或 **10 分頁完整全本版**！"
        )

        cache_key = f"v4_{meta.get('as_of','')}_{single_bf}_{lounge_bf}_{lounge_at}_{k_val}"
        if st.session_state.get("_fnb_roi_excel_key") != cache_key:
            st.session_state["_fnb_roi_excel_bytes"] = None
            st.session_state["_fnb_roi_slim_excel_bytes"] = None
            st.session_state["_fnb_roi_excel_key"] = cache_key

        today_tag = datetime.date.today().strftime("%Y%m%d")

        # --- 版本 A：5 分頁業主精簡底稿版（全新封面 + 原 05, 06, 07, 08 分頁）---
        st.markdown("### 🌟 版本一：業主精簡底稿版（共 5 分頁：全新規劃封面 ＋ 原 5、6、7、8 四大核心分頁）")
        st.caption("專供直接傳送給業主檢視：僅保留雙館有效計費原單底稿、334 天每日實際來客明細與餐飲成本統計分析，並搭配專屬重新規劃之封面導覽與自動加總公式。")
        slim_guide = pd.DataFrame([
            {"分頁": "00_封面與分頁導覽", "對應原分頁": "全新專屬規劃", "頁籤色": "🟦 深藍", "內容定位": "四大分頁內容白話閱讀指南 ＋ 雙館核心收益/來客/成本總覽（公式 100% 自動連動後方 4 分頁）＋ 口徑說明"},
            {"分頁": "01_站前館含餐訂單明細", "對應原分頁": "原 05 分頁", "頁籤色": "⬜ 鐵灰", "內容定位": f"站前館全部 {int((df_ord_calc['hotel']=='站前館').sum()):,} 筆金旭有效計費原單 (RV01)，每列內建 =人數×單價 與加總公式"},
            {"分頁": "02_主題館含餐訂單明細", "對應原分頁": "原 06 分頁", "頁籤色": "⬜ 鐵灰", "內容定位": f"主題館全部 {int((df_ord_calc['hotel']=='主題館').sum()):,} 筆金旭有效計費原單 (RV01)，每列內建 =人數×單價 與加總公式"},
            {"分頁": "03_每日實際來客明細", "對應原分頁": "原 07 分頁", "頁籤色": "🟨 金黃", "內容定位": f"f&b_report 2026/01/01–11/30 共 {len(meta.get('daily_guests', []))} 天雙館早/午預估 vs 實際來客與 4FHH 來客"},
            {"分頁": "04_餐飲成本統計分析", "對應原分頁": "原 08 分頁", "頁籤色": "🟥 珊瑚紅", "內容定位": "37F The Peak + 4FHH 每月採購與雙館分攤、單客平均食材成本、全部供應商排行、前 25 大品項排行"},
        ])
        st.dataframe(slim_guide, use_container_width=True, hide_index=True)

        col_s1, col_s2 = st.columns([1, 2])
        if col_s1.button("⚙️ 產生業主精簡版 Excel (5分頁)", type="primary", use_container_width=True, key="fnb_v4_gen_slim_xl"):
            with st.spinner("正在編寫 5 分頁業主精簡底稿版工作簿（專屬封面 ＋ 雙館原單 ＋ 每日來客 ＋ 成本統計）..."):
                st.session_state["_fnb_roi_slim_excel_bytes"] = build_owner_slim_excel_bytes(
                    meta=meta,
                    df_tot=df_tot,
                    df_cost=df_cost,
                    df_ord_calc=df_ord_calc,
                    df_pur=df_pur,
                    params_desc=params_desc,
                )

        fname_slim = f"路徒PLUS_2026_01-11_雙館餐飲明細與成本統計_業主精簡版_{today_tag}.xlsx"
        if st.session_state.get("_fnb_roi_slim_excel_bytes"):
            col_s2.download_button(
                label="📥 立即下載業主精簡版 Excel（5 分頁：專屬封面 ＋ 原 5~8 核心分頁 .xlsx）",
                data=st.session_state["_fnb_roi_slim_excel_bytes"],
                file_name=fname_slim,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
                key="fnb_v4_dl_slim_btn",
            )
            st.caption(f"✅ 已就緒：`{fname_slim}`（約 {len(st.session_state['_fnb_roi_slim_excel_bytes'])/1024:.0f} KB）。")
        else:
            col_s2.info("👈 點擊左側「⚙️ 產生業主精簡版 Excel (5分頁)」，即可一鍵下載。")

        st.divider()

        # --- 版本 B：10 分頁完整稽核全本版 ---
        st.markdown("### 📚 版本二：完整稽核全本版（共 10 分頁：含雙館月度總表、單含早專項核對與 3,366 筆採購逐筆原單）")
        preview_guide = pd.DataFrame([
            {"分頁": "00_導覽與口徑說明", "頁籤色": "🟦 深藍", "內容定位": "封面總結論 KPI（公式連動總表）＋ 10 個分頁白話指南 ＋ 三軌計價與成本規則"},
            {"分頁": "01_雙館月度總表與成本效益", "頁籤色": "🟩 翠綠", "內容定位": "2026/01–11 雙館合併主表：訂單筆數/房晚、實際來客、三大營收(早+午+F9-22)、收益比、The Peak 投報率與 4FHH 純成本"},
            {"分頁": "02_站前館月度統計", "頁籤色": "🟦 靛藍", "內容定位": f"站前館獨立月表：=行政廳早×${lounge_bf}、=單含早×${single_bf}、F9-22現場加購實收、The Peak 攤提投報率"},
            {"分頁": "03_主題館月度統計", "頁籤色": "🟧 琥珀", "內容定位": f"主題館獨立月表：=行政廳早/午×${lounge_bf}、F9-22現場加購實收、The Peak 攤提投報率；單含早為 0"},
            {"分頁": "04_單含早與現場加購核對", "頁籤色": "🟪 紫羅蘭", "內容定位": f"站前單含早(${single_bf})彙總與逐筆明細 ＋ 雙館 F9-22 現場加購逐筆實收($100,010)核對"},
            {"分頁": "05_站前館含餐訂單明細", "頁籤色": "⬜ 鐵灰", "內容定位": f"站前館全部 {int((df_ord_calc['hotel']=='站前館').sum()):,} 筆有效計費原單 (RV01)，每列內建公式，底部 SUM 100% 吻合 02 表"},
            {"分頁": "06_主題館含餐訂單明細", "頁籤色": "⬜ 鐵灰", "內容定位": f"主題館全部 {int((df_ord_calc['hotel']=='主題館').sum()):,} 筆有效計費原單 (RV01)，每列內建公式，底部 SUM 100% 吻合 03 表"},
            {"分頁": "07_每日實際來客明細", "頁籤色": "🟨 金黃", "內容定位": f"f&b_report 2026/01/01–11/30 共 {len(meta.get('daily_guests', []))} 天雙館預估 vs 實際來客與 4FHH 來客"},
            {"分頁": "08_餐飲成本統計分析", "頁籤色": "🟥 珊瑚紅", "內容定位": "The Peak + 4FHH 每月採購與雙館分攤、單客食材成本、供應商排行、前 25 大品項排行"},
            {"分頁": "09_採購成本逐筆明細", "頁籤色": "🟫 深棕", "內容定位": f"2026/01–11 共 {len(df_pur):,} 筆 The Peak + 4FHH 原始採購單據明細，底部 SUM 對齊 01/08 表"},
        ])
        st.dataframe(preview_guide, use_container_width=True, hide_index=True)

        col_dl1, col_dl2 = st.columns([1, 2])
        if col_dl1.button("⚙️ 產生完整稽核版 Excel (10分頁)", use_container_width=True, key="fnb_v4_gen_xl"):
            with st.spinner("正在編寫 10 分頁完整動態公式工作簿（含雙館月表、三軌原單與 3,366 筆採購原單）..."):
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

        fname = f"路徒PLUS_2026_01-11_雙館餐飲收益與成本分析_完整稽核版_{today_tag}.xlsx"
        if st.session_state.get("_fnb_roi_excel_bytes"):
            col_dl2.download_button(
                label="📥 立即下載完整稽核版 Excel（10 分頁全本動態公式 .xlsx）",
                data=st.session_state["_fnb_roi_excel_bytes"],
                file_name=fname,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key="fnb_v4_dl_full_btn",
            )
            st.caption(f"✅ 已就緒：`{fname}`（約 {len(st.session_state['_fnb_roi_excel_bytes'])/1024:.0f} KB）。")
        else:
            col_dl2.info("👈 點擊左側「⚙️ 產生完整稽核版 Excel (10分頁)」，即可一鍵下載全本工作簿。")
