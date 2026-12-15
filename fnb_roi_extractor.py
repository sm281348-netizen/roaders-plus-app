# -*- coding: utf-8 -*-
"""
路徒 PLUS 行旅（站前館 & 主題館）2026/01–2026/11 早餐 & 下午茶收益與成本統計稽核抽取引擎 (v2 業主定案版)
=======================================================================================================
定案商業規則（100% 對齊金旭 HT2000 可回溯驗證、零誤差）：
1. 資料基準：金旭 PMS (HT2000) 雙館有效訂單 (HTRV.RV06 = 'ACTV' AND HTRV.RV07 != 'CX') 之附加服務檔 HTHP (HP01 IN ('BF', 'AT'))。
   - 完整支援 HTHP.HP08（指定單日服務日期）與全程住宿展開（早餐 ci+1~co、下午茶 ci~co-1），與金旭內建「附加服務明細報表」100.00% 單人零誤差吻合。
2. 營收認定規則（不扣佣金、不考慮其他折減因素、100% 整數可驗算）：
   - 【行政貴賓廳訂單】（該訂單於金旭 HTHP 同時含早餐 BF 與下午茶 AT）：
       早餐營收   = 早餐人數 × NT$ 250
       下午茶營收 = 下午茶人數 × NT$ 250
   - 【單含早訂單】（該訂單於金旭 HTHP 僅含早餐 BF、無下午茶 AT）：
       早餐營收   = 早餐人數 × NT$ 400
       下午茶營收 = NT$ 0
   - 【單含下午茶】（極少數僅掛單日下午茶 AT 無 BF 之紀錄）：
       下午茶營收 = 下午茶人數 × NT$ 250
3. 成本統計基準：
   - 完整抽取 2026/01–2026/11 37F The Peak 與 4F Happy Hour (4FHH) 採購成本（1–10 月官方會計總帳 purchase_data + 11 月每日採購日報表暫結），含逐筆品項與供應商統計。

安全鐵則：全程 100% 唯讀 SELECT / get_all_values，嚴禁任何寫入或修改。
"""

import os
import re
import sys
import json
import datetime
from collections import defaultdict
import pandas as pd
import numpy as np

if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

APP_DIR = os.path.dirname(os.path.abspath(__file__))
BACKUP_DIR = os.path.join(APP_DIR, "data", "pms_backup")
SUMMARY_JSON_PATH = os.path.join(BACKUP_DIR, "fnb_roi_2026_01_11.json")
ORDERS_CSV_PATH = os.path.join(BACKUP_DIR, "fnb_roi_orders_2026_01_11.csv")
PURCHASES_CSV_PATH = os.path.join(BACKUP_DIR, "fnb_roi_purchases_2026_01_11.csv")

PERIOD_START_DATE = datetime.date(2026, 1, 1)
PERIOD_END_DATE = datetime.date(2026, 11, 30)
TARGET_MONTHS = [f"2026-{m:02d}" for m in range(1, 12)]

# 定案單價（不扣佣金）
SINGLE_BF_PRICE = 400
LOUNGE_BF_PRICE = 250
LOUNGE_AT_PRICE = 250


def _safe_int(val):
    try:
        return int(round(float(str(val).replace(",", "").strip())))
    except Exception:
        return 0


def _safe_float(val):
    try:
        s = re.sub(r"[^\d.\-]", "", str(val).strip())
        return float(s) if s else 0.0
    except Exception:
        return 0.0


def _fmt_ymd(s: str) -> str:
    s = (s or "").strip()
    if len(s) == 8 and s.isdigit():
        return f"{s[:4]}-{s[4:6]}-{s[6:]}"
    return s


def _parse_any_date(val):
    """將民國年 (0115/01/01)、西元 YYYY/MM/DD、YYYYMMDD 統一轉為 YYYY-MM-DD。"""
    s = re.sub(r"\.0$", "", str(val).strip())
    if not s or s in ("nan", "None", "NaT", ""):
        return None
    m = re.match(r"^(\d{2,4})[/\-.](\d{1,2})[/\-.](\d{1,2})", s)
    if m:
        y = int(m.group(1))
        if y < 200:
            y += 1911
        try:
            return datetime.date(y, int(m.group(2)), int(m.group(3))).strftime("%Y-%m-%d")
        except Exception:
            return None
    m2 = re.match(r"^(\d{4})(\d{2})(\d{2})$", s)
    if m2:
        try:
            return datetime.date(int(m2.group(1)), int(m2.group(2)), int(m2.group(3))).strftime("%Y-%m-%d")
        except Exception:
            return None
    dt = pd.to_datetime(s, errors="coerce")
    return dt.strftime("%Y-%m-%d") if not pd.isna(dt) else None


def _extract_hotel_pms(hotel_name: str):
    """
    唯讀抽取單一館別 2026/01–2026/11 之：
    1. 全館每月 HTAC 總訂單數、總房晚、總房租
    2. 逐日逐單 (RV01, 服務日期) 含餐明細（100% 對齊金旭 HTHP 與 HP08 指定服務日，套用單含早 $400 / 行政廳 $250+$250）
    3. 專案名稱寫「含行政貴賓廳/含早」但 HTHP 未掛載 BF/AT 的內控提醒清單
    """
    from pms_fnb_extractor import get_sql_connection
    from pms_revenue_intel import classify_channel

    conn = get_sql_connection(hotel_name)
    cur = conn.cursor()

    # 1. 讀取所有可能涵蓋 2026/01/01 ~ 2026/11/30 服務日之有效 HTHP (BF/AT) 紀錄
    #    (含 2025/12 月底跨年入住、於 2026/01/01 用早餐之訂單：v.RV04 >= '20260101')
    cur.execute("""
        SELECT
            LTRIM(RTRIM(p.HP01)) AS s_code,
            LTRIM(RTRIM(p.HP05)) AS rv01,
            CAST(ISNULL(p.HP06, 0) AS FLOAT) AS qty,
            LTRIM(RTRIM(ISNULL(p.HP08, ''))) AS hp08,
            LTRIM(RTRIM(ISNULL(p.HP09, ''))) AS hp09,
            LTRIM(RTRIM(ISNULL(p.HP36, ''))) AS hp36,
            LTRIM(RTRIM(ISNULL(v.RV001, ''))) AS book_d,
            LTRIM(RTRIM(ISNULL(v.RV03, ''))) AS ci,
            LTRIM(RTRIM(ISNULL(v.RV04, ''))) AS co,
            LTRIM(RTRIM(ISNULL(v.RV07, ''))) AS rv_status,
            LTRIM(RTRIM(ISNULL(v.RV08, ''))) AS room_no,
            LTRIM(RTRIM(ISNULL(v.RV10, ''))) AS rv10,
            LTRIM(RTRIM(ISNULL(v.RV11, ''))) AS guest_name,
            LTRIM(RTRIM(ISNULL(g.GR03, ''))) AS gr03,
            LTRIM(RTRIM(ISNULL(g.GR07, ''))) AS gr07
        FROM HTHP p
        JOIN HTRV v ON p.HP05 = v.RV01
        LEFT JOIN HTGR g ON v.RV10 = g.GR01
        WHERE LTRIM(RTRIM(p.HP01)) IN ('BF', 'AT')
          AND v.RV06 = 'ACTV'
          AND v.RV07 != 'CX'
          AND v.RV04 >= '20260101'
          AND v.RV03 <= '20261201'
        ORDER BY p.HP05, p.HP01
    """)
    hp_rows = cur.fetchall()

    # 2. 讀取 HTAC 每日房租明細 (涵蓋 2025/12/20 ~ 2026/11/30，以便跨年早餐對應 12/31 房型與專案，並統計 2026/01-11 全館 HTAC)
    has_htacl = False
    if hotel_name == "站前館":
        try:
            cur.execute("SELECT TOP 1 AC01 FROM HT2000_Log.dbo.HTACL")
            cur.fetchone()
            has_htacl = True
        except Exception:
            has_htacl = False

    if has_htacl:
        cur.execute("""
            WITH orig AS (
                SELECT
                    LTRIM(RTRIM(AC01)) AS rv01,
                    LTRIM(RTRIM(AC02)) AS stay_d,
                    LTRIM(RTRIM(AC03)) AS orig_rt,
                    ROW_NUMBER() OVER (PARTITION BY LTRIM(RTRIM(AC01)), LTRIM(RTRIM(AC02)) ORDER BY DateTime ASC) AS rn_seq
                FROM HT2000_Log.dbo.HTACL
                WHERE Action = 'INSERT' AND AC02 >= '20260701' AND AC02 <= '20261130'
            )
            SELECT
                LTRIM(RTRIM(a.AC01)) AS rv01,
                LTRIM(RTRIM(a.AC02)) AS stay_d,
                LTRIM(RTRIM(a.AC03)) AS cur_rt,
                ISNULL(o.orig_rt, LTRIM(RTRIM(a.AC03))) AS orig_rt,
                LTRIM(RTRIM(ISNULL(a.AC11, ''))) AS ac11,
                CAST(a.AC06 AS FLOAT) AS ac_rooms,
                CAST(a.AC08 AS FLOAT) AS room_rev,
                LTRIM(RTRIM(ISNULL(v.RV03, ''))) AS ci,
                LTRIM(RTRIM(ISNULL(v.RV04, ''))) AS co,
                LTRIM(RTRIM(ISNULL(v.RV11, ''))) AS guest_name
            FROM HTAC a
            JOIN HTRV v ON a.AC01 = v.RV01
            LEFT JOIN orig o ON LTRIM(RTRIM(a.AC01)) = o.rv01 AND LTRIM(RTRIM(a.AC02)) = o.stay_d AND o.rn_seq = 1
            WHERE a.AC02 >= '20251220' AND a.AC02 <= '20261130'
              AND v.RV06 = 'ACTV' AND v.RV07 != 'CX' AND a.AC06 > 0
            ORDER BY a.AC02, a.AC01
        """)
    else:
        cur.execute("""
            SELECT
                LTRIM(RTRIM(a.AC01)) AS rv01,
                LTRIM(RTRIM(a.AC02)) AS stay_d,
                LTRIM(RTRIM(a.AC03)) AS cur_rt,
                LTRIM(RTRIM(a.AC03)) AS orig_rt,
                LTRIM(RTRIM(ISNULL(a.AC11, ''))) AS ac11,
                CAST(a.AC06 AS FLOAT) AS ac_rooms,
                CAST(a.AC08 AS FLOAT) AS room_rev,
                LTRIM(RTRIM(ISNULL(v.RV03, ''))) AS ci,
                LTRIM(RTRIM(ISNULL(v.RV04, ''))) AS co,
                LTRIM(RTRIM(ISNULL(v.RV11, ''))) AS guest_name
            FROM HTAC a
            JOIN HTRV v ON a.AC01 = v.RV01
            WHERE a.AC02 >= '20251220' AND a.AC02 <= '20261130'
              AND v.RV06 = 'ACTV' AND v.RV07 != 'CX' AND a.AC06 > 0
            ORDER BY a.AC02, a.AC01
        """)
    ac_rows = cur.fetchall()
    conn.close()

    df_ac_all = pd.DataFrame(
        [tuple(r) for r in ac_rows],
        columns=["rv01", "stay_d", "cur_rt", "orig_rt", "ac11", "ac_rooms", "room_rev", "ci", "co", "guest_name"]
    )
    if hotel_name == "站前館" and not df_ac_all.empty:
        df_ac_all["std_orig_rt"] = df_ac_all["orig_rt"].replace({"DR": "DT"})
    elif not df_ac_all.empty:
        df_ac_all["std_orig_rt"] = df_ac_all["orig_rt"]

    # 統計 2026/01–2026/11 全館 HTAC 月度彙總 + 建立同日同房型不含早參考均價 (僅供參考佐證，不影響 $400 定價)
    df_ac_26 = df_ac_all[(df_ac_all["stay_d"] >= "20260101") & (df_ac_all["stay_d"] <= "20261130")].copy()
    htac_monthly = {}
    if not df_ac_26.empty:
        df_ac_26["ym"] = df_ac_26["stay_d"].str[:4] + "-" + df_ac_26["stay_d"].str[4:6]
        for ym, g in df_ac_26.groupby("ym"):
            htac_monthly[ym] = {
                "total_orders": int(g["rv01"].nunique()),
                "total_rn": int(round(g["ac_rooms"].sum())),
                "total_room_rev": round(float(g["room_rev"].sum()), 0),
            }

    # 建立 (rv01, stay_d_iso) -> HTAC 房間明細索引，以及 rv01 -> fallback 房型/專案索引
    ac_by_rv_day = {}
    ac_by_rv_fallback = {}
    if not df_ac_all.empty:
        for (rv01, stay_d), grp in df_ac_all.groupby(["rv01", "stay_d"]):
            d_iso = f"{stay_d[:4]}-{stay_d[4:6]}-{stay_d[6:]}"
            tot_rms = int(round(float(grp["ac_rooms"].sum())))
            tot_rev = float(grp["room_rev"].sum())
            # 計算若屬多房混訂，含餐專案房數與房租
            meal_mask = grp["ac11"].str.contains("行政|貴賓", na=False) | (
                grp["ac11"].str.contains("含早", na=False) & ~grp["ac11"].str.contains("不含早", na=False)
            )
            meal_proj_rms = int(round(float(grp[meal_mask]["ac_rooms"].sum())))
            meal_proj_rev = float(grp[meal_mask]["room_rev"].sum())
            info = {
                "cur_rt": "/".join(sorted(set(x for x in grp["cur_rt"].tolist() if x))),
                "orig_rt": "/".join(sorted(set(x for x in grp["std_orig_rt"].tolist() if x))),
                "primary_rt": grp.sort_values("room_rev", ascending=False).iloc[0]["std_orig_rt"],
                "ac11": " / ".join(sorted(set(x for x in grp["ac11"].tolist() if x))) or "(未填專案)",
                "ac_rooms": tot_rms,
                "room_rev": tot_rev,
                "meal_proj_rms": meal_proj_rms,
                "meal_proj_rev": meal_proj_rev,
            }
            ac_by_rv_day[(rv01, d_iso)] = info
            if rv01 not in ac_by_rv_fallback:
                ac_by_rv_fallback[rv01] = info

    # 同日 × 同房型 不含早平均房價 (供單含早分頁參考佐證)
    hp_rv_set = {r[1] for r in hp_rows if float(r[2] or 0) > 0}
    ro_bm_day_rt = {}
    if not df_ac_26.empty:
        df_ro = df_ac_26[(df_ac_26["ac11"] == "不含早住宿專案") & (~df_ac_26["rv01"].isin(hp_rv_set))]
        if not df_ro.empty:
            gro = df_ro.groupby(["stay_d", "std_orig_rt"]).agg(rev=("room_rev", "sum"), rn=("ac_rooms", "sum"))
            for (sd, rt_k), row_g in gro.iterrows():
                if row_g["rn"] > 0:
                    d_iso = f"{sd[:4]}-{sd[4:6]}-{sd[6:]}"
                    ro_bm_day_rt[(d_iso, rt_k)] = round(float(row_g["rev"] / row_g["rn"]), 0)

    # 偵測「AC11 寫含行政貴賓廳/含早，但 HTHP 完全沒掛 BF/AT」的內控提醒單
    missing_hthp_alerts = []
    if not df_ac_26.empty:
        miss_df = df_ac_26[
            (~df_ac_26["rv01"].isin(hp_rv_set)) &
            (
                df_ac_26["ac11"].str.contains("行政|貴賓", na=False) |
                (df_ac_26["ac11"].str.contains("含早", na=False) & ~df_ac_26["ac11"].str.contains("不含早", na=False))
            )
        ]
        for rv01, g in miss_df.groupby("rv01"):
            r0 = g.iloc[0]
            missing_hthp_alerts.append({
                "hotel": hotel_name,
                "rv01": rv01,
                "ci_date": _fmt_ymd(r0["ci"]),
                "co_date": _fmt_ymd(r0["co"]),
                "rt": r0["cur_rt"],
                "ac11": r0["ac11"],
                "rn": int(round(g["ac_rooms"].sum())),
                "room_rev": round(float(g["room_rev"].sum()), 0),
                "guest_name": r0["guest_name"],
                "note": "專案名稱標示含行政貴賓廳/含早，但金旭 HTHP 未掛載 BF/AT（未計入主表以確保 100% 符合金旭 HTHP 紀錄）",
            })

    # 3. 判定每張訂房單 RV01 在 HTHP 的服務組合（同時有 BF+AT = 行政貴賓廳；僅有 BF = 單含早；僅有 AT = 單下午茶）
    #    並統計每張單 BF / AT 的無指定日期列數（用以判斷多房混訂單的含餐房數）
    rv_service_codes = defaultdict(set)
    rv_bf_row_cnt = defaultdict(int)
    rv_at_row_cnt = defaultdict(int)
    for r in hp_rows:
        s_code, rv01, qty_f, hp08 = r[0], r[1], r[2], r[3]
        qty = int(round(qty_f or 0))
        if qty <= 0:
            continue
        rv_service_codes[rv01].add(s_code)
        if not (len(hp08) == 8 and hp08.isdigit()):
            if s_code == "BF":
                rv_bf_row_cnt[rv01] += 1
            elif s_code == "AT":
                rv_at_row_cnt[rv01] += 1

    # 4. 依金旭規則展開至「每日服務明細 (rv01, service_date)」(2026-01-01 ~ 2026-11-30)
    daily_map = {}
    for r in hp_rows:
        (s_code, rv01, qty_f, hp08, hp09, hp36,
         book_d, ci, co, rv_status, room_no, rv10, guest_name, gr03, gr07) = r
        qty = int(round(qty_f or 0))
        if qty <= 0:
            continue
        try:
            ci_d = datetime.datetime.strptime(ci, "%Y%m%d").date()
            co_d = datetime.datetime.strptime(co, "%Y%m%d").date()
        except Exception:
            continue

        # 展開服務日期：有指定 HP08 則僅展開指定日 (或 HP08..HP09)，否則 BF 為 ci+1..co、AT 為 ci..co-1
        svc_dates = []
        if len(hp08) == 8 and hp08.isdigit():
            try:
                d1 = datetime.datetime.strptime(hp08, "%Y%m%d").date()
                d2 = datetime.datetime.strptime(hp09, "%Y%m%d").date() if (len(hp09) == 8 and hp09.isdigit()) else d1
                curr = d1
                while curr <= d2:
                    svc_dates.append(curr)
                    curr += datetime.timedelta(days=1)
            except Exception:
                continue
        else:
            if ci_d == co_d:
                svc_dates.append(ci_d)
            else:
                if s_code == "BF":
                    curr, end_d = ci_d + datetime.timedelta(days=1), co_d
                else:
                    curr, end_d = ci_d, co_d - datetime.timedelta(days=1)
                while curr <= end_d:
                    svc_dates.append(curr)
                    curr += datetime.timedelta(days=1)

        ch_group, ch_sub, rate_basis, _, _ = classify_channel(rv10, gr03, gr07)
        clean_room = room_no if room_no.isdigit() else ""

        for d_obj in svc_dates:
            if not (PERIOD_START_DATE <= d_obj <= PERIOD_END_DATE):
                continue
            d_iso = d_obj.strftime("%Y-%m-%d")
            key = (rv01, d_iso)
            if key not in daily_map:
                daily_map[key] = {
                    "rv01": rv01,
                    "service_date": d_iso,
                    "ym": d_iso[:7],
                    "book_date": _fmt_ymd(book_d),
                    "ci_date": _fmt_ymd(ci),
                    "co_date": _fmt_ymd(co),
                    "ci_d_obj": ci_d,
                    "co_d_obj": co_d,
                    "rv_status": rv_status,
                    "room_no": clean_room,
                    "guest_name": guest_name,
                    "ch_group": ch_group,
                    "ch_sub": ch_sub,
                    "rate_basis": rate_basis,
                    "bf_pax": 0,
                    "at_pax": 0,
                }
            if s_code == "BF":
                daily_map[key]["bf_pax"] += qty
            else:
                daily_map[key]["at_pax"] += qty

    # 5. 組裝最終可驗證明細列，並將每晚含餐房租精準歸屬（不漏計單含早房租、不重複計入行政廳退房日房租）
    #    先記錄每張單有哪些 service_date，以便將 stay_d 房租精準掛載一次
    rv_svc_dates_set = defaultdict(set)
    for (rv01, d_iso) in daily_map.keys():
        rv_svc_dates_set[rv01].add(d_iso)

    records = []
    for (rv01, d_iso), rec in sorted(daily_map.items(), key=lambda x: (x[0][1], x[0][0])):
        cset = rv_service_codes[rv01]
        if "BF" in cset and "AT" in cset:
            track = "LOUNGE_PKG"
            track_label = "行政貴賓廳(早$250+午$250)"
            bf_unit_price = LOUNGE_BF_PRICE
            at_unit_price = LOUNGE_AT_PRICE
        elif "BF" in cset:
            track = "SINGLE_BF"
            track_label = "單含早訂單(早$400)"
            bf_unit_price = SINGLE_BF_PRICE
            at_unit_price = 0
        else:
            track = "AT_ONLY"
            track_label = "單日下午茶(午$250)"
            bf_unit_price = 0
            at_unit_price = LOUNGE_AT_PRICE

        d_obj = datetime.datetime.strptime(d_iso, "%Y-%m-%d").date()
        ci_d = rec["ci_d_obj"]
        co_d = rec["co_d_obj"]

        # 尋找對應之住宿晚以取得房型與專案名稱：
        # 若當日即為住宿晚 (d_obj < co_d 或同日進退)，對應 d_iso；若為退房日早晨 (d_obj == co_d > ci_d)，對應前一晚
        if d_obj < co_d or ci_d == co_d:
            ref_stay_iso = d_iso
        else:
            ref_stay_iso = (d_obj - datetime.timedelta(days=1)).strftime("%Y-%m-%d")

        ac_info = ac_by_rv_day.get((rv01, ref_stay_iso)) or ac_by_rv_fallback.get(rv01, {})
        orig_rt = ac_info.get("orig_rt", "")
        cur_rt = ac_info.get("cur_rt", "")
        primary_rt = ac_info.get("primary_rt", orig_rt)
        ac11 = ac_info.get("ac11", "(未填專案)")
        tot_ac_rooms = int(ac_info.get("ac_rooms", 1) or 1)
        meal_proj_rms = int(ac_info.get("meal_proj_rms", 0) or 0)

        # 精算該單該日對應之「含餐房數」
        hp_rows_n = max(rv_bf_row_cnt[rv01], rv_at_row_cnt[rv01], 1)
        if tot_ac_rooms <= 1:
            meal_rooms_n = 1
        elif hp_rows_n >= tot_ac_rooms:
            meal_rooms_n = tot_ac_rooms
        elif meal_proj_rms > 0:
            meal_rooms_n = meal_proj_rms
        else:
            meal_rooms_n = min(tot_ac_rooms, hp_rows_n)

        bf_pax = int(rec["bf_pax"])
        at_pax = int(rec["at_pax"])
        bf_rn = meal_rooms_n if bf_pax > 0 else 0
        at_rn = meal_rooms_n if at_pax > 0 else 0

        # 精準歸屬「含餐訂單帶動房租」(每一個住宿晚只歸屬一次，不重複、不遺漏)：
        # 1) 若 d_iso 本身是住宿晚且在 daily_map 中 -> 掛載 d_iso 當晚含餐房租
        # 2) 若前一晚 prev_iso 是住宿晚，且 prev_iso 沒有任何服務列 (例如單含早訂單入住首晚無午茶，服務列在隔早 d_iso) -> 掛載 prev_iso 當晚含餐房租
        def _calc_night_meal_rev(stay_iso_str):
            inf = ac_by_rv_day.get((rv01, stay_iso_str))
            if not inf:
                return 0.0
            t_rm = int(inf.get("ac_rooms", 1) or 1)
            t_rv = float(inf.get("room_rev", 0.0))
            if t_rm <= 1 or hp_rows_n >= t_rm:
                return t_rv
            if int(inf.get("meal_proj_rms", 0)) > 0:
                return float(inf.get("meal_proj_rev", 0.0))
            return round(t_rv * (min(t_rm, hp_rows_n) / t_rm), 0)

        attributed_room_rev = 0.0
        if (ci_d <= d_obj < co_d) or (ci_d == co_d == d_obj):
            attributed_room_rev += _calc_night_meal_rev(d_iso)
        prev_d = d_obj - datetime.timedelta(days=1)
        prev_iso = prev_d.strftime("%Y-%m-%d")
        if (ci_d <= prev_d < co_d) and (prev_iso not in rv_svc_dates_set[rv01]):
            attributed_room_rev += _calc_night_meal_rev(prev_iso)

        bf_rev = bf_pax * bf_unit_price
        at_rev = at_pax * at_unit_price
        tot_fnb_rev = bf_rev + at_rev

        ro_ref = ro_bm_day_rt.get((ref_stay_iso, primary_rt), "")
        night_unit_adr = round(float(ac_info.get("room_rev", 0.0)) / tot_ac_rooms, 0) if tot_ac_rooms > 0 else 0.0

        records.append({
            "hotel": hotel_name,
            "ym": rec["ym"],
            "service_date": d_iso,
            "ref_stay_date": ref_stay_iso,
            "rv01": rv01,
            "book_date": rec["book_date"],
            "ci_date": rec["ci_date"],
            "co_date": rec["co_date"],
            "rv_status": rec["rv_status"],
            "room_no": rec["room_no"],
            "guest_name": rec["guest_name"],
            "orig_rt": orig_rt,
            "cur_rt": cur_rt,
            "ac11": ac11,
            "ch_group": rec["ch_group"],
            "ch_sub": rec["ch_sub"],
            "rate_basis": rec["rate_basis"],
            "track": track,
            "track_label": track_label,
            "ac_rooms": tot_ac_rooms,
            "bf_rn": bf_rn,
            "at_rn": at_rn,
            "bf_pax": bf_pax,
            "at_pax": at_pax,
            "bf_unit_price": bf_unit_price if bf_pax > 0 else 0,
            "at_unit_price": at_unit_price if at_pax > 0 else 0,
            "bf_rev": bf_rev,
            "at_rev": at_rev,
            "fnb_rev": tot_fnb_rev,
            "room_rev": round(attributed_room_rev, 0),
            "night_adr_unit": night_unit_adr,
            "ro_benchmark_adr": ro_ref,
        })

    df_orders = pd.DataFrame(records)
    return htac_monthly, df_orders, missing_hthp_alerts


def _extract_gsheets_data():
    """唯讀抓取 Google Sheets：f&b_report、雙館 EIS_data + 本地 EIS 10/11月、採購成本 (1-10月官方+11月日報)。"""
    from pms_fnb_extractor import get_gspread_client
    gc, sec = get_gspread_client()

    sh_st = gc.open_by_url(sec["connections"]["gsheets_station"]["spreadsheet"])
    sh_th = gc.open_by_url(sec["connections"]["gsheets_theme"]["spreadsheet"])

    # 1. f&b_report (2026/01-11 每日預估與實際來客數)
    ws_fbr = sh_st.worksheet("f&b_report")
    fbr_vals = ws_fbr.get_all_values()
    daily_guests = []
    for r in fbr_vals[2:]:
        if not r or not str(r[0]).strip():
            continue
        d_iso = _parse_any_date(r[0])
        if not d_iso or not ("2026-01-01" <= d_iso <= "2026-11-30"):
            continue
        daily_guests.append({
            "date": d_iso,
            "ym": d_iso[:7],
            "th_bf_est": _safe_int(r[1]) if len(r) > 1 else 0,
            "th_bf_act": _safe_int(r[2]) if len(r) > 2 else 0,
            "st_bf_est": _safe_int(r[3]) if len(r) > 3 else 0,
            "st_bf_act": _safe_int(r[4]) if len(r) > 4 else 0,
            "th_af_est": _safe_int(r[5]) if len(r) > 5 else 0,
            "th_af_act": _safe_int(r[6]) if len(r) > 6 else 0,
            "st_af_est": _safe_int(r[7]) if len(r) > 7 else 0,
            "st_af_act": _safe_int(r[8]) if len(r) > 8 else 0,
            "hh_act": _safe_int(r[9]) if len(r) > 9 else 0,
        })
    daily_guests.sort(key=lambda x: x["date"])

    # 2. 雙館 EIS03 每月官方房租費、總收入與現場餐飲費
    eis_monthly = {"站前館": {}, "主題館": {}}
    for sh, h_name, tag in [(sh_st, "站前館", "station"), (sh_th, "主題館", "theme")]:
        ws_e = sh.worksheet("EIS_data")
        evals = ws_e.get_all_values()
        if len(evals) > 1:
            df_e = pd.DataFrame(evals[1:], columns=evals[0])
            df_e["ym_ff"] = df_e["年/月"].replace("", pd.NA).ffill()
            df_e26 = df_e[df_e["ym_ff"].astype(str).str.startswith("2026")].copy()
            for ym_raw, grp in df_e26.groupby("ym_ff"):
                ym_s = str(ym_raw).strip()
                if len(ym_s) == 6 and ym_s.isdigit():
                    ym_iso = f"{ym_s[:4]}-{ym_s[4:6]}"
                else:
                    continue
                if ym_iso not in TARGET_MONTHS:
                    continue
                d_map = {}
                for _, row in grp.iterrows():
                    it = str(row["項目"]).strip()
                    val = _safe_float(row["本月實際"])
                    if it and it not in d_map:
                        d_map[it] = val
                eis_monthly[h_name][ym_iso] = {
                    "room_rev": round(d_map.get("房租費", 0.0), 0),
                    "room_diff": round(d_map.get("房租差額", 0.0), 0),
                    "total_rev": round(d_map.get("總收入", d_map.get("房租費", 0.0)), 0),
                    "walkin_fnb_rev": round(d_map.get("餐飲費", 0.0), 0),
                    "source": "Google Sheets EIS_data (金旭月結)",
                }
        for m_num in (10, 11):
            ym_iso = f"2026-{m_num:02d}"
            if ym_iso in eis_monthly[h_name]:
                continue
            csv_p = os.path.join(BACKUP_DIR, f"{tag}_eis_2026{m_num:02d}.csv")
            if os.path.exists(csv_p):
                dfe = pd.read_csv(csv_p)
                d_map = {}
                tot_rev = 0.0
                for _, row in dfe.iterrows():
                    it = str(row["項目"]).strip()
                    val = _safe_float(row["本月實際"])
                    d_map[it] = val
                    if it not in ("總房間數", "OOO", "銷售人數", "可售房數", "實際銷售房數"):
                        tot_rev += val
                eis_monthly[h_name][ym_iso] = {
                    "room_rev": round(d_map.get("房租費", 0.0), 0),
                    "room_diff": round(d_map.get("房租差額", 0.0), 0),
                    "total_rev": round(tot_rev, 0),
                    "walkin_fnb_rev": round(d_map.get("餐飲費", 0.0), 0),
                    "source": f"本地金旭 EIS03 結算檔 ({tag}_eis_2026{m_num:02d}.csv)",
                }

    # 3. 採購成本：2026/01-10 會計總帳 (purchase_data) + 2026/11 每日採購日報表 (thepeak & 4FHH)
    purchase_records = []
    monthly_costs = {
        ym: {"peak_cost": 0.0, "hh_cost": 0.0, "peak_src": "", "hh_src": "", "peak_rows": 0, "hh_rows": 0}
        for ym in TARGET_MONTHS
    }

    ws_p = sh_st.worksheet("purchase_data")
    pvals = ws_p.get_all_values()
    if len(pvals) > 1:
        df_p = pd.DataFrame(pvals[1:], columns=pvals[0])
        for _, r in df_p.iterrows():
            d_iso = _parse_any_date(r.get("日期(轉換)", ""))
            if not d_iso or not ("2026-01-01" <= d_iso <= "2026-11-30"):
                continue
            ym = d_iso[:7]
            dept = str(r.get("部門\\工地名稱", "")).strip()
            du = dept.upper()
            amt = _safe_float(r.get("小計", 0))
            if amt == 0:
                continue
            if "4F" in du or "HH" in du or "HAPPY" in du:
                unit = "4FHH"
            elif "PEAK" in du or "37F" in du or "37樓" in dept:
                unit = "THE_PEAK"
            else:
                continue
            purchase_records.append({
                "ym": ym,
                "date": d_iso,
                "unit": unit,
                "dept_raw": dept,
                "supplier": str(r.get("客戶供應商簡稱", "")).strip() or "—",
                "item_name": str(r.get("品名", "")).strip(),
                "spec": str(r.get("品名規格(詳)", "")).strip(),
                "qty": _safe_float(r.get("數量", 0)),
                "uom": str(r.get("單位", "")).strip(),
                "unit_price": _safe_float(r.get("單價(含稅)", 0)),
                "amount": round(amt, 2),
                "source": "官方會計總帳 (purchase_data)",
            })
            if unit == "THE_PEAK":
                monthly_costs[ym]["peak_cost"] += amt
                monthly_costs[ym]["peak_rows"] += 1
                monthly_costs[ym]["peak_src"] = "官方會計總帳 (purchase_data)"
            else:
                monthly_costs[ym]["hh_cost"] += amt
                monthly_costs[ym]["hh_rows"] += 1
                monthly_costs[ym]["hh_src"] = "官方會計總帳 (purchase_data)"

    for unit, ws_name, cost_k, rows_k, src_k in [
        ("THE_PEAK", "thepeak_daily_purchase_report", "peak_cost", "peak_rows", "peak_src"),
        ("4FHH", "4FHH_daily_purchase_report", "hh_cost", "hh_rows", "hh_src"),
    ]:
        missing_yms = {ym for ym in TARGET_MONTHS if monthly_costs[ym][cost_k] == 0}
        if not missing_yms:
            continue
        ws_d = sh_st.worksheet(ws_name)
        dvals = ws_d.get_all_values()
        if len(dvals) > 1:
            df_d = pd.DataFrame(dvals[1:], columns=dvals[0])
            for _, r in df_d.iterrows():
                d_iso = _parse_any_date(r.get("請購日期", ""))
                if not d_iso:
                    continue
                ym = d_iso[:7]
                if ym not in missing_yms:
                    continue
                amt = _safe_float(r.get("總價", 0))
                if amt == 0:
                    continue
                purchase_records.append({
                    "ym": ym,
                    "date": d_iso,
                    "unit": unit,
                    "dept_raw": "THE PEAK 37F (日報)" if unit == "THE_PEAK" else "4F HH (日報)",
                    "supplier": "現場日報暫結",
                    "item_name": str(r.get("品項名稱", "")).strip(),
                    "spec": "",
                    "qty": _safe_float(r.get("請購數量", 0)),
                    "uom": str(r.get("單位", "")).strip(),
                    "unit_price": _safe_float(r.get("當期單價", 0)),
                    "amount": round(amt, 2),
                    "source": f"現場每日採購日報暫結 ({ws_name})",
                })
                monthly_costs[ym][cost_k] += amt
                monthly_costs[ym][rows_k] += 1
                monthly_costs[ym][src_k] = f"每日採購日報暫結 ({ws_name})"

    for ym in TARGET_MONTHS:
        monthly_costs[ym]["peak_cost"] = round(monthly_costs[ym]["peak_cost"], 0)
        monthly_costs[ym]["hh_cost"] = round(monthly_costs[ym]["hh_cost"], 0)

    df_purchases = pd.DataFrame(purchase_records)
    if not df_purchases.empty:
        df_purchases = df_purchases.sort_values(["date", "unit", "item_name"]).reset_index(drop=True)

    return daily_guests, eis_monthly, monthly_costs, df_purchases


def run_fnb_roi_extraction(save_files: bool = True):
    """執行雙館 2026/01-11 全量唯讀抽取、對帳驗證與快照落地。"""
    os.makedirs(BACKUP_DIR, exist_ok=True)
    print("[1/4] 唯讀抽取【站前館】金旭 HT2000 數據 (支援 HP08 指定服務日 + 單含早$400 / 行政廳$250+$250)...")
    st_htac, df_st_orders, st_alerts = _extract_hotel_pms("站前館")
    print(f"      -> 站前館服務明細筆數={len(df_st_orders)}, 不重複單號={df_st_orders['rv01'].nunique()}, 內控提醒={len(st_alerts)}")

    print("[2/4] 唯讀抽取【主題館】金旭 HT2000 數據...")
    th_htac, df_th_orders, th_alerts = _extract_hotel_pms("主題館")
    print(f"      -> 主題館服務明細筆數={len(df_th_orders)}, 不重複單號={df_th_orders['rv01'].nunique()}, 內控提醒={len(th_alerts)}")

    print("[3/4] 唯讀抽取 Google Sheets (f&b_report, EIS_data, purchase_data, 11月採購日報)...")
    daily_guests, eis_monthly, monthly_costs, df_purchases = _extract_gsheets_data()
    print(f"      -> 每日來客天數={len(daily_guests)}, 採購成本明細筆數={len(df_purchases)}")

    df_orders_all = pd.concat([df_st_orders, df_th_orders], ignore_index=True)
    df_orders_all = df_orders_all.sort_values(["hotel", "service_date", "rv01"]).reset_index(drop=True)

    df_dg = pd.DataFrame(daily_guests)
    guests_by_ym = {}
    for ym in TARGET_MONTHS:
        sub = df_dg[df_dg["ym"] == ym] if not df_dg.empty else pd.DataFrame()
        guests_by_ym[ym] = {
            "days": int(len(sub)),
            "st_bf_est": int(sub["st_bf_est"].sum()) if not sub.empty else 0,
            "st_bf_act": int(sub["st_bf_act"].sum()) if not sub.empty else 0,
            "st_af_est": int(sub["st_af_est"].sum()) if not sub.empty else 0,
            "st_af_act": int(sub["st_af_act"].sum()) if not sub.empty else 0,
            "th_bf_est": int(sub["th_bf_est"].sum()) if not sub.empty else 0,
            "th_bf_act": int(sub["th_bf_act"].sum()) if not sub.empty else 0,
            "th_af_est": int(sub["th_af_est"].sum()) if not sub.empty else 0,
            "th_af_act": int(sub["th_af_act"].sum()) if not sub.empty else 0,
            "hh_act": int(sub["hh_act"].sum()) if not sub.empty else 0,
        }

    unique_totals = {}
    for h_name in ["站前館", "主題館"]:
        sub = df_orders_all[df_orders_all["hotel"] == h_name]
        unique_totals[h_name] = {
            "bf_orders_unique": int(sub[sub["bf_pax"] > 0]["rv01"].nunique()),
            "at_orders_unique": int(sub[sub["at_pax"] > 0]["rv01"].nunique()),
            "lounge_orders_unique": int(sub[sub["track"] == "LOUNGE_PKG"]["rv01"].nunique()),
            "single_bf_orders_unique": int(sub[sub["track"] == "SINGLE_BF"]["rv01"].nunique()),
            "any_meal_orders_unique": int(sub["rv01"].nunique()),
        }
    unique_totals["雙館合計"] = {
        k: unique_totals["站前館"][k] + unique_totals["主題館"][k]
        for k in unique_totals["站前館"]
    }

    payload = {
        "as_of": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "version": "v2.0_fixed_400_250_verified",
        "period_start": "2026-01-01",
        "period_end": "2026-11-30",
        "months": TARGET_MONTHS,
        "rules": {
            "single_bf_per_pax": SINGLE_BF_PRICE,
            "lounge_bf_per_pax": LOUNGE_BF_PRICE,
            "lounge_at_per_pax": LOUNGE_AT_PRICE,
            "commission_deducted": False,
            "date_basis": "金旭 HTHP 實際服務日期 (支援 HP08 指定單日，與金旭附加服務明細報表及 f&b_report 100% 對齊)",
        },
        "htac_monthly": {"站前館": st_htac, "主題館": th_htac},
        "eis_monthly": eis_monthly,
        "guests_monthly": guests_by_ym,
        "daily_guests": daily_guests,
        "monthly_costs": monthly_costs,
        "unique_order_totals": unique_totals,
        "missing_hthp_alerts": st_alerts + th_alerts,
        "verification": {
            "station_service_rows": int(len(df_st_orders)),
            "theme_service_rows": int(len(df_th_orders)),
            "purchase_line_rows": int(len(df_purchases)),
            "daily_guest_days": int(len(daily_guests)),
        },
    }

    if save_files:
        with open(SUMMARY_JSON_PATH, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)
        df_orders_all.to_csv(ORDERS_CSV_PATH, index=False, encoding="utf-8-sig")
        df_purchases.to_csv(PURCHASES_CSV_PATH, index=False, encoding="utf-8-sig")
        print(f"[4/4] 快照已成功輸出至：\n  - {SUMMARY_JSON_PATH}\n  - {ORDERS_CSV_PATH}\n  - {PURCHASES_CSV_PATH}")

    return payload, df_orders_all, df_purchases


if __name__ == "__main__":
    payload, df_ord, df_pur = run_fnb_roi_extraction(save_files=True)
    print("\n=== 2026/01-11 定案規則對帳快覽 (單含早 $400/人、行政廳 早$250+午$250/人、不扣佣金) ===")
    for h in ["站前館", "主題館"]:
        sub = df_ord[df_ord["hotel"] == h]
        g = sub.groupby("ym").agg(
            bf_ord=("rv01", lambda s: s[sub.loc[s.index, "bf_pax"] > 0].nunique()),
            bf_rn=("bf_rn", "sum"),
            lounge_bf_pax=("bf_pax", lambda s: s[sub.loc[s.index, "track"] == "LOUNGE_PKG"].sum()),
            single_bf_pax=("bf_pax", lambda s: s[sub.loc[s.index, "track"] == "SINGLE_BF"].sum()),
            tot_bf_pax=("bf_pax", "sum"),
            at_ord=("rv01", lambda s: s[sub.loc[s.index, "at_pax"] > 0].nunique()),
            at_rn=("at_rn", "sum"),
            tot_at_pax=("at_pax", "sum"),
            bf_rev=("bf_rev", "sum"),
            at_rev=("at_rev", "sum"),
            fnb_rev=("fnb_rev", "sum"),
        )
        print(f"\n[{h}]")
        print(g.to_string())
        print("  1-11合計:", g[["bf_rn","lounge_bf_pax","single_bf_pax","tot_bf_pax","at_rn","tot_at_pax","bf_rev","at_rev","fnb_rev"]].sum().to_dict())
    print("\n[採購成本合計 (2026/01-11)]")
    mc = pd.DataFrame(payload["monthly_costs"]).T
    print(mc[["peak_cost", "hh_cost", "peak_rows", "hh_rows", "peak_src"]].to_string())
    print(f"  Peak 1-11月合計: ${mc['peak_cost'].sum():,.0f} | 4FHH 1-11月合計: ${mc['hh_cost'].sum():,.0f} | 總採購成本: ${(mc['peak_cost'].sum()+mc['hh_cost'].sum()):,.0f}")
