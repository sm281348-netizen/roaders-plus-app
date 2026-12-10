# -*- coding: utf-8 -*-
"""
路徒 PLUS 行旅（站前館 & 主題館）2026/01–2026/11 早餐 & 下午茶收益與成本 ROI 稽核抽取引擎
=======================================================================================
安全鐵則：
1. 金旭 PMS (HT2000) 雙館連線 100% 僅限唯讀 SELECT 查詢，嚴禁任何寫入/修改。
2. Google Sheets 100% 僅限唯讀抓取（f&b_report、EIS_data、purchase_data、日報表）。
3. 零假資料紅線：每一筆訂單、每日來客、每月 EIS 營收與採購金額皆可逐筆回溯驗證。

輸出快照（存於 data/pms_backup/，供本機與 Streamlit Cloud 雙軌零誤差載入）：
- data/pms_backup/fnb_roi_2026_01_11.json          (月度對帳總表、每日來客、EIS 營收、成本與稽核警訊)
- data/pms_backup/fnb_roi_orders_2026_01_11.csv    (雙館 2026/01-11 逐筆含餐房晚稽核底稿，附 RV01 & RO 對照)
- data/pms_backup/fnb_roi_purchases_2026_01_11.csv (2026/01-11 The Peak & 4FHH 逐筆採購成本底稿)
"""

import os
import re
import sys
import json
import datetime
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

START_YMD = "20260101"
END_YMD = "20261130"
TARGET_MONTHS = [f"2026-{m:02d}" for m in range(1, 12)]

# SiteMinder 標準含早加價規則（牌告價，每人淨加價 $400 ÷ 0.9 = $444.44）
# 依實測 SiteMinder Distribution 衍生規則與 pms_revenue_intel.py 驗證一致
SM_BF_SHELF_PER_PAX = 444.4444
SM_BF_90_PER_PAX = 400.0
SM_BF_ADDON_BY_RT = {
    "DF": (1778, 4), "F": (1778, 4),
    "DTP": (1333, 3),
    "LDT": (889, 2), "DT": (889, 2), "E": (889, 2), "ER": (889, 2), "PD": (889, 2), "PT": (889, 2),
    "SP": (0, 2), "S": (0, 2), "SD": (0, 2),
}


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
    唯讀抽取單一館別 2026/01-11 之：
    1. 全館每月 HTAC 總訂單數、總房晚、總房租
    2. 逐筆含餐房晚明細（含 HTHP BF/AT 人次、原始房型 HTACL、通路分類、同日同房型不含早基準價）
    3. 專案名稱寫「含行政貴賓廳/含早」但 HTHP 未掛載 BF/AT 的異常單清單
    """
    from pms_fnb_extractor import get_sql_connection
    from pms_revenue_intel import classify_channel

    conn = get_sql_connection(hotel_name)
    cur = conn.cursor()

    # 1. 拉取全館 2026/01-11 有效房晚 (用於建立 RO 對照基準與全館總量)
    # 註：僅站前館 2026/07 起有獨立含早方案需要回溯 HTACL 原始房型；限定 AC02 >= '20260701' 可將查詢加速 10 倍
    has_htacl = False
    if hotel_name == "站前館":
        try:
            cur.execute("SELECT TOP 1 AC01 FROM HT2000_Log.dbo.HTACL")
            cur.fetchone()
            has_htacl = True
        except Exception:
            has_htacl = False

    if has_htacl:
        sql_all = """
        WITH orig AS (
            SELECT
                LTRIM(RTRIM(AC01)) AS rv01,
                LTRIM(RTRIM(AC02)) AS stay_d,
                LTRIM(RTRIM(AC03)) AS orig_rt,
                ROW_NUMBER() OVER (PARTITION BY LTRIM(RTRIM(AC01)), LTRIM(RTRIM(AC02)) ORDER BY DateTime ASC) AS rn_seq
            FROM HT2000_Log.dbo.HTACL
            WHERE Action = 'INSERT' AND AC02 >= '20260701' AND AC02 <= ?
        ),
        hp_agg AS (
            SELECT
                LTRIM(RTRIM(HP05)) AS rv01,
                SUM(CASE WHEN LTRIM(RTRIM(HP01)) = 'BF' THEN ISNULL(HP06, 0) ELSE 0 END) AS bf_pax,
                SUM(CASE WHEN LTRIM(RTRIM(HP01)) = 'AT' THEN ISNULL(HP06, 0) ELSE 0 END) AS at_pax,
                COUNT(CASE WHEN LTRIM(RTRIM(HP01)) = 'BF' THEN 1 END) AS bf_rows,
                COUNT(CASE WHEN LTRIM(RTRIM(HP01)) = 'AT' THEN 1 END) AS at_rows
            FROM HTHP
            WHERE LTRIM(RTRIM(HP01)) IN ('BF', 'AT')
            GROUP BY LTRIM(RTRIM(HP05))
        )
        SELECT
            LTRIM(RTRIM(a.AC01)) AS rv01,
            LTRIM(RTRIM(a.AC02)) AS stay_date,
            LTRIM(RTRIM(ISNULL(v.RV001, ''))) AS book_date,
            LTRIM(RTRIM(ISNULL(v.RV03, ''))) AS ci_date,
            LTRIM(RTRIM(ISNULL(v.RV04, ''))) AS co_date,
            LTRIM(RTRIM(ISNULL(v.RV07, ''))) AS rv_status,
            LTRIM(RTRIM(ISNULL(v.RV11, ''))) AS guest_name,
            LTRIM(RTRIM(a.AC03)) AS cur_rt,
            ISNULL(o.orig_rt, LTRIM(RTRIM(a.AC03))) AS orig_rt,
            LTRIM(RTRIM(ISNULL(a.AC11, ''))) AS ac11,
            LTRIM(RTRIM(ISNULL(v.RV10, ''))) AS rv10,
            LTRIM(RTRIM(ISNULL(g.GR03, ''))) AS gr03,
            LTRIM(RTRIM(ISNULL(g.GR07, ''))) AS gr07,
            CAST(a.AC06 AS FLOAT) AS ac_rooms,
            CAST(a.AC08 AS FLOAT) AS room_rev,
            CAST(ISNULL(h.bf_pax, 0) AS FLOAT) AS bf_pax,
            CAST(ISNULL(h.at_pax, 0) AS FLOAT) AS at_pax,
            ISNULL(h.bf_rows, 0) AS bf_rows,
            ISNULL(h.at_rows, 0) AS at_rows
        FROM HTAC a
        JOIN HTRV v ON a.AC01 = v.RV01
        LEFT JOIN HTGR g ON v.RV10 = g.GR01
        LEFT JOIN hp_agg h ON LTRIM(RTRIM(a.AC01)) = h.rv01
        LEFT JOIN orig o ON LTRIM(RTRIM(a.AC01)) = o.rv01 AND LTRIM(RTRIM(a.AC02)) = o.stay_d AND o.rn_seq = 1
        WHERE a.AC02 >= ? AND a.AC02 <= ?
          AND v.RV06 = 'ACTV' AND a.AC06 > 0
        ORDER BY a.AC02, a.AC01
        """
        cur.execute(sql_all, (END_YMD, START_YMD, END_YMD))
    else:
        sql_all = """
        WITH hp_agg AS (
            SELECT
                LTRIM(RTRIM(HP05)) AS rv01,
                SUM(CASE WHEN LTRIM(RTRIM(HP01)) = 'BF' THEN ISNULL(HP06, 0) ELSE 0 END) AS bf_pax,
                SUM(CASE WHEN LTRIM(RTRIM(HP01)) = 'AT' THEN ISNULL(HP06, 0) ELSE 0 END) AS at_pax,
                COUNT(CASE WHEN LTRIM(RTRIM(HP01)) = 'BF' THEN 1 END) AS bf_rows,
                COUNT(CASE WHEN LTRIM(RTRIM(HP01)) = 'AT' THEN 1 END) AS at_rows
            FROM HTHP
            WHERE LTRIM(RTRIM(HP01)) IN ('BF', 'AT')
            GROUP BY LTRIM(RTRIM(HP05))
        )
        SELECT
            LTRIM(RTRIM(a.AC01)) AS rv01,
            LTRIM(RTRIM(a.AC02)) AS stay_date,
            LTRIM(RTRIM(ISNULL(v.RV001, ''))) AS book_date,
            LTRIM(RTRIM(ISNULL(v.RV03, ''))) AS ci_date,
            LTRIM(RTRIM(ISNULL(v.RV04, ''))) AS co_date,
            LTRIM(RTRIM(ISNULL(v.RV07, ''))) AS rv_status,
            LTRIM(RTRIM(ISNULL(v.RV11, ''))) AS guest_name,
            LTRIM(RTRIM(a.AC03)) AS cur_rt,
            LTRIM(RTRIM(a.AC03)) AS orig_rt,
            LTRIM(RTRIM(ISNULL(a.AC11, ''))) AS ac11,
            LTRIM(RTRIM(ISNULL(v.RV10, ''))) AS rv10,
            LTRIM(RTRIM(ISNULL(g.GR03, ''))) AS gr03,
            LTRIM(RTRIM(ISNULL(g.GR07, ''))) AS gr07,
            CAST(a.AC06 AS FLOAT) AS ac_rooms,
            CAST(a.AC08 AS FLOAT) AS room_rev,
            CAST(ISNULL(h.bf_pax, 0) AS FLOAT) AS bf_pax,
            CAST(ISNULL(h.at_pax, 0) AS FLOAT) AS at_pax,
            ISNULL(h.bf_rows, 0) AS bf_rows,
            ISNULL(h.at_rows, 0) AS at_rows
        FROM HTAC a
        JOIN HTRV v ON a.AC01 = v.RV01
        LEFT JOIN HTGR g ON v.RV10 = g.GR01
        LEFT JOIN hp_agg h ON LTRIM(RTRIM(a.AC01)) = h.rv01
        WHERE a.AC02 >= ? AND a.AC02 <= ?
          AND v.RV06 = 'ACTV' AND a.AC06 > 0
        ORDER BY a.AC02, a.AC01
        """
        cur.execute(sql_all, (START_YMD, END_YMD))

    cols = [
        "rv01", "stay_date", "book_date", "ci_date", "co_date", "rv_status", "guest_name",
        "cur_rt", "orig_rt", "ac11", "rv10", "gr03", "gr07", "ac_rooms", "room_rev",
        "bf_pax", "at_pax", "bf_rows", "at_rows"
    ]
    raw_rows = cur.fetchall()
    conn.close()

    df = pd.DataFrame([tuple(r) for r in raw_rows], columns=cols)
    if df.empty:
        return {}, pd.DataFrame(), []

    # 站前館 DR 已於 2026-03 併入 DT（僅標準化比對房型，保留 cur_rt 原始值）
    df["std_orig_rt"] = df["orig_rt"].apply(lambda x: "DT" if (hotel_name == "站前館" and x == "DR") else x)
    df["ym"] = df["stay_date"].str[:4] + "-" + df["stay_date"].str[4:6]

    ch_info = [classify_channel(r.rv10, r.gr03, r.gr07) for r in df.itertuples()]
    df["ch_group"] = [c[0] for c in ch_info]
    df["ch_sub"] = [c[1] for c in ch_info]
    df["rate_basis"] = [c[2] for c in ch_info]
    df["comm_pct"] = [c[3] for c in ch_info]

    # 全館每月 HTAC 彙總（供對照核驗）
    htac_monthly = {}
    for ym, g in df.groupby("ym"):
        htac_monthly[ym] = {
            "total_orders": int(g["rv01"].nunique()),
            "total_rn": int(round(g["ac_rooms"].sum())),
            "total_room_rev": round(float(g["room_rev"].sum()), 0),
        }

    # 建立站前館 RO (不含早住宿專案、無 HTHP BF/AT) 每日同房型同通路基準價
    df_ro = df[(df["ac11"] == "不含早住宿專案") & (df["bf_pax"] == 0) & (df["at_pax"] == 0)].copy()
    bm_l1 = {}
    bm_l2 = {}
    bm_l3 = {}
    if not df_ro.empty:
        g1 = df_ro.groupby(["stay_date", "std_orig_rt", "ch_group", "rate_basis"]).agg(rev=("room_rev", "sum"), rn=("ac_rooms", "sum"))
        bm_l1 = (g1["rev"] / g1["rn"]).to_dict()
        g2 = df_ro.groupby(["stay_date", "std_orig_rt", "rate_basis"]).agg(rev=("room_rev", "sum"), rn=("ac_rooms", "sum"))
        bm_l2 = (g2["rev"] / g2["rn"]).to_dict()
        g3 = df_ro.groupby(["stay_date", "std_orig_rt"]).agg(rev=("room_rev", "sum"), rn=("ac_rooms", "sum"))
        bm_l3 = (g3["rev"] / g3["rn"]).to_dict()

    # 偵測「AC11 寫含行政貴賓廳/含早，但 HTHP 完全沒掛 BF/AT」的異常稽核單
    miss_mask = (
        (df["bf_pax"] == 0) & (df["at_pax"] == 0) &
        (
            df["ac11"].str.contains("行政|貴賓", na=False) |
            (df["ac11"].str.contains("含早", na=False) & ~df["ac11"].str.contains("不含早", na=False))
        )
    )
    missing_hthp_alerts = []
    if miss_mask.any():
        for rv01, g in df[miss_mask].groupby("rv01"):
            r0 = g.iloc[0]
            missing_hthp_alerts.append({
                "hotel": hotel_name,
                "rv01": rv01,
                "ci_date": r0["ci_date"],
                "co_date": r0["co_date"],
                "rt": r0["cur_rt"],
                "ac11": r0["ac11"],
                "rn": int(round(g["ac_rooms"].sum())),
                "room_rev": round(float(g["room_rev"].sum()), 0),
                "guest_name": r0["guest_name"],
                "note": "專案名稱標示含行政貴賓廳/含早，但金旭 HTHP 未掛載 BF/AT（未計入主表以維持與金旭 HTHP 100% 一致）",
            })

    # 核心：按「每張訂房單 × 每個入住日 (rv01, stay_date)」歸一化，杜絕多房訂單雙重計算 HTHP 人數！
    # 若單筆訂房單在同日有 2 筆 HTAC（例如升等/雙房型），bf_pax/at_pax 來自 HTHP 的 SUM(HP06)，天然已是該單當日總人數！
    df_meal_raw = df[(df["bf_pax"] > 0) | (df["at_pax"] > 0)].copy()
    order_night_records = []

    for (rv01, stay_date), grp in df_meal_raw.groupby(["rv01", "stay_date"], sort=True):
        r0 = grp.iloc[0]
        bf_pax = int(round(float(r0["bf_pax"])))
        at_pax = int(round(float(r0["at_pax"])))
        bf_rows = int(r0["bf_rows"])
        at_rows = int(r0["at_rows"])
        total_ac_rooms = int(round(float(grp["ac_rooms"].sum())))
        total_room_rev = float(grp["room_rev"].sum())
        ac11_list = sorted(set(x for x in grp["ac11"].tolist() if x))
        ac11_str = " / ".join(ac11_list) if ac11_list else "(未填專案)"
        cur_rts = "/".join(sorted(set(grp["cur_rt"].tolist())))
        orig_rts = "/".join(sorted(set(grp["std_orig_rt"].tolist())))
        primary_orig_rt = grp.sort_values("room_rev", ascending=False).iloc[0]["std_orig_rt"]

        # 精算該單當日「含餐房晚數」：
        # 1) 單房單 -> 1 晚
        # 2) 多房單且 HTHP 筆數 == 總房數 -> 全部房數皆含餐
        # 3) 多房單且 AC11 含行政貴賓廳/含早 -> 該專案房數皆含餐
        # 4) 多房單但 AC11 為「不含早住宿專案」且 HTHP 僅 1 筆 (如 94417 2房僅1房贈行政酒廊) -> 僅計 HTHP 對應房數
        lounge_or_bf_rooms = int(round(float(
            grp[grp["ac11"].str.contains("行政|貴賓", na=False) |
                (grp["ac11"].str.contains("含早", na=False) & ~grp["ac11"].str.contains("不含早", na=False))]["ac_rooms"].sum()
        )))
        if total_ac_rooms <= 1:
            meal_rn = 1
        elif bf_rows >= total_ac_rooms:
            meal_rn = total_ac_rooms
        elif lounge_or_bf_rooms > 0:
            meal_rn = lounge_or_bf_rooms
        else:
            meal_rn = max(1, min(total_ac_rooms, bf_rows if bf_rows > 0 else 1))

        # 歸類雙軌方案：
        # Track 1 (LOUNGE_PKG): 同時含早餐 & 下午茶 (BF > 0 and AT > 0) -> 行政貴賓廳方案 (每晚每人 早$250 + 午$250)
        # Track 2 (STANDALONE_BF): 僅含早餐、不含下午茶 (BF > 0 and AT == 0) -> 獨立含早加價方案 (依 SiteMinder × PMS 差價)
        # Track 3 (AT_ONLY): 理論上極罕見 (BF == 0 and AT > 0) -> 按午茶 $250/人計
        if bf_pax > 0 and at_pax > 0:
            track = "LOUNGE_PKG"
            track_label = "軌一：行政貴賓廳套裝(早+午茶)"
            bf_rev_sm_rule = bf_pax * 250.0
            at_rev_rule = at_pax * 250.0
            bf_rev_sm_400 = bf_rev_sm_rule
            bf_rev_pms_cal = bf_rev_sm_rule
            bf_rev_pms_raw = bf_rev_sm_rule
            ro_adr = None
            bf_adr_unit = round(total_room_rev / total_ac_rooms, 1) if total_ac_rooms > 0 else 0.0
            match_lvl = "LOUNGE_FIXED_250"
            pms_raw_diff = None
            sm_std_diff = bf_rev_sm_rule
        elif bf_pax > 0 and at_pax == 0:
            track = "STANDALONE_BF"
            track_label = "軌二：獨立含早加價方案"
            at_rev_rule = 0.0
            bf_adr_unit = round(total_room_rev / total_ac_rooms, 1) if total_ac_rooms > 0 else 0.0

            # SiteMinder 標準含早差價（對應房型/人數與渠道毛淨口徑）
            # SiteMinder 牌告: $444.44/人 (2人=$889, 3人=$1333, 4人=$1778)
            # SiteMinder 9折/官網直訂: $400/人 (2人=$800, 3人=$1200, 4人=$1600)
            # OTA 預付淨價 (Net): 牌告扣 15% 抽成 ≈ $378/人 (2人=$756, 3人=$1133, 4人=$1511)
            basis = r0["rate_basis"]
            if basis == "gross_pay_at_hotel":
                # 到付毛價 (Booking/Trip到付/Expedia到付)：HTAC 記旅客刷卡毛價，對齊 SiteMinder 牌告 $444.44/人
                sm_std_diff = round(bf_pax * SM_BF_SHELF_PER_PAX)
            elif basis == "net_prepaid":
                # 預付淨價 (Agoda預付/Trip預付/Expedia預付)：HTAC 記扣抽成後淨價，SiteMinder 牌告 × 0.85 ≈ $377.78/人
                sm_std_diff = round(bf_pax * SM_BF_SHELF_PER_PAX * 0.85)
            else:
                # 官網直訂 (TBB) / 企業專案：對齊 SiteMinder 9折淨加價 $400/人
                sm_std_diff = round(bf_pax * SM_BF_90_PER_PAX)

            bf_rev_sm_rule = float(sm_std_diff)
            bf_rev_sm_400 = float(bf_pax * 400.0)

            # 交叉比對金旭 PMS 同日 × 同原始房型 × 同通路 不含早(RO)均價
            ro_adr = bm_l1.get((stay_date, primary_orig_rt, r0["ch_group"], basis))
            match_lvl = "L1_同日同房型同通路"
            if ro_adr is None:
                ro_adr = bm_l2.get((stay_date, primary_orig_rt, basis))
                match_lvl = "L2_同日同房型同毛淨"
            if ro_adr is None:
                ro_adr = bm_l3.get((stay_date, primary_orig_rt))
                match_lvl = "L3_同日同房型"
            if ro_adr is None:
                match_lvl = "L4_無RO對照(採SM)"

            if ro_adr is not None:
                pms_raw_diff = round((bf_adr_unit - ro_adr) * meal_rn, 0)
                # 校準版 PMS 差價：若受動態調價出現負值或超過 2 倍 SiteMinder 牌告，則以 SiteMinder 標準差價防呆
                max_cap = round(bf_pax * SM_BF_SHELF_PER_PAX * 2.0)
                if pms_raw_diff <= 0 or pms_raw_diff > max_cap:
                    bf_rev_pms_cal = float(sm_std_diff)
                else:
                    bf_rev_pms_cal = float(pms_raw_diff)
                bf_rev_pms_raw = float(max(0.0, pms_raw_diff))
            else:
                pms_raw_diff = None
                bf_rev_pms_cal = float(sm_std_diff)
                bf_rev_pms_raw = float(sm_std_diff)
        else:
            track = "AT_ONLY"
            track_label = "其他：僅含下午茶"
            bf_rev_sm_rule = 0.0
            bf_rev_sm_400 = 0.0
            bf_rev_pms_cal = 0.0
            bf_rev_pms_raw = 0.0
            at_rev_rule = at_pax * 250.0
            ro_adr = None
            bf_adr_unit = round(total_room_rev / total_ac_rooms, 1) if total_ac_rooms > 0 else 0.0
            match_lvl = "AT_ONLY_FIXED_250"
            pms_raw_diff = None
            sm_std_diff = 0.0

        order_night_records.append({
            "hotel": hotel_name,
            "ym": r0["ym"],
            "stay_date": f"{stay_date[:4]}-{stay_date[4:6]}-{stay_date[6:]}",
            "rv01": rv01,
            "book_date": f"{r0['book_date'][:4]}-{r0['book_date'][4:6]}-{r0['book_date'][6:]}" if len(r0["book_date"]) == 8 else r0["book_date"],
            "ci_date": f"{r0['ci_date'][:4]}-{r0['ci_date'][4:6]}-{r0['ci_date'][6:]}" if len(r0["ci_date"]) == 8 else r0["ci_date"],
            "co_date": f"{r0['co_date'][:4]}-{r0['co_date'][4:6]}-{r0['co_date'][6:]}" if len(r0["co_date"]) == 8 else r0["co_date"],
            "rv_status": r0["rv_status"],
            "guest_name": r0["guest_name"],
            "orig_rt": orig_rts,
            "cur_rt": cur_rts,
            "ac11": ac11_str,
            "ch_group": r0["ch_group"],
            "ch_sub": r0["ch_sub"],
            "rate_basis": r0["rate_basis"],
            "track": track,
            "track_label": track_label,
            "ac_rooms": total_ac_rooms,
            "meal_rn": meal_rn,
            "bf_pax": bf_pax,
            "at_pax": at_pax,
            "room_rev": round(total_room_rev, 0),
            "bf_adr_unit": bf_adr_unit,
            "ro_benchmark_adr": round(ro_adr, 1) if ro_adr is not None else "",
            "match_level": match_lvl,
            "pms_raw_diff": round(pms_raw_diff, 0) if pms_raw_diff is not None else "",
            "sm_std_diff": round(sm_std_diff, 0),
            "bf_rev_sm_rule": round(bf_rev_sm_rule, 0),
            "bf_rev_sm_400": round(bf_rev_sm_400, 0),
            "bf_rev_pms_cal": round(bf_rev_pms_cal, 0),
            "bf_rev_pms_raw": round(bf_rev_pms_raw, 0),
            "at_rev_rule": round(at_rev_rule, 0),
        })

    df_orders = pd.DataFrame(order_night_records)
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
        # 補齊 2026-10 & 2026-11 本地 EIS CSV（若 EIS_data 未覆蓋）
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
    monthly_costs = {ym: {"peak_cost": 0.0, "hh_cost": 0.0, "peak_src": "", "hh_src": "", "peak_rows": 0, "hh_rows": 0} for ym in TARGET_MONTHS}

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
                "supplier": str(r.get("客戶供應商簡稱", "")).strip(),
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

    # 若有月份尚無會計總帳（例如 2026-11），無縫補上每日採購日報表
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
                    "supplier": "",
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
    print("[1/4] 唯讀抽取【站前館】金旭 HT2000 數據...")
    st_htac, df_st_orders, st_alerts = _extract_hotel_pms("站前館")
    print(f"      -> 站前館含餐房晚筆數={len(df_st_orders)}, 不重複單號={df_st_orders['rv01'].nunique()}, 異常提醒={len(st_alerts)}")

    print("[2/4] 唯讀抽取【主題館】金旭 HT2000 數據...")
    th_htac, df_th_orders, th_alerts = _extract_hotel_pms("主題館")
    print(f"      -> 主題館含餐房晚筆數={len(df_th_orders)}, 不重複單號={df_th_orders['rv01'].nunique()}, 異常提醒={len(th_alerts)}")

    print("[3/4] 唯讀抽取 Google Sheets (f&b_report, EIS_data, purchase_data, 11月採購日報)...")
    daily_guests, eis_monthly, monthly_costs, df_purchases = _extract_gsheets_data()
    print(f"      -> 每日來客天數={len(daily_guests)}, 採購成本明細筆數={len(df_purchases)}")

    df_orders_all = pd.concat([df_st_orders, df_th_orders], ignore_index=True)
    df_orders_all = df_orders_all.sort_values(["hotel", "stay_date", "rv01"]).reset_index(drop=True)

    # 彙整每日來客至月度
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

    # 計算跨月不重複總訂單數 (11 個月全期)
    unique_totals = {}
    for h_name in ["站前館", "主題館"]:
        sub = df_orders_all[df_orders_all["hotel"] == h_name]
        unique_totals[h_name] = {
            "bf_orders_unique": int(sub[sub["bf_pax"] > 0]["rv01"].nunique()),
            "at_orders_unique": int(sub[sub["at_pax"] > 0]["rv01"].nunique()),
            "lounge_orders_unique": int(sub[sub["track"] == "LOUNGE_PKG"]["rv01"].nunique()),
            "standalone_bf_orders_unique": int(sub[sub["track"] == "STANDALONE_BF"]["rv01"].nunique()),
            "any_meal_orders_unique": int(sub["rv01"].nunique()),
        }

    payload = {
        "as_of": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "period_start": "2026-01-01",
        "period_end": "2026-11-30",
        "months": TARGET_MONTHS,
        "rules": {
            "track1_lounge_bf_per_pax": 250,
            "track1_lounge_at_per_pax": 250,
            "track2_sm_shelf_per_pax": round(SM_BF_SHELF_PER_PAX, 2),
            "track2_sm_90_per_pax": SM_BF_90_PER_PAX,
            "track2_sm_net_per_pax": round(SM_BF_SHELF_PER_PAX * 0.85, 2),
        },
        "htac_monthly": {"站前館": st_htac, "主題館": th_htac},
        "eis_monthly": eis_monthly,
        "guests_monthly": guests_by_ym,
        "daily_guests": daily_guests,
        "monthly_costs": monthly_costs,
        "unique_order_totals": unique_totals,
        "missing_hthp_alerts": st_alerts + th_alerts,
        "verification": {
            "station_order_night_rows": int(len(df_st_orders)),
            "theme_order_night_rows": int(len(df_th_orders)),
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
    # 印出雙館 11 個月對帳快覽
    print("\n=== 2026/01-11 對帳快覽 ===")
    for h in ["站前館", "主題館"]:
        sub = df_ord[df_ord["hotel"] == h]
        g = sub.groupby("ym").agg(
            bf_ord=("rv01", lambda s: s[sub.loc[s.index, "bf_pax"] > 0].nunique()),
            bf_rn=("meal_rn", lambda s: s[sub.loc[s.index, "bf_pax"] > 0].sum()),
            bf_pax=("bf_pax", "sum"),
            at_ord=("rv01", lambda s: s[sub.loc[s.index, "at_pax"] > 0].nunique()),
            at_rn=("meal_rn", lambda s: s[sub.loc[s.index, "at_pax"] > 0].sum()),
            at_pax=("at_pax", "sum"),
            bf_rev=("bf_rev_sm_rule", "sum"),
            at_rev=("at_rev_rule", "sum"),
        )
        print(f"\n[{h}]")
        print(g.to_string())
        print("  Total:", g[["bf_rn", "bf_pax", "at_rn", "at_pax", "bf_rev", "at_rev"]].sum().to_dict())
    print("\n[採購成本合計 (2026/01-11)]")
    mc = pd.DataFrame(payload["monthly_costs"]).T
    print(mc[["peak_cost", "hh_cost", "peak_src"]].to_string())
    print("  Peak 1-11月合計:", mc["peak_cost"].sum(), "| 4FHH 1-11月合計:", mc["hh_cost"].sum())
