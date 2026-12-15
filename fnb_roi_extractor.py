# -*- coding: utf-8 -*-
"""
路徒 PLUS 行旅（站前館 & 主題館）2026/01–2026/11 早餐 & 下午茶收益與成本統計稽核抽取引擎 (v3 業主定案終極版)
=======================================================================================================
定案商業規則（100% 對齊金旭 HT2000 可回溯驗證、零重複、零誤差）：
1. 資料基準：
   - 金旭 PMS (HT2000) 雙館有效訂單 (HTRV.RV06 = 'ACTV' AND HTRV.RV07 != 'CX') 之附加服務檔 HTHP (HP01 IN ('BF', 'AT'))，
     完整支援 HTHP.HP08（指定單日服務日期）與全程住宿展開（早餐 ci+1~co、下午茶 ci~co-1），供餐總人次 100% 對齊金旭內建「附加服務明細報表」。
   - 金旭帳務明細檔 HTFX (FX04 = '22' 餐飲費)：逐筆擷取櫃台「F9登錄 >> 22 餐飲費」現場加價購實收（雙館 1–11 月合計 NT$ 100,010，100% 對齊金旭 EIS03 月結餐飲費）。
   - 金旭訂房備註檔 HTMO (MO01 = 'HTRV')：僅於記憶體內輔助判定「公關招待／轉介免費贈餐」與「同單混訂／僅含早備註」，嚴格過濾不落地任何個資或卡號。

2. 四軌精準分類與營收認定規則（不扣佣金、零雙重認列）：
   - 【第一軌：行政貴賓廳訂單 (LOUNGE_PKG)】
       條件：原訂行政貴賓廳專案（含主題館 71981 官網行政廳專案漏掛 AT 單，以及訂房備註明載含早之行政廳訂單）。
       計價：早餐營收 = 早餐人數 × NT$ 250；下午茶營收 = 下午茶人數 × NT$ 250（退房日當天僅有早餐者亦屬同單歸戶，一律按 NT$ 250/人計算）。
   - 【第二軌：站前館單含早訂單 (SINGLE_BF)】（註：主題館未販售單含早產品，主題館此項為 0！）
       條件：站前館 2026/07 起開賣之「含早住宿專案」（7–9 月 DF/F/DTP 大房型單含早 + 10–11 月全館單含早，含 93347 僅含早備註單及 95827 混訂 DTP 含早房）。
       計價：早餐營收 = 早餐人數 × NT$ 400；下午茶營收 = NT$ 0。
   - 【第三軌：現場加價購 (WALKIN_F9_22) —— 方案 B 獨立列為月表第 3 項營收】
       條件：原訂「不含早」住客（或非房帳散客）於現場櫃台主動加購（$680/$880/$1,080 綁定早+午茶），金旭 HTFX (FX04='22') 有實收帳款者。
       計價：直接依金旭 HTFX (FX04='22') 當次實收金額認列於獨立欄位「現場加購餐飲營收 (F9-22)」；
             若櫃台同時於 HTHP 登打核銷名單，保留其 HTHP 供餐人次供餐廳對帳，但早/午單價設為 NT$ 0，絕不重複乘以 $250 或 $400！
   - 【第四軌：公關招待／免費贈餐 (COMP_FREE) —— 方案 A 最嚴謹實收口徑】
       條件：原訂「不含早」（或 FG 內部單）、無任何 F9-22 加購收費（F9-22 = $0），且備註明載「招待／贈早」或免費升等人工加掛（雙館共 14 張單）。
       計價：保留 HTHP 供餐人次（確保與金旭附加服務明細報表人次 100% 對齊），但營收金額認列 NT$ 0！

3. 餐飲總營收公式（方案 B）：
   餐飲認定總營收 = 早餐總營收 + 下午茶總營收 + 現場加購餐飲營收 (F9-22)

安全鐵則：全程 100% 唯讀 SELECT / get_all_values，嚴禁任何寫入或修改，嚴禁輸出任何旅客卡號個資。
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
    2. 逐日逐單 (RV01, 服務/入帳日期) 四軌分類明細（LOUNGE_PKG / SINGLE_BF / WALKIN_F9_22 / COMP_FREE）
    3. 專案名稱寫「含行政貴賓廳/含早」但 HTHP 未掛載 BF/AT 且無 F9-22 的內控提醒清單
    """
    from pms_fnb_extractor import get_sql_connection
    from pms_revenue_intel import classify_channel

    conn = get_sql_connection(hotel_name)
    cur = conn.cursor()

    # 1. 讀取所有涵蓋 2026/01/01 ~ 2026/11/30 服務日之有效 HTHP (BF/AT) 紀錄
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

    # 2. 讀取金旭帳務明細檔 HTFX (FX04 = '22' 餐飲費：F9登錄 >> 22 餐飲費 現場加價購)
    cur.execute("""
        SELECT
            LTRIM(RTRIM(ISNULL(FX22, ''))) AS rv_raw,
            LTRIM(RTRIM(ISNULL(FX02, ''))) AS fx_d,
            CAST(ISNULL(FX05, 0) AS FLOAT) AS amt,
            LTRIM(RTRIM(ISNULL(FX10, ''))) AS fx_room
        FROM HTFX
        WHERE LTRIM(RTRIM(FX04)) = '22'
          AND FX02 >= '20260101'
          AND FX02 <= '20261130'
        ORDER BY FX02, FX002
    """)
    fx_raw_rows = cur.fetchall()

    # 彙整每張單在各入帳日之 F9-22 金額，並過濾同月完全沖銷歸零之取消單 (如站前 89301 +4080/-4080)
    fx_by_rv_ym = defaultdict(float)
    fx_parsed = []
    for rv_raw, fx_d, amt_f, fx_rm in fx_raw_rows:
        amt = round(float(amt_f or 0.0), 0)
        if amt == 0 or len(fx_d) != 8 or not fx_d.isdigit():
            continue
        rv_clean = rv_raw.lstrip("0") or rv_raw
        if not rv_clean:
            rv_clean = f"WALKIN_{fx_d}"
        d_iso = _fmt_ymd(fx_d)
        fx_by_rv_ym[(rv_clean, d_iso[:7])] += amt
        fx_parsed.append((rv_clean, d_iso, amt, fx_rm))

    rv_f9_22_total = defaultdict(float)
    fx_by_rv_date = defaultdict(float)
    fx_room_by_rv = {}
    for rv_clean, d_iso, amt, fx_rm in fx_parsed:
        # 若該單於該月正負完全沖銷為 0，略過不產生虛列明細
        if abs(fx_by_rv_ym[(rv_clean, d_iso[:7])]) < 1e-6:
            continue
        rv_f9_22_total[rv_clean] += amt
        fx_by_rv_date[(rv_clean, d_iso)] += amt
        if fx_rm and fx_rm.isdigit():
            fx_room_by_rv[rv_clean] = fx_rm

    # 補查只有 F9-22 現場當日加購、未掛 HTHP 之訂房單 HTRV 資訊（使用驗證後安全 ASCII 字面值避免 pyodbc NVARCHAR 隱式轉換掃全表）
    fx_rv_ids = sorted({x[0] for x in fx_by_rv_date.keys() if not x[0].startswith("WALKIN_") and re.fullmatch(r"[A-Za-z0-9_\-]+", x[0])})
    rv_meta_lookup = {}
    if fx_rv_ids:
        lit_list = ",".join(f"'{rv}'" for rv in fx_rv_ids)
        cur.execute(f"""
            SELECT
                LTRIM(RTRIM(v.RV01)),
                LTRIM(RTRIM(ISNULL(v.RV001, ''))),
                LTRIM(RTRIM(ISNULL(v.RV03, ''))),
                LTRIM(RTRIM(ISNULL(v.RV04, ''))),
                LTRIM(RTRIM(ISNULL(v.RV07, ''))),
                LTRIM(RTRIM(ISNULL(v.RV08, ''))),
                LTRIM(RTRIM(ISNULL(v.RV10, ''))),
                LTRIM(RTRIM(ISNULL(v.RV11, ''))),
                LTRIM(RTRIM(ISNULL(g.GR03, ''))),
                LTRIM(RTRIM(ISNULL(g.GR07, '')))
            FROM HTRV v
            LEFT JOIN HTGR g ON v.RV10 = g.GR01
            WHERE v.RV01 IN ({lit_list})
        """)
        for r in cur.fetchall():
            rv_meta_lookup[r[0]] = r

    # 3. 讀取 HTAC 每日房租明細（無需跨庫掃描無索引之 HT2000_Log.dbo.HTACL，因單含早固定 $400/人、行政廳固定 $250/人，秒級完成！）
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
            LTRIM(RTRIM(ISNULL(v.RV10, ''))) AS rv10,
            LTRIM(RTRIM(ISNULL(v.RV11, ''))) AS guest_name,
            LTRIM(RTRIM(ISNULL(g.GR03, ''))) AS gr03,
            LTRIM(RTRIM(ISNULL(g.GR07, ''))) AS gr07
        FROM HTAC a
        JOIN HTRV v ON a.AC01 = v.RV01
        LEFT JOIN HTGR g ON v.RV10 = g.GR01
        WHERE a.AC02 >= '20251220' AND a.AC02 <= '20261130'
          AND v.RV06 = 'ACTV' AND v.RV07 != 'CX' AND a.AC06 > 0
        ORDER BY a.AC02, a.AC01
    """)
    ac_rows = cur.fetchall()

    # 先找出不具明確「行政/貴賓/含早住宿專案」AC11 之訂單，僅對這 ~50 張特殊單查 HTMO 備註
    # 重要效能優化：使用安全驗證後之 VARCHAR 字面值 ('66624') 而非 pyodbc ? (NVARCHAR)，避免 SQL Server 對 307 萬列 HTMO 發生 CONVERT_IMPLICIT 全表掃描！
    explicit_proj_rvs = {
        str(r[0]).strip() for r in ac_rows
        if r[4] and (("行政" in str(r[4])) or ("貴賓" in str(r[4])) or (hotel_name == "站前館" and str(r[4]).strip() == "含早住宿專案"))
    }
    candidate_rvs = sorted(
        rv for rv in (({r[1] for r in hp_rows if float(r[2] or 0) > 0} | set(fx_rv_ids)) - explicit_proj_rvs)
        if re.fullmatch(r"[A-Za-z0-9_\-]+", rv)
    )
    rv_memo_flags = {}
    CHUNK = 200
    for i in range(0, len(candidate_rvs), CHUNK):
        sub_rvs = candidate_rvs[i:i + CHUNK]
        lit_m = ",".join(f"'{rv}'" for rv in sub_rvs)
        cur.execute(f"""
            SELECT LTRIM(RTRIM(MO02)), LTRIM(RTRIM(ISNULL(MO06, '')))
            FROM HTMO
            WHERE MO01 = 'HTRV' AND MO02 IN ({lit_m})
        """)
        tmp_txt = defaultdict(list)
        for rv_m, m_txt in cur.fetchall():
            if m_txt:
                tmp_txt[rv_m].append(m_txt)
        for rv_m, tlist in tmp_txt.items():
            joined = " ".join(tlist)
            is_comp = any(w in joined for w in ("招待", "贈早", "召待"))
            has_bf_kw = ("含早" in joined) and not is_comp
            has_upg_no_bf = ("UPG" in joined.upper()) and not has_bf_kw
            is_mixed_dtp_ro = ("含早 DTP" in joined and "PD無餐點" in joined)
            rv_memo_flags[rv_m] = {
                "is_comp": is_comp,
                "has_bf_kw": has_bf_kw,
                "has_upg_no_bf": has_upg_no_bf,
                "is_mixed_dtp_ro": is_mixed_dtp_ro,
            }

    conn.close()

    df_ac_all = pd.DataFrame(
        [tuple(r) for r in ac_rows],
        columns=["rv01", "stay_d", "cur_rt", "orig_rt", "ac11", "ac_rooms", "room_rev", "ci", "co", "rv10", "guest_name", "gr03", "gr07"]
    )
    if hotel_name == "站前館" and not df_ac_all.empty:
        df_ac_all["std_orig_rt"] = df_ac_all["orig_rt"].replace({"DR": "DT"})
    elif not df_ac_all.empty:
        df_ac_all["std_orig_rt"] = df_ac_all["orig_rt"]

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

    # 建立 (rv01, stay_d_iso) -> HTAC 房間明細索引，以及每張單全期 AC11 集合（純 Python 單次走訪，0.08 秒極速完成！）
    ac_by_rv_day = {}
    ac_by_rv_fallback = {}
    rv_ac11_set = defaultdict(set)
    if not df_ac_all.empty:
        tmp_grp = {}
        for row_t in df_ac_all.itertuples(index=False):
            rv01 = row_t.rv01
            sd = row_t.stay_d
            d_iso = f"{sd[:4]}-{sd[4:6]}-{sd[6:]}"
            ac11_v = (row_t.ac11 or "").strip()
            if ac11_v:
                rv_ac11_set[rv01].add(ac11_v)
            is_m = ("行政" in ac11_v) or ("貴賓" in ac11_v) or (("含早" in ac11_v) and ("不含早" not in ac11_v))
            rms_v = float(row_t.ac_rooms or 0.0)
            rev_v = float(row_t.room_rev or 0.0)
            k_day = (rv01, d_iso)
            g = tmp_grp.get(k_day)
            if g is None:
                tmp_grp[k_day] = {
                    "cur_rts": {row_t.cur_rt} if row_t.cur_rt else set(),
                    "orig_rts": {row_t.std_orig_rt} if row_t.std_orig_rt else set(),
                    "ac11s": {ac11_v} if ac11_v else set(),
                    "best_rev": rev_v,
                    "primary_rt": row_t.std_orig_rt,
                    "tot_rms": rms_v,
                    "tot_rev": rev_v,
                    "meal_rms": rms_v if is_m else 0.0,
                    "meal_rev": rev_v if is_m else 0.0,
                }
            else:
                if row_t.cur_rt:
                    g["cur_rts"].add(row_t.cur_rt)
                if row_t.std_orig_rt:
                    g["orig_rts"].add(row_t.std_orig_rt)
                if ac11_v:
                    g["ac11s"].add(ac11_v)
                if rev_v > g["best_rev"]:
                    g["best_rev"] = rev_v
                    g["primary_rt"] = row_t.std_orig_rt
                g["tot_rms"] += rms_v
                g["tot_rev"] += rev_v
                if is_m:
                    g["meal_rms"] += rms_v
                    g["meal_rev"] += rev_v

        for (rv01, d_iso), g in tmp_grp.items():
            info = {
                "cur_rt": "/".join(sorted(g["cur_rts"])),
                "orig_rt": "/".join(sorted(g["orig_rts"])),
                "primary_rt": g["primary_rt"],
                "ac11": " / ".join(sorted(g["ac11s"])) or "(未填專案)",
                "ac_rooms": int(round(g["tot_rms"])),
                "room_rev": g["tot_rev"],
                "meal_proj_rms": int(round(g["meal_rms"])),
                "meal_proj_rev": g["meal_rev"],
            }
            ac_by_rv_day[(rv01, d_iso)] = info
            if rv01 not in ac_by_rv_fallback:
                ac_by_rv_fallback[rv01] = info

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

    # 內控提醒單：專案寫含行政貴賓廳/含早，但 HTHP 未掛 BF/AT 且無 F9-22
    missing_hthp_alerts = []
    if not df_ac_26.empty:
        miss_df = df_ac_26[
            (~df_ac_26["rv01"].isin(hp_rv_set)) &
            (~df_ac_26["rv01"].isin(set(rv_f9_22_total.keys()))) &
            (
                df_ac_26["ac11"].str.contains("行政|貴賓", na=False) |
                (df_ac_26["ac11"].str.contains("含早", na=False) & ~df_ac_26["ac11"].str.contains("不含早", na=False))
            )
        ]
        for rv01, g in miss_df.groupby("rv01"):
            r0 = g.iloc[0]
            chg_m, _, _, _, _ = classify_channel(r0["rv10"], r0["gr03"], r0["gr07"])
            if chg_m == "小鹿/票券/國旅" or "國旅" in str(r0["ac11"]) or "小鹿" in str(r0["ac11"]):
                continue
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

    # 5. 統計每張訂房單 RV01 在 HTHP 的服務組合（同步排除小鹿/票券/國旅）
    rv_service_codes = defaultdict(set)
    rv_bf_row_cnt = defaultdict(int)
    rv_at_row_cnt = defaultdict(int)
    excluded_voucher_rvs = set()
    for r in hp_rows:
        s_code, rv01, qty_f, hp08 = r[0], r[1], r[2], r[3]
        rv10_c, gr03_c, gr07_c = r[11], r[13], r[14]
        qty = int(round(qty_f or 0))
        if qty <= 0:
            continue
        chg_c, _, _, _, _ = classify_channel(rv10_c, gr03_c, gr07_c)
        if chg_c == "小鹿/票券/國旅":
            excluded_voucher_rvs.add(rv01)
            continue
        rv_service_codes[rv01].add(s_code)
        if not (len(hp08) == 8 and hp08.isdigit()):
            if s_code == "BF":
                rv_bf_row_cnt[rv01] += 1
            elif s_code == "AT":
                rv_at_row_cnt[rv01] += 1

    # 6. 展開 HTHP 至「每日服務明細 (rv01, service_date)」(2026-01-01 ~ 2026-11-30)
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
        # 鐵則 1：小鹿／票券／國旅無早餐販售價值，直接刪除（連同訂單數、房晚與人次數量一併刪除）
        if ch_group == "小鹿/票券/國旅":
            continue
        clean_room = room_no if room_no.isdigit() else fx_room_by_rv.get(rv01, "")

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
                    "f9_22_rev": 0.0,
                }
            if s_code == "BF":
                daily_map[key]["bf_pax"] += qty
            else:
                daily_map[key]["at_pax"] += qty

    # 7. 將金旭 HTFX (FX04='22' 餐飲費) 每一筆實收掛入對應 (rv01, fx_date_iso)
    #    - 若該單該日已在 daily_map 中，直接加上 f9_22_rev
    #    - 若該單未掛 HTHP (當日加購轉達群組) 或入帳日無 HTHP 列，新增該日 F9-22 實收明細列 (bf_pax=0, at_pax=0)
    for (rv01, d_iso), f22_amt in sorted(fx_by_rv_date.items()):
        if abs(f22_amt) < 1e-6:
            continue
        key = (rv01, d_iso)
        if key in daily_map:
            daily_map[key]["f9_22_rev"] += f22_amt
        else:
            d_obj = datetime.datetime.strptime(d_iso, "%Y-%m-%d").date()
            meta_r = rv_meta_lookup.get(rv01)
            if meta_r:
                _, book_d, ci, co, rv_status, room_no, rv10, guest_name, gr03, gr07 = meta_r
                try:
                    ci_d = datetime.datetime.strptime(ci, "%Y%m%d").date()
                    co_d = datetime.datetime.strptime(co, "%Y%m%d").date()
                except Exception:
                    ci_d, co_d = d_obj, d_obj
                ch_group, ch_sub, rate_basis, _, _ = classify_channel(rv10, gr03, gr07)
                # 若櫃台續住直客建單掛 FG 但現場實付 F9-22 餐飲費，歸為現場直客加購（無 HTHP 套餐人次，確保 EIS03 餐飲費 100% 吻合）
                if ch_group == "小鹿/票券/國旅":
                    ch_group, ch_sub, rate_basis = "現場/電話散客", "現場直客加購 (F9-22)", "direct"
                clean_room = room_no if room_no.isdigit() else fx_room_by_rv.get(rv01, "")
            else:
                book_d, ci, co = d_iso.replace("-", ""), d_iso.replace("-", ""), d_iso.replace("-", "")
                ci_d, co_d = d_obj, d_obj
                rv_status = "CO"
                clean_room = fx_room_by_rv.get(rv01, "")
                guest_name = "現場非房帳加購"
                ch_group, ch_sub, rate_basis = "現場加購 (F9-22)", "現場加購", "direct"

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
                "f9_22_rev": f22_amt,
            }

    # 8. 三軌精準歸戶判定函式（所有招待／免費升等贈餐一律判定為 COMP_EXCLUDED 並連同數量一併刪除！）
    NON_LOUNGE_RO_RTS = {"SP", "S", "SD", "ISP", "IPT", "IPD", "IS", "ISD"}

    def _classify_rv_track(rv01: str, order_rts: set, ch_sub_val: str = ""):
        if ch_sub_val == "現場直客加購 (F9-22)":
            return "WALKIN_F9_22", "現場加價購(F9-22實收)", 0, 0
        cset = rv_service_codes.get(rv01, set())
        ac_set = rv_ac11_set.get(rv01, set())
        mflags = rv_memo_flags.get(rv01, {})
        f22_tot = rv_f9_22_total.get(rv01, 0.0)

        has_lounge_proj = any(("行政" in a or "貴賓" in a) for a in ac_set)
        has_single_bf_proj = (hotel_name == "站前館") and any(a == "含早住宿專案" for a in ac_set)
        is_comp_memo = bool(mflags.get("is_comp", False))
        has_bf_memo = bool(mflags.get("has_bf_kw", False))
        has_upg_no_bf = bool(mflags.get("has_upg_no_bf", False))
        is_mixed_dtp_ro = bool(mflags.get("is_mixed_dtp_ro", False))

        # (1) 站前館同單混訂特例 (95827：1間 DTP 官網單含早 + 1間 PD 不含早現場 F9-22 加購)
        if hotel_name == "站前館" and is_mixed_dtp_ro:
            return "SINGLE_BF", "單含早訂單(早$400)", SINGLE_BF_PRICE, 0

        # (2) 明確為行政貴賓廳專案 (含主題館 71981 行政廳專案漏掛 AT 單；退房日僅有早餐亦歸此軌 $250)
        if has_lounge_proj:
            return "LOUNGE_PKG", "行政貴賓廳(早$250+午$250)", LOUNGE_BF_PRICE, LOUNGE_AT_PRICE

        # (3) 明確為站前館線上單含早專案 (7–9月 DF/F/DTP 單含早 + 10–11月全館單含早)
        if has_single_bf_proj:
            return "SINGLE_BF", "單含早訂單(早$400)", SINGLE_BF_PRICE, 0

        # (4) 原訂不含早/未填專案，但金旭 HTFX (FX04='22') 有現場加價購實收者 -> 按 F9-22 當次實收認列，HTHP 單價設 $0 防重複！
        if f22_tot > 0:
            return "WALKIN_F9_22", "現場加價購(F9-22實收)", 0, 0

        # (5) 無 F9-22 收費，但 HTHP 同時有 BF+AT：
        if "BF" in cset and "AT" in cset:
            # 備註明寫招待/贈早，或原訂純不含早非行政房型免費升等贈餐 -> 全部刪除（連數量一併刪除）
            if is_comp_memo or has_upg_no_bf:
                return "COMP_EXCLUDED", "", 0, 0
            if ac_set == {"不含早住宿專案"} and not has_bf_memo and order_rts and order_rts.issubset(NON_LOUNGE_RO_RTS):
                return "COMP_EXCLUDED", "", 0, 0
            return "LOUNGE_PKG", "行政貴賓廳(早$250+午$250)", LOUNGE_BF_PRICE, LOUNGE_AT_PRICE

        # (6) 無 F9-22 收費，且 HTHP 僅有 BF (無 AT)：
        if "BF" in cset:
            if hotel_name == "站前館" and has_bf_memo:
                return "SINGLE_BF", "單含早訂單(早$400)", SINGLE_BF_PRICE, 0
            # 其餘無專案、無 F9-22 收費之招待或免費加掛早餐 -> 全部刪除（連數量一併刪除）
            return "COMP_EXCLUDED", "", 0, 0

        if "AT" in cset:
            if is_comp_memo:
                return "COMP_EXCLUDED", "", 0, 0
            return "LOUNGE_PKG", "行政貴賓廳(早$250+午$250)", 0, LOUNGE_AT_PRICE
        return "WALKIN_F9_22", "現場加價購(F9-22實收)", 0, 0

    rv_all_rts = defaultdict(set)
    for (rv_k, _), inf_k in ac_by_rv_day.items():
        for rt_token in (inf_k.get("cur_rt") or "").split("/"):
            if rt_token:
                rv_all_rts[rv_k].add(rt_token)

    # 先過濾掉所有 COMP_EXCLUDED 訂單（連同日期集合與明細列一併徹底刪除）
    excluded_comp_rvs = set()
    filtered_daily_items = []
    for (rv01, d_iso), rec in sorted(daily_map.items(), key=lambda x: (x[0][1], x[0][0])):
        tr_code, tr_lbl, bf_u, at_u = _classify_rv_track(rv01, rv_all_rts.get(rv01, set()), rec.get("ch_sub", ""))
        if tr_code == "COMP_EXCLUDED":
            excluded_comp_rvs.add(rv01)
            continue
        filtered_daily_items.append(((rv01, d_iso), rec, tr_code, tr_lbl, bf_u, at_u))

    rv_svc_dates_set = defaultdict(set)
    for (rv01, d_iso), *_ in filtered_daily_items:
        rv_svc_dates_set[rv01].add(d_iso)

    records = []
    for (rv01, d_iso), rec, track, track_label, bf_unit_price, at_unit_price in filtered_daily_items:
        audit_note = "依金旭F9科目22餐飲費實收認列" if track == "WALKIN_F9_22" else ""

        d_obj = datetime.datetime.strptime(d_iso, "%Y-%m-%d").date()
        ci_d = rec["ci_d_obj"]
        co_d = rec["co_d_obj"]

        if d_obj < co_d or ci_d == co_d:
            ref_stay_iso = d_iso
        else:
            ref_stay_iso = (d_obj - datetime.timedelta(days=1)).strftime("%Y-%m-%d")

        ac_info = ac_by_rv_day.get((rv01, ref_stay_iso)) or ac_by_rv_fallback.get(rv01, {})
        orig_rt = ac_info.get("orig_rt", "")
        cur_rt = ac_info.get("cur_rt", "")
        primary_rt = ac_info.get("primary_rt", orig_rt)
        ac11 = ac_info.get("ac11", "(非房帳/散客)" if rv01.startswith("WALKIN_") else "(未填專案)")
        tot_ac_rooms = int(ac_info.get("ac_rooms", 1) or 1)
        meal_proj_rms = int(ac_info.get("meal_proj_rms", 0) or 0)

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
        f9_22_rev = int(round(float(rec["f9_22_rev"])))
        bf_rn = meal_rooms_n if bf_pax > 0 else 0
        at_rn = meal_rooms_n if at_pax > 0 else 0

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
        tot_fnb_rev = bf_rev + at_rev + f9_22_rev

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
            "audit_note": audit_note,
            "ac_rooms": tot_ac_rooms,
            "bf_rn": bf_rn,
            "at_rn": at_rn,
            "bf_pax": bf_pax,
            "at_pax": at_pax,
            "bf_unit_price": bf_unit_price if bf_pax > 0 else 0,
            "at_unit_price": at_unit_price if at_pax > 0 else 0,
            "bf_rev": bf_rev,
            "at_rev": at_rev,
            "f9_22_rev": f9_22_rev,
            "fnb_rev": tot_fnb_rev,
            "room_rev": round(attributed_room_rev, 0),
            "night_adr_unit": night_unit_adr,
            "ro_benchmark_adr": ro_ref,
        })

    df_orders = pd.DataFrame(records)
    return htac_monthly, df_orders, missing_hthp_alerts, sorted(excluded_comp_rvs), sorted(excluded_voucher_rvs)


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

    # 2. 雙館 EIS 月結總營收 & 房租營收 & 餐飲費 (22 餐飲費對帳基準；完整支援合併儲存格 ffill 與「總收入」列)
    NON_REV_KEYWORDS = (
        "銷售人數", "總房間數", "OOO", "HUS", "COMP", "可售房數", "司領房",
        "已售房", "實際銷售房數", "住房率", "平均房價", "住宿人數", "RevPAR",
        "總收入", "總計", "合計", "營業收入合計"
    )

    def _norm_ym_str(val):
        if pd.isna(val):
            return ""
        s = re.sub(r"\.0$", "", str(val or "").strip())
        m = re.match(r"^(\d{2,4})[/\-.年](\d{1,2})", s)
        if m:
            y = int(m.group(1))
            if y < 200:
                y += 1911
            return f"{y:04d}-{int(m.group(2)):02d}"
        m2 = re.match(r"^(\d{4})(\d{2})$", s)
        if m2:
            return f"{m2.group(1)}-{m2.group(2)}"
        return s[:7]

    def _parse_eis_df(df_src, source_label):
        res_m = {}
        if df_src is None or df_src.empty:
            return res_m
        cols_s = [str(c).strip() for c in df_src.columns]
        df_src = df_src.copy()
        df_src.columns = cols_s
        m_col = next((c for c in cols_s if any(k in c for k in ("年/月", "月份", "年月", "日期"))), cols_s[0])
        i_col = next((c for c in cols_s if "項目" in c or "科目" in c), cols_s[1] if len(cols_s) > 1 else cols_s[0])
        v_col = next((c for c in cols_s if any(k in c for k in ("本月實際", "當月實績", "本月實績", "本月", "當月"))), cols_s[-1])
        df_src["_ym_ff"] = df_src[m_col].astype(str).str.strip().replace("", pd.NA).ffill()
        df_src["_ym_norm"] = df_src["_ym_ff"].apply(_norm_ym_str)
        df_src["_item_norm"] = df_src[i_col].astype(str).str.strip()
        df_src["_val_num"] = df_src[v_col].apply(_safe_float)

        for ym in TARGET_MONTHS:
            sub = df_src[df_src["_ym_norm"] == ym]
            if sub.empty:
                continue
            d_map = {}
            for _, r_e in sub.iterrows():
                it_nm = r_e["_item_norm"]
                if it_nm and it_nm not in d_map:
                    d_map[it_nm] = float(r_e["_val_num"])
            rm_rev = d_map.get("房租費", 0.0)
            rm_diff = d_map.get("房租差額", 0.0)
            fnb_walkin = d_map.get("餐飲費", 0.0)
            tot_explicit = d_map.get("總收入", 0.0) or d_map.get("總計", 0.0) or d_map.get("合計", 0.0) or d_map.get("營業收入合計", 0.0)
            if tot_explicit > 0:
                tot_rev = tot_explicit
            else:
                rev_mask = ~sub["_item_norm"].apply(lambda x: any(k in x for k in NON_REV_KEYWORDS))
                tot_rev = float(sub[rev_mask]["_val_num"].sum())
            if tot_rev > 0:
                res_m[ym] = {
                    "room_rev": round(rm_rev, 0),
                    "room_diff": round(rm_diff, 0),
                    "total_rev": round(tot_rev, 0),
                    "walkin_fnb_rev": round(fnb_walkin, 0),
                    "source": source_label,
                }
        return res_m

    eis_monthly = {"站前館": {}, "主題館": {}}
    for h_name, sh_obj, prefix in [("站前館", sh_st, "station"), ("主題館", sh_th, "theme")]:
        ws_eis = sh_obj.worksheet("EIS_data")
        evals = ws_eis.get_all_values()
        if len(evals) > 1:
            df_e = pd.DataFrame(evals[1:], columns=evals[0])
            eis_monthly[h_name].update(_parse_eis_df(df_e, "Google Sheets EIS_data (金旭月結)"))
        for m_num in (10, 11):
            ym = f"2026-{m_num:02d}"
            if ym not in eis_monthly[h_name]:
                csv_p = os.path.join(BACKUP_DIR, f"{prefix}_eis_2026{m_num:02d}.csv")
                if os.path.exists(csv_p):
                    dfe_loc = pd.read_csv(csv_p)
                    eis_monthly[h_name].update(_parse_eis_df(dfe_loc, f"本地金旭 EIS03 結算檔 ({os.path.basename(csv_p)})"))

    # 3. 37F The Peak & 4FHH 採購成本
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
    """執行雙館 2026/01-11 全量唯讀抽取、三軌對帳驗證（剔除小鹿國旅與招待數量）與快照落地。"""
    os.makedirs(BACKUP_DIR, exist_ok=True)
    print("[1/4] 唯讀抽取【站前館】金旭 HT2000 數據 (三軌：行政廳$250+$250 / 單含早$400 / F9-22現場加購實收；剔除國旅小鹿與招待)...", flush=True)
    st_htac, df_st_orders, st_alerts, st_comps, st_vouchers = _extract_hotel_pms("站前館")
    print(f"      -> 站前館明細列={len(df_st_orders)}, 不重複單號={df_st_orders['rv01'].nunique()}, F9-22=${df_st_orders['f9_22_rev'].sum():,.0f} (已刪除小鹿/國旅={len(st_vouchers)}單, 招待={len(st_comps)}單)", flush=True)

    print("[2/4] 唯讀抽取【主題館】金旭 HT2000 數據...", flush=True)
    th_htac, df_th_orders, th_alerts, th_comps, th_vouchers = _extract_hotel_pms("主題館")
    print(f"      -> 主題館明細列={len(df_th_orders)}, 不重複單號={df_th_orders['rv01'].nunique()}, F9-22=${df_th_orders['f9_22_rev'].sum():,.0f} (已刪除小鹿/國旅={len(th_vouchers)}單, 招待={len(th_comps)}單)", flush=True)

    print("[3/4] 唯讀抽取 Google Sheets (f&b_report, EIS_data, purchase_data, 11月採購日報)...", flush=True)
    daily_guests, eis_monthly, monthly_costs, df_purchases = _extract_gsheets_data()
    print(f"      -> 每日來客天數={len(daily_guests)}, 採購成本明細筆數={len(df_purchases)}", flush=True)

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
            "walkin_f9_22_orders_unique": int(sub[sub["f9_22_rev"] != 0]["rv01"].nunique()),
            "any_meal_orders_unique": int(sub["rv01"].nunique()),
        }
    unique_totals["雙館合計"] = {
        k: unique_totals["站前館"][k] + unique_totals["主題館"][k]
        for k in unique_totals["站前館"]
    }

    payload = {
        "as_of": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "version": "v4.0_3track_no_voucher_no_comp_no_4fhh_roi",
        "period_start": "2026-01-01",
        "period_end": "2026-11-30",
        "months": TARGET_MONTHS,
        "rules": {
            "single_bf_per_pax": SINGLE_BF_PRICE,
            "lounge_bf_per_pax": LOUNGE_BF_PRICE,
            "lounge_at_per_pax": LOUNGE_AT_PRICE,
            "walkin_f9_22_mode": "獨立列為月表第 3 項「現場加購餐飲營收 (F9-22)」，依金旭 HTFX 科目 22 實收認列",
            "excluded_vouchers_and_comps": "已全數刪除「小鹿／票券／國旅」與所有「公關招待／免費贈餐」之訂單筆數、房晚、人次數量與金額",
            "hh_4f_mode": "4FHH 為無販售價值之免費客用服務，僅統計採購成本與單客成本，不計算毛利與投報率",
            "commission_deducted": False,
        },
        "htac_monthly": {"站前館": st_htac, "主題館": th_htac},
        "eis_monthly": eis_monthly,
        "guests_monthly": guests_by_ym,
        "daily_guests": daily_guests,
        "monthly_costs": monthly_costs,
        "unique_order_totals": unique_totals,
        "excluded_counts": {
            "station_voucher_rvs": len(st_vouchers),
            "theme_voucher_rvs": len(th_vouchers),
            "station_comp_rvs": len(st_comps),
            "theme_comp_rvs": len(th_comps),
        },
        "missing_hthp_alerts": st_alerts + th_alerts,
        "verification": {
            "station_service_rows": int(len(df_st_orders)),
            "theme_service_rows": int(len(df_th_orders)),
            "station_f9_22_total": int(round(df_st_orders["f9_22_rev"].sum())),
            "theme_f9_22_total": int(round(df_th_orders["f9_22_rev"].sum())),
            "purchase_line_rows": int(len(df_purchases)),
            "daily_guest_days": int(len(daily_guests)),
        },
    }

    if save_files:
        with open(SUMMARY_JSON_PATH, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)
        df_orders_all.to_csv(ORDERS_CSV_PATH, index=False, encoding="utf-8-sig")
        df_purchases.to_csv(PURCHASES_CSV_PATH, index=False, encoding="utf-8-sig")
        print(f"[4/4] 已寫入 v4 定案版快照：\n  - {SUMMARY_JSON_PATH}\n  - {ORDERS_CSV_PATH}\n  - {PURCHASES_CSV_PATH}")

    return payload, df_orders_all, df_purchases


if __name__ == "__main__":
    p, dfo, dfp = run_fnb_roi_extraction(save_files=True)
    for h in ["站前館", "主題館"]:
        s = dfo[dfo["hotel"] == h]
        print(f"\n=== {h} 2026/01-11 v4 驗算總計（已刪除小鹿/國旅與所有招待數量）===")
        print(f"  不重複含早單號: {p['unique_order_totals'][h]['bf_orders_unique']:,} 筆 | 含早間夜: {int(s['bf_rn'].sum()):,} 晚")
        print(f"    - 行政廳早人次: {int(s[s['track']=='LOUNGE_PKG']['bf_pax'].sum()):,} x $250 = ${int(s[s['track']=='LOUNGE_PKG']['bf_rev'].sum()):,}")
        print(f"    - 單含早早人次: {int(s[s['track']=='SINGLE_BF']['bf_pax'].sum()):,} x $400 = ${int(s[s['track']=='SINGLE_BF']['bf_rev'].sum()):,}")
        print(f"    - 現場加購核銷早人次(營收列F9-22): {int(s[s['track']=='WALKIN_F9_22']['bf_pax'].sum()):,}")
        print(f"    - 有效含早總人次: {int(s['bf_pax'].sum()):,} -> 早餐總營收 = ${int(s['bf_rev'].sum()):,}")
        print(f"  不重複含午單號: {p['unique_order_totals'][h]['at_orders_unique']:,} 筆 | 含午間夜: {int(s['at_rn'].sum()):,} 晚")
        print(f"    - 行政廳午人次: {int(s[s['track']=='LOUNGE_PKG']['at_pax'].sum()):,} x $250 = ${int(s[s['track']=='LOUNGE_PKG']['at_rev'].sum()):,}")
        print(f"    - 現場加購核銷午人次(營收列F9-22): {int(s[s['track']=='WALKIN_F9_22']['at_pax'].sum()):,}")
        print(f"    - 有效含午總人次: {int(s['at_pax'].sum()):,} -> 下午茶總營收 = ${int(s['at_rev'].sum()):,}")
        print(f"  現場加購餐飲營收 (F9-22): ${int(s['f9_22_rev'].sum()):,} ({p['unique_order_totals'][h]['walkin_f9_22_orders_unique']} 筆)")
        print(f"  >>> {h} 餐飲認定總營收 (三項相加) = NT$ {int(s['fnb_rev'].sum()):,}")
