# -*- coding: utf-8 -*-
"""
金旭 PMS 雙館國籍客源全自動唯讀抽取與同步引擎 (PMS Nationality Sync)
======================================================================
功能：
1. 100% 唯讀 SELECT 查詢金旭 PMS (HT2000) 雙館 SQL Server（站前館與主題館）。
2. 從 HTMSB（每日夜審房態與客源實績）關聯 HTTB（TB01='OR', TB02='C' 國籍代碼主檔），
   精準還原與金旭國籍分析報表 100% 一致之月彙總指標：
   - date   : YYYYMM（如 202611）
   - nation : 國籍代碼＋中文名稱（如 KOR韓國、SGP新加坡、HKG香港）
   - person : 入住人次（依 (MSB25, MSB26, MSB18, MSB19) 去重後加總 MSB19，WHERE MSB19 > 0）
   - rate   : 房租營收（SUM(MSB05)，含退房後調帳列）
   - nights : 房晚數（SUM(MSB24)）
   （經 202608~202610 雙館共 6 個月、244 筆國籍逐筆對帳驗證：人次與房晚誤差皆為 0。）
3. 雙軌落地：
   - 本地雲端快照：data/pms_backup/station_nationality.csv 與 theme_nationality.csv
     （供 Streamlit Cloud 零時差合併顯示，不受 Google Sheets API 瞬斷影響）
   - Google Sheets 增量回寫：同步更新雙館 nationality_report 工作表
     （嚴格保留 202610 及以前人工歷史存檔，僅覆蓋更新本次同步月份 >= 202611）
"""

import os
import re
import sys
import time
import datetime
import logging
import argparse
import pandas as pd

try:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

from pms_fnb_extractor import (
    HOTEL_SQL_CONFIGS,
    get_sql_connection,
    get_gspread_client,
)

logger = logging.getLogger("pms_sync")

APP_DIR = os.path.dirname(os.path.abspath(__file__))
BACKUP_DIR = os.path.join(APP_DIR, "data", "pms_backup")
os.makedirs(BACKUP_DIR, exist_ok=True)

HEADERS = ["date", "nation", "person", "rate", "nights"]
MIN_AUTO_SYNC_YM = "202611"  # 保護 202601~202610 既有人工核定歷史檔


def _normalize_ym(val) -> str:
    """將各種日期/月份格式標準化為 6 碼 YYYYMM，無法解析時回傳空字串。"""
    s = str(val).strip().replace(".0", "")
    if not s or s.lower() in ("nan", "none", "nat"):
        return ""
    if re.match(r"^\d{6}$", s):
        return s
    m = re.match(r"^(\d{4})[-/](\d{1,2})", s)
    if m:
        return f"{m.group(1)}{int(m.group(2)):02d}"
    if re.match(r"^\d{8}$", s):
        return s[:6]
    return ""


def get_default_sync_months(ref_date: datetime.date = None) -> list:
    """
    依基準日（預設為昨日，對應最近一次夜審結帳日）決定自動同步之月份清單：
    回傳 [上個月, 昨日所屬月份]（自動過濾 < MIN_AUTO_SYNC_YM）。
    例如今日 2026-12-09（昨日 2026-12-08）→ ['202611', '202612']。
    """
    if ref_date is None:
        ref_date = datetime.date.today() - datetime.timedelta(days=1)
    curr_ym = ref_date.strftime("%Y%m")
    prev_month_end = ref_date.replace(day=1) - datetime.timedelta(days=1)
    prev_ym = prev_month_end.strftime("%Y%m")
    months = []
    for ym in (prev_ym, curr_ym):
        if ym >= MIN_AUTO_SYNC_YM and ym not in months:
            months.append(ym)
    return months


def extract_nationality_month(hotel_name: str, ym: str) -> pd.DataFrame:
    """
    100% 唯讀 SELECT 查詢指定館別與月份 (YYYYMM) 之國籍客源彙總。
    回傳欄位：['date', 'nation', 'person', 'rate', 'nights']（僅含非零國籍列）。
    """
    ym_clean = _normalize_ym(ym)
    if not ym_clean:
        raise ValueError(f"無效的月份格式: {ym}（需為 YYYYMM）")

    start_ymd = f"{ym_clean}01"
    end_ymd = f"{ym_clean}31"

    conn = get_sql_connection(hotel_name)
    try:
        cur = conn.cursor()
        # 100% 唯讀 SELECT：單次查詢取得 nights / rate 與去重後 person
        sql = """
        WITH BaseRows AS (
            SELECT
                LTRIM(RTRIM(ISNULL(m.MSB18, ''))) AS nat_code,
                CASE
                    WHEN LTRIM(RTRIM(ISNULL(t.TB05, ''))) <> '' THEN LTRIM(RTRIM(t.TB05))
                    WHEN LTRIM(RTRIM(ISNULL(m.MSB18, ''))) IN ('', '**') THEN N'NO ENTRY'
                    ELSE LTRIM(RTRIM(m.MSB18))
                END AS nat_name,
                LTRIM(RTRIM(ISNULL(m.MSB25, ''))) AS rv,
                LTRIM(RTRIM(ISNULL(m.MSB26, ''))) AS gu,
                ISNULL(m.MSB19, 0) AS adt,
                ISNULL(m.MSB24, 0) AS rmn,
                ISNULL(m.MSB05, 0) AS rate
            FROM HTMSB m
            LEFT JOIN HTTB t
                ON t.TB01 = 'OR'
               AND t.TB02 = 'C'
               AND LTRIM(RTRIM(t.TB04)) = LTRIM(RTRIM(m.MSB18))
            WHERE m.MSB01 >= ? AND m.MSB01 <= ?
        ),
        NightsRate AS (
            SELECT
                nat_name,
                SUM(rmn) AS nights,
                SUM(rate) AS rate
            FROM BaseRows
            GROUP BY nat_name
        ),
        DistinctPersons AS (
            SELECT DISTINCT
                rv, gu, nat_code, nat_name, adt
            FROM BaseRows
            WHERE adt > 0
        ),
        PersonAgg AS (
            SELECT
                nat_name,
                SUM(adt) AS person
            FROM DistinctPersons
            GROUP BY nat_name
        )
        SELECT
            nr.nat_name,
            ISNULL(pa.person, 0) AS person,
            nr.rate,
            nr.nights
        FROM NightsRate nr
        LEFT JOIN PersonAgg pa ON nr.nat_name = pa.nat_name
        WHERE ISNULL(pa.person, 0) <> 0
           OR nr.nights <> 0
           OR nr.rate <> 0
        ORDER BY ISNULL(pa.person, 0) DESC, nr.nights DESC, nr.rate DESC, nr.nat_name ASC
        """
        cur.execute(sql, (start_ymd, end_ymd))
        rows = cur.fetchall()
    finally:
        conn.close()

    if not rows:
        logger.info(f"[{hotel_name}] [nationality] {ym_clean} 尚無夜審紀錄（可能為月初首日尚未日結）")
        return pd.DataFrame(columns=HEADERS)

    records = []
    for nat_name, person, rate, nights in rows:
        nat_s = str(nat_name or "").strip()
        if not nat_s:
            nat_s = "NO ENTRY"
        p_int = int(round(float(person or 0)))
        r_int = int(round(float(rate or 0)))
        n_int = int(round(float(nights or 0)))
        if p_int == 0 and r_int == 0 and n_int == 0:
            continue
        records.append({
            "date": ym_clean,
            "nation": nat_s,
            "person": p_int,
            "rate": r_int,
            "nights": n_int,
        })

    df_out = pd.DataFrame(records, columns=HEADERS)
    if not df_out.empty:
        logger.info(
            f"[SUCCESS] [{hotel_name}] [nationality] {ym_clean} PMS 唯讀抽取完成: "
            f"{len(df_out)} 個國籍, 總人次={int(df_out['person'].sum()):,}, "
            f"總房晚={int(df_out['nights'].sum()):,}, 總房租=NT${int(df_out['rate'].sum()):,}"
        )
    return df_out


def save_nationality_backup_csv(hotel_name: str, df_new: pd.DataFrame) -> str:
    """
    將新抽取的國籍月彙總增量合併儲存至 data/pms_backup/{station|theme}_nationality.csv。
    僅覆蓋 df_new 中實際包含的月份，其他月份完整保留。
    """
    h_tag = "station" if hotel_name == "站前館" else "theme"
    csv_path = os.path.join(BACKUP_DIR, f"{h_tag}_nationality.csv")

    if df_new is None or df_new.empty:
        return csv_path

    df_new_clean = df_new[HEADERS].copy()
    df_new_clean["date"] = df_new_clean["date"].apply(_normalize_ym)
    new_months = set(df_new_clean["date"].unique()) - {""}

    if os.path.exists(csv_path):
        try:
            df_old = pd.read_csv(csv_path, dtype={"date": str, "nation": str})
            df_old.columns = [str(c).strip().lower() for c in df_old.columns]
            if set(HEADERS).issubset(set(df_old.columns)):
                df_old = df_old[HEADERS].copy()
                df_old["date"] = df_old["date"].apply(_normalize_ym)
                df_old = df_old[~df_old["date"].isin(new_months)]
                df_final = pd.concat([df_old, df_new_clean], ignore_index=True)
            else:
                df_final = df_new_clean
        except Exception as e:
            logger.warning(f"[{hotel_name}] 讀取既有國籍快照失敗，改以新資料重建: {e}")
            df_final = df_new_clean
    else:
        df_final = df_new_clean

    for col in ("person", "rate", "nights"):
        df_final[col] = pd.to_numeric(df_final[col], errors="coerce").fillna(0).round().astype(int)

    df_final = df_final.sort_values(
        by=["date", "person", "nights", "nation"],
        ascending=[True, False, False, True],
    ).reset_index(drop=True)

    df_final.to_csv(csv_path, index=False, encoding="utf-8-sig")
    months_str = ", ".join(sorted(df_final["date"].unique()))
    logger.info(
        f"[SUCCESS] [{hotel_name}] 國籍本地雲端快照已更新 -> {csv_path} "
        f"(共 {len(df_final)} 筆，涵蓋月份: {months_str})"
    )
    return csv_path


def sync_nationality_to_gsheets(
    hotel_name: str,
    df_new: pd.DataFrame,
    min_protected_ym: str = MIN_AUTO_SYNC_YM,
    max_retries: int = 3,
) -> bool:
    """
    增量回寫指定館別的 Google Sheets `nationality_report` 工作表。
    - 嚴格保留 < min_protected_ym（預設 202610 及以前）與非本次同步月份之既有歷史列。
    - 採用「先擴充列數 -> 從 A1 覆寫 -> 再裁切尾列」之安全寫回模式，避免 clear 後寫入失敗導致清空。
    - 內建重試機制，防禦偶發 SSL 連線中斷。
    """
    if df_new is None or df_new.empty:
        logger.info(f"[{hotel_name}] [nationality_report] 無待寫入新月份資料，略過 Google Sheets 更新。")
        return False

    cfg = HOTEL_SQL_CONFIGS.get(hotel_name)
    if not cfg:
        raise ValueError(f"未知的館別: {hotel_name}")
    conn_key = cfg["gsheet_conn"]

    df_new_clean = df_new[HEADERS].copy()
    df_new_clean["date"] = df_new_clean["date"].apply(_normalize_ym)
    df_new_clean = df_new_clean[df_new_clean["date"] >= min_protected_ym].copy()
    target_months = sorted(set(df_new_clean["date"].unique()) - {""})
    if not target_months:
        logger.warning(f"[{hotel_name}] [nationality_report] 無 >= {min_protected_ym} 之月份可寫入，略過。")
        return False

    for col in ("person", "rate", "nights"):
        df_new_clean[col] = pd.to_numeric(df_new_clean[col], errors="coerce").fillna(0).round().astype(int)
    df_new_clean = df_new_clean.sort_values(
        by=["date", "person", "nights", "nation"],
        ascending=[True, False, False, True],
    ).reset_index(drop=True)

    last_err = None
    for attempt in range(1, max_retries + 1):
        try:
            gc, sec = get_gspread_client()
            sh_url = sec["connections"][conn_key]["spreadsheet"]
            sh = gc.open_by_url(sh_url)
            ws = sh.worksheet("nationality_report")

            existing_rows = ws.get_all_values()
            preserved_rows = []
            if len(existing_rows) > 1:
                curr_ym = ""
                for raw_r in existing_rows[1:]:
                    # 補齊或裁切為 5 欄
                    row5 = (list(raw_r) + ["", "", "", "", ""])[:5]
                    ym_cell = _normalize_ym(row5[0])
                    if ym_cell:
                        curr_ym = ym_cell
                    # 若該列屬於本次同步目標月份（且 >= min_protected_ym），則跳過以新資料取代
                    if curr_ym in target_months:
                        continue
                    preserved_rows.append(row5)

            new_rows = [
                [str(r["date"]), str(r["nation"]), int(r["person"]), int(r["rate"]), int(r["nights"])]
                for _, r in df_new_clean.iterrows()
            ]
            final_rows = [HEADERS] + preserved_rows + new_rows

            target_row_cnt = max(len(final_rows), 2)
            if target_row_cnt > ws.row_count:
                ws.resize(rows=target_row_cnt, cols=5)
            ws.update(values=final_rows, range_name="A1", value_input_option="USER_ENTERED")
            if ws.row_count > target_row_cnt:
                ws.resize(rows=target_row_cnt, cols=5)

            logger.info(
                f"[SUCCESS] [{hotel_name}] [nationality_report] Google Sheets 增量同步成功！"
                f"保留歷史={len(preserved_rows)} 列, 寫入新資料={len(new_rows)} 列 "
                f"(更新月份: {', '.join(target_months)}, 總列數={len(final_rows) - 1})"
            )
            return True
        except Exception as e:
            last_err = e
            logger.warning(
                f"[WARN] [{hotel_name}] [nationality_report] Google Sheets 寫入第 {attempt}/{max_retries} 次失敗: {e}"
            )
            if attempt < max_retries:
                time.sleep(2 * attempt)

    logger.error(f"[FAIL] [{hotel_name}] [nationality_report] Google Sheets 寫入重試均失敗: {last_err}")
    return False


def sync_hotel_nationality(
    hotel_name: str,
    months: list,
    write_gsheets: bool = True,
) -> pd.DataFrame:
    """單館完整流程：PMS 唯讀抽取 -> 本地快照 CSV -> Google Sheets 增量回寫。"""
    dfs = []
    for ym in months:
        try:
            df_m = extract_nationality_month(hotel_name, ym)
            if not df_m.empty:
                dfs.append(df_m)
        except Exception as e:
            logger.error(f"[FAIL] [{hotel_name}] 抽取 {ym} 國籍數據失敗: {e}", exc_info=True)

    if not dfs:
        logger.warning(f"[WARN] [{hotel_name}] 本次指定的月份 ({months}) 均未取得國籍數據。")
        return pd.DataFrame(columns=HEADERS)

    df_all = pd.concat(dfs, ignore_index=True)
    save_nationality_backup_csv(hotel_name, df_all)

    if write_gsheets:
        sync_nationality_to_gsheets(hotel_name, df_all)

    return df_all


def run_nationality_scheduled_sync(
    hotels: list = None,
    months: list = None,
    write_gsheets: bool = True,
) -> dict:
    """
    供 run_daily_sync.py 呼叫的每日排程入口。
    預設同步雙館（「站前館」、「主題館」）之上月與當月國籍統計。
    """
    if hotels is None:
        hotels = ["站前館", "主題館"]
    if not months:
        months = get_default_sync_months()

    logger.info(
        f"========== 開始執行雙館金旭國籍客源全自動同步 (館別: {hotels}, 月份: {months}, 回寫GSheet: {write_gsheets}) =========="
    )
    results = {}
    for h in hotels:
        try:
            df_h = sync_hotel_nationality(h, months=months, write_gsheets=write_gsheets)
            results[h] = {
                "rows": len(df_h),
                "months": sorted(df_h["date"].unique().tolist()) if not df_h.empty else [],
            }
        except Exception as e:
            logger.error(f"[FAIL] [{h}] 國籍客源同步發生未預期異常: {e}", exc_info=True)
            results[h] = {"rows": 0, "months": [], "error": str(e)}

    logger.info("========== 雙館金旭國籍客源全自動同步作業完成 ==========")
    return results


if __name__ == "__main__":
    logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
    parser = argparse.ArgumentParser(description="金旭 PMS 雙館國籍客源唯讀同步引擎")
    parser.add_argument("--hotel", default="all", choices=["站前館", "主題館", "all"], help="指定館別")
    parser.add_argument("--months", nargs="*", default=None, help="指定月份清單 (YYYYMM)，預設為上月與當月")
    parser.add_argument("--no-gsheets", action="store_true", help="僅更新本地快照 CSV，不回寫 Google Sheets")
    args = parser.parse_args()

    target_hotels = ["站前館", "主題館"] if args.hotel == "all" else [args.hotel]
    target_months = [_normalize_ym(m) for m in args.months] if args.months else get_default_sync_months()
    target_months = [m for m in target_months if m]

    run_nationality_scheduled_sync(
        hotels=target_hotels,
        months=target_months,
        write_gsheets=(not args.no_gsheets),
    )
