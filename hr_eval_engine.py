# -*- coding: utf-8 -*-
"""
hr_eval_engine.py
路徒 PLUS 行旅（站前館）電子化績效考核核心引擎
========================================================
職責：
1. 解析總部人資考核表 Excel (.xlsx) 30 頁籤結構（動態擷取個人 14+1 題綱、異質權重、一二層主管與既填分數）。
2. 100% 對齊 Excel ROUND_HALF_UP 逐題四捨五入計分邏輯（消除 Python 銀行家捨入法 4.45 -> 4.4 尾差）。
3. 透過 gspread 實作 Append-Only 原子寫入（eval_submissions_log），根絕多人同時送出覆蓋災難。
4. 壓縮保存原始 .xlsx 模版二進位檔至雲端，支援隨時無損回填黃底儲存格匯出繳回總部人資，並支援總部填回檔差額吸回。
5. 提供核定成績一鍵對齊推送至 bonus_config（連動人事概況「純點數積分制」獎金分配系統）。
"""

import os
import io
import re
import math
import json
import uuid
import zlib
import base64
import datetime
from copy import copy
from decimal import Decimal, ROUND_HALF_UP, InvalidOperation

import openpyxl
import pandas as pd
import streamlit as st

APP_DIR = os.path.dirname(os.path.abspath(__file__))
LOCAL_CACHE_DIR = os.path.join(APP_DIR, "data", "hr_eval_cache")
_ENGINE_V5_TAG = "v5.4"

# Google Sheets 專屬工作表名稱（自動建立，免手動開表）
WS_META = "eval_period_meta"
WS_ROSTER = "eval_roster_tpl"
WS_LOG = "eval_submissions_log"
WS_ARCHIVE = "eval_final_archive"

META_COLS = [
    "period", "period_range", "cutoff_date", "blind_self_first",
    "is_locked", "hq_accounts_json", "updated_at", "xlsx_chunks_start",
]
ROSTER_COLS = [
    "period", "seq", "sheet_name", "emp_id", "name", "dept", "dept_short",
    "title", "eval_role", "hire_date", "l1_manager", "l2_manager",
    "pin_code", "items_schema_json",
]
LOG_COLS = [
    "log_id", "submitted_at", "period", "emp_id", "emp_name",
    "rater_tier", "rater_id", "rater_name", "status",
    "raw_scores_json", "task_subtotal", "att_subtotal", "total_score",
    "feedback_category", "feedback_comment", "gm_rec_category", "gm_rec_reason",
]
ARCHIVE_COLS = [
    "period", "emp_id", "name", "dept_short", "title", "eval_role", "hire_date",
    "l1_manager", "l2_manager", "self_total", "l1_total", "l2_total",
    "final_mgr_avg", "grade", "self_mgr_gap", "l1_feedback_cat", "l1_feedback_text",
    "l2_feedback_cat", "l2_feedback_text", "gm_rec_cat", "gm_rec_reason", "archived_at",
]

FEEDBACK_CATEGORIES = [
    "1.尚未做但應該做",
    "2.員工已經做但應改變方式做",
    "3.員工已經做但應停止",
    "4.員工已經做得很好，並且應該繼續做",
]

GM_REC_CATEGORIES = [
    "",
    "校正薪資",
    "晉升",
    "特殊表現",
]

SCORE_ANCHORS_TEXT = (
    "📌 **評分標準（0.0–10.0 分，最多一位小數）**："
    "`10` 超出標準令人讚賞 ｜ `8.0–9.9` 符合且部分超出 ｜ "
    "`7.0–7.9` 符合標準 ｜ `6.0–6.9` 部分符合 ｜ `≤5.9` 大部分不符合/不足"
)

INTERVIEW_Q1_COMMON = (
    "如果明年我們能先解決站前館一件事，讓你每天上班更順手、客人體驗更好，你會最想先改哪一件？"
)


def get_interview_questions_for_emp(emp: dict, cutoff_date_str: str = "2026-12-31") -> list[dict]:
    """
    依受評同仁之角色職級與到職年資，自動回傳「1＋1 面談前暖身思考題」：
    - Q1：全館共通（一件最想優化的事）
    - Q2：依「館長助理 → 部門主管／副組長 → 到職未滿一年新人 → 一線執行／職代」自動分層匹配
    """
    role = str(emp.get("eval_role") or "").strip()
    hire_str = str(emp.get("hire_date") or "").strip()

    is_new_hire = False
    if hire_str:
        try:
            hd = pd.to_datetime(hire_str, errors="coerce")
            cd = pd.to_datetime(cutoff_date_str or "2026-12-31", errors="coerce")
            if pd.notna(hd) and pd.notna(cd) and (cd - hd).days < 365:
                is_new_hire = True
        except Exception:
            pass

    if "助理" in role:
        q2_tag = "館長助理專屬"
        q2_text = "這半年協助各類專案與數據彙整中，哪一類工作你覺得最有價值、明年想往更深入的方向負責？哪一類繁瑣作業值得簡化或自動化？"
    elif any(k in role for k in ("主管", "副組長")):
        q2_tag = "部門主管／副組長"
        q2_text = "看整個部門明年上半年的運作，你覺得目前團隊最大的隱憂（人員或流程）是什麼？如果要推一項改善，需要館長給你什麼支持？"
    elif role == "館長":
        q2_tag = "館長年度聚焦"
        q2_text = "展望明年上半年，站前館最優先突破的營運瓶頸與團隊培育重心是什麼？"
    elif is_new_hire:
        q2_tag = "到職未滿一年新人"
        q2_text = "加入站前館這幾個月，有沒有哪件事跟你原本想像的最不一樣？目前還有哪個工作環節讓你覺得摸索起來最吃力？"
    else:
        q2_tag = "跨部門協作交接"
        q2_text = "每天跟其他部門（櫃檯／房務／工務／餐飲）交接或互相支援時，哪一個環節最常讓你覺得資訊沒對上、或需要多花時間溝通？"

    return [
        {"key": "q1", "tag": "全館共通話題", "question": INTERVIEW_Q1_COMMON},
        {"key": "q2", "tag": q2_tag, "question": q2_text},
    ]


def encode_interview_answers(q1_ans: str, q2_ans: str) -> str:
    """將面談前思考題作答序列化存於 SELF 日誌的 feedback_comment（絕不寫入人資 Excel）"""
    a1 = str(q1_ans or "").strip()
    a2 = str(q2_ans or "").strip()
    if not a1 and not a2:
        return ""
    return json.dumps({"q1": a1, "q2": a2}, ensure_ascii=False)


def parse_interview_answers(self_tier_data: dict | None) -> dict:
    """解析 SELF 紀錄中的面談思考題作答"""
    raw = str((self_tier_data or {}).get("feedback_comment") or "").strip()
    if not raw:
        return {"q1": "", "q2": ""}
    try:
        obj = json.loads(raw)
        if isinstance(obj, dict):
            return {"q1": str(obj.get("q1", "") or ""), "q2": str(obj.get("q2", "") or "")}
    except Exception:
        pass
    return {"q1": raw, "q2": ""}


FEEDBACK_AUTO_SEP = "\n\n【系統自動彙整－逐題具體事蹟】\n"


def extract_item_notes(raw_scores: dict | None) -> dict:
    """從 raw_scores 字典安全擷取各題具體事蹟／特質說明 (__notes__)"""
    if not isinstance(raw_scores, dict):
        return {}
    notes = raw_scores.get("__notes__")
    return dict(notes) if isinstance(notes, dict) else {}


def extract_sub_scores(raw_scores: dict | None) -> dict:
    """從 raw_scores 字典安全擷取自評 2 小題行為點選紀錄 (__sub__)"""
    if not isinstance(raw_scores, dict):
        return {}
    subs = raw_scores.get("__sub__")
    return dict(subs) if isinstance(subs, dict) else {}


def merge_scores_with_meta(
    score_map: dict,
    item_notes: dict | None = None,
    sub_scores: dict | None = None,
) -> dict:
    """合併 14 題分數與逐題事蹟／2 小題紀錄（不影響任何分數計算與 Excel 匯出）"""
    out = {k: v for k, v in (score_map or {}).items() if not str(k).startswith("__")}
    clean_notes = {k: str(v).strip() for k, v in (item_notes or {}).items() if str(v or "").strip()}
    if clean_notes:
        out["__notes__"] = clean_notes
    if sub_scores:
        out["__sub__"] = sub_scores
    return out


def compile_item_notes_into_summary(items_schema: list, score_map: dict, item_notes: dict) -> str:
    """將逐題填寫之高分亮點 (>=8.0) 與待改善事蹟 (<=6.9) 依題號彙整為結構化條列文字"""
    lines = []
    for it in items_schema:
        k = it["key"]
        note = str((item_notes or {}).get(k) or "").strip()
        if not note:
            continue
        sc = parse_valid_score((score_map or {}).get(k))
        if sc is None:
            tag = "補充"
        elif sc >= 9.0:
            tag = f"標竿特優 {sc:.1f}"
        elif sc >= 8.0:
            tag = f"優良超出 {sc:.1f}"
        elif sc <= 6.9:
            tag = f"待改善 {sc:.1f}"
        else:
            tag = f"備註 {sc:.1f}"
        lines.append(f"•【{tag}】{it['seq']}.{it['title']}：{note}")
    return "\n".join(lines)


def clean_feedback_for_export(full_comment: str | None) -> str:
    """移除舊版『【系統自動彙整－逐題具體事蹟】』標題並整理空白換行，保留完整評語與逐題內容"""
    txt = str(full_comment or "").replace("\r\n", "\n").strip()
    if not txt:
        return ""
    # 移除舊版分隔標題（含前後多餘空行），在總結與條列間保留乾淨換行
    txt = txt.replace(FEEDBACK_AUTO_SEP, "\n\n")
    txt = re.sub(r"(?m)^\s*【系統自動彙整－逐題具體事蹟】\s*\n?", "", txt)
    txt = re.sub(r"\n{3,}", "\n\n", txt)
    return txt.strip()


def combine_manager_feedback(manual_summary: str, auto_notes_text: str) -> str:
    """合併主管總結評語與逐題具體事蹟（不顯示系統自動彙整標題），寫入資料庫並無損回填人資 Excel"""
    m = str(manual_summary or "").strip()
    a = str(auto_notes_text or "").strip()
    if m and a:
        return f"{m}\n\n{a}"
    return a or m


def split_manager_feedback(full_comment: str) -> tuple[str, str]:
    """還原主管手動總結文字與逐題事蹟區段（相容新舊格式），避免草稿重載或修改時重複堆疊"""
    txt = str(full_comment or "").replace("\r\n", "\n").strip()
    if not txt:
        return "", ""
    if FEEDBACK_AUTO_SEP in txt:
        parts = txt.split(FEEDBACK_AUTO_SEP, 1)
        return parts[0].strip(), parts[1].strip()
    prefix = "【系統自動彙整－逐題具體事蹟】\n"
    if txt.startswith(prefix):
        return "", txt[len(prefix):].strip()
    if txt.startswith("•【"):
        return "", txt
    m_auto = re.search(r"\n{1,2}(•【(?:標竿特優|優良超出|待改善|備註|補充)[^\n]*)", txt)
    if m_auto:
        return txt[:m_auto.start()].strip(), txt[m_auto.start():].strip()
    return txt, ""


def _short_kpi_label(title: str, max_len: int = 14) -> str:
    """精簡過長指標名稱，讓自動生成的評語句自然順口"""
    t = str(title or "").strip()
    if len(t) <= max_len:
        return t
    for sep in ("/", "／", "、", "與", "及"):
        if sep in t:
            head = t.split(sep, 1)[0].strip()
            if 3 <= len(head) <= max_len:
                return head
    return t[:max_len]


def infer_feedback_category_from_text(
    summary_text: str | None,
    fallback_category: str | None = None,
) -> tuple[str, str]:
    """
    根據「整體總結補充」實際文字內容，自動判定最貼合官方 4 選 1 的反饋類別與精簡判讀理由。
    若補充說明為空白，則回退至依當下分數計算之 fallback_category。
    """
    cat_1 = FEEDBACK_CATEGORIES[0]  # 1.尚未做但應該做
    cat_2 = FEEDBACK_CATEGORIES[1]  # 2.員工已經做但應改變方式做
    cat_3 = FEEDBACK_CATEGORIES[2]  # 3.員工已經做但應停止
    cat_4 = FEEDBACK_CATEGORIES[3]  # 4.員工已經做得很好，並且應該繼續做

    fb_default = fallback_category if fallback_category in FEEDBACK_CATEGORIES else cat_4
    txt = clean_feedback_for_export(summary_text)
    if not txt:
        return fb_default, "依當下考核分數與強弱項自動對應"

    # 規則 1：明確「應停止／杜絕／反覆違規」訊號 → 3.員工已經做但應停止
    stop_kw = (
        "應停止", "立即停止", "停止被動", "停止", "嚴禁", "杜絕",
        "不可再", "勿再", "禁止", "反覆出現", "重複出錯", "不當行為",
    )
    hit_stop = [k for k in stop_kw if k in txt]
    if hit_stop:
        return cat_3, f"補充說明含停損／改除紅線關鍵詞（{hit_stop[0]}）"

    # 規則 2：量化各類語意訊號
    not_done_kw = (
        "尚未", "無學習動機", "未做到", "缺乏", "缺少", "應開始", "尚未具備",
        "待建立", "待培養", "未達標", "主動性不足", "積極性不足", "明顯補強空間",
        "應主動", "尚未建立", "補齊", "延伸至",
    )
    change_kw = (
        "改變方式", "調整", "改善", "改進", "優化", "校準", "惟", "不穩定",
        "待強化", "待提升", "待加強", "待優化", "仍有", "尚待", "需正視",
        "細膩度", "嚴謹度", "突破現狀", "避免僅停留", "落差較明顯", "不夠",
        "稍嫌", "偏被動", "應更", "但",
    )
    great_kw = (
        "做得很好", "繼續保持", "持續保持", "值得肯定", "表現突出", "穩定可靠",
        "表現佳", "態度佳", "配合度佳", "主力", "骨幹", "主導者", "定海神針",
        "正向肯定", "可栽培", "放心交付", "核心幹部", "高水準", "稱職表現",
        "穩定品質", "可靠", "優秀", "良好學習吸收度", "以身作則",
    )

    hit_1 = [k for k in not_done_kw if k in txt]
    hit_2 = [k for k in change_kw if k in txt]
    hit_4 = [k for k in great_kw if k in txt]

    # 強烈的「尚未做／未做到／缺動機」優先判為 1
    strong_1 = [k for k in ("尚未", "無學習動機", "未做到", "明顯補強空間", "主動性不足", "積極性不足", "延伸至", "待建立", "待培養") if k in txt]
    if strong_1 and not any(k in txt for k in ("校準", "改變方式", "調整作業", "不穩定", "細膩度", "嚴謹度")):
        return cat_1, f"補充說明聚焦待建立或尚欠缺之能力項目（{strong_1[0]}）"

    # 同時含正向肯定＋轉折／改善／校準詞 → 2.員工已經做但應改變方式做
    if hit_2:
        # 例外：純正向鼓勵且僅出現輕微「但/調整」以外的強肯定句（例如「繼續保持」）仍需檢視
        hard_2 = [k for k in ("校準", "改善", "改進", "優化", "調整", "不穩定", "待強化", "待提升", "待加強", "待優化", "仍有", "尚待", "需正視", "細膩度", "嚴謹度", "突破現狀", "避免僅停留", "落差較明顯", "稍嫌", "偏被動", "惟") if k in txt]
        if hard_2:
            return cat_2, f"補充說明包含調整方向或校準精進重點（{hard_2[0]}）"

    if hit_1 and not hit_4:
        return cat_1, f"補充說明聚焦應補強但尚未落實之項目（{hit_1[0]}）"

    if hit_4:
        return cat_4, f"補充說明以肯定穩定表現與持續發揚為主（{hit_4[0]}）"

    if hit_2:
        return cat_2, f"補充說明具調整精進方向（{hit_2[0]}）"

    return fb_default, "依當下考核分數與強弱項自動對應"


def generate_gm_feedback_suggestions(
    emp: dict,
    live_scores: dict | None,
    rater_tier: str = "L2",
    l1_data: dict | None = None,
    self_data: dict | None = None,
    cutoff_date_str: str = "2026-12-31",
) -> dict:
    """
    依單一同仁當下實際考核分數、強弱項指標、年資職級、一層主管分數/評語與自評落差，
    動態生成：
      - recommended_category：最貼合實況的官方 4 選 1 反饋類別
      - diagnostic_summary：1 行精簡實績診斷（強項／留意項／校準狀態）
      - options：至少 3 則不同管理視角的客製化總結補充（每則含 tag / category / summary）
    完全基於當下真實考核數據動態組裝，無假資料。
    """
    cat_1 = FEEDBACK_CATEGORIES[0]  # 1.尚未做但應該做
    cat_2 = FEEDBACK_CATEGORIES[1]  # 2.員工已經做但應改變方式做
    cat_3 = FEEDBACK_CATEGORIES[2]  # 3.員工已經做但應停止
    cat_4 = FEEDBACK_CATEGORIES[3]  # 4.員工已經做得很好，並且應該繼續做

    items_schema = emp.get("items_schema") or []
    role = str(emp.get("eval_role") or emp.get("title") or "同仁").strip()
    dept = str(emp.get("dept_short") or emp.get("dept") or "").strip()
    l1_d = l1_data or {}
    self_d = self_data or {}

    live_clean = {k: parse_valid_score(v) for k, v in (live_scores or {}).items() if not str(k).startswith("__")}
    live_clean = {k: v for k, v in live_clean.items() if v is not None}
    l1_raw = l1_d.get("raw_scores") or {}
    l1_clean = {k: parse_valid_score(v) for k, v in l1_raw.items() if not str(k).startswith("__")}
    l1_clean = {k: v for k, v in l1_clean.items() if v is not None}

    # 若館長尚未填分數但有一層分數，先以一層分數產生參考建議；一旦館長開始填分即即時切換為館長實績
    src_scores = live_clean if live_clean else l1_clean
    using_l1_preview = (not live_clean) and bool(l1_clean)

    live_calc = calculate_tier_scores(items_schema, live_clean, allow_bonus=True) if live_clean else {}
    live_tot = live_calc.get("total_score")
    l1_tot = l1_d.get("total_score")
    if l1_tot is None and l1_clean:
        l1_tot = calculate_tier_scores(items_schema, l1_clean, allow_bonus=True).get("total_score")

    if rater_tier == "L2" and l1_tot is not None and live_tot is not None:
        official_score = excel_round((float(l1_tot) + float(live_tot)) / 2.0, 1)
    elif live_tot is not None:
        official_score = float(live_tot)
    elif l1_tot is not None:
        official_score = float(l1_tot)
    else:
        official_score = None

    # 計算任務與態度加權均分 (0-10) 並排序強弱項指標
    task_items, att_items = [], []
    t_num, t_den, a_num, a_den = 0.0, 0.0, 0.0, 0.0
    for it in items_schema:
        if it.get("section") == "bonus":
            continue
        k = it["key"]
        sv = src_scores.get(k)
        if sv is None:
            continue
        w = float(it.get("weight") or 0.05)
        rec = {
            "key": k,
            "title": str(it.get("title") or "").strip(),
            "short": _short_kpi_label(it.get("title") or ""),
            "score": float(sv),
            "section": it.get("section"),
        }
        if it.get("section") == "task":
            task_items.append(rec)
            t_num += sv * w
            t_den += w
        elif it.get("section") == "attitude":
            att_items.append(rec)
            a_num += sv * w
            a_den += w

    all_scored = task_items + att_items
    task_avg = excel_round(t_num / t_den, 1) if t_den > 0 else None
    att_avg = excel_round(a_num / a_den, 1) if a_den > 0 else None

    # 強項（優先 >=8.0，其次取最高分不與弱項重疊）
    sorted_desc = sorted(all_scored, key=lambda x: (-x["score"], 0 if x["section"] == "task" else 1))
    strong_ge8 = [x for x in sorted_desc if x["score"] >= 8.0]
    top_items = strong_ge8[:2] if strong_ge8 else [x for x in sorted_desc if x["score"] >= 7.5][:2]
    if not top_items and sorted_desc:
        top_items = [sorted_desc[0]]
    top_keys = {x["key"] for x in top_items}

    # 弱項（優先 <=6.9，其次取明顯低於最高分的 <7.5 項目）
    sorted_asc = sorted(all_scored, key=lambda x: (x["score"], 0 if x["section"] == "task" else 1))
    weak_le69 = [x for x in sorted_asc if x["score"] <= 6.9 and x["key"] not in top_keys]
    red_le60 = [x for x in sorted_asc if x["score"] <= 6.0]
    watch_items = weak_le69[:2] if weak_le69 else [
        x for x in sorted_asc if x["score"] <= 7.0 and x["key"] not in top_keys and (not top_items or top_items[0]["score"] - x["score"] >= 0.5)
    ][:2]

    top_str = "、".join(f"「{x['short']}」" for x in top_items) if top_items else f"{dept}核心業務"
    weak_str = "、".join(f"「{x['short']}」" for x in watch_items) if watch_items else ""

    # 角色、年資與一二層落差判斷
    is_leader = any(k in role for k in ("主管", "副組長", "職代", "領班", "領台"))
    is_assistant = "助理" in role
    hd = pd.to_datetime(emp.get("hire_date", ""), errors="coerce")
    cd = pd.to_datetime(cutoff_date_str or "2026-12-31", errors="coerce")
    tenure_yrs = round(max(0.0, (cd - hd).days / 365.25), 1) if (pd.notna(hd) and pd.notna(cd)) else 1.5
    is_new = tenure_yrs < 1.0
    is_senior = tenure_yrs >= 3.0

    l1_l2_gap = (float(l1_tot) - float(live_tot)) if (rater_tier == "L2" and l1_tot is not None and live_tot is not None) else 0.0
    is_cal_down = l1_l2_gap >= 4.0
    is_cal_up = l1_l2_gap <= -3.0
    l1_mgr_name = str(emp.get("l1_manager") or "一層主管").strip()

    # 判定優先推薦的官方 4 選 1 反饋類別
    score_ref = official_score if official_score is not None else 75.0
    if (live_tot is not None and live_tot < 70.0) or len(red_le60) >= 2:
        rec_cat = cat_2 if not red_le60 else cat_1
    elif len(weak_le69) >= 2 or is_cal_down:
        rec_cat = cat_2
    elif len(weak_le69) == 1:
        rec_cat = cat_1 if (is_new or weak_le69[0]["score"] <= 6.0) else cat_2
    elif score_ref >= 76.0 and not weak_le69:
        rec_cat = cat_4
    elif score_ref >= 73.0 and (att_avg is None or att_avg >= 7.5):
        rec_cat = cat_4
    else:
        rec_cat = cat_2

    # 組合 1 行精簡實績診斷
    diag_parts = []
    if using_l1_preview:
        diag_parts.append("依一層評分預覽")
    if top_items:
        diag_parts.append("強項：" + "、".join(f"{x['short']}({x['score']:.1f})" for x in top_items))
    if watch_items:
        diag_parts.append("待強化：" + "、".join(f"{x['short']}({x['score']:.1f})" for x in watch_items))
    if is_cal_down:
        diag_parts.append(f"一層/館長落差 {l1_l2_gap:.1f} 分（校準下修）")
    elif is_cal_up:
        diag_parts.append(f"館長較一層加碼 {abs(l1_l2_gap):.1f} 分")
    elif official_score is not None:
        diag_parts.append(f"核定落點 {official_score:.1f} 分")
    diagnostic_summary = " ｜ ".join(diag_parts) if diag_parts else f"依{dept}{role}職務基準提供建議"

    # =========================================================================
    # 生成 3 則不同管理視角的客製化總結補充（每則附對應官方反饋類別）
    # =========================================================================
    options = []

    # --- 選項 1：肯定優勢＋進階期許版 ---
    if score_ref >= 80.0 and not weak_le69:
        s1_cat = cat_4
        if is_leader:
            s1_txt = (
                f"本期於{top_str}表現突出，能穩定帶領{dept}團隊運作並妥善處理現場異常，"
                f"已具備核心幹部格局；期許下期持續擴大跨組協作影響力並強化部屬培育。"
            )
        else:
            s1_txt = (
                f"本期在{top_str}維持高水準輸出，作業精準度與現場配合度皆值得肯定，"
                f"是{dept}團隊可信賴的主力；期許下期進一步主動補位並協助經驗傳承。"
            )
    elif score_ref >= 74.0 and not weak_le69:
        s1_cat = cat_4
        if is_leader:
            s1_txt = (
                f"擔任{role}期間於{top_str}展現穩定掌控力，日常運作與團隊協調皆能按計畫推進；"
                f"期許下期在主動預防問題與跨部門溝通上更進一步，拉開幹部辨識度。"
            )
        elif is_assistant:
            s1_txt = (
                f"本期於{top_str}能按時穩健推進並配合館內各項行政與專案需求；"
                f"期許下期在異常預警與流程簡化上多提出主動提案，提升專案支援價值。"
            )
        else:
            s1_txt = (
                f"本期於{top_str}維持穩健稱職表現，日常 SOP 執行與交辦配合度佳；"
                f"期許下期持續保持穩定度，並在跨班交接與主動補位上累積更多亮點。"
            )
    else:
        s1_cat = cat_2 if top_items else cat_1
        if strong_ge8:
            s1_txt = (
                f"本期於{top_str}展現亮眼專業度，惟整體穩定度與各項均衡性尚未達最佳水準；"
                f"期許下期在保有核心優勢之餘同步補齊短板，讓強項價值更完整發揮。"
            )
        else:
            s1_txt = (
                f"本期在{top_str}仍展現基本執行力與配合基礎，惟整體穩定度尚未達最佳水準；"
                f"期許下期先穩固日常核心流程，逐步提升自我要求與現場回應效率。"
            )
    options.append({
        "id": 1,
        "tag": "肯定亮點＋進階期許",
        "category": s1_cat,
        "summary": s1_txt,
    })

    # --- 選項 2：務實平衡＋具體精進版（直指最低分或待突破指標） ---
    if weak_le69:
        s2_cat = cat_1 if (len(red_le60) >= 1 or is_new) else cat_2
        if len(red_le60) >= 1 and (live_tot is not None and live_tot < 70.0):
            s2_txt = (
                f"雖於{top_str}維持基本表現，但本期在{weak_str}落差較明顯，已影響整體職務成效；"
                f"下期須立即調整作業方式並配合主管逐項追蹤檢核，確保達標。"
            )
        else:
            s2_txt = (
                f"日常在{top_str}具一定穩定基礎，惟本期於{weak_str}仍有明顯補強空間；"
                f"建議下期針對該項目優化執行細節並提高主動回報頻率，讓整體表現更均衡。"
            )
    elif watch_items:
        s2_cat = cat_2
        s2_txt = (
            f"整體作業符合{role}稱職標準，其中{top_str}表現較佳；"
            f"若下期能在{weak_str}提升細膩度與前瞻判斷力，將更有條件往高標邁進。"
        )
    else:
        # 全項平均無明顯短板，依任務 vs 態度細微差異給務實建議
        if task_avg is not None and att_avg is not None and task_avg - att_avg >= 0.4:
            s2_cat = cat_2
            s2_txt = (
                f"專業執行力穩健，於{top_str}皆能確實完成；"
                f"期許下期在跨部門溝通語氣、團隊互動與彈性補位上多一分主動，讓專業更具帶動力。"
            )
        elif task_avg is not None and att_avg is not None and att_avg - task_avg >= 0.4:
            s2_cat = cat_1
            s2_txt = (
                f"工作態度與團隊配合度值得肯定，現場互動融洽；"
                f"期許下期將正向態度延伸至專業深化與異常獨立排解，拉高業務產出深度。"
            )
        else:
            s2_cat = cat_2
            s2_txt = (
                f"本期各指標表現平穩、無重大疏失，具備穩定站穩崗位的能力；"
                f"期許下期跳脫例行完成思維，挑選 1 至 2 項核心指標主動做出流程優化。"
            )
    options.append({
        "id": 2,
        "tag": "務實診斷＋關鍵補強",
        "category": s2_cat,
        "summary": s2_txt,
    })

    # --- 選項 3：全館校準／團隊定位視角版 ---
    if is_cal_down:
        s3_cat = cat_2
        focus_gap = weak_str if weak_str else "主動承擔與整體突破度"
        s3_txt = (
            f"肯定{l1_mgr_name}對其{top_str}之日常觀察，惟從全館跨部門一致性標準審視，"
            f"該員於{focus_gap}仍屬正常稱職或待強化區間，本期依全館基準校準評核，期許下期主動突破現狀。"
        )
    elif is_cal_up:
        s3_cat = cat_4
        s3_txt = (
            f"除部門日常表現外，從全館營運視角觀察其於{top_str}之實際貢獻與配合彈性具加分價值，"
            f"予以正向肯定；期許下期持續擴大正面示範效應。"
        )
    elif is_new:
        s3_cat = cat_4 if (score_ref >= 75.0 and not weak_le69) else cat_1
        s3_txt = (
            f"到職未滿一年已逐步融入{dept}節奏，於{top_str}展現良好學習吸收度；"
            f"期許下期加速熟練跨組作業銜接，早日成長為可獨立作業的穩定戰力。"
        )
    elif is_leader or is_senior:
        s3_cat = cat_4 if (score_ref >= 75.0 and not weak_le69) else cat_2
        if s3_cat == cat_2:
            gap_focus = weak_str if weak_str else "主動提案與跨組推進深度"
            s3_txt = (
                f"身為{dept}資深夥伴，對{top_str}具熟練經驗；惟以站前館對資深同仁之期待衡量，"
                f"於{gap_focus}仍須更積極突破與以身作則，避免僅停留在既有例行節奏。"
            )
        else:
            s3_txt = (
                f"身為{dept}重要中堅人力，於{top_str}長期維持穩定品質，對團隊運作具定海神針效果；"
                f"期許下期多分享實務經驗並協助跨部門銜接，持續提升團隊整體戰力。"
            )
    else:
        s3_cat = cat_3 if (len(red_le60) >= 2) else (cat_4 if (score_ref >= 76.0 and not weak_le69) else cat_1)
        if s3_cat == cat_3:
            s3_txt = (
                f"本期於{weak_str}反覆出現需提醒或影響現場效率之情形，須立即停止被動應付習慣，"
                f"確實依 SOP 改善並配合主管階段性檢核。"
            )
        elif s3_cat == cat_4:
            s3_txt = (
                f"在{dept}團隊中配合度穩定、於{top_str}輸出可靠，有助維持現場服務一致性；"
                f"建議持續保持良好工作節奏，並逐步培養第二專長以擴大支援彈性。"
            )
        else:
            s3_txt = (
                f"目前能完成基礎例行任務，但在主動發現問題與跨班／跨組補位上仍較被動；"
                f"期許下期多主動承擔現場協調事務，提升在{dept}團隊中的不可替代性。"
            )

    options.append({
        "id": 3,
        "tag": "全館校準說明" if is_cal_down else ("全館正向肯定" if is_cal_up else "全館視角＋團隊定位"),
        "category": s3_cat,
        "summary": s3_txt,
    })

    return {
        "recommended_category": rec_cat,
        "diagnostic_summary": diagnostic_summary,
        "options": options,
    }


NINE_BOX_MATRIX = {
    ("高", "高"): ("🏆 全能領袖型", "接班儲備、帶新人導師、跨組專案負責人"),
    ("高", "中"): ("⚡ 專業王牌型", "高難度客訴／SOP 技術主力（引導多主動跨組補位）"),
    ("高", "低"): ("🔥 孤狼刺頭型", "專業強但傷團隊氣氛；須明確畫配合紅線、勿賦予帶人權"),
    ("中", "高"): ("🤝 文化黏著劑", "穩住班別氣氛、跨組救火機動支援、新人好夥伴"),
    ("中", "中"): ("🧱 穩健基石型", "標準作業中堅主力，可從單項亮點給予階段任務"),
    ("中", "低"): ("🌫️ 倦怠游離型", "能力尚可但配合度下滑；優先排查過勞、心結或離職徵兆"),
    ("低", "高"): ("🌱 潛力待育型", "態度滿分、學習意願高；排師徒制與 SOP 拆解成長最快"),
    ("低", "中"): ("🔧 技能補強型", "執行力與細節不足；拆小任務、每日檢核補齊基本功"),
    ("低", "低"): ("🚨 紅線觀察型", "任務與態度雙重不足；立書面改善計畫（PIP）設定觀察期"),
}


def _score_band_10(val_10: float | None) -> str:
    """依館長核定切線：>=8.0 高、7.0-7.9 中、<=6.9 低"""
    if val_10 is None:
        return ""
    if val_10 >= 8.0:
        return "高"
    if val_10 >= 7.0:
        return "中"
    return "低"


def analyze_employee_talent_profile(emp: dict, compiled_emp_state: dict) -> dict:
    """
    針對單一同仁進行多維度人才調性剖析：
    - 9 宮格調性（任務 0-10 × 態度 0-10，切線 8.0 / 7.0）與團隊運用建議
    - Top 2 最強可運用優勢指標 & 優先補強 1 項弱點指標
    - 自我覺察調性（認知精準 / 樂觀高估 / 低調內斂）
    - 一二層主管分歧警示（|L1 - L2| >= 5.0）
    """
    items_schema = emp.get("items_schema", [])
    s_d = compiled_emp_state.get("SELF") or {}
    l1_d = compiled_emp_state.get("L1") or {}
    l2_d = compiled_emp_state.get("L2") or {}

    l1_raw = l1_d.get("raw_scores") or {}
    l2_raw = l2_d.get("raw_scores") or {}
    s_raw = s_d.get("raw_scores") or {}

    # 計算各題主管平均原始分 (0-10) 與任務／態度加權平均 (0-10，不含加分項避免扭曲調性)
    task_num, task_den = 0.0, 0.0
    att_num, att_den = 0.0, 0.0
    scored_items = []

    for it in items_schema:
        if it["section"] == "bonus":
            continue
        k = it["key"]
        v1 = parse_valid_score(l1_raw.get(k))
        v2 = parse_valid_score(l2_raw.get(k))
        m_vals = [x for x in (v1, v2) if x is not None]
        if not m_vals:
            continue
        m_avg = excel_round(sum(m_vals) / len(m_vals), 1)
        w = float(it["weight"])
        if it["section"] == "task":
            task_num += m_avg * w
            task_den += w
        elif it["section"] == "attitude":
            att_num += m_avg * w
            att_den += w
        sv = parse_valid_score(s_raw.get(k))
        scored_items.append({
            "key": k,
            "seq": it["seq"],
            "title": it["title"],
            "section": it["section"],
            "mgr_avg": m_avg,
            "self_val": sv,
            "gap": excel_round(sv - m_avg, 1) if sv is not None else None,
        })

    task_avg_10 = excel_round(task_num / task_den, 1) if task_den > 0 else None
    att_avg_10 = excel_round(att_num / att_den, 1) if att_den > 0 else None
    t_band = _score_band_10(task_avg_10)
    a_band = _score_band_10(att_avg_10)

    if t_band and a_band:
        archetype, team_usage = NINE_BOX_MATRIX[(t_band, a_band)]
    else:
        archetype, team_usage = "⚪ 待主管評核", "尚無主管評分可供調性判讀"

    top2_str = ""
    weak1_str = ""
    if scored_items:
        by_high = sorted(scored_items, key=lambda x: x["mgr_avg"], reverse=True)
        top2 = by_high[:2]
        top2_str = "、".join(f"{x['title']}({x['mgr_avg']:.1f})" for x in top2)
        by_low = sorted(scored_items, key=lambda x: x["mgr_avg"])
        weak1_str = f"{by_low[0]['title']}({by_low[0]['mgr_avg']:.1f})"

    # 自我覺察標籤
    s_tot = s_d.get("total_score")
    l1_tot = l1_d.get("total_score")
    l2_tot = l2_d.get("total_score")
    fin = compute_final_manager_summary(l1_tot, l2_tot, emp.get("l2_manager", ""))
    mgr_avg = fin["mgr_avg"]

    if s_tot is not None and mgr_avg is not None:
        g_diff = excel_round(s_tot - mgr_avg, 1)
        if g_diff >= 3.0:
            awareness = f"🎈 樂觀高估 ({g_diff:+.1f})"
        elif g_diff <= -3.0:
            awareness = f"💎 低調內斂 ({g_diff:+.1f})"
        else:
            awareness = f"🎯 認知精準 ({g_diff:+.1f})"
    else:
        awareness = "—"

    # 一二層主管分歧警示 (|L1 - L2| >= 5.0)
    mgr_div_val = None
    mgr_div_flag = ""
    if l1_tot is not None and l2_tot is not None:
        mgr_div_val = excel_round(l1_tot - l2_tot, 1)
        if abs(mgr_div_val) >= 5.0:
            tend = "一層偏鬆" if mgr_div_val > 0 else "一層偏嚴"
            mgr_div_flag = f"⚠️ 雙主管分歧 {mgr_div_val:+.1f}（{tend}，建議先與{emp.get('l1_manager', '主管')}對焦）"

    return {
        "task_avg_10": task_avg_10,
        "att_avg_10": att_avg_10,
        "nine_box_label": archetype,
        "team_usage": team_usage,
        "top2_strengths": top2_str,
        "weak1_area": weak1_str,
        "awareness_tag": awareness,
        "mgr_div_val": mgr_div_val,
        "mgr_div_flag": mgr_div_flag,
        "scored_items": scored_items,
    }


EMPLOYEE_ROSTER_COLS = [
    "employee_id", "name", "dept", "position", "salary", "start_date",
    "official_title", "l1_manager", "l2_manager", "employment_type",
]


def save_employees_dataframe(df_emp: pd.DataFrame) -> tuple[bool, str]:
    """將人事概況升級版員工名冊（含職稱、直屬主管與正職/PT/留停狀態）安全寫回 employees 工作表"""
    try:
        sh = _get_station_gspread_spreadsheet()
        ws = _ensure_worksheet(sh, "employees", EMPLOYEE_ROSTER_COLS, rows=120)
        out_df = df_emp.copy()
        for c in EMPLOYEE_ROSTER_COLS:
            if c not in out_df.columns:
                out_df[c] = ""
        out_df["employee_id"] = out_df["employee_id"].apply(clean_emp_id)
        out_df = out_df[out_df["employee_id"] != ""].copy()
        out_df = out_df[EMPLOYEE_ROSTER_COLS].fillna("")
        payload = [EMPLOYEE_ROSTER_COLS] + out_df.astype(str).values.tolist()
        ws.clear()
        ws.update(values=payload, range_name="A1", value_input_option="RAW")
        return True, f"已成功更新 {len(out_df)} 筆員工資料至雲端名冊！"
    except Exception as e:
        return False, f"儲存員工名冊失敗：{e}"


# ==============================================================================
# 1. 精準數學與計分核心（100% 對齊 Excel ROUND 四捨五入）
# ==============================================================================
def excel_round(val, digits: int = 1) -> float:
    """使用標準四捨五入 (ROUND_HALF_UP)，確保如 8.9*0.05*10 = 4.45 -> 4.5 與 Excel 完全一致"""
    if val is None or val == "":
        return 0.0
    try:
        d = Decimal(str(val))
        q = Decimal("1") if digits == 0 else Decimal("0." + "0" * (digits - 1) + "1")
        return float(d.quantize(q, rounding=ROUND_HALF_UP))
    except (InvalidOperation, ValueError, TypeError):
        return 0.0


def clean_emp_id(raw) -> str:
    if raw is None:
        return ""
    s = str(raw).strip()
    s = re.sub(r"\.0$", "", s)
    return "" if s.lower() == "nan" else s


def normalize_dept_short(raw_dept: str) -> str:
    s = str(raw_dept or "").strip()
    if "工務" in s:
        return "工務"
    if "房務" in s or "公清" in s:
        return "房務"
    if "餐飲" in s or "Peak" in s or "食堂" in s:
        return "餐飲"
    if "櫃檯" in s or "櫃台" in s or "客務" in s:
        return "櫃檯"
    if "站前" in s or "館長" in s:
        return "館長室"
    return s or "未分類"


def compute_grade(score: float | None) -> str:
    if score is None:
        return "未評定"
    if score >= 90.0:
        return "優等"
    if score >= 80.0:
        return "甲等"
    if score >= 70.0:
        return "乙等"
    return "丙等"


def parse_valid_score(val) -> float | None:
    """驗證單題分數是否介於 0~10（至多一位小數），空白回傳 None"""
    if val is None or str(val).strip() == "":
        return None
    try:
        f = float(val)
        if f < 0.0 or f > 10.0:
            return None
        return excel_round(f, 1)
    except (ValueError, TypeError):
        return None


def calculate_tier_scores(items_schema: list, raw_scores: dict, allow_bonus: bool = True) -> dict:
    """
    依個人題庫權重計算單一層級（SELF / L1 / L2）之：
    - task_subtotal: 主要工作任務小計（含選填加分項）
    - att_subtotal: 核心態度指標小計
    - total_score: 合計總分
    - req_filled / req_total: 必填題完成數（標準為 14 題）
    - item_weighted: 各題換算後得分字典
    """
    task_sum = Decimal("0.0")
    att_sum = Decimal("0.0")
    task_filled = 0
    att_filled = 0
    req_filled = 0
    req_total = 0
    missing_titles = []
    item_weighted = {}

    for it in items_schema:
        k = it["key"]
        sec = it["section"]
        w = Decimal(str(it["weight"]))
        is_opt = bool(it.get("optional", False))
        s_val = parse_valid_score(raw_scores.get(k))

        if not is_opt:
            req_total += 1
            if s_val is not None:
                req_filled += 1
            else:
                missing_titles.append(f"第{it['seq']}題「{it['title']}」")

        if sec == "bonus" and not allow_bonus:
            item_weighted[k] = None
            continue

        if s_val is not None:
            pts = (Decimal(str(s_val)) * w * Decimal("10")).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)
            item_weighted[k] = float(pts)
            if sec in ("task", "bonus"):
                task_sum += pts
                task_filled += 1
            elif sec == "attitude":
                att_sum += pts
                att_filled += 1
        else:
            item_weighted[k] = None

    has_any = (task_filled + att_filled) > 0
    total = float(task_sum + att_sum) if has_any else None
    return {
        "task_subtotal": float(task_sum) if task_filled > 0 else None,
        "att_subtotal": float(att_sum) if att_filled > 0 else None,
        "total_score": excel_round(total, 1) if total is not None else None,
        "req_filled": req_filled,
        "req_total": req_total,
        "is_complete": (req_filled == req_total and req_total > 0),
        "missing_titles": missing_titles,
        "item_weighted": item_weighted,
    }


def compute_final_manager_summary(l1_total: float | None, l2_total: float | None, l2_manager: str = "") -> dict:
    """
    對齊 Excel L26 公式：=IF(COUNT(M25:N25)=0,"",ROUND(AVERAGE(M25:N25),1))
    同時標記是否為「雙層皆完評之正式核定分 (is_final)」。
    """
    l2_required = bool(str(l2_manager).strip() and str(l2_manager).strip() != "-")
    valid_mgr = [x for x in (l1_total, l2_total) if x is not None]
    if not valid_mgr:
        return {"mgr_avg": None, "grade": "未評定", "is_final": False}

    avg_val = excel_round(sum(valid_mgr) / len(valid_mgr), 1)
    is_final = (l1_total is not None) and ((l2_total is not None) or (not l2_required))
    return {
        "mgr_avg": avg_val,
        "grade": compute_grade(avg_val),
        "is_final": is_final,
    }


def get_cliff_edge_warning(score: float | None) -> str:
    """偵測是否落於等第懸崖邊緣（69.5-69.9 / 79.5-79.9 / 89.5-89.9），避免因 0.1 分尾差意外掉等第"""
    if score is None:
        return ""
    s = float(score)
    if 89.5 <= s < 90.0:
        return f"距優等(90.0)僅差 {90.0 - s:.1f} 分"
    if 79.5 <= s < 80.0:
        return f"距甲等(80.0)僅差 {80.0 - s:.1f} 分"
    if 69.5 <= s < 70.0:
        return f"距乙等(70.0)僅差 {70.0 - s:.1f} 分"
    return ""


def estimate_bonus_points_for_emp(
    emp: dict,
    official_score: float | None,
    cutoff_date_str: str = "2026-12-31",
) -> dict:
    """
    對齊 app.py『獎金發放與試算系統（模型 B：純點數積分制）』真實公式：
      個人總點數 = (職位點數 A + 年資點數 B) × (現場正式核定分數 / 100)
    供館長於評分與反推落點當下即時預估獎金點數影響。
    """
    name = str(emp.get("name") or "").strip()
    role_txt = f"{emp.get('eval_role', '')} {emp.get('title', '')}".strip()

    eval_role_clean = str(emp.get("eval_role") or "").strip()
    if name == "余冠傑" or eval_role_clean == "館長":
        return {"eligible": False, "reason": "管理職不列入基層獎金池", "pos_pts": 0.0, "tenure_pts": 0.0, "total_pts": None}

    # 職位基準點數 (A)：完全對齊 app.py 規則
    if any(k in role_txt for k in ("房務主管", "組長", "大廳經理")) and "副組長" not in role_txt:
        pos_pts = 18.0
    elif "副組長" in role_txt or "副房務長" in role_txt:
        pos_pts = 15.0
    elif any(k in role_txt for k in ("職代", "領班", "領台", "內場", "工務")) and "房務員" not in str(emp.get("eval_role") or "") and "專員" not in str(emp.get("eval_role") or ""):
        pos_pts = 13.0
    else:
        pos_pts = 10.0

    # 年資點數 (B)：精確至小數兩位，最高上限 10 點；未滿 180 天不具資格
    hd = pd.to_datetime(emp.get("hire_date", ""), errors="coerce")
    cd = pd.to_datetime(cutoff_date_str or "2026-12-31", errors="coerce")
    if pd.notna(hd) and pd.notna(cd):
        t_days = int((cd - hd).days)
        if t_days < 180:
            return {"eligible": False, "reason": f"年資 {t_days} 天未滿 180 天", "pos_pts": pos_pts, "tenure_pts": 0.0, "total_pts": None}
        tenure_pts = round(min(10.0, max(0.0, t_days / 365.25)), 2)
    else:
        tenure_pts = 1.0

    base_pts = round(pos_pts + tenure_pts, 2)
    tot_pts = round(base_pts * (float(official_score) / 100.0), 2) if official_score is not None else None
    per_1pt_delta = round(base_pts * 0.01, 3)
    return {
        "eligible": True,
        "reason": "",
        "pos_pts": pos_pts,
        "tenure_pts": tenure_pts,
        "base_pts": base_pts,
        "total_pts": tot_pts,
        "per_1pt_delta": per_1pt_delta,
    }


def solve_target_tier_scores(
    items_schema: list[dict],
    target_final_score: float,
    peer_tier_score: float | None = None,
    base_scores: dict | None = None,
    mode: str = "profile",
    allow_fine_tenth: bool = True,
    min_score: float = 5.0,
    max_score: float = 10.0,
) -> dict:
    """
    館長專屬「目標現場正式核定分數 → 零尾差反推 14 題配分求解器」。
    嚴格使用 calculate_tier_scores() 與 compute_final_manager_summary()（Excel ROUND_HALF_UP）驗算，
    確保套用後之 (一層 + 二層) / 2 四捨五入結果精準命中 target_final_score。
    """
    req_items = [it for it in items_schema if not it.get("optional", False)]
    if not req_items:
        return {"feasible": False, "reason": "查無有效必評題目。"}

    t_final = excel_round(float(target_final_score), 1)
    if peer_tier_score is not None:
        req_my_total = excel_round(2.0 * t_final - float(peer_tier_score), 1)
    else:
        req_my_total = t_final

    # 理論區間檢查（不含選填加分項）
    min_possible = calculate_tier_scores(
        items_schema, {it["key"]: min_score for it in req_items}, allow_bonus=False
    )["total_score"]
    max_possible = calculate_tier_scores(
        items_schema, {it["key"]: max_score for it in req_items}, allow_bonus=False
    )["total_score"]

    if req_my_total < min_possible or req_my_total > max_possible:
        return {
            "feasible": False,
            "reason": (
                f"若欲使現場正式平均落在 {t_final:.1f} 分（對照另一層 {peer_tier_score:.1f} 分），"
                f"本層需給出 {req_my_total:.1f} 分，已超出合理給分區間（{min_possible:.1f}–{max_possible:.1f}）。"
                f"建議先與另一層主管溝通調整分數。"
            ),
            "required_my_total": req_my_total,
            "diff_from_peer": excel_round(req_my_total - peer_tier_score, 1) if peer_tier_score is not None else None,
        }

    # 建立基底分數（profile 模式保留原本強弱輪廓；flat 模式從均線起步）
    clean_base = {}
    if base_scores:
        for it in req_items:
            v = parse_valid_score(base_scores.get(it["key"]))
            if v is not None:
                clean_base[it["key"]] = float(v)

    if mode == "profile" and len(clean_base) == len(req_items):
        orig_profile = dict(clean_base)
        base_tot = calculate_tier_scores(items_schema, orig_profile, allow_bonus=False)["total_score"]
        shift = (req_my_total - base_tot) / 10.0
        cur = {}
        for it in req_items:
            k = it["key"]
            v = max(min_score, min(max_score, orig_profile[k] + shift))
            cur[k] = excel_round(round(v * 2.0) / 2.0, 1)
    else:
        orig_profile = {it["key"]: clean_base.get(it["key"], 7.5) for it in req_items}
        base_v = max(min_score, min(max_score, round((req_my_total / 10.0) * 2.0) / 2.0))
        cur = {it["key"]: excel_round(base_v, 1) for it in req_items}

    def _eval_state(sc_map: dict) -> tuple[float, float]:
        tot = calculate_tier_scores(items_schema, sc_map, allow_bonus=False)["total_score"]
        if peer_tier_score is not None:
            fin = compute_final_manager_summary(peer_tier_score, tot, "L2")["mgr_avg"]
        else:
            fin = tot
        return float(tot), float(fin)

    def _crosses_evidence(old_v: float, new_v: float) -> bool:
        old_ev = (old_v >= 8.0 or old_v <= 6.9)
        new_ev = (new_v >= 8.0 or new_v <= 6.9)
        return (not old_ev) and new_ev

    def _greedy_refine(step_sz: float, max_iters: int):
        for _ in range(max_iters):
            cur_tot, cur_fin = _eval_state(cur)
            err_tot = req_my_total - cur_tot
            if abs(err_tot) < 1e-6:
                break
            direction = 1.0 if err_tot > 0 else -1.0
            best_key = None
            best_val = None
            best_rank = None

            for it in req_items:
                k = it["key"]
                cand_v = excel_round(cur[k] + direction * step_sz, 1)
                if cand_v < min_score - 1e-6 or cand_v > max_score + 1e-6:
                    continue
                trial = dict(cur)
                trial[k] = cand_v
                n_tot, n_fin = _eval_state(trial)
                new_err = abs(req_my_total - n_tot)
                if new_err >= abs(err_tot) - 1e-9:
                    continue
                # 優先順序：誤差最小 > 命中正式平均 > 不無故跨過 >=8.0 / <=6.9 事蹟線 > 貼近原輪廓
                fin_err = abs(t_final - n_fin)
                ev_pen = 1 if _crosses_evidence(orig_profile[k], cand_v) else 0
                drift_pen = abs(cand_v - orig_profile[k])
                rank = (round(new_err, 4), round(fin_err, 4), ev_pen, round(drift_pen, 3))
                if best_rank is None or rank < best_rank:
                    best_rank = rank
                    best_key = k
                    best_val = cand_v

            if best_key is None:
                break
            cur[best_key] = best_val

    # Phase 1：以 0.5 級距逼近（保持乾淨整數／半整數為主）
    _greedy_refine(0.5, 60)

    # Phase 2：若允許小數 1 位微調，精準消除 0.1–0.3 尾差，確保 100% 命中目標正式平均分
    if allow_fine_tenth:
        _greedy_refine(0.1, 60)

    solved_tot, solved_fin = _eval_state(cur)
    diff_peer = excel_round(solved_tot - float(peer_tier_score), 1) if peer_tier_score is not None else None
    div_warn = (diff_peer is not None and abs(diff_peer) >= 5.0)

    evidence_items = []
    changed_items = []
    for it in req_items:
        k = it["key"]
        nv = cur[k]
        ov = clean_base.get(k)
        if nv >= 8.0 or nv <= 6.9:
            evidence_items.append({"key": k, "seq": it["seq"], "title": it["title"], "score": nv})
        if ov is None or abs(nv - ov) > 1e-6:
            changed_items.append({
                "key": k,
                "seq": it["seq"],
                "title": it["title"],
                "weight_pct": int(round(float(it["weight"]) * 100)),
                "old_score": ov,
                "new_score": nv,
            })

    return {
        "feasible": True,
        "reason": "",
        "target_final_score": t_final,
        "required_my_total": req_my_total,
        "solved_my_total": solved_tot,
        "resulting_final_avg": solved_fin,
        "resulting_grade": compute_grade(solved_fin),
        "exact_hit": abs(solved_fin - t_final) < 1e-6,
        "solved_scores": cur,
        "diff_from_peer": diff_peer,
        "divergence_warning": div_warn,
        "evidence_items": evidence_items,
        "changed_items": changed_items,
    }


# ==============================================================================
# 2. 人資原版 Excel (.xlsx) 解析器與無損回填匯出器
# ==============================================================================
def _extract_signer_name(header_text: str) -> str:
    """從『第一層主管簽名（余冠傑）』擷取括號內姓名"""
    if not header_text:
        return ""
    m = re.search(r"[（(]([^）)]+)[）)]", str(header_text))
    return m.group(1).strip() if m else ""


def _format_date_str(val) -> str:
    if val is None or val == "":
        return ""
    if isinstance(val, (datetime.datetime, datetime.date)):
        return val.strftime("%Y-%m-%d")
    s = str(val).strip()
    m = re.match(r"^(\d{4})[-/](\d{1,2})[-/](\d{1,2})", s)
    if m:
        return f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
    return s


def _derive_default_pin(hire_date_str: str, emp_id: str) -> str:
    """預設驗證碼採到職月日 MMDD（如 2022-06-21 -> 0621），若無到職日則取工號末四碼"""
    m = re.match(r"^\d{4}-(\d{2})-(\d{2})$", str(hire_date_str or "").strip())
    if m:
        return f"{m.group(1)}{m.group(2)}"
    eid_digits = re.sub(r"\D", "", str(emp_id or ""))
    if len(eid_digits) >= 4:
        return eid_digits[-4:]
    return "0000"


def parse_hr_eval_workbook(xlsx_bytes: bytes) -> dict:
    """
    解析總部人資考核表 Excel 二進位內容，回傳：
    - period, period_range, cutoff_date
    - roster: 27 位同仁完整題庫、權重、主管對應與預設 PIN
    - prefilled_logs: 若該 Excel 已填有部分或全部成績（如總部填回二層、或匯入上半年歷史檔），自動轉為標準評核紀錄
    - hq_accounts: 不在館內受評名單內之總部評核主管（如江佩如、許祥誌）虛擬登入帳號設定
    """
    wb_val = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=True)
    wb_fml = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=False)

    # 先從『名單與進度』讀取主管對應字典（若有）
    list_sup_map = {}
    if "名單與進度" in wb_val.sheetnames:
        ws_l = wb_val["名單與進度"]
        for r in range(4, ws_l.max_row + 1):
            nm = str(ws_l.cell(r, 2).value or "").strip()
            eid = clean_emp_id(ws_l.cell(r, 3).value)
            l1 = str(ws_l.cell(r, 7).value or "").strip()
            l2 = str(ws_l.cell(r, 8).value or "").strip()
            if eid or nm:
                list_sup_map[eid or nm] = {"l1": l1, "l2": l2, "seq": ws_l.cell(r, 1).value or (r - 3)}

    skip_sheets = {"填寫說明", "名單與進度", "匯出"}
    emp_sheets = [s for s in wb_fml.sheetnames if s not in skip_sheets]

    roster = []
    prefilled_logs = []
    detected_period = ""
    detected_range = ""
    detected_cutoff = ""

    for idx, s_name in enumerate(emp_sheets, 1):
        ws = wb_val[s_name]
        ws_f = wb_fml[s_name]

        emp_id = clean_emp_id(ws.cell(4, 2).value or ws_f.cell(4, 2).value)
        name = str(ws.cell(4, 5).value or ws_f.cell(4, 5).value or "").strip()
        if not name and not emp_id:
            continue

        dept = str(ws.cell(5, 2).value or "").strip()
        eval_role = str(ws.cell(5, 5).value or "").strip()
        title = str(ws.cell(6, 2).value or "").strip()
        hire_date = _format_date_str(ws.cell(6, 5).value or ws_f.cell(6, 5).value)
        period = str(ws.cell(8, 2).value or ws_f.cell(8, 2).value or "").strip() or "2026下半年"

        p_start = _format_date_str(ws.cell(7, 16).value or ws_f.cell(7, 16).value)
        p_end = _format_date_str(ws.cell(7, 17).value or ws_f.cell(7, 17).value)
        if p_start and p_end:
            p_range = f"{p_start.replace('-', '/')} – {p_end.replace('-', '/')}"
        else:
            p_range = str(ws.cell(7, 2).value or "2026/07/01 – 2026/12/31").strip()

        if not detected_period:
            detected_period = period
        if not detected_range:
            detected_range = p_range
        if not detected_cutoff and p_end:
            detected_cutoff = p_end

        sup_info = list_sup_map.get(emp_id) or list_sup_map.get(name) or {}
        l1_mgr = sup_info.get("l1") or _extract_signer_name(ws_f.cell(38, 4).value)
        l2_mgr = sup_info.get("l2") or _extract_signer_name(ws_f.cell(38, 8).value)
        seq_no = int(sup_info.get("seq") or idx)

        # 動態擷取 15 道題綱與座標（10 任務 + 1 選填加分 + 4 核心態度）
        items_schema = []
        # 左欄任務 1..5 (Rows 11..15)
        for r in range(11, 16):
            t_name = str(ws_f.cell(r, 1).value or "").strip()
            t_seq = ws_f.cell(r, 2).value or (r - 10)
            t_desc = str(ws_f.cell(r, 3).value or "").strip()
            t_w = float(ws.cell(r, 4).value if ws.cell(r, 4).value is not None else 0.05)
            items_schema.append({
                "key": f"T{r - 10}",
                "section": "task",
                "seq": str(t_seq),
                "title": t_name,
                "desc": t_desc,
                "weight": t_w,
                "optional": False,
                "cells": {"SELF": f"E{r}", "L1": f"F{r}", "L2": f"G{r}"},
            })

        # 右欄任務 6..10 (Rows 11..15)
        for r in range(11, 16):
            t_name = str(ws_f.cell(r, 8).value or "").strip()
            t_seq = ws_f.cell(r, 9).value or (r - 5)
            t_desc = str(ws_f.cell(r, 10).value or "").strip()
            t_w = float(ws.cell(r, 11).value if ws.cell(r, 11).value is not None else 0.05)
            items_schema.append({
                "key": f"T{r - 5}",
                "section": "task",
                "seq": str(t_seq),
                "title": t_name,
                "desc": t_desc,
                "weight": t_w,
                "optional": False,
                "cells": {"SELF": f"L{r}", "L1": f"M{r}", "L2": f"N{r}"},
            })

        # 加分項 (Row 16)
        b_name = str(ws_f.cell(16, 1).value or "加分(選填)").strip()
        b_desc = str(ws_f.cell(16, 3).value or "").strip()
        b_w = float(ws.cell(16, 4).value if ws.cell(16, 4).value is not None else 0.05)
        items_schema.append({
            "key": "TBONUS",
            "section": "bonus",
            "seq": "加",
            "title": b_name,
            "desc": b_desc,
            "weight": b_w,
            "optional": True,
            "cells": {"SELF": "E16", "L1": "F16", "L2": "G16"},
        })

        # 核心態度指標 1..4 (Rows 20..23)
        for r in range(20, 24):
            a_name = str(ws_f.cell(r, 1).value or "").strip()
            a_desc = str(ws_f.cell(r, 2).value or "").strip()
            a_w = float(ws.cell(r, 11).value if ws.cell(r, 11).value is not None else (0.2 if r == 20 else 0.1))
            items_schema.append({
                "key": f"A{r - 19}",
                "section": "attitude",
                "seq": str(r - 9),
                "title": a_name,
                "desc": a_desc,
                "weight": a_w,
                "optional": False,
                "cells": {"SELF": f"L{r}", "L1": f"M{r}", "L2": f"N{r}"},
            })

        emp_entry = {
            "period": period,
            "seq": seq_no,
            "sheet_name": s_name,
            "emp_id": emp_id,
            "name": name,
            "dept": dept,
            "dept_short": normalize_dept_short(dept),
            "title": title,
            "eval_role": eval_role,
            "hire_date": hire_date,
            "l1_manager": l1_mgr,
            "l2_manager": l2_mgr,
            "pin_code": _derive_default_pin(hire_date, emp_id),
            "items_schema": items_schema,
        }
        roster.append(emp_entry)

        # 檢查此頁籤是否已有填寫好的分數或評語（支援匯入半成品或歷史完成檔）
        for tier_code, rater_nm, fb_cat_cell, fb_txt_cell in [
            ("SELF", name, None, None),
            ("L1", l1_mgr, "B31", "D31"),
            ("L2", l2_mgr, "B32", "D32"),
        ]:
            tier_scores = {}
            for it in items_schema:
                coord = it["cells"][tier_code]
                raw_v = ws[coord].value
                if raw_v is None:
                    raw_v = ws_f[coord].value
                sv = parse_valid_score(raw_v)
                if sv is not None:
                    tier_scores[it["key"]] = sv

            fb_cat = str(ws[fb_cat_cell].value or ws_f[fb_cat_cell].value or "").strip() if fb_cat_cell else ""
            fb_txt = str(ws[fb_txt_cell].value or ws_f[fb_txt_cell].value or "").strip() if fb_txt_cell else ""

            if tier_scores or fb_cat or fb_txt:
                calc = calculate_tier_scores(items_schema, tier_scores, allow_bonus=(tier_code != "SELF"))
                st_flag = "SUBMITTED" if calc["is_complete"] else "DRAFT"
                prefilled_logs.append({
                    "period": period,
                    "emp_id": emp_id,
                    "emp_name": name,
                    "rater_tier": tier_code,
                    "rater_id": emp_id if tier_code == "SELF" else rater_nm,
                    "rater_name": rater_nm,
                    "status": st_flag,
                    "raw_scores": tier_scores,
                    "task_subtotal": calc["task_subtotal"],
                    "att_subtotal": calc["att_subtotal"],
                    "total_score": calc["total_score"],
                    "feedback_category": fb_cat,
                    "feedback_comment": fb_txt,
                    "gm_rec_category": "",
                    "gm_rec_reason": "",
                })

        gm_cat = str(ws["D35"].value or ws_f["D35"].value or "").strip()
        gm_rsn = str(ws["H35"].value or ws_f["H35"].value or "").strip()
        if gm_cat or gm_rsn:
            prefilled_logs.append({
                "period": period,
                "emp_id": emp_id,
                "emp_name": name,
                "rater_tier": "GM_REC",
                "rater_id": "GM",
                "rater_name": "館長",
                "status": "SUBMITTED",
                "raw_scores": {},
                "task_subtotal": None,
                "att_subtotal": None,
                "total_score": None,
                "feedback_category": "",
                "feedback_comment": "",
                "gm_rec_category": gm_cat,
                "gm_rec_reason": gm_rsn,
            })

    # 自動偵測不在 27 人受評名單內的總部主管（如 江佩如、許祥誌），建立專屬簽核代碼 HQ01, HQ02...
    roster_names = {r["name"] for r in roster}
    ext_mgrs = []
    for r in roster:
        for m in (r["l1_manager"], r["l2_manager"]):
            if m and m != "-" and m not in roster_names and m not in ext_mgrs:
                ext_mgrs.append(m)

    hq_accounts = []
    for i, m_name in enumerate(ext_mgrs, 1):
        hq_accounts.append({
            "login_id": f"HQ{i:02d}",
            "name": m_name,
            "pin_code": f"88{i:02d}",
            "role_label": "總部評核主管",
        })

    return {
        "period": detected_period or "2026下半年",
        "period_range": detected_range or "2026/07/01 – 2026/12/31",
        "cutoff_date": detected_cutoff or "2026-12-31",
        "roster": sorted(roster, key=lambda x: x["seq"]),
        "prefilled_logs": prefilled_logs,
        "hq_accounts": hq_accounts,
    }


def _clean_excel_number(val: float | None):
    if val is None:
        return None
    f = excel_round(val, 1)
    return int(f) if float(f).is_integer() else f


def _estimate_excel_row_height(
    text: str | None,
    chars_per_line: int = 42,
    min_height: float = 46.05,
    line_pt: float = 19.5,
) -> float:
    """依微軟正黑體 10pt 視覺寬度與換行數估算 Excel 儲存格列高（上限 409pt 符合 Excel 規格），避免長評語遭裁切"""
    txt = str(text or "").replace("\r\n", "\n").strip()
    if not txt:
        return min_height
    total_lines = 0
    for para in txt.splitlines():
        if not para.strip():
            total_lines += 1
            continue
        visual_len = sum(1.0 if ord(ch) > 127 else 0.58 for ch in para)
        total_lines += max(1, int(math.ceil(visual_len / max(10, chars_per_line))))
    est = round(total_lines * line_pt + 18.0, 1)
    return min(409.0, max(min_height, est))


def export_filled_hr_workbook(
    original_xlsx_bytes: bytes | None,
    roster: list,
    compiled_map: dict,
    write_signatures: bool = True,
    submitted_only: bool = True,
) -> bytes:
    """
    將系統彙整之三層成績、評語與館長建議無損寫回原版人資 Excel (.xlsx) 黃底儲存格，
    100% 保留原檔所有公式、保護格式、合併儲存格與『匯出』66 欄公式分頁。
    並自動同步『名單與進度』主管/職位欄、調整職位同仁之 E5/題綱文字、自動撐開長評語列高，
    且預設僅寫入已正式送出 (SUBMITTED) 紀錄，防範未完成草稿外洩。
    若無原始二進位檔（極端備援），則自動生成結構化多頁籤對帳報表。
    """
    if not original_xlsx_bytes:
        return _export_fallback_summary_workbook(roster, compiled_map)

    wb = openpyxl.load_workbook(io.BytesIO(original_xlsx_bytes))
    emp_by_sheet = {r["sheet_name"]: r for r in roster}
    emp_by_id = {r["emp_id"]: r for r in roster}

    # 1. 同步『名單與進度』分頁之考核表職位與一二層主管（保留全部公式與工作表保護）
    if "名單與進度" in wb.sheetnames:
        ws_list = wb["名單與進度"]
        for r_idx in range(4, ws_list.max_row + 1):
            eid_l = clean_emp_id(ws_list.cell(r_idx, 3).value)
            emp_l = emp_by_id.get(eid_l)
            if not emp_l:
                continue
            if emp_l.get("eval_role"):
                ws_list.cell(r_idx, 6).value = emp_l["eval_role"]
            if emp_l.get("l1_manager"):
                ws_list.cell(r_idx, 7).value = emp_l["l1_manager"]
            if emp_l.get("l2_manager"):
                ws_list.cell(r_idx, 8).value = emp_l["l2_manager"]

    # 2. 逐頁回填個人考核分頁
    for s_name in wb.sheetnames:
        if s_name in ("填寫說明", "名單與進度", "匯出"):
            continue
        ws = wb[s_name]
        emp = emp_by_sheet.get(s_name)
        if not emp:
            eid_cell = clean_emp_id(ws.cell(4, 2).value)
            emp = emp_by_id.get(eid_cell)
        if not emp:
            continue

        eid = emp["emp_id"]
        st_rec = compiled_map.get(eid, {})
        items_schema = emp.get("items_schema") or []

        # 若系統有調整考核職位（如李俊毅改房務員、陳匡鈿改櫃檯專員），同步 E5（連動『匯出』E 欄）與任務題目文字
        orig_role_cell = str(ws["E5"].value or "").strip()
        new_role_val = str(emp.get("eval_role") or "").strip()
        if new_role_val and orig_role_cell != new_role_val:
            ws["E5"].value = new_role_val
            for it in items_schema:
                if it.get("section") != "task":
                    continue
                try:
                    seq_n = int(it.get("seq") or 0)
                except Exception:
                    continue
                if 1 <= seq_n <= 5:
                    ws.cell(10 + seq_n, 1).value = it.get("title") or ws.cell(10 + seq_n, 1).value
                    ws.cell(10 + seq_n, 3).value = it.get("desc") or ws.cell(10 + seq_n, 3).value
                elif 6 <= seq_n <= 10:
                    ws.cell(5 + seq_n, 8).value = it.get("title") or ws.cell(5 + seq_n, 8).value
                    ws.cell(5 + seq_n, 10).value = it.get("desc") or ws.cell(5 + seq_n, 10).value

        latest_date = ""
        for tier_code in ("SELF", "L1", "L2"):
            t_data = st_rec.get(tier_code) or {}
            is_valid_tier = (not submitted_only) or (t_data.get("status") == "SUBMITTED")
            t_scores = (t_data.get("raw_scores") or {}) if is_valid_tier else {}
            if is_valid_tier:
                sub_at = str(t_data.get("submitted_at") or "")[:10].replace("-", "/")
                if sub_at > latest_date:
                    latest_date = sub_at

            for it in items_schema:
                coord = it["cells"][tier_code]
                if tier_code == "SELF" and it["section"] == "bonus":
                    ws[coord].value = None
                    continue
                val = parse_valid_score(t_scores.get(it["key"])) if is_valid_tier else None
                ws[coord].value = _clean_excel_number(val)

        if latest_date:
            ws["E8"].value = latest_date

        # 第一層與第二層主管反饋（預設僅寫入已正式送出紀錄，並移除系統自動彙整標題）
        l1_data = st_rec.get("L1") or {}
        l2_data = st_rec.get("L2") or {}
        l1_ok = (not submitted_only) or (l1_data.get("status") == "SUBMITTED")
        l2_ok = (not submitted_only) or (l2_data.get("status") == "SUBMITTED")
        l1_cat = (l1_data.get("feedback_category") or None) if l1_ok else None
        l1_txt = (clean_feedback_for_export(l1_data.get("feedback_comment")) or None) if l1_ok else None
        l2_cat = (l2_data.get("feedback_category") or None) if l2_ok else None
        l2_txt = (clean_feedback_for_export(l2_data.get("feedback_comment")) or None) if l2_ok else None
        ws["B31"].value = l1_cat
        ws["D31"].value = l1_txt
        ws["B32"].value = l2_cat
        ws["D32"].value = l2_txt

        # 館長調薪建議權
        gm_data = st_rec.get("GM_REC") or {}
        gm_ok = (not submitted_only) or (gm_data.get("status") == "SUBMITTED")
        gm_cat = (gm_data.get("gm_rec_category") or None) if gm_ok else None
        gm_rsn = (gm_data.get("gm_rec_reason") or None) if gm_ok else None
        ws["D35"].value = gm_cat
        ws["H35"].value = gm_rsn

        # 自動撐開評語與建議列高（依微軟正黑體 10pt 寬度計算，多行改為靠上對齊避免上下裁切）
        for cell_c, row_n, cpl in (("D31", 31, 42), ("D32", 32, 42), ("H35", 35, 30)):
            txt_v = ws[cell_c].value
            if txt_v:
                base_h = ws.row_dimensions[row_n].height or 46.05
                new_h = max(base_h, _estimate_excel_row_height(txt_v, chars_per_line=cpl, min_height=base_h))
                ws.row_dimensions[row_n].height = new_h
                cur_align = ws[cell_c].alignment
                if cur_align is not None:
                    new_align = copy(cur_align)
                    new_align.wrap_text = True
                    if new_h > 60.0:
                        new_align.vertical = "top"
                    ws[cell_c].alignment = new_align

        # 選填：於第 39 列簽名格寫入姓名與完評日（並同步第 38 列主管簽名標題，不影響『匯出』分頁任何公式）
        if emp.get("l1_manager"):
            ws["D38"].value = f"第一層主管簽名（{emp['l1_manager']}）"
        if emp.get("l2_manager"):
            ws["H38"].value = f"第二層主管簽名（{emp['l2_manager']}）"
        if write_signatures:
            self_d = st_rec.get("SELF") or {}
            if self_d.get("status") == "SUBMITTED":
                d_str = str(self_d.get("submitted_at") or "")[:10]
                ws["A39"].value = f"{emp['name']}({d_str})" if d_str else emp["name"]
            if l1_data.get("status") == "SUBMITTED":
                d_str = str(l1_data.get("submitted_at") or "")[:10]
                ws["D39"].value = f"{emp['l1_manager']}({d_str})" if d_str else emp["l1_manager"]
            if l2_data.get("status") == "SUBMITTED":
                d_str = str(l2_data.get("submitted_at") or "")[:10]
                ws["H39"].value = f"{emp['l2_manager']}({d_str})" if d_str else emp["l2_manager"]

    # 強制要求 Excel 開啟時自動重算全部公式
    try:
        wb.calculation.fullCalcOnLoad = True
    except Exception:
        pass

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _export_fallback_summary_workbook(roster: list, compiled_map: dict) -> bytes:
    """當無原版模版二進位時的結構化多頁籤備援匯出"""
    rows = []
    for emp in roster:
        eid = emp["emp_id"]
        c = compiled_map.get(eid, {})
        s_tot = (c.get("SELF") or {}).get("total_score")
        l1_tot = (c.get("L1") or {}).get("total_score")
        l2_tot = (c.get("L2") or {}).get("total_score")
        fin = compute_final_manager_summary(l1_tot, l2_tot, emp.get("l2_manager", ""))
        rows.append({
            "期別": emp["period"],
            "序": emp["seq"],
            "工號": eid,
            "姓名": emp["name"],
            "部門": emp["dept"],
            "考核職位": emp["eval_role"],
            "自評總分": s_tot,
            "第一層主管": emp["l1_manager"],
            "第一層總分": l1_tot,
            "第二層主管": emp["l2_manager"],
            "第二層總分": l2_tot,
            "主管評分平均": fin["mgr_avg"],
            "等第": fin["grade"],
            "第一層反饋類別": (c.get("L1") or {}).get("feedback_category", ""),
            "第一層具體事項": clean_feedback_for_export((c.get("L1") or {}).get("feedback_comment", "")),
            "第二層反饋類別": (c.get("L2") or {}).get("feedback_category", ""),
            "第二層具體事項": clean_feedback_for_export((c.get("L2") or {}).get("feedback_comment", "")),
            "館長建議類別": (c.get("GM_REC") or {}).get("gm_rec_category", ""),
            "館長建議說明": (c.get("GM_REC") or {}).get("gm_rec_reason", ""),
        })
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        pd.DataFrame(rows).to_excel(writer, sheet_name="考核總覽彙整", index=False)
    return buf.getvalue()


# ==============================================================================
# 3. Google Sheets 原生 gspread 連線與防覆蓋讀寫層
# ==============================================================================
def _get_station_gspread_spreadsheet():
    """取得站前館 RTS_backup 試算表之原生 gspread Spreadsheet 物件"""
    import gspread

    cfg = st.secrets["connections"]["gsheets_station"]
    sa_keys = [
        "type", "project_id", "private_key_id", "private_key",
        "client_email", "client_id", "auth_uri", "token_uri",
        "auth_provider_x509_cert_url", "client_x509_cert_url",
    ]
    sa_info = {k: cfg[k] for k in sa_keys if k in cfg}
    gc = gspread.service_account_from_dict(sa_info)
    url = cfg.get(
        "spreadsheet",
        st.secrets.get(
            "station_spreadsheet_url",
            "https://docs.google.com/spreadsheets/d/190DAPuSoorfuQzLb1f8E-jAVCnmm6gXC7YrahxCL-VQ/edit",
        ),
    )
    return gc.open_by_url(url)


def _ensure_worksheet(sh, title: str, headers: list, rows: int = 500):
    """確保目標工作表存在且第一列具備標準欄位表頭"""
    try:
        ws = sh.worksheet(title)
        first_row = ws.row_values(1)
        if not first_row:
            ws.update(values=[headers], range_name="A1")
        return ws
    except Exception as e:
        if "not found" in str(e).lower() or "WorksheetNotFound" in type(e).__name__:
            ws = sh.add_worksheet(title=title, rows=rows, cols=max(len(headers) + 2, 20))
            ws.update(values=[headers], range_name="A1")
            return ws
        raise


def _compress_xlsx_to_chunks(xlsx_bytes: bytes | None, chunk_size: int = 40000) -> list[str]:
    """將原版 .xlsx 以 zlib 壓縮轉為 Base64 並自動切分為 <=40,000 字元動態區塊陣列（無數量上限、零截斷）"""
    if not xlsx_bytes:
        return []
    comp = zlib.compress(xlsx_bytes, level=9)
    b64 = base64.b64encode(comp).decode("ascii")
    return [b64[i: i + chunk_size] for i in range(0, len(b64), chunk_size)]


def _decompress_chunks_to_xlsx(chunks: list[str], period: str = "") -> bytes | None:
    """從雲端儲存格區塊（或本地快取備份）還原原版 .xlsx 二進位檔"""
    joined = "".join(str(c or "").strip() for c in chunks)
    if joined:
        try:
            comp = base64.b64decode(joined.encode("ascii"))
            return zlib.decompress(comp)
        except Exception:
            pass
    if period:
        safe_p = re.sub(r'[\\/:*?"<>|]', "_", period)
        local_p = os.path.join(LOCAL_CACHE_DIR, f"{safe_p}_template.xlsx")
        if os.path.exists(local_p):
            try:
                with open(local_p, "rb") as f:
                    return f.read()
            except Exception:
                pass
    return None


def clear_eval_caches():
    """清除考核模組讀取快取，確保寫入後前端立即呈現最新狀態"""
    load_eval_periods_meta.clear()
    load_eval_roster.clear()
    load_eval_logs.clear()
    load_eval_archive.clear()


@st.cache_data(ttl=300)
def load_eval_periods_meta() -> list[dict]:
    """讀取所有已建檔考核期別設定（支援任意長度之動態 Excel 壓縮區塊列）"""
    try:
        sh = _get_station_gspread_spreadsheet()
        ws = _ensure_worksheet(sh, WS_META, META_COLS, rows=50)
        all_vals = ws.get_all_values()
        if len(all_vals) <= 1:
            return []
        out = []
        for row in all_vals[1:]:
            if not any(row):
                continue
            p = str(row[0] if len(row) > 0 else "").strip()
            if not p:
                continue
            hq_raw = str(row[5] if len(row) > 5 and row[5] else "[]")
            try:
                hq_acc = json.loads(hq_raw)
            except Exception:
                hq_acc = []
            chunks = [c for c in row[7:] if str(c).strip()] if len(row) > 7 else []
            out.append({
                "period": p,
                "period_range": str(row[1] if len(row) > 1 else ""),
                "cutoff_date": str(row[2] if len(row) > 2 else ""),
                "blind_self_first": str(row[3] if len(row) > 3 else "TRUE").upper() != "FALSE",
                "is_locked": str(row[4] if len(row) > 4 else "FALSE").upper() == "TRUE",
                "hq_accounts": hq_acc,
                "updated_at": str(row[6] if len(row) > 6 else ""),
                "_chunks": chunks,
            })
        return out
    except Exception:
        return []


@st.cache_data(ttl=300)
def load_eval_roster(period: str) -> list[dict]:
    """讀取指定期別之受評人題庫與權重設定"""
    if not period:
        return []
    try:
        sh = _get_station_gspread_spreadsheet()
        ws = _ensure_worksheet(sh, WS_ROSTER, ROSTER_COLS, rows=300)
        records = ws.get_all_records()
        out = []
        for r in records:
            if str(r.get("period", "")).strip() != str(period).strip():
                continue
            eid = clean_emp_id(r.get("emp_id", ""))
            if not eid:
                continue
            try:
                schema = json.loads(str(r.get("items_schema_json", "[]")))
            except Exception:
                schema = []
            pin_raw = str(r.get("pin_code", "")).strip()
            if pin_raw.isdigit() and len(pin_raw) < 4:
                pin_raw = pin_raw.zfill(4)
            out.append({
                "period": str(r.get("period", "")).strip(),
                "seq": int(float(r.get("seq", 0) or 0)),
                "sheet_name": str(r.get("sheet_name", "")).strip(),
                "emp_id": eid,
                "name": str(r.get("name", "")).strip(),
                "dept": str(r.get("dept", "")).strip(),
                "dept_short": str(r.get("dept_short", "")).strip() or normalize_dept_short(r.get("dept", "")),
                "title": str(r.get("title", "")).strip(),
                "eval_role": str(r.get("eval_role", "")).strip(),
                "hire_date": str(r.get("hire_date", "")).strip(),
                "l1_manager": str(r.get("l1_manager", "")).strip(),
                "l2_manager": str(r.get("l2_manager", "")).strip(),
                "pin_code": pin_raw or _derive_default_pin(r.get("hire_date", ""), eid),
                "items_schema": schema,
            })
        return sorted(out, key=lambda x: x["seq"])
    except Exception:
        return []


@st.cache_data(ttl=60)
def load_eval_logs(period: str = "") -> list[dict]:
    """讀取評核事件日誌（短快取 60 秒；寫入動作會主動呼叫 clear_eval_caches() 即時刷新）"""
    try:
        sh = _get_station_gspread_spreadsheet()
        ws = _ensure_worksheet(sh, WS_LOG, LOG_COLS, rows=2000)
        all_vals = ws.get_all_values()
        if len(all_vals) <= 1:
            return []
        headers = [str(h).strip() for h in all_vals[0]]
        out = []
        for row in all_vals[1:]:
            if not any(row):
                continue
            rec = {headers[i]: (row[i] if i < len(row) else "") for i in range(len(headers))}
            p = str(rec.get("period", "")).strip()
            if period and p != str(period).strip():
                continue
            try:
                scores = json.loads(rec.get("raw_scores_json", "{}") or "{}")
            except Exception:
                scores = {}

            def _to_f(v):
                try:
                    return float(v) if str(v).strip() != "" else None
                except Exception:
                    return None

            out.append({
                "log_id": str(rec.get("log_id", "")),
                "submitted_at": str(rec.get("submitted_at", "")),
                "period": p,
                "emp_id": clean_emp_id(rec.get("emp_id", "")),
                "emp_name": str(rec.get("emp_name", "")).strip(),
                "rater_tier": str(rec.get("rater_tier", "")).strip(),
                "rater_id": clean_emp_id(rec.get("rater_id", "")),
                "rater_name": str(rec.get("rater_name", "")).strip(),
                "status": str(rec.get("status", "")).strip(),
                "raw_scores": scores,
                "task_subtotal": _to_f(rec.get("task_subtotal")),
                "att_subtotal": _to_f(rec.get("att_subtotal")),
                "total_score": _to_f(rec.get("total_score")),
                "feedback_category": str(rec.get("feedback_category", "")).strip(),
                "feedback_comment": str(rec.get("feedback_comment", "")).strip(),
                "gm_rec_category": str(rec.get("gm_rec_category", "")).strip(),
                "gm_rec_reason": str(rec.get("gm_rec_reason", "")).strip(),
            })
        return out
    except Exception:
        return []


@st.cache_data(ttl=300)
def load_eval_archive() -> pd.DataFrame:
    """讀取歷年已核定歸檔之績效考核總表（供跨期個人成長曲線與檔案櫃調閱）"""
    try:
        sh = _get_station_gspread_spreadsheet()
        ws = _ensure_worksheet(sh, WS_ARCHIVE, ARCHIVE_COLS, rows=500)
        records = ws.get_all_records()
        if not records:
            return pd.DataFrame(columns=ARCHIVE_COLS)
        df = pd.DataFrame(records)
        if "emp_id" in df.columns:
            df["emp_id"] = df["emp_id"].apply(clean_emp_id)
            df = df[df["emp_id"] != ""].copy()
        for num_c in ("self_total", "l1_total", "l2_total", "final_mgr_avg", "self_mgr_gap"):
            if num_c in df.columns:
                df[num_c] = pd.to_numeric(df[num_c], errors="coerce")
        return df
    except Exception:
        return pd.DataFrame(columns=ARCHIVE_COLS)


def compile_period_state(roster: list[dict], logs: list[dict]) -> dict:
    """
    將 Append-Only 日誌依 (emp_id, rater_tier) 摺疊為每位受評人的最新有效狀態。
    若最新狀態為 UNLOCKED，保留先前填寫的分數與評語但將狀態降為 DRAFT 供重新編輯。
    """
    compiled = {r["emp_id"]: {} for r in roster}
    schema_by_eid = {r["emp_id"]: r.get("items_schema", []) for r in roster}

    # 依時間排序（由舊到新覆疊）
    sorted_logs = sorted(logs, key=lambda x: str(x.get("submitted_at", "")))
    for lg in sorted_logs:
        eid = lg["emp_id"]
        tier = lg["rater_tier"]
        if eid not in compiled:
            compiled[eid] = {}
        prev = compiled[eid].get(tier, {})

        if lg["status"] == "UNLOCKED":
            # 退回重填：保留前次填寫內容，僅解除 SUBMITTED 鎖定
            if prev:
                prev_copy = dict(prev)
                prev_copy["status"] = "DRAFT"
                prev_copy["unlocked_at"] = lg["submitted_at"]
                compiled[eid][tier] = prev_copy
            continue

        raw_sc = lg.get("raw_scores") or prev.get("raw_scores") or {}
        schema = schema_by_eid.get(eid)
        if schema and tier in ("SELF", "L1", "L2"):
            calc = calculate_tier_scores(schema, raw_sc, allow_bonus=(tier != "SELF"))
            t_sub = calc["task_subtotal"]
            a_sub = calc["att_subtotal"]
            tot = calc["total_score"]
            req_done = calc["req_filled"]
            req_tot = calc["req_total"]
            item_w = calc["item_weighted"]
        else:
            t_sub = lg.get("task_subtotal")
            a_sub = lg.get("att_subtotal")
            tot = lg.get("total_score")
            req_done = len(raw_sc)
            req_tot = 14
            item_w = {}

        compiled[eid][tier] = {
            "status": lg["status"],
            "submitted_at": lg["submitted_at"],
            "rater_id": lg["rater_id"],
            "rater_name": lg["rater_name"],
            "raw_scores": raw_sc,
            "task_subtotal": t_sub,
            "att_subtotal": a_sub,
            "total_score": tot,
            "req_filled": req_done,
            "req_total": req_tot,
            "item_weighted": item_w,
            "feedback_category": lg.get("feedback_category", ""),
            "feedback_comment": lg.get("feedback_comment", ""),
            "gm_rec_category": lg.get("gm_rec_category", ""),
            "gm_rec_reason": lg.get("gm_rec_reason", ""),
        }
    return compiled


def build_period_analytics_df(roster: list[dict], compiled_map: dict) -> pd.DataFrame:
    """將當期名單與評核狀態轉為結構化統計 DataFrame，供管理後台圖表、催繳與獎金串接使用"""
    rows = []
    for emp in roster:
        eid = emp["emp_id"]
        c = compiled_map.get(eid, {})
        s_d = c.get("SELF") or {}
        l1_d = c.get("L1") or {}
        l2_d = c.get("L2") or {}
        gm_d = c.get("GM_REC") or {}

        s_ok = s_d.get("status") == "SUBMITTED"
        l1_ok = l1_d.get("status") == "SUBMITTED"
        l2_req = bool(emp["l2_manager"] and emp["l2_manager"] != "-")
        l2_ok = (l2_d.get("status") == "SUBMITTED") or (not l2_req)

        s_tot = s_d.get("total_score")
        l1_tot = l1_d.get("total_score")
        l2_tot = l2_d.get("total_score")
        fin = compute_final_manager_summary(l1_tot, l2_tot, emp["l2_manager"])
        mgr_avg = fin["mgr_avg"]
        gap = excel_round(s_tot - mgr_avg, 1) if (s_tot is not None and mgr_avg is not None) else None

        if s_ok and l1_ok and l2_ok:
            stage = "🟢 已完評"
        elif s_ok and l1_ok:
            stage = "🔵 待二層複評"
        elif s_ok:
            stage = "🟠 待一層初評"
        elif any(x.get("raw_scores") for x in (s_d, l1_d, l2_d)):
            stage = "🟡 填寫草稿中"
        else:
            stage = "⚪ 自評未交"

        iv_ans = parse_interview_answers(s_d)
        profile = analyze_employee_talent_profile(emp, c)
        gm_note_txt = (c.get("GM_NOTE") or {}).get("feedback_comment", "")
        rows.append({
            "seq": emp["seq"],
            "emp_id": eid,
            "name": emp["name"],
            "dept": emp["dept"],
            "dept_short": emp["dept_short"],
            "title": emp["title"],
            "eval_role": emp["eval_role"],
            "hire_date": emp["hire_date"],
            "pin_code": emp["pin_code"],
            "l1_manager": emp["l1_manager"],
            "l2_manager": emp["l2_manager"],
            "stage": stage,
            "self_status": "已送出" if s_ok else ("草稿" if s_d.get("raw_scores") else "未填"),
            "l1_status": "已送出" if l1_ok else ("草稿" if l1_d.get("raw_scores") else "未填"),
            "l2_status": ("免評" if not l2_req else ("已送出" if l2_d.get("status") == "SUBMITTED" else ("草稿" if l2_d.get("raw_scores") else "未填"))),
            "self_total": s_tot,
            "l1_total": l1_tot,
            "l2_total": l2_tot,
            "mgr_avg": mgr_avg,
            "is_final": fin["is_final"],
            "official_status": ("✅ 正式定案" if fin["is_final"] else ("⏳ 單層暫估" if mgr_avg is not None else "—")),
            "cliff_warning": get_cliff_edge_warning(mgr_avg),
            "grade": fin["grade"],
            "self_mgr_gap": gap,
            "task_avg_10": profile["task_avg_10"],
            "att_avg_10": profile["att_avg_10"],
            "nine_box_label": profile["nine_box_label"],
            "team_usage": profile["team_usage"],
            "top2_strengths": profile["top2_strengths"],
            "weak1_area": profile["weak1_area"],
            "awareness_tag": profile["awareness_tag"],
            "mgr_div_val": profile["mgr_div_val"],
            "mgr_div_flag": profile["mgr_div_flag"],
            "interview_q1": iv_ans["q1"],
            "interview_q2": iv_ans["q2"],
            "gm_private_note": gm_note_txt,
            "l1_feedback_cat": l1_d.get("feedback_category", ""),
            "l1_feedback_text": clean_feedback_for_export(l1_d.get("feedback_comment", "")),
            "l2_feedback_cat": l2_d.get("feedback_category", ""),
            "l2_feedback_text": clean_feedback_for_export(l2_d.get("feedback_comment", "")),
            "gm_rec_cat": gm_d.get("gm_rec_category", ""),
            "gm_rec_reason": gm_d.get("gm_rec_reason", ""),
        })
    return pd.DataFrame(rows)


# ==============================================================================
# 4. 原子寫入動作 API（供前端填報頁與管理後台呼叫）
# ==============================================================================
def append_eval_submission(
    period: str,
    emp_id: str,
    emp_name: str,
    rater_tier: str,
    rater_id: str,
    rater_name: str,
    status: str,
    raw_scores: dict | None = None,
    items_schema: list | None = None,
    feedback_category: str = "",
    feedback_comment: str = "",
    gm_rec_category: str = "",
    gm_rec_reason: str = "",
) -> tuple[bool, str]:
    """
    核心防覆蓋寫入函數：以 gspread ws.append_row() 原子追加單筆評核紀錄。
    即使 20 位同仁同一秒按下送出，Google API 亦保證依序追加、絕不互洗資料。
    """
    try:
        sh = _get_station_gspread_spreadsheet()
        ws = _ensure_worksheet(sh, WS_LOG, LOG_COLS, rows=2000)

        raw_scores = raw_scores or {}
        t_sub, a_sub, tot = "", "", ""
        if items_schema and rater_tier in ("SELF", "L1", "L2") and status != "UNLOCKED":
            calc = calculate_tier_scores(items_schema, raw_scores, allow_bonus=(rater_tier != "SELF"))
            t_sub = calc["task_subtotal"] if calc["task_subtotal"] is not None else ""
            a_sub = calc["att_subtotal"] if calc["att_subtotal"] is not None else ""
            tot = calc["total_score"] if calc["total_score"] is not None else ""

        now_tw = (datetime.datetime.now(datetime.timezone.utc) + datetime.timedelta(hours=8)).strftime("%Y-%m-%d %H:%M:%S")
        row_vals = [
            str(uuid.uuid4())[:8],
            now_tw,
            str(period).strip(),
            clean_emp_id(emp_id),
            str(emp_name).strip(),
            str(rater_tier).strip(),
            clean_emp_id(rater_id),
            str(rater_name).strip(),
            str(status).strip(),
            json.dumps(raw_scores, ensure_ascii=False),
            t_sub,
            a_sub,
            tot,
            str(feedback_category or "").strip(),
            str(feedback_comment or "").strip(),
            str(gm_rec_category or "").strip(),
            str(gm_rec_reason or "").strip(),
        ]
        ws.append_row(row_vals, value_input_option="RAW")
        clear_eval_caches()
        return True, now_tw
    except Exception as e:
        return False, str(e)


def initialize_or_import_period_from_xlsx(
    xlsx_bytes: bytes,
    override_period: str = "",
    blind_self_first: bool = True,
    import_prefilled_scores: bool = True,
    only_import_missing_or_newer: bool = True,
) -> tuple[bool, str, dict]:
    """
    由館長上傳總部人資 .xlsx：
    1. 建立或更新該期別設定 (eval_period_meta) 與壓縮原檔二進位。
    2. 儲存 27 位同仁個人題庫與預設 PIN（若該期已有自訂 PIN 則自動保留原 PIN 不覆蓋）。
    3. 若檔案內已填有分數（如總部主管填回二層分數，或匯入歷史學期總表），自動差額追加寫入 eval_submissions_log。
    """
    try:
        parsed = parse_hr_eval_workbook(xlsx_bytes)
        period = str(override_period or parsed["period"]).strip()
        cutoff_ts = pd.to_datetime(parsed.get("cutoff_date") or "2026-12-31", errors="coerce")

        # 依公司制度自動過濾考核截止日前到職未滿 6 個月（< 180 天）之同仁（如楊嘉茵 2026-07-15）
        roster = []
        skipped_under_6m = []
        for r in parsed["roster"]:
            r["period"] = period
            hd_ts = pd.to_datetime(r.get("hire_date", ""), errors="coerce")
            if pd.notna(cutoff_ts) and pd.notna(hd_ts) and (cutoff_ts - hd_ts).days < 180:
                skipped_under_6m.append(f"{r['name']}({(cutoff_ts - hd_ts).days}天)")
                continue
            roster.append(r)

        # 本地快取備份一份原版 .xlsx
        os.makedirs(LOCAL_CACHE_DIR, exist_ok=True)
        safe_p = re.sub(r'[\\/:*?"<>|]', "_", period)
        with open(os.path.join(LOCAL_CACHE_DIR, f"{safe_p}_template.xlsx"), "wb") as f:
            f.write(xlsx_bytes)

        sh = _get_station_gspread_spreadsheet()
        ws_meta = _ensure_worksheet(sh, WS_META, META_COLS, rows=50)
        ws_ros = _ensure_worksheet(sh, WS_ROSTER, ROSTER_COLS, rows=400)
        ws_log = _ensure_worksheet(sh, WS_LOG, LOG_COLS, rows=2000)

        now_tw = (datetime.datetime.now(datetime.timezone.utc) + datetime.timedelta(hours=8)).strftime("%Y-%m-%d %H:%M:%S")
        chunks = _compress_xlsx_to_chunks(xlsx_bytes)

        # 1. 更新 Meta（保留既有 HQ 帳號 PIN 若已存在，並動態擴充欄位容納全部壓縮區塊）
        meta_rows = ws_meta.get_all_values()
        existing_hq = None
        existing_locked = "FALSE"
        keep_meta_rows = []
        for mr in meta_rows[1:]:
            if not any(mr):
                continue
            if str(mr[0]).strip() == period:
                existing_locked = mr[4] if len(mr) > 4 else "FALSE"
                if len(mr) > 5 and mr[5]:
                    try:
                        existing_hq = json.loads(mr[5])
                    except Exception:
                        existing_hq = None
            else:
                keep_meta_rows.append(list(mr))

        hq_accounts = existing_hq if existing_hq else parsed["hq_accounts"]
        new_meta_row = [
            period,
            parsed["period_range"],
            parsed["cutoff_date"],
            "TRUE" if blind_self_first else "FALSE",
            existing_locked,
            json.dumps(hq_accounts, ensure_ascii=False),
            now_tw,
        ] + chunks
        keep_meta_rows.append(new_meta_row)

        max_cols = max([len(META_COLS)] + [len(r) for r in keep_meta_rows])
        if ws_meta.col_count < max_cols + 1:
            ws_meta.resize(rows=max(ws_meta.row_count, 50), cols=max_cols + 2)
        header_row = META_COLS[:7] + [f"xlsx_b64_{i}" for i in range(1, max_cols - 6)]
        final_meta_matrix = [header_row] + [r + [""] * (max_cols - len(r)) for r in keep_meta_rows]
        ws_meta.clear()
        ws_meta.update(values=final_meta_matrix, range_name="A1", value_input_option="RAW")

        # 2. 更新 Roster（保留既有員工自訂 PIN 碼，以及館長已手動調整之考核職位／題綱／一二層主管覆寫，避免重匯總部檔時洗回舊設定）
        ros_rows = ws_ros.get_all_values()
        existing_pins = {}
        existing_overrides = {}
        existing_mgr_overrides = {}
        keep_ros_rows = [ROSTER_COLS]
        for rr in ros_rows[1:]:
            if not any(rr):
                continue
            if str(rr[0]).strip() == period:
                eid_old = clean_emp_id(rr[3] if len(rr) > 3 else "")
                pin_old = str(rr[12] if len(rr) > 12 else "").strip()
                role_old = str(rr[8] if len(rr) > 8 else "").strip()
                l1_old = str(rr[10] if len(rr) > 10 else "").strip()
                l2_old = str(rr[11] if len(rr) > 11 else "").strip()
                schema_old = str(rr[13] if len(rr) > 13 else "").strip()
                if eid_old and pin_old:
                    existing_pins[eid_old] = pin_old
                if eid_old and role_old and schema_old:
                    existing_overrides[eid_old] = (role_old, schema_old)
                if eid_old and (l1_old or l2_old):
                    existing_mgr_overrides[eid_old] = (l1_old, l2_old)
            else:
                keep_ros_rows.append(rr[:len(ROSTER_COLS)] + [""] * max(0, len(ROSTER_COLS) - len(rr)))

        for r in roster:
            eid = r["emp_id"]
            pin_final = existing_pins.get(eid) or r["pin_code"]
            r["pin_code"] = pin_final
            role_final = r["eval_role"]
            schema_json_final = json.dumps(r["items_schema"], ensure_ascii=False)
            if eid in existing_overrides:
                ov_role, ov_schema = existing_overrides[eid]
                if ov_role != r["eval_role"]:
                    try:
                        r["items_schema"] = json.loads(ov_schema)
                        role_final = ov_role
                        r["eval_role"] = ov_role
                        schema_json_final = ov_schema
                    except Exception:
                        pass
            l1_final = r["l1_manager"]
            l2_final = r["l2_manager"]
            if eid in existing_mgr_overrides:
                ov_l1, ov_l2 = existing_mgr_overrides[eid]
                if ov_l1:
                    l1_final = ov_l1
                    r["l1_manager"] = ov_l1
                if ov_l2:
                    l2_final = ov_l2
                    r["l2_manager"] = ov_l2
            keep_ros_rows.append([
                period,
                r["seq"],
                r["sheet_name"],
                eid,
                r["name"],
                r["dept"],
                r["dept_short"],
                r["title"],
                role_final,
                r["hire_date"],
                l1_final,
                l2_final,
                pin_final,
                schema_json_final,
            ])
        ws_ros.clear()
        ws_ros.update(values=keep_ros_rows, range_name="A1", value_input_option="RAW")

        # 3. 差額匯入 Excel 內已填寫的分數與評語（如總部填回二層成績、或歷史考核匯入）
        imported_cnt = 0
        if import_prefilled_scores and parsed["prefilled_logs"]:
            existing_logs = load_eval_logs(period)
            comp_now = compile_period_state(roster, existing_logs)
            batch_to_append = []

            for pl in parsed["prefilled_logs"]:
                eid = pl["emp_id"]
                tier = pl["rater_tier"]
                cur_tier = (comp_now.get(eid) or {}).get(tier) or {}

                # 若設定僅吸回缺漏或有變動之層級，避免重複塞入相同紀錄
                if only_import_missing_or_newer and cur_tier.get("status") == "SUBMITTED":
                    if (
                        cur_tier.get("raw_scores") == pl["raw_scores"]
                        and cur_tier.get("feedback_category", "") == pl["feedback_category"]
                        and cur_tier.get("feedback_comment", "") == pl["feedback_comment"]
                        and cur_tier.get("gm_rec_category", "") == pl["gm_rec_category"]
                        and cur_tier.get("gm_rec_reason", "") == pl["gm_rec_reason"]
                    ):
                        continue

                batch_to_append.append([
                    str(uuid.uuid4())[:8],
                    now_tw,
                    period,
                    eid,
                    pl["emp_name"],
                    tier,
                    clean_emp_id(pl["rater_id"]),
                    pl["rater_name"],
                    pl["status"],
                    json.dumps(pl["raw_scores"], ensure_ascii=False),
                    pl["task_subtotal"] if pl["task_subtotal"] is not None else "",
                    pl["att_subtotal"] if pl["att_subtotal"] is not None else "",
                    pl["total_score"] if pl["total_score"] is not None else "",
                    pl["feedback_category"],
                    pl["feedback_comment"],
                    pl["gm_rec_category"],
                    pl["gm_rec_reason"],
                ])

            if batch_to_append:
                ws_log.append_rows(batch_to_append, value_input_option="RAW")
                imported_cnt = len(batch_to_append)

        clear_eval_caches()
        summary = {
            "period": period,
            "roster_count": len(roster),
            "imported_logs_count": imported_cnt,
            "hq_accounts": hq_accounts,
        }
        skip_6m_msg = f"；已自動排除未滿 6 個月不具考核資格：{', '.join(skipped_under_6m)}" if skipped_under_6m else ""
        return True, f"成功建立/更新「{period}」考核名單（共 {len(roster)} 人，自動吸回 {imported_cnt} 筆既有評核紀錄{skip_6m_msg}）", summary
    except Exception as e:
        return False, f"匯入失敗：{e}", {}


def update_period_settings(
    period: str,
    blind_self_first: bool | None = None,
    is_locked: bool | None = None,
    pin_updates: dict | None = None,
    hq_accounts: list | None = None,
) -> tuple[bool, str]:
    """更新期別全域規則（盲評順序開關、鎖定結算開關、員工或總部主管 PIN 碼調整）"""
    try:
        sh = _get_station_gspread_spreadsheet()
        now_tw = (datetime.datetime.now(datetime.timezone.utc) + datetime.timedelta(hours=8)).strftime("%Y-%m-%d %H:%M:%S")

        if blind_self_first is not None or is_locked is not None or hq_accounts is not None:
            ws_meta = _ensure_worksheet(sh, WS_META, META_COLS, rows=50)
            m_vals = ws_meta.get_all_values()
            for r_idx in range(1, len(m_vals)):
                row = m_vals[r_idx]
                if row and str(row[0]).strip() == str(period).strip():
                    while len(row) < len(META_COLS):
                        row.append("")
                    if blind_self_first is not None:
                        row[3] = "TRUE" if blind_self_first else "FALSE"
                    if is_locked is not None:
                        row[4] = "TRUE" if is_locked else "FALSE"
                    if hq_accounts is not None:
                        row[5] = json.dumps(hq_accounts, ensure_ascii=False)
                    row[6] = now_tw
                    ws_meta.update(values=[row[:7]], range_name=f"A{r_idx + 1}:G{r_idx + 1}", value_input_option="RAW")
                    break

        if pin_updates:
            ws_ros = _ensure_worksheet(sh, WS_ROSTER, ROSTER_COLS, rows=400)
            r_vals = ws_ros.get_all_values()
            changed = False
            for r_idx in range(1, len(r_vals)):
                row = r_vals[r_idx]
                if len(row) >= 13 and str(row[0]).strip() == str(period).strip():
                    eid = clean_emp_id(row[3])
                    if eid in pin_updates:
                        new_pin = str(pin_updates[eid]).strip()
                        if new_pin and row[12] != new_pin:
                            row[12] = new_pin
                            changed = True
            if changed:
                ws_ros.update(values=r_vals, range_name="A1", value_input_option="RAW")

        clear_eval_caches()
        return True, "設定已成功更新"
    except Exception as e:
        return False, str(e)


def archive_period_results(period: str, analytics_df: pd.DataFrame, lock_period: bool = True) -> tuple[bool, str]:
    """將當期成績正式寫入 eval_final_archive 歷年檔案櫃（支援跨年度對比），並可同時鎖定當期填報"""
    try:
        sh = _get_station_gspread_spreadsheet()
        ws_arc = _ensure_worksheet(sh, WS_ARCHIVE, ARCHIVE_COLS, rows=600)
        all_vals = ws_arc.get_all_values()
        keep_rows = [ARCHIVE_COLS]
        for r in all_vals[1:]:
            if not any(r):
                continue
            if str(r[0]).strip() != str(period).strip():
                keep_rows.append(r[:len(ARCHIVE_COLS)] + [""] * max(0, len(ARCHIVE_COLS) - len(r)))

        now_tw = (datetime.datetime.now(datetime.timezone.utc) + datetime.timedelta(hours=8)).strftime("%Y-%m-%d %H:%M:%S")
        for _, row in analytics_df.iterrows():
            def _clean_v(v):
                return "" if pd.isna(v) or v is None else v

            keep_rows.append([
                period,
                clean_emp_id(row["emp_id"]),
                row["name"],
                row["dept_short"],
                row["title"],
                row["eval_role"],
                row["hire_date"],
                row["l1_manager"],
                row["l2_manager"],
                _clean_v(row["self_total"]),
                _clean_v(row["l1_total"]),
                _clean_v(row["l2_total"]),
                _clean_v(row["mgr_avg"]),
                row["grade"],
                _clean_v(row["self_mgr_gap"]),
                row["l1_feedback_cat"],
                row["l1_feedback_text"],
                row["l2_feedback_cat"],
                row["l2_feedback_text"],
                row["gm_rec_cat"],
                row["gm_rec_reason"],
                now_tw,
            ])

        ws_arc.clear()
        ws_arc.update(values=keep_rows, range_name="A1", value_input_option="RAW")

        if lock_period:
            update_period_settings(period, is_locked=True)
        else:
            clear_eval_caches()

        return True, f"已將「{period}」共 {len(analytics_df)} 筆考核紀錄永久歸檔至歷年人事檔案櫃！"
    except Exception as e:
        return False, f"歸檔失敗：{e}"


def get_original_xlsx_for_period(period: str) -> bytes | None:
    metas = load_eval_periods_meta()
    for m in metas:
        if m["period"] == period:
            return _decompress_chunks_to_xlsx(m.get("_chunks", []), period=period)
    return _decompress_chunks_to_xlsx([], period=period)


def sync_eval_to_bonus_config(
    analytics_df: pd.DataFrame,
    employees_df: pd.DataFrame,
    cutoff_date: datetime.date,
    min_tenure_days: int = 180,
    exclude_names: tuple = ("余冠傑",),
) -> tuple[bool, str, pd.DataFrame]:
    """
    將考核中樞核定（或預估）分數一鍵同步至 Google Sheets `bonus_config` 頁籤，
    雙向對齊工號與姓名，自動過濾未滿 180 天年資與排除名單，無縫銜接『💰 獎金發放與試算系統』。
    """
    try:
        if analytics_df.empty:
            return False, "目前無考核成績可供同步。", pd.DataFrame()

        # 建立現有 employees 表的姓名 -> employee_id 對照（防止兩表工號格式差異）
        emp_name_to_id = {}
        emp_valid_ids = set()
        if employees_df is not None and not employees_df.empty and "employee_id" in employees_df.columns:
            for _, er in employees_df.iterrows():
                eid_e = clean_emp_id(er.get("employee_id", ""))
                nm_e = str(er.get("name", "")).strip()
                if eid_e:
                    emp_valid_ids.add(eid_e)
                if nm_e and eid_e:
                    emp_name_to_id[nm_e] = eid_e

        out_rows = []
        skipped_info = []
        cutoff_ts = pd.to_datetime(cutoff_date)

        for _, r in analytics_df.iterrows():
            nm = str(r["name"]).strip()
            eid = clean_emp_id(r["emp_id"])
            if nm in exclude_names:
                skipped_info.append(f"{nm}（管理職排除）")
                continue

            # 檢查年資 180 天門檻
            hd_dt = pd.to_datetime(r.get("hire_date", ""), errors="coerce")
            if pd.notna(hd_dt):
                t_days = (cutoff_ts - hd_dt).days
                if t_days < min_tenure_days:
                    skipped_info.append(f"{nm}（年資 {t_days} 天未滿 {min_tenure_days} 天）")
                    continue

            # 對齊 employees 表中的 employee_id
            mapped_eid = eid if (not emp_valid_ids or eid in emp_valid_ids) else emp_name_to_id.get(nm, eid)
            score = r["mgr_avg"] if pd.notna(r["mgr_avg"]) and r["mgr_avg"] is not None else 80.0

            out_rows.append({
                "employee_id": str(mapped_eid),
                "name": nm,
                "perf_score": excel_round(score, 1),
            })

        save_df = pd.DataFrame(out_rows)
        sh = _get_station_gspread_spreadsheet()
        ws_b = _ensure_worksheet(sh, "bonus_config", ["employee_id", "name", "perf_score"], rows=150)
        ws_b.clear()
        payload = [["employee_id", "name", "perf_score"]] + save_df.values.tolist()
        ws_b.update(values=payload, range_name="A1", value_input_option="RAW")

        skip_msg = f"（自動排除未達門檻／管理職：{', '.join(skipped_info)}）" if skipped_info else ""
        return True, f"成功同步 {len(save_df)} 位合格同仁考核分數至獎金試算池！{skip_msg}", save_df
    except Exception as e:
        return False, f"同步至 bonus_config 失敗：{e}", pd.DataFrame()
