# -*- coding: utf-8 -*-
"""
hr_eval_portal.py
路徒 PLUS 行旅（站前館）極簡專業線上績效考核專區 (?mode=eval)
====================================================================
V3 極簡 UX 重構重點：
1. 原生深淺色自適應（iOS 暗黑模式與亮色模式皆自然融洽，徹底告別黑底亮白塊與彩虹撞色）。
2. 零多餘 Emoji、字數精簡 70%，隱藏 Streamlit 原生頂部 Fork/GitHub 工具列。
3. 零鍵盤干擾：全面以原生 st.segmented_control 與 st.radio 取代 selectbox / number_input，手機單指點選完全不彈鍵盤。
4. 自評 2 小題採整數 5–10 點選直接平均（移除 .5 限制與微調滑桿）；平均 >=8.0 或 <=6.9 展開簡短必填事蹟欄。
5. 三頁分區（工作任務 / 核心態度 / 面談與送出）＋ 單行吸頂進度條，大幅減少長頁捲動煩躁感。
"""

import hashlib
import hmac
import html
import importlib
import pandas as pd
import streamlit as st

import hr_eval_engine as _hr_eval_engine_mod

if getattr(_hr_eval_engine_mod, "_ENGINE_V5_TAG", "") != "v5.4":
    _hr_eval_engine_mod = importlib.reload(_hr_eval_engine_mod)

from hr_eval_engine import (
    FEEDBACK_CATEGORIES,
    GM_REC_CATEGORIES,
    append_eval_submission,
    calculate_tier_scores,
    clean_emp_id,
    clear_eval_caches,
    combine_manager_feedback,
    compile_item_notes_into_summary,
    compile_period_state,
    compute_final_manager_summary,
    compute_grade,
    encode_interview_answers,
    estimate_bonus_points_for_emp,
    excel_round,
    extract_item_notes,
    extract_sub_scores,
    generate_gm_feedback_suggestions,
    get_cliff_edge_warning,
    get_interview_questions_for_emp,
    infer_feedback_category_from_text,
    load_eval_logs,
    load_eval_periods_meta,
    load_eval_roster,
    merge_scores_with_meta,
    parse_interview_answers,
    parse_valid_score,
    solve_target_tier_scores,
    split_manager_feedback,
)
import hr_eval_rpg as _hr_eval_rpg_mod

if getattr(_hr_eval_rpg_mod, "_RPG_UI_VERSION", "") != "v4.2":
    _hr_eval_rpg_mod = importlib.reload(_hr_eval_rpg_mod)

_PORTAL_V5_TAG = "v5.5"

from hr_eval_rpg import (
    build_line_share_card_text,
    build_personal_archive_text,
    compute_employee_rpg_profile,
    compute_guild_distribution,
    get_rpg_portrait_bytes,
    render_guild_codex_html,
    render_mmorpg_character_sheet_html,
)
from hr_eval_subitems import (
    MANAGER_SCORE_OPTIONS,
    RUBRIC_GUIDE_MANAGER,
    RUBRIC_GUIDE_STAFF,
    SUBITEM_SCORE_OPTIONS,
    get_subitems_for_kpi,
)


@st.cache_resource
def _get_live_draft_store() -> dict:
    """伺服器端跨重整草稿暫存（避免同仁誤按重新整理時遺失尚未送出的作答）"""
    return {}


def _get_portal_hmac_secret() -> bytes:
    salt = "roaders_plus_eval_portal_v4"
    try:
        adm = str(st.secrets.get("admin_password", "") or "")
        if adm:
            salt = f"{salt}:{adm}"
    except Exception:
        pass
    return salt.encode("utf-8")


def _make_auth_token(period: str, login_id: str, pin_code: str) -> str:
    lid = str(login_id or "").strip().upper()
    pin = str(pin_code or "").strip()
    msg = f"{period}|{lid}|{pin}".encode("utf-8")
    sig = hmac.new(_get_portal_hmac_secret(), msg, hashlib.sha256).hexdigest()[:14]
    return f"{lid}.{sig}"


def _verify_auth_token(
    token: str,
    period: str,
    roster: list[dict],
    hq_accounts: list[dict],
) -> dict | None:
    raw = str(token or "").strip()
    if "." not in raw:
        return None
    lid, _ = raw.split(".", 1)
    lid_u = lid.strip().upper()
    if not lid_u:
        return None

    for r in roster:
        if str(r.get("emp_id", "")).strip().upper() == lid_u:
            expected = _make_auth_token(period, r["emp_id"], str(r.get("pin_code", "")).strip())
            if hmac.compare_digest(expected, raw):
                return {
                    "login_id": r["emp_id"],
                    "name": r["name"],
                    "role_label": f"{r['dept_short']} · {r['eval_role']}",
                    "is_gm": (r["eval_role"] == "館長"),
                    "self_emp_id": r["emp_id"],
                }
            return None

    for hq in (hq_accounts or []):
        if str(hq.get("login_id", "")).strip().upper() == lid_u:
            expected = _make_auth_token(period, hq["login_id"], str(hq.get("pin_code", "")).strip())
            if hmac.compare_digest(expected, raw):
                return {
                    "login_id": hq["login_id"],
                    "name": hq["name"],
                    "role_label": hq.get("role_label", "總部評核主管"),
                    "is_gm": False,
                    "self_emp_id": None,
                }
            return None

    return None


def _inject_portal_css(hide_sidebar: bool = True):
    chrome_rule = (
        """
        [data-testid="stSidebar"],
        [data-testid="collapsedControl"],
        header[data-testid="stHeader"],
        [data-testid="stToolbar"],
        #MainMenu,
        footer {
            display: none !important;
        }
        .main .block-container {
            max-width: 720px !important;
            padding-top: 1.1rem !important;
            padding-bottom: 3.5rem !important;
            padding-left: 1.0rem !important;
            padding-right: 1.0rem !important;
            margin: 0 auto !important;
        }
        """
        if hide_sidebar
        else ""
    )
    st.markdown(
        f"""
<style>
{chrome_rule}
/* 極簡中性色系：自動適應系統亮色／iOS 暗黑模式，零視覺割裂 */
.ev-header {{
    padding-bottom: 12px;
    margin-bottom: 14px;
    border-bottom: 1px solid rgba(128, 128, 128, 0.22);
}}
.ev-brand {{
    font-size: 1.15rem;
    font-weight: 700;
    letter-spacing: 0.4px;
    color: var(--text-color);
    margin: 0;
}}
.ev-sub {{
    font-size: 0.84rem;
    color: var(--text-color);
    opacity: 0.65;
    margin: 2px 0 0 0;
}}
.ev-sticky {{
    position: sticky;
    top: 0;
    z-index: 90;
    background: var(--background-color);
    border-top: 1px solid rgba(128, 128, 128, 0.18);
    border-bottom: 1px solid rgba(128, 128, 128, 0.22);
    padding: 9px 2px;
    margin: 4px 0 14px 0;
    display: flex;
    justify-content: space-between;
    align-items: center;
    font-size: 0.88rem;
}}
.ev-rubric-strip {{
    background: var(--secondary-background-color);
    border: 1px solid rgba(128, 128, 128, 0.18);
    border-radius: 10px;
    padding: 10px 14px;
    margin: 8px 0 10px 0;
    font-size: 0.84rem;
    line-height: 1.55;
    color: var(--text-color);
}}
.ev-kpi-box {{
    border: 1px solid rgba(128, 128, 128, 0.22);
    border-radius: 12px;
    padding: 14px 16px 10px 16px;
    margin: 14px 0 8px 0;
    background: var(--secondary-background-color);
}}
.ev-kpi-head {{
    display: flex;
    justify-content: space-between;
    align-items: baseline;
    gap: 8px;
}}
.ev-kpi-title {{
    font-size: 0.98rem;
    font-weight: 700;
    color: var(--text-color);
}}
.ev-kpi-meta {{
    font-size: 0.78rem;
    color: var(--text-color);
    opacity: 0.6;
    white-space: nowrap;
}}
.ev-kpi-desc {{
    font-size: 0.82rem;
    color: var(--text-color);
    opacity: 0.7;
    margin-top: 4px;
    line-height: 1.45;
}}
.ev-ref-block {{
    margin-top: 8px;
    padding: 8px 10px;
    border-left: 2px solid rgba(128, 128, 128, 0.45);
    font-size: 0.81rem;
    color: var(--text-color);
    opacity: 0.85;
    line-height: 1.5;
}}
.ev-sub-title {{
    font-size: 0.86rem;
    font-weight: 600;
    color: var(--text-color);
    margin: 10px 0 2px 0;
}}
.ev-sub-prompt {{
    font-size: 0.81rem;
    color: var(--text-color);
    opacity: 0.68;
    margin: 0 0 6px 0;
    line-height: 1.4;
}}
.ev-avg-row {{
    display: flex;
    justify-content: space-between;
    align-items: center;
    font-size: 0.83rem;
    color: var(--text-color);
    opacity: 0.85;
    margin: 6px 0 4px 0;
}}
.ev-calib-strip {{
    background: var(--secondary-background-color);
    border: 1px solid rgba(128, 128, 128, 0.22);
    border-radius: 10px;
    padding: 9px 14px;
    margin-bottom: 10px;
    font-size: 0.84rem;
    color: var(--text-color);
}}
.ev-score-grid {{
    display: grid;
    grid-template-columns: repeat(2, minmax(0, 1fr));
    gap: 10px;
    margin: 10px 0 14px 0;
}}
.ev-score-box {{
    background: var(--secondary-background-color);
    border: 1px solid rgba(128, 128, 128, 0.22);
    border-radius: 10px;
    padding: 12px 14px;
}}
.ev-score-lbl {{
    font-size: 0.78rem;
    color: var(--text-color);
    opacity: 0.65;
}}
.ev-score-val {{
    font-size: 1.28rem;
    font-weight: 700;
    color: var(--text-color);
    margin-top: 2px;
}}
.ev-score-sub {{
    font-size: 0.76rem;
    color: var(--text-color);
    opacity: 0.62;
    margin-top: 2px;
}}
.ev-rpg-card {{
    background: var(--secondary-background-color);
    border: 1px solid rgba(128, 128, 128, 0.28);
    border-top: 3px solid rgba(217, 119, 6, 0.85);
    border-radius: 12px;
    padding: 16px 18px;
    margin: 8px 0 14px 0;
}}
.ev-rpg-top {{
    display: flex;
    justify-content: space-between;
    align-items: center;
    font-size: 0.78rem;
    color: var(--text-color);
    opacity: 0.68;
}}
.ev-rpg-name {{
    font-size: 1.35rem;
    font-weight: 800;
    color: var(--text-color);
    margin: 4px 0 2px 0;
}}
.ev-rpg-code {{
    font-size: 0.82rem;
    font-weight: 600;
    opacity: 0.65;
    margin-left: 6px;
}}
.ev-rpg-tag {{
    font-size: 0.86rem;
    color: var(--text-color);
    opacity: 0.88;
    line-height: 1.5;
    margin: 6px 0 10px 0;
}}
.ev-rpg-meta {{
    font-size: 0.8rem;
    color: var(--text-color);
    opacity: 0.72;
    margin-bottom: 10px;
}}
.ev-stat-row {{
    display: grid;
    grid-template-columns: 68px 1fr 34px;
    align-items: center;
    gap: 8px;
    margin: 5px 0;
    font-size: 0.8rem;
    color: var(--text-color);
}}
.ev-stat-track {{
    height: 7px;
    border-radius: 999px;
    background: rgba(128, 128, 128, 0.22);
    overflow: hidden;
}}
.ev-stat-fill {{
    height: 100%;
    border-radius: 999px;
    background: rgba(217, 119, 6, 0.85);
}}
.ev-guild-grid {{
    display: grid;
    grid-template-columns: repeat(auto-fill, minmax(145px, 1fr));
    gap: 8px;
    margin: 8px 0 10px 0;
}}
.ev-guild-cell {{
    background: var(--secondary-background-color);
    border: 1px solid rgba(128, 128, 128, 0.2);
    border-radius: 9px;
    padding: 9px 11px;
    display: flex;
    justify-content: space-between;
    align-items: center;
}}
.ev-guild-cell-me {{
    border: 1.5px solid rgba(217, 119, 6, 0.9);
}}
.ev-guild-nm {{
    font-size: 0.84rem;
    font-weight: 600;
    color: var(--text-color);
}}
.ev-guild-cd {{
    font-size: 0.72rem;
    color: var(--text-color);
    opacity: 0.58;
}}
.ev-guild-cnt {{
    font-size: 0.92rem;
    font-weight: 700;
    color: var(--text-color);
}}
.stButton > button {{
    min-height: 44px !important;
    border-radius: 8px !important;
    font-weight: 600 !important;
}}
</style>
        """,
        unsafe_allow_html=True,
    )


def _render_self_result_and_rpg_panel(
    period_meta: dict,
    target_emp: dict,
    compiled_emp_state: dict,
    full_roster: list[dict] | None,
    full_compiled_map: dict | None,
    key_prefix: str,
):
    """自評送出後呈現：個人分數回查 ＋ 專屬冒險者角色卡 ＋ 全館角色人數即時刷新 ＋ LINE 複製／存檔"""
    period = period_meta["period"]
    period_range = period_meta.get("period_range", "")
    cutoff_date = period_meta.get("cutoff_date", "2026-12-31")
    is_period_locked = bool(period_meta.get("is_locked", False))
    eid = target_emp["emp_id"]

    self_d = compiled_emp_state.get("SELF") or {}
    l1_d = compiled_emp_state.get("L1") or {}
    l2_d = compiled_emp_state.get("L2") or {}

    s_tot = self_d.get("total_score")
    fin = compute_final_manager_summary(l1_d.get("total_score"), l2_d.get("total_score"), target_emp.get("l2_manager", ""))

    # 1. 專屬 MMORPG 遊戲角色資訊介面（含繪製立繪、等級 EXP、專屬武裝、雙主動技與四維能力面板）
    rpg_prof = compute_employee_rpg_profile(target_emp, self_d, cutoff_date)
    if rpg_prof:
        st.markdown(
            render_mmorpg_character_sheet_html(period, target_emp, rpg_prof),
            unsafe_allow_html=True,
        )

    # 2. 個人分數回顧（含主管完評後可回查綜合核定分數）
    s_disp = f"{s_tot:.1f} 分" if s_tot is not None else "—"
    if fin["is_final"] or is_period_locked:
        if fin["mgr_avg"] is not None:
            m_disp = f"{fin['mgr_avg']:.1f} 分"
            m_sub = f"核定等第：{fin['grade']}（已完成主管綜合評核）"
        else:
            m_disp = "—"
            m_sub = "尚無主管評分紀錄"
    else:
        m_disp = "評核進行中"
        m_sub = "主管完評後，重新開啟此頁即可查閱綜合分數"

    st.markdown(
        f"""
        <div class="ev-score-grid">
            <div class="ev-score-box">
                <div class="ev-score-lbl">本人自評總分</div>
                <div class="ev-score-val">{html.escape(s_disp)}</div>
                <div class="ev-score-sub">送出時間：{html.escape(str(self_d.get('submitted_at') or '—'))}</div>
            </div>
            <div class="ev-score-box">
                <div class="ev-score-lbl">主管綜合核定分數</div>
                <div class="ev-score-val">{html.escape(m_disp)}</div>
                <div class="ev-score-sub">{html.escape(m_sub)}</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # 3. 全館冒險者公會立繪圖鑑與即時人數（可隨時刷新，零個人隱私外洩）
    if full_roster and full_compiled_map is not None:
        guild = compute_guild_distribution(full_roster, full_compiled_map, cutoff_date)
        my_cls_id = rpg_prof["class_id"] if rpg_prof else ""
        st.markdown(render_guild_codex_html(guild, my_cls_id), unsafe_allow_html=True)
        if st.button("重新整理全館各角色人數", key=f"{key_prefix}_{period}_{eid}_refresh_guild", use_container_width=True):
            clear_eval_caches()
            st.rerun()
        st.caption("僅統計全館各職業人數，不公開個人姓名與考核分數。")

    # 4. 轉出存檔與一鍵複製貼到 LINE
    st.markdown("<div style='height:6px;'></div>", unsafe_allow_html=True)
    share_tab, archive_tab = st.tabs(["複製角色卡貼到 LINE", "個人完整分數存檔"])
    with share_tab:
        if rpg_prof:
            st.caption("不含分數，點右上角複製鈕即可貼到 LINE 群組與夥伴分享；也可直接截圖上方角色介面或下載立繪。")
            share_txt = build_line_share_card_text(period, target_emp, rpg_prof)
            st.code(share_txt, language=None)
            portrait_bytes = get_rpg_portrait_bytes(rpg_prof["class_id"], thumb=False)
            if portrait_bytes:
                st.download_button(
                    label=f"下載「{rpg_prof['class_name']}」專屬角色立繪",
                    data=portrait_bytes,
                    file_name=f"{target_emp['name']}_{rpg_prof['class_name']}_角色立繪.webp",
                    mime="image/webp",
                    use_container_width=True,
                    key=f"{key_prefix}_{period}_{eid}_dl_portrait",
                )
    with archive_tab:
        st.caption("點右上角複製可貼到 LINE 記事本，或下載文字檔留存（主管完評後將同步顯示綜合分數）。")
        archive_txt = build_personal_archive_text(
            period=period,
            period_range=period_range,
            emp=target_emp,
            compiled_emp_state=compiled_emp_state,
            rpg_profile=rpg_prof,
            is_period_locked=is_period_locked,
        )
        st.code(archive_txt, language=None)
        st.download_button(
            label="下載個人考核存檔 (.txt)",
            data=archive_txt.encode("utf-8"),
            file_name=f"{period}_{target_emp['name']}_考核存檔.txt",
            mime="text/plain",
            use_container_width=True,
            key=f"{key_prefix}_{period}_{eid}_dl_archive",
        )


def _needs_evidence_reason(score: float | None) -> str:
    """依站前館尺規：>=8.0 必填具體亮點/特質、<=6.9 必填具體不足/待改善處"""
    if score is None:
        return ""
    if score >= 9.0:
        return "HIGH9"
    if score >= 8.0:
        return "HIGH8"
    if score <= 6.9:
        return "LOW6"
    return ""


def _fmt_clean_num(x: float) -> str:
    return f"{int(x)}" if float(x).is_integer() else f"{x:.1f}"


def render_four_tier_score_banner(
    target_emp: dict,
    self_total: float | None,
    l1_total: float | None,
    l2_total: float | None,
    self_status: str = "",
    l1_status: str = "",
    l2_status: str = "",
    hide_l2: bool = False,
    cutoff_date_str: str = "2026-12-31",
    show_bonus_hint: bool = False,
) -> str:
    """
    全系統統一「四層計分明確看板」HTML（深淺色自適應、零空行防 Markdown 誤判）：
      ① 同仁自評（僅供參考，不計入正式分）
      ② 第一層主管分數
      ③ 第二層主管分數（一層副組長檢視時可盲評遮罩）
      ④ 現場正式核定分數（一、二層平均，不含自評）＋ 等第 ＋ 懸崖邊界微提醒
    """
    l1_name = str(target_emp.get("l1_manager") or "第一層")
    l2_name = str(target_emp.get("l2_manager") or "第二層")

    s_val = f"{self_total:.1f}" if self_total is not None else "—"
    l1_val = f"{l1_total:.1f}" if l1_total is not None else "—"

    if hide_l2:
        l2_val = "不公開"
        l2_sub = f"{l2_name}（盲評隔離）"
        fin = compute_final_manager_summary(l1_total, None, l2_name)
    else:
        l2_val = f"{l2_total:.1f}" if l2_total is not None else "—"
        l2_sub = f"{l2_name} · {l2_status or ('已評' if l2_total is not None else '待評')}"
        fin = compute_final_manager_summary(l1_total, l2_total, l2_name)

    s_sub = f"參考不計分 · {self_status or ('已交' if self_total is not None else '未填')}"
    l1_sub = f"{l1_name} · {l1_status or ('已評' if l1_total is not None else '待評')}"

    if fin["mgr_avg"] is not None:
        if hide_l2:
            off_val = f"{fin['mgr_avg']:.1f}"
            off_grade = fin["grade"]
            off_sub = f"一層暫估（{off_grade}）· 待二層複評平均"
        elif fin["is_final"]:
            off_val = f"{fin['mgr_avg']:.1f}"
            off_grade = fin["grade"]
            off_sub = f"現場正式成績（{off_grade}）· 一二層平均"
        else:
            off_val = f"{fin['mgr_avg']:.1f}"
            off_grade = fin["grade"]
            off_sub = f"單層暫估（{off_grade}）· 尚未雙層完評"
    else:
        off_val = "—"
        off_sub = "一、二層平均（不含自評）"

    cliff_msg = "" if hide_l2 else get_cliff_edge_warning(fin["mgr_avg"])
    cliff_html = (
        f"<div style='margin-top:4px;font-size:0.74rem;color:#d97706;font-weight:700;'>臨界提醒：{html.escape(cliff_msg)}</div>"
        if cliff_msg
        else ""
    )

    bonus_html = ""
    if show_bonus_hint and not hide_l2 and fin["mgr_avg"] is not None:
        b_est = estimate_bonus_points_for_emp(target_emp, fin["mgr_avg"], cutoff_date_str)
        if b_est["eligible"] and b_est["total_pts"] is not None:
            bonus_html = (
                f"<div style='margin-top:3px;font-size:0.72rem;opacity:0.78;'>"
                f"獎金點數預估：{b_est['total_pts']:.2f} 點（基底 {b_est['base_pts']:.2f} × {fin['mgr_avg']:.1f}%）</div>"
            )

    raw_html = f"""
    <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(145px,1fr));gap:8px;margin:8px 0 12px 0;">
        <div style="background:var(--secondary-background-color);border:1px solid rgba(128,128,128,0.22);border-top:3px solid rgba(148,163,184,0.85);border-radius:10px;padding:10px 12px;">
            <div style="font-size:0.74rem;opacity:0.7;font-weight:600;">① 同仁自評</div>
            <div style="font-size:1.25rem;font-weight:800;margin-top:2px;">{html.escape(s_val)}<span style="font-size:0.75rem;font-weight:500;opacity:0.65;"> 分</span></div>
            <div style="font-size:0.72rem;opacity:0.65;margin-top:2px;">{html.escape(s_sub)}</div>
        </div>
        <div style="background:var(--secondary-background-color);border:1px solid rgba(128,128,128,0.22);border-top:3px solid #3b82f6;border-radius:10px;padding:10px 12px;">
            <div style="font-size:0.74rem;opacity:0.7;font-weight:600;">② 第一層主管</div>
            <div style="font-size:1.25rem;font-weight:800;margin-top:2px;">{html.escape(l1_val)}<span style="font-size:0.75rem;font-weight:500;opacity:0.65;"> 分</span></div>
            <div style="font-size:0.72rem;opacity:0.65;margin-top:2px;">{html.escape(l1_sub)}</div>
        </div>
        <div style="background:var(--secondary-background-color);border:1px solid rgba(128,128,128,0.22);border-top:3px solid #06b6d4;border-radius:10px;padding:10px 12px;">
            <div style="font-size:0.74rem;opacity:0.7;font-weight:600;">③ 第二層主管</div>
            <div style="font-size:1.25rem;font-weight:800;margin-top:2px;">{html.escape(l2_val)}<span style="font-size:0.75rem;font-weight:500;opacity:0.65;">{'' if hide_l2 else ' 分'}</span></div>
            <div style="font-size:0.72rem;opacity:0.65;margin-top:2px;">{html.escape(l2_sub)}</div>
        </div>
        <div style="background:var(--secondary-background-color);border:1.5px solid rgba(245,158,11,0.75);border-top:3px solid #f59e0b;border-radius:10px;padding:10px 12px;">
            <div style="font-size:0.74rem;color:#d97706;font-weight:800;">④ 現場正式核定分數</div>
            <div style="font-size:1.3rem;font-weight:800;margin-top:2px;">{html.escape(off_val)}<span style="font-size:0.76rem;font-weight:600;opacity:0.75;"> 分</span></div>
            <div style="font-size:0.72rem;opacity:0.78;margin-top:2px;">{html.escape(off_sub)}</div>
            {cliff_html}
            {bonus_html}
        </div>
    </div>
    """
    return "\n".join(line.strip() for line in raw_html.splitlines() if line.strip())


def render_supervisor_calibration_strip(targets: list[dict], rater_tier: str, compiled_map: dict):
    """極簡主管給分校準列（無多餘符號與刺眼顏色）"""
    scored = []
    done_cnt = 0
    for t in targets:
        td = (compiled_map.get(t["emp_id"], {}).get(rater_tier) or {})
        if td.get("status") == "SUBMITTED":
            done_cnt += 1
        if td.get("total_score") is not None:
            scored.append(float(td["total_score"]))

    if scored:
        avg_sc = excel_round(sum(scored) / len(scored), 1)
        if avg_sc >= 85.0:
            note = "（均分偏高，請確認 8.0 以上皆具具體事蹟）"
        elif avg_sc < 73.0:
            note = "（均分偏嚴，請對照 7.0–7.9 稱職基準）"
        else:
            note = "（落於健康區間 76–84）"
        avg_txt = f"平均 <b>{avg_sc:.1f}</b> 分（{min(scored):.1f}–{max(scored):.1f}）{note}"
    else:
        avg_txt = "尚無已評分數（參考區間 76–84 分）"

    st.markdown(
        f"<div class='ev-calib-strip'>已完評 <b>{done_cnt}/{len(targets)}</b> 位 ｜ {avg_txt}</div>",
        unsafe_allow_html=True,
    )


# ==============================================================================
# 共用單人評核表單元件（極簡無符號、零鍵盤干擾、三頁分區）
# ==============================================================================
def render_evaluation_form_card(
    period_meta: dict,
    target_emp: dict,
    rater_tier: str,
    rater_id: str,
    rater_name: str,
    compiled_emp_state: dict,
    allow_gm_rec: bool = False,
    key_prefix: str = "evf",
    full_roster: list[dict] | None = None,
    full_compiled_map: dict | None = None,
):
    period = period_meta["period"]
    is_period_locked = bool(period_meta.get("is_locked", False))
    blind_self_first = bool(period_meta.get("blind_self_first", True))

    eid = target_emp["emp_id"]
    emp_name = target_emp["name"]
    eval_role = target_emp.get("eval_role", "")
    items_schema = target_emp.get("items_schema", [])

    cur_tier_data = compiled_emp_state.get(rater_tier) or {}
    self_data = compiled_emp_state.get("SELF") or {}
    l1_data = compiled_emp_state.get("L1") or {}
    l2_data = compiled_emp_state.get("L2") or {}
    gm_data = compiled_emp_state.get("GM_REC") or {}

    is_submitted = cur_tier_data.get("status") == "SUBMITTED"
    read_only = is_submitted or is_period_locked
    gm_skip_item_ev = bool(allow_gm_rec and rater_tier in ("L1", "L2"))

    # 盲評順序卡控
    if rater_tier in ("L1", "L2") and blind_self_first and self_data.get("status") != "SUBMITTED":
        st.info(
            f"同仁 {emp_name}（{eid}）尚未送出自評表。依規則須待同仁完成自評後再進行主管評核。"
        )
        return

    # 一層未完評提醒（二層不硬擋但清楚告知）
    if rater_tier == "L2" and l1_data.get("status") != "SUBMITTED":
        st.warning(f"提醒：第一層主管（{target_emp['l1_manager']}）尚未送出初評，建議待初評完成後再複評。")

    tier_text = {
        "SELF": "本人自評",
        "L1": f"第一層評核（{target_emp['l1_manager']}）",
        "L2": f"第二層複評（{target_emp['l2_manager']}）",
    }.get(rater_tier, rater_tier)

    # 極簡受評人基本資料
    st.markdown(
        f"""
        <div style="display:flex;flex-wrap:wrap;justify-content:space-between;align-items:baseline;gap:6px;margin-bottom:4px;">
            <span style="font-size:1.05rem;font-weight:700;">{html.escape(emp_name)}</span>
            <span style="font-size:0.82rem;opacity:0.68;">{html.escape(eid)} · {html.escape(target_emp['dept_short'])} · {html.escape(eval_role)} · {html.escape(tier_text)}</span>
        </div>
        """,
        unsafe_allow_html=True,
    )

    if is_period_locked:
        st.info("本期考核已結算鎖定，目前為唯讀狀態。")
    elif is_submitted:
        st.success(f"已於 {cur_tier_data.get('submitted_at', '')} 送出完成。如需修改請聯繫館長退回草稿。")

    # 自評已送出時，優先呈現分數回查、專屬 RPG 角色卡、全館角色人數與 LINE 存檔
    is_self_done_view = (rater_tier == "SELF" and is_submitted)
    if is_self_done_view:
        _render_self_result_and_rpg_panel(
            period_meta=period_meta,
            target_emp=target_emp,
            compiled_emp_state=compiled_emp_state,
            full_roster=full_roster,
            full_compiled_map=full_compiled_map,
            key_prefix=key_prefix,
        )
        st.divider()
        st.markdown("##### 已送出自評明細檢視（唯讀）")
    else:
        # 精簡單行評分基準（預設不展開長文）
        ev_rule_note = (
            "館長評核模式：全分數區間（含 ≥8.0 與 ≤6.9）皆免填逐題說明；主管反饋與整體總結亦為選填。"
            if gm_skip_item_ev
            else "單項平均達 8.0 以上或 6.9 以下時，須簡述具體案例或待改善處。"
        )
        st.markdown(
            "<div class='ev-rubric-strip'>"
            "<b>評分基準</b>　5–6 待改善 ｜ 7 稱職達標 ｜ 8 優良超出 ｜ 9–10 標竿突破<br/>"
            f"<span style='opacity:0.72;'>{ev_rule_note}</span>"
            "</div>",
            unsafe_allow_html=True,
        )
        with st.expander("查看評分舉例說明", expanded=False):
            st.markdown(RUBRIC_GUIDE_STAFF if rater_tier == "SELF" else RUBRIC_GUIDE_MANAGER)

    # 主管批閱端頂部「四層計分明確看板」預留位（會隨下方點選即時更新）
    four_tier_placeholder = st.empty()

    # 頂部單行吸頂進度與總分條
    sticky_placeholder = st.empty()

    draft_store = _get_live_draft_store()
    draft_key = (period, eid, rater_tier)
    mem_draft = (draft_store.get(draft_key) or {}) if not read_only else {}

    saved_raw = dict(cur_tier_data.get("raw_scores") or {})
    saved_notes = extract_item_notes(saved_raw)
    saved_subs = extract_sub_scores(saved_raw)

    if mem_draft:
        if mem_draft.get("scores"):
            saved_raw.update(mem_draft["scores"])
        if mem_draft.get("notes"):
            saved_notes.update(mem_draft["notes"])
        if mem_draft.get("subs"):
            for sk_k, sk_v in mem_draft["subs"].items():
                if isinstance(sk_v, dict):
                    saved_subs[sk_k] = {**(saved_subs.get(sk_k) or {}), **sk_v}

    self_raw = self_data.get("raw_scores") or {}
    self_notes = extract_item_notes(self_raw)
    self_subs = extract_sub_scores(self_raw)
    l1_raw = l1_data.get("raw_scores") or {}
    l1_notes = extract_item_notes(l1_raw)

    # 主管端一鍵快速帶入按鈕（純按鈕，零鍵盤干擾）
    if not read_only and rater_tier in ("L1", "L2"):
        has_l1_copy = (rater_tier == "L2") and any(parse_valid_score(l1_raw.get(it["key"])) is not None for it in items_schema if not it.get("optional"))
        if has_l1_copy:
            qb1, qb2, qb3 = st.columns([1.0, 1.0, 1.4])
        else:
            qb1, qb2, _ = st.columns([1.2, 1.2, 1.6])
            qb3 = None

        if qb1.button("空白題先帶入 7.0", key=f"{key_prefix}_{period}_{eid}_{rater_tier}_qf70", use_container_width=True):
            for it in items_schema:
                if not it.get("optional"):
                    wk = f"{key_prefix}_{period}_{eid}_{rater_tier}_sc_{it['key']}"
                    if st.session_state.get(wk) is None:
                        st.session_state[wk] = 7.0
            st.rerun()
        if qb2.button("空白題先帶入 7.5", key=f"{key_prefix}_{period}_{eid}_{rater_tier}_qf75", use_container_width=True):
            for it in items_schema:
                if not it.get("optional"):
                    wk = f"{key_prefix}_{period}_{eid}_{rater_tier}_sc_{it['key']}"
                    if st.session_state.get(wk) is None:
                        st.session_state[wk] = 7.5
            st.rerun()
        if qb3 is not None and qb3.button(
            f"一鍵複製一層（{target_emp['l1_manager']}）各題分數當草稿",
            key=f"{key_prefix}_{period}_{eid}_{rater_tier}_qfcopyl1",
            use_container_width=True,
        ):
            for it in items_schema:
                if not it.get("optional"):
                    l1_v = parse_valid_score(l1_raw.get(it["key"]))
                    if l1_v is not None:
                        wk = f"{key_prefix}_{period}_{eid}_{rater_tier}_sc_{it['key']}"
                        st.session_state[wk] = float(l1_v)
            st.toast(f"已帶入第一層（{target_emp['l1_manager']}）各題分數作為微調起點")
            st.rerun()

    # ==========================================================================
    # 館長專屬：目標現場正式平均分 → 自動反推 14 題配分器（嚴格限 allow_gm_rec=True）
    # ==========================================================================
    if allow_gm_rec and not read_only and rater_tier in ("L1", "L2"):
        undo_key = f"{key_prefix}_{period}_{eid}_{rater_tier}_solver_undo"
        with st.expander("🎯 館長專屬：目標現場正式平均分 → 自動反推 14 題配分器", expanded=False):
            req_items_s = [it for it in items_schema if not it.get("optional")]
            l1_tot_ref = l1_data.get("total_score")
            if rater_tier == "L2" and l1_tot_ref is None:
                st.info(f"第一層主管（{target_emp['l1_manager']}）尚未送出分數，須待一層有分數後方可依公式 (一層+二層)/2 精準反推。")
            else:
                st.caption("設定您希望這位同仁最終「現場正式核定分數（一、二層平均）」的落點，系統將依原版 Excel 逐題四捨五入規則精準反推您的 14 題建議配分（預覽確認後才會寫入）。")

                t_inp_key = f"{key_prefix}_{period}_{eid}_{rater_tier}_target_avg"
                default_target = 80.0
                if l1_tot_ref is not None:
                    default_target = excel_round(max(65.0, min(95.0, round(float(l1_tot_ref) * 2) / 2.0)), 1)
                if t_inp_key not in st.session_state:
                    st.session_state[t_inp_key] = float(default_target)

                # 快速等第目標按鈕
                q_t1, q_t2, q_t3, q_t4, q_t5 = st.columns(5)
                for q_col, q_val, q_lbl in [
                    (q_t1, 75.0, "75.0 乙"),
                    (q_t2, 78.0, "78.0 乙+"),
                    (q_t3, 80.0, "80.0 甲"),
                    (q_t4, 85.0, "85.0 甲+"),
                    (q_t5, 90.0, "90.0 優"),
                ]:
                    if q_col.button(q_lbl, key=f"{t_inp_key}_btn_{q_val}", use_container_width=True):
                        st.session_state[t_inp_key] = float(q_val)
                        st.rerun()

                sc1, sc2 = st.columns([1.2, 1.2])
                target_final_val = sc1.number_input(
                    "目標現場正式平均分（一、二層平均）",
                    min_value=50.0,
                    max_value=100.0,
                    step=0.5,
                    format="%.1f",
                    key=t_inp_key,
                )

                if rater_tier == "L2":
                    peer_score_val = float(l1_tot_ref)
                    sc2.markdown(
                        f"<div style='padding:8px 10px;border-radius:8px;background:var(--secondary-background-color);"
                        f"border:1px solid rgba(128,128,128,0.22);margin-top:22px;font-size:0.84rem;'>"
                        f"第一層（{html.escape(target_emp['l1_manager'])}）分數：<b>{peer_score_val:.1f} 分</b></div>",
                        unsafe_allow_html=True,
                    )
                else:
                    peer_l2_saved = l2_data.get("total_score")
                    peer_score_val = sc2.number_input(
                        f"預期第二層（{target_emp['l2_manager']}）分數（預設同分）",
                        min_value=50.0,
                        max_value=100.0,
                        value=float(peer_l2_saved) if peer_l2_saved is not None else float(target_final_val),
                        step=0.5,
                        format="%.1f",
                        key=f"{key_prefix}_{period}_{eid}_L1_peer_est",
                    )

                opt_c1, opt_c2 = st.columns([1.4, 1.0])
                solve_mode = opt_c1.radio(
                    "配分策略",
                    options=["profile", "flat"],
                    format_func=lambda m: "保留強弱輪廓平移（推薦）" if m == "profile" else "均勻基準微調",
                    horizontal=True,
                    key=f"{key_prefix}_{period}_{eid}_{rater_tier}_solve_mode",
                )
                allow_tenth = opt_c2.checkbox(
                    "允許 0.1 分微調（確保 100% 零尾差）",
                    value=True,
                    key=f"{key_prefix}_{period}_{eid}_{rater_tier}_allow_tenth",
                )

                # 收集基底分數：優先用目前草稿，若未填齊且為 L2 則以 L1 分數作強弱輪廓基底
                cur_state_scores = {
                    it["key"]: parse_valid_score(st.session_state.get(f"{key_prefix}_{period}_{eid}_{rater_tier}_sc_{it['key']}"))
                    for it in req_items_s
                }
                cur_state_clean = {k: v for k, v in cur_state_scores.items() if v is not None}
                if len(cur_state_clean) == len(req_items_s):
                    solver_base = cur_state_clean
                    base_desc = "目前草稿分數"
                elif rater_tier == "L2" and sum(1 for it in req_items_s if parse_valid_score(l1_raw.get(it["key"])) is not None) == len(req_items_s):
                    solver_base = {it["key"]: float(parse_valid_score(l1_raw.get(it["key"]))) for it in req_items_s}
                    base_desc = f"第一層（{target_emp['l1_manager']}）強弱輪廓"
                else:
                    solver_base = cur_state_clean
                    base_desc = "稱職均線基準"

                solved = solve_target_tier_scores(
                    items_schema=items_schema,
                    target_final_score=float(target_final_val),
                    peer_tier_score=peer_score_val,
                    base_scores=solver_base,
                    mode=solve_mode,
                    allow_fine_tenth=bool(allow_tenth),
                )

                if not solved["feasible"]:
                    st.error(solved["reason"])
                else:
                    m1, m2, m3 = st.columns(3)
                    m1.metric(
                        "本層反推目標總分",
                        f"{solved['solved_my_total']:.1f} 分",
                        delta=f"與另一層差 {solved['diff_from_peer']:+.1f}" if solved["diff_from_peer"] is not None else None,
                    )
                    m2.metric(
                        "套用後現場正式平均",
                        f"{solved['resulting_final_avg']:.1f} 分（{solved['resulting_grade']}）",
                        delta="精準命中 0.0 誤差" if solved["exact_hit"] else f"差 {solved['resulting_final_avg'] - target_final_val:+.1f}",
                    )
                    b_prev = estimate_bonus_points_for_emp(target_emp, solved["resulting_final_avg"], period_meta.get("cutoff_date", "2026-12-31"))
                    if b_prev["eligible"] and b_prev["total_pts"] is not None:
                        m3.metric(
                            "對應獎金點數預估",
                            f"{b_prev['total_pts']:.2f} 點",
                            delta=f"每 ±1 分 ≈ ±{b_prev['per_1pt_delta']:.2f} 點",
                        )
                    else:
                        m3.metric("對應獎金點數", "不計入", delta=b_prev.get("reason", ""))

                    if solved["divergence_warning"]:
                        st.warning(
                            f"⚠️ 紅隊提醒：此目標將使一、二層分數落差達 **{abs(solved['diff_from_peer']):.1f} 分（≥ 5.0 分分歧線）**，"
                            f"建議先與 {target_emp['l1_manager'] if rater_tier == 'L2' else target_emp['l2_manager']} 確認對焦，再決定是否套用。"
                        )

                    ev_warn_list = [] if gm_skip_item_ev else solved["evidence_items"]
                    if ev_warn_list:
                        ev_list_txt = "、".join(f"{x['seq']}.{x['title']}({x['score']:.1f})" for x in ev_warn_list[:6])
                        more_ev = f" 等共 {len(ev_warn_list)} 題" if len(ev_warn_list) > 6 else ""
                        st.caption(f"事蹟提醒：套用後有 {len(ev_warn_list)} 題達 ≥8.0 或 ≤6.9（{ev_list_txt}{more_ev}），送出前須補寫簡短說明。")

                    # 展開 14 題預覽明細
                    prev_rows = []
                    for it in req_items_s:
                        k = it["key"]
                        old_v = cur_state_clean.get(k)
                        l1_v = parse_valid_score(l1_raw.get(k)) if rater_tier == "L2" else None
                        new_v = solved["solved_scores"][k]
                        if new_v >= 8.0:
                            flag_txt = "優良(免填)" if gm_skip_item_ev else "需事蹟(≥8.0)"
                        elif new_v <= 6.9:
                            flag_txt = "待改善(免填)" if gm_skip_item_ev else "需說明(≤6.9)"
                        else:
                            flag_txt = "稱職區"
                        row_d = {
                            "題目": f"{it['seq']}.{it['title']}",
                            "權重": f"{int(round(float(it['weight']) * 100))}%",
                            "目前草稿": f"{old_v:.1f}" if old_v is not None else "—",
                            "反推建議分": f"{new_v:.1f}",
                            "門檻": flag_txt,
                        }
                        if rater_tier == "L2":
                            row_d["一層分"] = f"{l1_v:.1f}" if l1_v is not None else "—"
                        prev_rows.append(row_d)
                    st.caption(f"配分基底：{base_desc}")
                    st.dataframe(pd.DataFrame(prev_rows), use_container_width=True, hide_index=True, height=220)

                    ab1, ab2 = st.columns([1.4, 1.0])
                    if ab1.button(
                        f"✅ 一鍵套用配分（本層 {solved['solved_my_total']:.1f} → 正式 {solved['resulting_final_avg']:.1f}）",
                        type="primary",
                        key=f"{key_prefix}_{period}_{eid}_{rater_tier}_apply_solver",
                        use_container_width=True,
                    ):
                        # 備份套用前草稿以支援一鍵復原
                        st.session_state[undo_key] = {
                            it["key"]: st.session_state.get(f"{key_prefix}_{period}_{eid}_{rater_tier}_sc_{it['key']}")
                            for it in req_items_s
                        }
                        for k_s, v_s in solved["solved_scores"].items():
                            st.session_state[f"{key_prefix}_{period}_{eid}_{rater_tier}_sc_{k_s}"] = float(v_s)
                        st.toast(f"已套用反推配分！現場正式平均預計為 {solved['resulting_final_avg']:.1f} 分（{solved['resulting_grade']}）")
                        st.rerun()

                    if st.session_state.get(undo_key) is not None:
                        if ab2.button("↩️ 復原套用前分數", key=f"{key_prefix}_{period}_{eid}_{rater_tier}_undo_solver", use_container_width=True):
                            prev_bk = st.session_state.pop(undo_key, {})
                            for k_b, v_b in prev_bk.items():
                                st.session_state[f"{key_prefix}_{period}_{eid}_{rater_tier}_sc_{k_b}"] = v_b
                            st.toast("已還原至套用前分數")
                            st.rerun()

    live_scores = {}
    live_notes = {}
    live_subs = {}

    def _render_single_item(it: dict):
        k = it["key"]
        w_pct = int(round(float(it["weight"]) * 100))
        w_key = f"{key_prefix}_{period}_{eid}_{rater_tier}_sc_{k}"
        n_key = f"{key_prefix}_{period}_{eid}_{rater_tier}_nt_{k}"
        sub_defs = get_subitems_for_kpi(eval_role, it["title"], it.get("desc", "")) if it["section"] != "bonus" else []

        init_v = parse_valid_score(saved_raw.get(k))
        if w_key not in st.session_state:
            st.session_state[w_key] = float(init_v) if init_v is not None else None
        if n_key not in st.session_state:
            st.session_state[n_key] = str(saved_notes.get(k, "") or "")

        # 主管端精簡參考區（顯示同仁自評＋小題明細＋自舉案例＋一層評分）
        ref_html = ""
        if rater_tier in ("L1", "L2"):
            ref_lines = []
            s_v = parse_valid_score(self_raw.get(k))
            cur_v_prev = parse_valid_score(st.session_state.get(w_key))
            head_parts = []
            if s_v is not None:
                s_sub_k = self_subs.get(k) if isinstance(self_subs.get(k), dict) else None
                sub_txt = ""
                if s_sub_k and sub_defs:
                    ps = [f"{sd['label']} {_fmt_clean_num(float(s_sub_k[sd['sub_key']]))}" for sd in sub_defs if s_sub_k.get(sd["sub_key"]) is not None]
                    if ps:
                        sub_txt = f"（{' / '.join(ps)}）"
                head_parts.append(f"自評 <b>{s_v:.1f}</b>{html.escape(sub_txt)}")
            if rater_tier == "L2":
                l1_v = parse_valid_score(l1_raw.get(k))
                if l1_v is not None:
                    head_parts.append(f"一層 {html.escape(target_emp['l1_manager'])} <b>{l1_v:.1f}</b>")
            if s_v is not None and cur_v_prev is not None and abs(cur_v_prev - s_v) >= 2.0:
                diff = excel_round(cur_v_prev - s_v, 1)
                head_parts.append(f"<b>與自評差 {diff:+.1f}</b>")
            if head_parts:
                ref_lines.append(" ｜ ".join(head_parts))

            s_note_txt = str(self_notes.get(k) or "").strip()
            if s_note_txt:
                ref_lines.append(f"自評案例：{html.escape(s_note_txt)}")
            if rater_tier == "L2":
                l1_note_txt = str(l1_notes.get(k) or "").strip()
                if l1_note_txt:
                    ref_lines.append(f"一層事蹟：{html.escape(l1_note_txt)}")

            if ref_lines:
                ref_html = f"<div class='ev-ref-block'>{'<br/>'.join(ref_lines)}</div>"

        # 自評端不重複顯示冗長官方原描述（由 2 小題精準說明）；主管端保留原描述供對照
        desc_html = f"<div class='ev-kpi-desc'>{html.escape(it['desc'])}</div>" if rater_tier != "SELF" else ""

        st.markdown(
            f"""
            <div class="ev-kpi-box">
                <div class="ev-kpi-head">
                    <span class="ev-kpi-title">{html.escape(str(it['seq']))}. {html.escape(it['title'])}</span>
                    <span class="ev-kpi-meta">權重 {w_pct}%</span>
                </div>
                {desc_html}
                {ref_html}
            </div>
            """,
            unsafe_allow_html=True,
        )

        # ---- 自評階段：2 小題整數 5–10 純點擊按鈕，直接算平均（無滑桿、零鍵盤彈出）----
        if rater_tier == "SELF" and sub_defs:
            saved_k_sub = saved_subs.get(k) if isinstance(saved_subs.get(k), dict) else {}
            sub_vals = {}

            for idx_s, sd in enumerate(sub_defs):
                sk = sd["sub_key"]
                sub_wkey = f"{key_prefix}_{period}_{eid}_SELF_sub_{k}_{sk}"
                if sub_wkey not in st.session_state:
                    sv_init = parse_valid_score(saved_k_sub.get(sk))
                    sv_int = int(round(sv_init)) if sv_init is not None else None
                    st.session_state[sub_wkey] = sv_int if sv_int in SUBITEM_SCORE_OPTIONS else None

                st.markdown(
                    f"<div class='ev-sub-title'>{it['seq']}-{idx_s + 1} {html.escape(sd['label'])}</div>"
                    f"<div class='ev-sub-prompt'>{html.escape(sd['prompt'])}</div>",
                    unsafe_allow_html=True,
                )
                chosen_s = st.segmented_control(
                    label=f"{it['seq']}-{idx_s + 1} {sd['label']}",
                    options=SUBITEM_SCORE_OPTIONS,
                    selection_mode="single",
                    format_func=lambda x: str(x),
                    disabled=read_only,
                    key=sub_wkey,
                    label_visibility="collapsed",
                    width="stretch",
                )
                if chosen_s is not None:
                    sub_vals[sk] = float(chosen_s)

            if sub_vals:
                live_subs[k] = sub_vals

            if len(sub_vals) == 2:
                clean_v = excel_round((sub_vals["s1"] + sub_vals["s2"]) / 2.0, 1)
                st.session_state[w_key] = clean_v
                w_pts = excel_round(clean_v * float(it["weight"]) * 10, 1)
                st.markdown(
                    f"<div class='ev-avg-row'><span>兩題平均 <b>{clean_v:.1f} 分</b></span><span style='opacity:0.65;'>加權 {w_pts:.1f} / {w_pct}</span></div>",
                    unsafe_allow_html=True,
                )
            else:
                clean_v = None
                st.session_state[w_key] = None
        else:
            # ---- 主管批閱端（與選填加分項）：純點擊按鈕群組，零鍵盤干擾 ----
            opts = [5.0, 6.0, 7.0, 8.0, 9.0, 10.0] if it["section"] == "bonus" else MANAGER_SCORE_OPTIONS
            # 相容既有非標準小數分數（如 8.3）
            cur_st_v = parse_valid_score(st.session_state.get(w_key))
            if cur_st_v is not None and cur_st_v not in opts:
                opts = sorted(list(set(opts + [cur_st_v])))

            chosen_m = st.pills(
                label=f"{it['seq']}.{it['title']}",
                options=opts,
                selection_mode="single",
                format_func=_fmt_clean_num,
                disabled=read_only,
                key=w_key,
                label_visibility="collapsed",
            )
            clean_v = parse_valid_score(chosen_m)
            if clean_v is not None:
                w_pts = excel_round(clean_v * float(it["weight"]) * 10, 1)
                st.markdown(
                    f"<div class='ev-avg-row'><span>給分 <b>{clean_v:.1f} 分</b></span><span style='opacity:0.65;'>加權 {w_pts:.1f} / {w_pct}</span></div>",
                    unsafe_allow_html=True,
                )

        if clean_v is not None:
            live_scores[k] = clean_v

        # 單項 >=8.0 或 <=6.9 時展開極簡必填說明欄（館長評核全區間免填逐題說明）
        ev_trigger = _needs_evidence_reason(clean_v) if it["section"] != "bonus" else ("HIGH8" if clean_v is not None else "")
        if gm_skip_item_ev:
            ev_trigger = ""
        if ev_trigger or str(st.session_state.get(n_key, "")).strip():
            if ev_trigger in ("HIGH9", "HIGH8"):
                nt_lbl = f"具體案例或特質說明（平均 {clean_v:.1f}，必填）" if rater_tier == "SELF" else f"具體優良事蹟（{clean_v:.1f} 分，必填，將自動彙整至評語）"
                nt_ph = "簡述一件實際表現案例或個人特質"
            elif ev_trigger == "LOW6":
                nt_lbl = f"待改善或需協助說明（平均 {clean_v:.1f}，必填）" if rater_tier == "SELF" else f"具體待改善事項（{clean_v:.1f} 分，必填，將自動彙整至評語）"
                nt_ph = "簡述目前卡點或具體待改進之處"
            else:
                nt_lbl = "補充說明（選填）"
                nt_ph = ""

            nt_val = st.text_input(
                label=nt_lbl,
                placeholder=nt_ph,
                disabled=read_only,
                key=n_key,
            )
            if str(nt_val or "").strip():
                live_notes[k] = str(nt_val).strip()

    # ==========================================================================
    # 三步驟極簡分頁（大幅縮短手機單頁長度，零視覺疲勞）
    # ==========================================================================
    step3_title = "3. 面談與送出" if rater_tier == "SELF" else "3. 評語與送出"
    tab_task, tab_att, tab_fin = st.tabs(["1. 工作任務 (10)", "2. 核心態度 (4)", step3_title])

    with tab_task:
        for it in [x for x in items_schema if x["section"] == "task"]:
            _render_single_item(it)

        if rater_tier in ("L1", "L2"):
            with st.expander("特殊貢獻加分（選填，未加分請留白）", expanded=bool(saved_raw.get("TBONUS") is not None)):
                for it in [x for x in items_schema if x["section"] == "bonus"]:
                    _render_single_item(it)
        st.caption("完成後請點選上方「2. 核心態度 (4)」繼續。")

    with tab_att:
        for it in [x for x in items_schema if x["section"] == "attitude"]:
            _render_single_item(it)
        st.caption(f"完成後請點選上方「{step3_title}」檢核送出。")

    # 即時彙總 14 題總分與事蹟缺漏，更新頂部極簡吸頂條
    live_calc = calculate_tier_scores(items_schema, live_scores, allow_bonus=(rater_tier != "SELF"))
    tot_disp = f"{live_calc['total_score']:.1f}" if live_calc["total_score"] is not None else "—"
    g_disp = compute_grade(live_calc["total_score"]) if live_calc["total_score"] is not None else ""

    req_ev_items = []
    missing_ev_titles = []
    for it in items_schema:
        k = it["key"]
        sc = live_scores.get(k)
        trig = _needs_evidence_reason(sc) if it["section"] != "bonus" else ("HIGH8" if sc is not None else "")
        if gm_skip_item_ev:
            trig = ""
        if trig:
            req_ev_items.append(k)
            if not live_notes.get(k):
                missing_ev_titles.append(f"{it['seq']}.{it['title']}({sc:.1f})")

    ev_part = f" · 事蹟 {len(req_ev_items) - len(missing_ev_titles)}/{len(req_ev_items)}" if req_ev_items else ""
    mgr_avg_part = ""
    if rater_tier == "L2" and l1_data.get("total_score") is not None and live_calc["total_score"] is not None:
        fin_sim = compute_final_manager_summary(l1_data["total_score"], live_calc["total_score"], target_emp["l2_manager"])
        mgr_avg_part = f" · 現場正式均分 <b>{fin_sim['mgr_avg']:.1f}</b> ({fin_sim['grade']})"

    # 即時更新頂部「四層計分明確看板」（主管端顯示，一層副組長盲評時自動遮罩二層分數）
    if rater_tier in ("L1", "L2"):
        live_self_tot = self_data.get("total_score")
        live_l1_tot = live_calc["total_score"] if rater_tier == "L1" else l1_data.get("total_score")
        live_l2_tot = live_calc["total_score"] if rater_tier == "L2" else l2_data.get("total_score")
        s_st_lbl = "已送出" if self_data.get("status") == "SUBMITTED" else ("草稿" if self_data.get("raw_scores") else "未填")
        l1_st_lbl = ("已送出" if l1_data.get("status") == "SUBMITTED" else ("評分中" if rater_tier == "L1" and live_l1_tot is not None else "待評"))
        l2_st_lbl = ("已送出" if l2_data.get("status") == "SUBMITTED" else ("評分中" if rater_tier == "L2" and live_l2_tot is not None else "待評"))
        hide_l2_flag = (rater_tier == "L1" and not allow_gm_rec)
        four_tier_placeholder.markdown(
            render_four_tier_score_banner(
                target_emp=target_emp,
                self_total=live_self_tot,
                l1_total=live_l1_tot,
                l2_total=live_l2_tot,
                self_status=s_st_lbl,
                l1_status=l1_st_lbl,
                l2_status=l2_st_lbl,
                hide_l2=hide_l2_flag,
                cutoff_date_str=period_meta.get("cutoff_date", "2026-12-31"),
                show_bonus_hint=bool(allow_gm_rec),
            ),
            unsafe_allow_html=True,
        )

    if not is_self_done_view:
        sticky_placeholder.markdown(
            f"""
            <div class="ev-sticky">
                <span>已完成 <b>{live_calc['req_filled']}/{live_calc['req_total']}</b> 題{ev_part}</span>
                <span>本層 <b>{tot_disp}</b> {f'({g_disp})' if g_disp else ''}{mgr_avg_part}</span>
            </div>
            """,
            unsafe_allow_html=True,
        )

    # ---- Step 3：面談思考題 / 主管反饋彙整 ＋ 確認送出 ----
    with tab_fin:
        fb_cat_val = ""
        fb_txt_val = ""
        iv_q1_ans = ""
        iv_q2_ans = ""
        manual_summary_val = ""
        iv_qs = get_interview_questions_for_emp(target_emp, period_meta.get("cutoff_date", "2026-12-31"))
        saved_iv = parse_interview_answers(self_data)

        if rater_tier == "SELF":
            st.markdown("##### 面談前思考（不計分，供一對一面談對焦）")
            iv1_key = f"{key_prefix}_{period}_{eid}_iv_q1"
            iv2_key = f"{key_prefix}_{period}_{eid}_iv_q2"
            if iv1_key not in st.session_state:
                st.session_state[iv1_key] = mem_draft.get("iv_q1", saved_iv["q1"]) if not read_only else saved_iv["q1"]
            if iv2_key not in st.session_state:
                st.session_state[iv2_key] = mem_draft.get("iv_q2", saved_iv["q2"]) if not read_only else saved_iv["q2"]
            iv_q1_ans = st.text_area(
                f"1. {iv_qs[0]['question']}",
                height=84,
                placeholder="寫 1～3 句想法即可",
                disabled=read_only,
                key=iv1_key,
            )
            iv_q2_ans = st.text_area(
                f"2. {iv_qs[1]['question']}",
                height=84,
                placeholder="寫下日常交接或工作上的真實想法",
                disabled=read_only,
                key=iv2_key,
            )
            fb_cat_val = "INTERVIEW_PREP"
            fb_txt_val = encode_interview_answers(iv_q1_ans, iv_q2_ans)

        if rater_tier in ("L1", "L2"):
            if allow_gm_rec and (saved_iv["q1"] or saved_iv["q2"]):
                with st.expander("檢視同仁填寫的面談思考題", expanded=False):
                    st.markdown(f"**1. {iv_qs[0]['question']}**\n\n{saved_iv['q1'] or '未填寫'}")
                    st.markdown(f"**2. {iv_qs[1]['question']}**\n\n{saved_iv['q2'] or '未填寫'}")

            if rater_tier == "L2" and (l1_data.get("feedback_category") or l1_data.get("feedback_comment")):
                with st.expander(f"參考：第一層主管（{target_emp['l1_manager']}）評語", expanded=True):
                    st.caption(f"類別：{l1_data.get('feedback_category', '未分類')}")
                    st.text(l1_data.get("feedback_comment", ""))

            auto_notes_compiled = compile_item_notes_into_summary(items_schema, live_scores, live_notes)
            if auto_notes_compiled:
                st.markdown("##### 已自動彙整的逐題具體事蹟")
                st.markdown(
                    f"<div class='ev-rubric-strip' style='white-space:pre-line;'>{html.escape(auto_notes_compiled)}</div>",
                    unsafe_allow_html=True,
                )

            st.markdown("##### 主管反饋（館長選填）" if allow_gm_rec else "##### 主管反饋")
            fbcat_key = f"{key_prefix}_{period}_{eid}_{rater_tier}_fbcat_radio"
            fbman_key = f"{key_prefix}_{period}_{eid}_{rater_tier}_fbtxt_manual"
            fbunlock_key = f"{key_prefix}_{period}_{eid}_{rater_tier}_fbcat_unlock"
            fblast_txt_key = f"{key_prefix}_{period}_{eid}_{rater_tier}_fb_last_txt"

            saved_cat = (mem_draft.get("fb_cat") if (not read_only and "fb_cat" in mem_draft) else None) or cur_tier_data.get("feedback_category", "")
            saved_manual, _ = split_manager_feedback(cur_tier_data.get("feedback_comment", ""))

            if allow_gm_rec:
                fb_sug = generate_gm_feedback_suggestions(
                    emp=target_emp,
                    live_scores=live_scores,
                    rater_tier=rater_tier,
                    l1_data=l1_data,
                    self_data=self_data,
                )

                if not read_only:
                    def _apply_gm_fb_suggestion(
                        cat_v: str,
                        sum_v: str,
                        c_key: str = fbcat_key,
                        m_key: str = fbman_key,
                        u_key: str = fbunlock_key,
                        l_key: str = fblast_txt_key,
                    ) -> None:
                        st.session_state[m_key] = sum_v
                        st.session_state[c_key] = cat_v
                        st.session_state[l_key] = sum_v
                        st.session_state[u_key] = False

                    with st.expander("依本員考核實況推薦：反饋類別 ＆ 3 則整體總結補充（點選一鍵帶入）", expanded=True):
                        st.caption(f"{fb_sug['diagnostic_summary']} ｜ 系統優先建議類別：{fb_sug['recommended_category']}")
                        for opt in fb_sug["options"]:
                            o_id = opt["id"]
                            o_tag = html.escape(opt["tag"])
                            o_cat = opt["category"]
                            o_sum = opt["summary"]
                            st.markdown(
                                f"<div class='ev-rubric-strip' style='margin-bottom:6px;'>"
                                f"<strong>選項 {o_id}｜{o_tag}</strong>"
                                f"<span style='opacity:0.75;font-size:0.86rem;margin-left:8px;'>建議類別：{html.escape(o_cat)}</span>"
                                f"<div style='margin-top:4px;line-height:1.55;'>{html.escape(o_sum)}</div>"
                                f"</div>",
                                unsafe_allow_html=True,
                            )
                            st.button(
                                f"套用選項 {o_id}（自動填入總結並鎖定對應類別）",
                                key=f"{key_prefix}_{period}_{eid}_{rater_tier}_apply_fbsug_{o_id}",
                                on_click=_apply_gm_fb_suggestion,
                                args=(o_cat, o_sum),
                                use_container_width=True,
                            )

                if fbman_key not in st.session_state:
                    st.session_state[fbman_key] = mem_draft.get("manual_summary", saved_manual) if not read_only else saved_manual
                manual_summary_val = st.text_area(
                    "整體總結補充（選填，系統將依此內容自動鎖定最適反饋類別）",
                    height=105,
                    placeholder="可直接輸入補充說明，或點選上方 3 則推薦一鍵帶入（系統將自動對應最適反饋類別）",
                    disabled=read_only,
                    key=fbman_key,
                )

                # 依補充說明內容即時判讀最適反饋類別；預設鎖定，開啟手動切換即可自由調整
                inferred_cat, infer_reason = infer_feedback_category_from_text(
                    manual_summary_val,
                    fallback_category=fb_sug["recommended_category"],
                )
                unlock_fb_cat = st.toggle(
                    "手動調整反饋類別（預設依補充說明自動鎖定，開啟即可自行改選）",
                    value=False,
                    disabled=read_only,
                    key=fbunlock_key,
                )

                if fbcat_key not in st.session_state:
                    st.session_state[fbcat_key] = saved_cat if saved_cat in FEEDBACK_CATEGORIES else inferred_cat
                    st.session_state[fblast_txt_key] = manual_summary_val
                elif not read_only and not unlock_fb_cat:
                    prev_txt = st.session_state.get(fblast_txt_key)
                    if (
                        prev_txt != manual_summary_val
                        or (not str(manual_summary_val or "").strip() and saved_cat not in FEEDBACK_CATEGORIES)
                        or st.session_state.get(fbcat_key) not in FEEDBACK_CATEGORIES
                    ):
                        st.session_state[fbcat_key] = inferred_cat
                        st.session_state[fblast_txt_key] = manual_summary_val

                st.caption(
                    f"反饋類別狀態：{'手動調整中（可自由改選下方 4 項）' if unlock_fb_cat else f'已自動鎖定 → {st.session_state[fbcat_key]}（{infer_reason}）'}"
                )
                fb_cat_val = st.radio(
                    "反饋類別（自動鎖定，開啟上方切換可調整）",
                    options=FEEDBACK_CATEGORIES,
                    disabled=(read_only or not unlock_fb_cat),
                    key=fbcat_key,
                ) or ""
                fb_txt_val = combine_manager_feedback(manual_summary_val, auto_notes_compiled)
            else:
                cat_idx = FEEDBACK_CATEGORIES.index(saved_cat) if saved_cat in FEEDBACK_CATEGORIES else None
                # 使用 st.radio 取代 selectbox，手機點選零鍵盤彈出
                fb_cat_val = st.radio(
                    "反饋類別（必選）",
                    options=FEEDBACK_CATEGORIES,
                    index=cat_idx,
                    disabled=read_only,
                    key=fbcat_key,
                ) or ""

                if fbman_key not in st.session_state:
                    st.session_state[fbman_key] = mem_draft.get("manual_summary", saved_manual) if not read_only else saved_manual
                manual_summary_val = st.text_area(
                    "整體總結補充（若全數落在 7.0–7.9 則此欄必填）",
                    height=90,
                    placeholder="補充整體表現總結或下期期許",
                    disabled=read_only,
                    key=fbman_key,
                )
                fb_txt_val = combine_manager_feedback(manual_summary_val, auto_notes_compiled)

        # 即時同步未送出作答至跨重整記憶體草稿（零 API 消耗，防止誤按重新整理白填）
        if not read_only:
            if (
                live_scores
                or live_notes
                or live_subs
                or str(iv_q1_ans).strip()
                or str(iv_q2_ans).strip()
                or str(fb_cat_val).strip()
                or str(manual_summary_val).strip()
                or (draft_key in draft_store)
            ):
                draft_store[draft_key] = {
                    "scores": dict(live_scores),
                    "notes": dict(live_notes),
                    "subs": {sk: dict(sv) for sk, sv in live_subs.items()},
                    "iv_q1": iv_q1_ans,
                    "iv_q2": iv_q2_ans,
                    "fb_cat": fb_cat_val if rater_tier in ("L1", "L2") else "",
                    "manual_summary": manual_summary_val if rater_tier in ("L1", "L2") else "",
                }

        gm_cat_val = gm_data.get("gm_rec_category", "")
        gm_rsn_val = gm_data.get("gm_rec_reason", "")
        if allow_gm_rec and rater_tier in ("L1", "L2"):
            st.markdown("##### 館長調薪／晉升建議（選填）")
            gm_opts = ["無建議", "校正薪資", "晉升", "特殊表現"]
            gm_def = gm_cat_val if gm_cat_val in gm_opts else "無建議"
            chosen_gm = st.segmented_control(
                "建議類別",
                options=gm_opts,
                default=gm_def,
                disabled=is_period_locked,
                key=f"{key_prefix}_{period}_{eid}_gmcat_seg",
                label_visibility="collapsed",
                width="stretch",
            )
            gm_cat_val = "" if (not chosen_gm or chosen_gm == "無建議") else chosen_gm
            if gm_cat_val or gm_rsn_val:
                gm_rsn_val = st.text_input(
                    "建議說明",
                    value=gm_rsn_val,
                    placeholder="填寫具體說明供人資彙整",
                    disabled=is_period_locked,
                    key=f"{key_prefix}_{period}_{eid}_gmrsn",
                )

        # 檢核摘要（清楚告知還缺什麼）
        if not read_only:
            if not live_calc["is_complete"]:
                miss_p = "、".join(live_calc["missing_titles"][:4])
                more_p = f" 等 {len(live_calc['missing_titles'])} 題" if len(live_calc["missing_titles"]) > 4 else ""
                st.caption(f"尚缺評分：{miss_p}{more_p}")
            if missing_ev_titles:
                ev_p = "、".join(missing_ev_titles[:4])
                ev_m = f" 等 {len(missing_ev_titles)} 題" if len(missing_ev_titles) > 4 else ""
                st.caption(f"尚缺事蹟說明：{ev_p}{ev_m}")

        packed_scores = merge_scores_with_meta(live_scores, live_notes, live_subs if rater_tier == "SELF" else None)

        if not read_only:
            st.divider()
            confirm_submit = st.checkbox(
                "我已核對分數與說明，確認正式送出",
                value=False,
                key=f"{key_prefix}_{period}_{eid}_{rater_tier}_confirm_chk",
            )
            b_col1, b_col2 = st.columns([1, 1.3])
            if b_col1.button("暫存草稿", key=f"{key_prefix}_{period}_{eid}_{rater_tier}_draft", use_container_width=True):
                ok, msg = append_eval_submission(
                    period=period,
                    emp_id=eid,
                    emp_name=emp_name,
                    rater_tier=rater_tier,
                    rater_id=rater_id,
                    rater_name=rater_name,
                    status="DRAFT",
                    raw_scores=packed_scores,
                    items_schema=items_schema,
                    feedback_category=fb_cat_val,
                    feedback_comment=fb_txt_val,
                )
                if allow_gm_rec and rater_tier in ("L1", "L2") and (gm_cat_val or gm_rsn_val or gm_data):
                    append_eval_submission(
                        period=period, emp_id=eid, emp_name=emp_name, rater_tier="GM_REC",
                        rater_id=rater_id, rater_name=rater_name, status="SUBMITTED",
                        gm_rec_category=gm_cat_val, gm_rec_reason=gm_rsn_val,
                    )
                if ok:
                    draft_store.pop(draft_key, None)
                    st.toast("已暫存草稿")
                    st.rerun()
                else:
                    st.error(f"暫存失敗：{msg}")

            if b_col2.button(
                "送出考核",
                type="primary",
                disabled=not confirm_submit,
                key=f"{key_prefix}_{period}_{eid}_{rater_tier}_submit",
                use_container_width=True,
            ):
                errors = []
                if not live_calc["is_complete"]:
                    preview_miss = "、".join(live_calc["missing_titles"][:5])
                    more_txt = f" 等共 {len(live_calc['missing_titles'])} 題" if len(live_calc["missing_titles"]) > 5 else ""
                    errors.append(f"尚有必填題未完成：{preview_miss}{more_txt}")
                if missing_ev_titles:
                    ev_miss_str = "、".join(missing_ev_titles[:5])
                    ev_more = f" 等共 {len(missing_ev_titles)} 題" if len(missing_ev_titles) > 5 else ""
                    errors.append(f"評分 ≥8.0 或 ≤6.9 須填寫事蹟說明，尚缺：{ev_miss_str}{ev_more}")
                if rater_tier in ("L1", "L2") and not allow_gm_rec:
                    if not str(fb_cat_val).strip():
                        errors.append("請選擇反饋類別。")
                    if not str(fb_txt_val).strip():
                        errors.append("請填寫主管總結或逐題事蹟說明。")
                if allow_gm_rec and gm_cat_val and not str(gm_rsn_val).strip():
                    errors.append("已選擇調薪／晉升建議，請補寫建議說明。")

                if errors:
                    for err in errors:
                        st.error(err)
                else:
                    ok, msg = append_eval_submission(
                        period=period,
                        emp_id=eid,
                        emp_name=emp_name,
                        rater_tier=rater_tier,
                        rater_id=rater_id,
                        rater_name=rater_name,
                        status="SUBMITTED",
                        raw_scores=packed_scores,
                        items_schema=items_schema,
                        feedback_category=fb_cat_val,
                        feedback_comment=fb_txt_val,
                    )
                    if allow_gm_rec and rater_tier in ("L1", "L2") and (gm_cat_val or gm_rsn_val or gm_data):
                        append_eval_submission(
                            period=period, emp_id=eid, emp_name=emp_name, rater_tier="GM_REC",
                            rater_id=rater_id, rater_name=rater_name, status="SUBMITTED",
                            gm_rec_category=gm_cat_val, gm_rec_reason=gm_rsn_val,
                        )
                    if ok:
                        draft_store.pop(draft_key, None)
                        st.success(f"送出成功（簽核時間：{msg}）")
                        st.rerun()
                    else:
                        st.error(f"送出失敗：{msg}")
        elif allow_gm_rec and not is_period_locked and rater_tier in ("L1", "L2"):
            if st.button("更新館長建議", key=f"{key_prefix}_{period}_{eid}_gmsave"):
                ok, msg = append_eval_submission(
                    period=period, emp_id=eid, emp_name=emp_name, rater_tier="GM_REC",
                    rater_id=rater_id, rater_name=rater_name, status="SUBMITTED",
                    gm_rec_category=gm_cat_val, gm_rec_reason=gm_rsn_val,
                )
                if ok:
                    st.success("已更新館長建議")
                    st.rerun()


def _render_supervisor_queue(
    period_meta: dict,
    targets: list[dict],
    rater_tier: str,
    rater_id: str,
    rater_name: str,
    compiled_map: dict,
    allow_gm_rec: bool = False,
    key_prefix: str = "supq",
):
    """主管評核待辦清單（採用純點擊 pills 選同仁，手機點選零鍵盤彈出）"""
    render_supervisor_calibration_strip(targets, rater_tier, compiled_map)

    def _fmt_pill(i: int) -> str:
        emp = targets[i]
        c_emp = compiled_map.get(emp["emp_id"], {})
        my_st = (c_emp.get(rater_tier) or {}).get("status")
        self_st = (c_emp.get("SELF") or {}).get("status")
        my_tot = (c_emp.get(rater_tier) or {}).get("total_score")
        if my_st == "SUBMITTED":
            tag = f"已評 {my_tot:.0f}" if my_tot is not None else "已評"
        elif (c_emp.get(rater_tier) or {}).get("raw_scores"):
            tag = "草稿"
        elif self_st == "SUBMITTED":
            tag = "待評"
        else:
            tag = "未自評"
        return f"{emp['name']} ({tag})"

    st.caption("選擇受評同仁：")
    sel_idx = st.pills(
        "受評同仁",
        options=list(range(len(targets))),
        default=0,
        format_func=_fmt_pill,
        key=f"{key_prefix}_{period_meta['period']}_{rater_tier}_target_pills",
        label_visibility="collapsed",
    )
    if sel_idx is None:
        sel_idx = 0
    chosen_emp = targets[sel_idx]
    st.divider()
    render_evaluation_form_card(
        period_meta=period_meta,
        target_emp=chosen_emp,
        rater_tier=rater_tier,
        rater_id=rater_id,
        rater_name=rater_name,
        compiled_emp_state=compiled_map.get(chosen_emp["emp_id"], {}),
        allow_gm_rec=allow_gm_rec,
        key_prefix=f"{key_prefix}_{rater_tier}",
    )


# ==============================================================================
# 對外主入口：?mode=eval 獨立隔離填報頁
# ==============================================================================
def render_eval_portal():
    _inject_portal_css(hide_sidebar=True)

    metas = load_eval_periods_meta()
    active_metas = [m for m in metas if not m.get("is_locked")] or metas

    if not active_metas:
        st.markdown(
            "<div class='ev-header'><div class='ev-brand'>路徒 Plus 行旅站前館</div>"
            "<p class='ev-sub'>員工績效考核系統</p></div>",
            unsafe_allow_html=True,
        )
        st.info("目前尚未開放線上考核期別，請待館長發布通知後重新整理。")
        return

    if len(active_metas) == 1:
        cur_meta = active_metas[0]
    else:
        p_names = [m["period"] for m in active_metas]
        sel_p = st.segmented_control("考核期別", options=p_names, default=p_names[-1], label_visibility="collapsed")
        cur_meta = next((m for m in active_metas if m["period"] == sel_p), active_metas[-1])

    period = cur_meta["period"]
    roster = load_eval_roster(period)
    if not roster:
        st.warning("本期尚無受評名單資料，請聯繫館長。")
        return

    sess_key = f"eval_portal_auth_{period}"
    auth_user = st.session_state.get(sess_key)

    # 跨重整自動維持登入狀態（以簽章 Token 驗證，不外洩 PIN 碼；若驗證碼變更則自動失效）
    if not auth_user:
        tk_param = st.query_params.get("tk")
        if tk_param:
            restored = _verify_auth_token(tk_param, period, roster, cur_meta.get("hq_accounts", []))
            if restored:
                st.session_state[sess_key] = restored
                auth_user = restored
            else:
                try:
                    st.query_params.pop("tk", None)
                except Exception:
                    pass

    # 極簡頁首（已登入時右側附精簡登出按鈕）
    if auth_user:
        hc1, hc2 = st.columns([3.8, 1.0])
        hc1.markdown(
            f"<div class='ev-header' style='border-bottom:none;margin-bottom:0;padding-bottom:0;'>"
            f"<div class='ev-brand'>路徒 Plus 行旅站前館</div>"
            f"<p class='ev-sub'>{html.escape(period)} · {html.escape(cur_meta.get('period_range', ''))}</p></div>",
            unsafe_allow_html=True,
        )
        if hc2.button("登出", use_container_width=True):
            st.session_state.pop(sess_key, None)
            try:
                st.query_params.pop("tk", None)
            except Exception:
                pass
            st.rerun()
        st.markdown("<hr style='margin:6px 0 12px 0;opacity:0.2;'/>", unsafe_allow_html=True)
    else:
        st.markdown(
            f"<div class='ev-header'><div class='ev-brand'>路徒 Plus 行旅站前館</div>"
            f"<p class='ev-sub'>{html.escape(period)} 員工績效考核（{html.escape(cur_meta.get('period_range', ''))}）</p></div>",
            unsafe_allow_html=True,
        )

    if not auth_user:
        with st.form("eval_portal_login_form"):
            inp_id = st.text_input("工號", placeholder="請輸入 5 碼工號（如 22615）")
            inp_pin = st.text_input("個人驗證碼", type="password", placeholder="預設為到職月日 4 碼（如 0621）")
            login_btn = st.form_submit_button("登入", use_container_width=True, type="primary")

            if login_btn:
                clean_id = clean_emp_id(inp_id).upper()
                clean_pin = str(inp_pin or "").strip()

                matched = None
                for r in roster:
                    if r["emp_id"].upper() == clean_id and str(r["pin_code"]).strip() == clean_pin:
                        matched = {
                            "login_id": r["emp_id"],
                            "name": r["name"],
                            "role_label": f"{r['dept_short']} · {r['eval_role']}",
                            "is_gm": (r["eval_role"] == "館長"),
                            "self_emp_id": r["emp_id"],
                        }
                        break

                if not matched:
                    for hq in cur_meta.get("hq_accounts", []):
                        if str(hq.get("login_id", "")).upper() == clean_id and str(hq.get("pin_code", "")).strip() == clean_pin:
                            matched = {
                                "login_id": hq["login_id"],
                                "name": hq["name"],
                                "role_label": hq.get("role_label", "總部評核主管"),
                                "is_gm": False,
                                "self_emp_id": None,
                            }
                            break

                if matched:
                    st.session_state[sess_key] = matched
                    try:
                        st.query_params["tk"] = _make_auth_token(period, matched["login_id"], clean_pin)
                    except Exception:
                        pass
                    st.rerun()
                else:
                    st.error("工號或驗證碼不正確，預設驗證碼為到職月日 4 碼（MMDD）。")

        with st.expander("忘記工號？依部門查詢"):
            depts = sorted(list({r["dept_short"] for r in roster}))
            q_dept = st.segmented_control("部門", options=depts, default=depts[0], label_visibility="collapsed", key="lookup_dept_seg")
            if q_dept:
                dept_emps = [r for r in roster if r["dept_short"] == q_dept]
                st.markdown("\n".join(f"- {r['name']}（{r['eval_role']}）：`{r['emp_id']}`" for r in dept_emps))
        return

    logs = load_eval_logs(period)
    compiled_map = compile_period_state(roster, logs)

    user_name = auth_user["name"]
    self_emp = next((r for r in roster if r["emp_id"] == auth_user.get("self_emp_id")), None)
    l1_targets = [r for r in roster if r["l1_manager"] == user_name]
    l2_targets = [r for r in roster if r["l2_manager"] == user_name]

    sections = []
    if self_emp:
        s_done = (compiled_map.get(self_emp["emp_id"], {}).get("SELF") or {}).get("status") == "SUBMITTED"
        sections.append(("SELF", f"本人自評{'（已送出）' if s_done else ''}"))
    if l1_targets:
        l1_done = sum(1 for t in l1_targets if (compiled_map.get(t["emp_id"], {}).get("L1") or {}).get("status") == "SUBMITTED")
        sections.append(("L1", f"一層初評 ({l1_done}/{len(l1_targets)})"))
    if l2_targets:
        l2_done = sum(1 for t in l2_targets if (compiled_map.get(t["emp_id"], {}).get("L2") or {}).get("status") == "SUBMITTED")
        sections.append(("L2", f"二層複評 ({l2_done}/{len(l2_targets)})"))

    if not sections:
        st.info("本期尚無待辦評核項目。")
        return

    if len(sections) == 1:
        sec_code = sections[0][0]
        if sec_code == "SELF":
            render_evaluation_form_card(
                period_meta=cur_meta, target_emp=self_emp, rater_tier="SELF",
                rater_id=auth_user["login_id"], rater_name=user_name,
                compiled_emp_state=compiled_map.get(self_emp["emp_id"], {}),
                allow_gm_rec=False, key_prefix="portal_single",
                full_roster=roster, full_compiled_map=compiled_map,
            )
        elif sec_code == "L1":
            _render_supervisor_queue(
                cur_meta, l1_targets, "L1", auth_user["login_id"], user_name, compiled_map,
                allow_gm_rec=auth_user["is_gm"], key_prefix="portal_single",
            )
        elif sec_code == "L2":
            _render_supervisor_queue(
                cur_meta, l2_targets, "L2", auth_user["login_id"], user_name, compiled_map,
                allow_gm_rec=auth_user["is_gm"], key_prefix="portal_single",
            )
    else:
        ui_tabs = st.tabs([lbl for _, lbl in sections])
        for idx, (sec_code, _) in enumerate(sections):
            with ui_tabs[idx]:
                if sec_code == "SELF":
                    render_evaluation_form_card(
                        period_meta=cur_meta, target_emp=self_emp, rater_tier="SELF",
                        rater_id=auth_user["login_id"], rater_name=user_name,
                        compiled_emp_state=compiled_map.get(self_emp["emp_id"], {}),
                        allow_gm_rec=False, key_prefix="portal_multi",
                        full_roster=roster, full_compiled_map=compiled_map,
                    )
                elif sec_code == "L1":
                    _render_supervisor_queue(
                        cur_meta, l1_targets, "L1", auth_user["login_id"], user_name, compiled_map,
                        allow_gm_rec=auth_user["is_gm"], key_prefix="portal_multi",
                    )
                elif sec_code == "L2":
                    _render_supervisor_queue(
                        cur_meta, l2_targets, "L2", auth_user["login_id"], user_name, compiled_map,
                        allow_gm_rec=auth_user["is_gm"], key_prefix="portal_multi",
                    )
