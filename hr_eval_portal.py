# -*- coding: utf-8 -*-
"""
hr_eval_portal.py
路徒 PLUS 行旅（站前館）隔離式電子考核填報與主管批閱專區 (?mode=eval)
====================================================================
V2 全面升級重點：
1. 自評「2 小題行為量化拆解 (BARS)」：14 題 × 2 小題自動平均為大指標分數（支援 0.1 微調），徹底告別憑感覺打分。
2. 嚴格防通膨事蹟機制：分數 >=8.0 或 <=6.9 即時展開「必填具體事蹟／特質欄」，主管端自動條列彙整至下方總評語並無損寫回人資 Excel。
3. 雙向案例可視化：同仁自評的 2 小題明細與自舉案例，即時呈現於主管批閱卡片中。
4. 修復 5 項 UI/UX 紅隊漏洞：頂部吸頂進度總分條、主管基準帶入收斂為 7.0/7.5、一層未評二層提醒、純 session_state 防殘留、送出前二次確認勾選。
5. 主管自我給分校準儀表板條（顯示組內已評人數與平均給分，自然防分數通膨）。
"""

import html
import streamlit as st

from hr_eval_engine import (
    FEEDBACK_CATEGORIES,
    GM_REC_CATEGORIES,
    append_eval_submission,
    calculate_tier_scores,
    clean_emp_id,
    combine_manager_feedback,
    compile_item_notes_into_summary,
    compile_period_state,
    compute_final_manager_summary,
    compute_grade,
    encode_interview_answers,
    excel_round,
    extract_item_notes,
    extract_sub_scores,
    get_interview_questions_for_emp,
    load_eval_logs,
    load_eval_periods_meta,
    load_eval_roster,
    merge_scores_with_meta,
    parse_interview_answers,
    parse_valid_score,
    split_manager_feedback,
)
from hr_eval_subitems import (
    BARS_SCALE,
    RUBRIC_GUIDE_MANAGER,
    RUBRIC_GUIDE_STAFF,
    get_subitems_for_kpi,
)


def _inject_portal_css(hide_sidebar: bool = True):
    sidebar_rule = (
        """
        [data-testid="stSidebar"],
        [data-testid="collapsedControl"] {
            display: none !important;
        }
        .main .block-container {
            max-width: 840px !important;
            padding-top: 0.9rem !important;
            padding-bottom: 4.0rem !important;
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
{sidebar_rule}
.ev-hero {{
    background: linear-gradient(135deg, #1e293b 0%, #0f172a 100%);
    border-left: 5px solid #f59e0b;
    border-radius: 14px;
    padding: 18px 20px;
    color: #f8fafc;
    margin-bottom: 12px;
    box-shadow: 0 6px 18px rgba(15, 23, 42, 0.16);
}}
.ev-hero-title {{
    font-size: 1.25rem;
    font-weight: 800;
    margin: 0 0 4px 0;
    letter-spacing: 0.3px;
}}
.ev-hero-sub {{
    font-size: 0.88rem;
    color: #cbd5e1;
    margin: 0;
}}
.ev-sticky-bar {{
    position: sticky;
    top: 0;
    z-index: 95;
    background: rgba(255, 255, 255, 0.96);
    backdrop-filter: blur(6px);
    border: 1px solid #cbd5e1;
    border-top: 4px solid #3b82f6;
    border-radius: 12px;
    padding: 10px 16px;
    margin: 6px 0 14px 0;
    box-shadow: 0 4px 14px rgba(15, 23, 42, 0.08);
}}
.ev-item-card {{
    background: #ffffff;
    border: 1px solid #e2e8f0;
    border-radius: 12px;
    padding: 14px 16px 10px 16px;
    margin-bottom: 8px;
}}
.ev-item-head {{
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
    margin-bottom: 4px;
}}
.ev-item-title {{
    font-size: 1.0rem;
    font-weight: 700;
    color: #0f172a;
}}
.ev-weight-pill {{
    background: #eff6ff;
    color: #1d4ed8;
    border: 1px solid #bfdbfe;
    border-radius: 999px;
    padding: 2px 10px;
    font-size: 0.78rem;
    font-weight: 700;
    white-space: nowrap;
}}
.ev-item-desc {{
    font-size: 0.86rem;
    color: #475569;
    line-height: 1.5;
    margin-bottom: 6px;
}}
.ev-ref-row {{
    display: flex;
    flex-wrap: wrap;
    gap: 6px;
    margin: 6px 0 4px 0;
}}
.ev-ref-badge {{
    background: #f8fafc;
    border: 1px solid #cbd5e1;
    color: #334155;
    border-radius: 8px;
    padding: 3px 9px;
    font-size: 0.8rem;
    font-weight: 600;
}}
.ev-sub-detail {{
    background: #f1f5f9;
    border-left: 3px solid #64748b;
    border-radius: 6px;
    padding: 6px 10px;
    margin-top: 6px;
    font-size: 0.81rem;
    color: #334155;
}}
.ev-self-case {{
    background: #fffbeb;
    border: 1px solid #fde68a;
    border-left: 3px solid #f59e0b;
    border-radius: 6px;
    padding: 6px 10px;
    margin-top: 6px;
    font-size: 0.82rem;
    color: #78350f;
}}
.ev-gap-warn {{
    background: #fef3c7;
    border: 1px solid #f59e0b;
    color: #92400e;
    border-radius: 8px;
    padding: 3px 9px;
    font-size: 0.8rem;
    font-weight: 700;
}}
.ev-calib-bar {{
    background: #f8fafc;
    border: 1px solid #cbd5e1;
    border-left: 4px solid #6366f1;
    border-radius: 10px;
    padding: 10px 14px;
    margin-bottom: 10px;
    font-size: 0.86rem;
    color: #1e293b;
}}
.stButton > button {{
    min-height: 46px !important;
    border-radius: 10px !important;
    font-weight: 700 !important;
}}
</style>
        """,
        unsafe_allow_html=True,
    )


def _needs_evidence_reason(score: float | None) -> str:
    """依館長核定規則：>=8.0 必填具體亮點/特質、<=6.9 必填具體不足/待改善處"""
    if score is None:
        return ""
    if score >= 9.0:
        return "HIGH9"
    if score >= 8.0:
        return "HIGH8"
    if score <= 6.9:
        return "LOW6"
    return ""


# ==============================================================================
# 共用單人評核表單元件（自評 2 小題量化 + 主管對照批閱 + 事蹟必填自動彙整）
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
    gm_data = compiled_emp_state.get("GM_REC") or {}

    is_submitted = cur_tier_data.get("status") == "SUBMITTED"
    read_only = is_submitted or is_period_locked

    # 盲評順序卡控（同仁未交自評 -> 阻擋 L1/L2）
    if rater_tier in ("L1", "L2") and blind_self_first and self_data.get("status") != "SUBMITTED":
        st.warning(
            f"🔒 **盲評順序保護中**：同仁 **{emp_name}（{eid}）** 尚未正式送出自評表（目前狀態：`{'草稿暫存' if self_data.get('raw_scores') else '尚未開始'}`）。\n\n"
            "依考核規範，建議由同仁先完成自評再進行主管評分以免互相影響。若遇同仁長假等特殊情況，館長可於後台暫時關閉盲評順序鎖。"
        )
        return

    # 漏洞 #2 修復：第二層主管點開時，若第一層主管尚未送出初評，給予顯眼提醒
    if rater_tier == "L2" and l1_data.get("status") != "SUBMITTED":
        st.warning(
            f"⏳ **一層初評尚未完成提醒**：第一層主管 **{target_emp['l1_manager']}** 尚未送出對 {emp_name} 的初評分數與反饋。"
            "建議等初評完畢後再複評以利雙層對照；若因時程急迫欲先行評核，您仍可照常填寫。"
        )

    tier_label_map = {
        "SELF": "📝 本人自評（2 小題行為量化版）",
        "L1": f"👔 第一層主管評核（{target_emp['l1_manager']}）",
        "L2": f"🏛️ 第二層主管複評（{target_emp['l2_manager']}）",
    }

    # 受評人資訊卡
    st.markdown(
        f"""
        <div style="background:#f8fafc;border:1px solid #cbd5e1;border-radius:12px;padding:12px 16px;margin-bottom:10px;">
            <div style="display:flex;flex-wrap:wrap;justify-content:space-between;align-items:center;gap:8px;">
                <div>
                    <span style="font-size:1.1rem;font-weight:800;color:#0f172a;">{html.escape(emp_name)}</span>
                    <span style="color:#64748b;font-size:0.9rem;margin-left:6px;">#{html.escape(eid)} ｜ {html.escape(target_emp['dept'])} ｜ {html.escape(eval_role)}</span>
                </div>
                <div style="font-size:0.84rem;font-weight:700;color:#1e40af;background:#dbeafe;padding:4px 10px;border-radius:999px;">
                    {html.escape(tier_label_map.get(rater_tier, rater_tier))}
                </div>
            </div>
            <div style="font-size:0.82rem;color:#64748b;margin-top:4px;">
                到職日：{html.escape(target_emp['hire_date'] or '—')} ｜ 考核期間：{html.escape(period_meta.get('period_range', ''))} ｜ 第一層：{html.escape(target_emp['l1_manager'])} ／ 第二層：{html.escape(target_emp['l2_manager'])}
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    if is_period_locked:
        st.info("📌 本期考核已由館長結算鎖定歸檔，目前為唯讀檢視模式。")
    elif is_submitted:
        st.success(
            f"✅ **您已於 `{cur_tier_data.get('submitted_at', '')}` 正式送出本表並完成電子簽核！**（目前已鎖定防誤改；如需修正請聯繫館長於後台點選「退回重填」）"
        )

    # 評分尺規防通膨小抄（同仁端 vs 主管端客製化呈現）
    with st.expander("🧭 必讀：站前館評分尺規與具體舉例（7.0–7.9 正常稱職｜≥8.0 與 ≤6.9 必填事蹟）", expanded=not read_only):
        st.markdown(RUBRIC_GUIDE_STAFF if rater_tier == "SELF" else RUBRIC_GUIDE_MANAGER)

    # 取得已存分數、逐題事蹟、自評小題明細
    saved_raw = cur_tier_data.get("raw_scores") or {}
    saved_notes = extract_item_notes(saved_raw)
    saved_subs = extract_sub_scores(saved_raw)

    self_raw = self_data.get("raw_scores") or {}
    self_notes = extract_item_notes(self_raw)
    self_subs = extract_sub_scores(self_raw)
    l1_raw = l1_data.get("raw_scores") or {}
    l1_notes = extract_item_notes(l1_raw)

    # 漏洞 #4 修復：頂部吸頂預留容器（稍後將即時算好的分數與進度寫入此處！）
    sticky_placeholder = st.empty()

    # 漏洞 #1 修復：主管快速基準帶入收斂為 [7.0, 7.5] 稱職起跳，徹底杜絕一鍵全套 8.5 通膨！
    quick_fill_key = f"{key_prefix}_{period}_{eid}_{rater_tier}_qfill"
    if not read_only and rater_tier in ("L1", "L2"):
        qf_c1, qf_c2, _ = st.columns([2.4, 1.3, 1.5])
        qf_val = qf_c1.selectbox(
            "⚡ 主管效率輔助：將空白題先以「正常稱職基準」起跳（要給 8.0+ 或 ≤6.9 請逐題調整並寫事蹟）",
            options=[None, 7.0, 7.5],
            format_func=lambda x: "— 選擇稱職基準起跳分 —" if x is None else f"空白題先帶入稱職基準 {x:.1f} 分",
            key=f"{quick_fill_key}_sel",
        )
        if qf_c2.button("套用稱職基準", key=f"{quick_fill_key}_btn", disabled=(qf_val is None)):
            for it in items_schema:
                if not it.get("optional"):
                    w_key = f"{key_prefix}_{period}_{eid}_{rater_tier}_sc_{it['key']}"
                    if st.session_state.get(w_key) is None:
                        st.session_state[w_key] = float(qf_val)
            st.rerun()

    # 同仁自評模式切換（預設開啟「2 小題行為量化拆解」）
    use_subitems = False
    if rater_tier == "SELF":
        use_subitems = st.toggle(
            "🎯 啟用「每項指標拆解 2 行為小題」量化自評（推薦：單指點選自動平均，避免憑感覺打分）",
            value=True,
            disabled=read_only and not bool(saved_subs),
            key=f"{key_prefix}_{period}_{eid}_use_sub",
        )

    live_scores = {}
    live_notes = {}
    live_subs = {}
    bars_values = [None] + [v for v, _ in BARS_SCALE]
    bars_label_map = {v: lbl for v, lbl in BARS_SCALE}

    def _render_single_item(it: dict):
        k = it["key"]
        w_pct = int(round(float(it["weight"]) * 100))
        w_key = f"{key_prefix}_{period}_{eid}_{rater_tier}_sc_{k}"
        n_key = f"{key_prefix}_{period}_{eid}_{rater_tier}_nt_{k}"
        sub_defs = get_subitems_for_kpi(eval_role, it["title"], it.get("desc", "")) if it["section"] != "bonus" else []

        # 漏洞 #5 修復：純 session_state 初始化（不再同時傳 value 與 key 引發殘留）
        init_v = parse_valid_score(saved_raw.get(k))
        if w_key not in st.session_state:
            st.session_state[w_key] = float(init_v) if init_v is not None else None
        if n_key not in st.session_state:
            st.session_state[n_key] = str(saved_notes.get(k, "") or "")

        # 建立對照區塊（主管端可看見：自評總分 + 自評2小題拆解明細 + 自舉案例 + 第一層分數與案例）
        ref_extra_html = ""
        if rater_tier in ("L1", "L2"):
            badges = []
            s_v = parse_valid_score(self_raw.get(k))
            cur_v_prev = st.session_state.get(w_key)
            if s_v is not None:
                badges.append(f"<span class='ev-ref-badge'>👤 同仁自評：{s_v:.1f}</span>")
            if rater_tier == "L2":
                l1_v = parse_valid_score(l1_raw.get(k))
                if l1_v is not None:
                    badges.append(f"<span class='ev-ref-badge'>👔 第一層（{html.escape(target_emp['l1_manager'])}）：{l1_v:.1f}</span>")
            if s_v is not None and cur_v_prev is not None:
                diff = excel_round(float(cur_v_prev) - s_v, 1)
                if abs(diff) >= 2.0:
                    sign = "+" if diff > 0 else ""
                    badges.append(f"<span class='ev-gap-warn'>⚠️ 與自評落差 {sign}{diff:.1f} 分</span>")
            if badges:
                ref_extra_html += f"<div class='ev-ref-row'>{''.join(badges)}</div>"

            # 顯示同仁自評的 2 小題細項分數（讓主管看穿分數怎麼來的！）
            s_sub_k = self_subs.get(k) if isinstance(self_subs.get(k), dict) else None
            if s_sub_k and sub_defs:
                parts_txt = []
                for sd in sub_defs:
                    sv_sub = parse_valid_score(s_sub_k.get(sd["sub_key"]))
                    if sv_sub is not None:
                        parts_txt.append(f"{html.escape(sd['label'])} <b>{sv_sub:.1f}</b>")
                if parts_txt:
                    ref_extra_html += f"<div class='ev-sub-detail'>🔍 同仁自評拆解：{' ＋ '.join(parts_txt)}</div>"

            # 顯示同仁自舉案例／特質（主管面談與給分的寶藏參考！）
            s_note_txt = str(self_notes.get(k) or "").strip()
            if s_note_txt:
                ref_extra_html += f"<div class='ev-self-case'>✨ <b>同仁自舉案例／特質</b>：{html.escape(s_note_txt)}</div>"

            # 二層主管亦可見第一層主管該題事蹟
            if rater_tier == "L2":
                l1_note_txt = str(l1_notes.get(k) or "").strip()
                if l1_note_txt:
                    ref_extra_html += f"<div class='ev-sub-detail'>👔 <b>第一層主管該題事蹟</b>：{html.escape(l1_note_txt)}</div>"

        st.markdown(
            f"""
            <div class="ev-item-card">
                <div class="ev-item-head">
                    <span class="ev-item-title">{html.escape(str(it['seq']))}. {html.escape(it['title'])}</span>
                    <span class="ev-weight-pill">權重 {w_pct}%</span>
                </div>
                <div class="ev-item-desc">{html.escape(it['desc'])}</div>
                {ref_extra_html}
            </div>
            """,
            unsafe_allow_html=True,
        )

        # ---- 模式 A：自評「2 小題行為點選 (BARS)」自動平均 ----
        if rater_tier == "SELF" and use_subitems and sub_defs:
            saved_k_sub = saved_subs.get(k) if isinstance(saved_subs.get(k), dict) else {}
            sub_vals = {}
            sc_c1, sc_c2 = st.columns(2)
            for idx_s, sd in enumerate(sub_defs):
                sk = sd["sub_key"]
                sub_wkey = f"{key_prefix}_{period}_{eid}_SELF_sub_{k}_{sk}"
                if sub_wkey not in st.session_state:
                    sv_init = parse_valid_score(saved_k_sub.get(sk))
                    st.session_state[sub_wkey] = sv_init if sv_init in bars_values else None
                col_box = sc_c1 if idx_s == 0 else sc_c2
                col_box.markdown(f"**{it['seq']}-{idx_s + 1} {sd['label']}**")
                col_box.caption(sd["prompt"])
                chosen_s = col_box.selectbox(
                    label=f"{it['seq']}-{idx_s + 1} {sd['label']}",
                    options=bars_values,
                    format_func=lambda x: "— 請點選最貼近事實之等級 —" if x is None else bars_label_map[x],
                    disabled=read_only,
                    key=sub_wkey,
                    label_visibility="collapsed",
                )
                if chosen_s is not None:
                    sub_vals[sk] = float(chosen_s)

            if sub_vals:
                live_subs[k] = sub_vals

            # 若 2 小題皆已點選，自動算出平均並允許 0.1 微調
            if len(sub_vals) == 2:
                auto_avg = excel_round((sub_vals["s1"] + sub_vals["s2"]) / 2.0, 1)
                adj_key = f"{key_prefix}_{period}_{eid}_SELF_adj_{k}"
                if adj_key not in st.session_state:
                    # 若先前有手動微調差額則還原，否則為 0.0
                    prev_adj = excel_round(init_v - auto_avg, 1) if (init_v is not None and abs(init_v - auto_avg) <= 0.5) else 0.0
                    st.session_state[adj_key] = prev_adj if prev_adj in (-0.5, -0.4, -0.3, -0.2, -0.1, 0.0, 0.1, 0.2, 0.3, 0.4, 0.5) else 0.0

                r_c1, r_c2 = st.columns([2.2, 1.8])
                adj_v = r_c2.select_slider(
                    "精細微調 (±0.5)",
                    options=[-0.5, -0.4, -0.3, -0.2, -0.1, 0.0, 0.1, 0.2, 0.3, 0.4, 0.5],
                    disabled=read_only,
                    key=adj_key,
                )
                clean_v = excel_round(min(10.0, max(0.0, auto_avg + float(adj_v))), 1)
                st.session_state[w_key] = clean_v
                w_pts = excel_round(clean_v * float(it["weight"]) * 10, 1)
                r_c1.markdown(
                    f"🧮 2 小題平均得出本項分數：**`{clean_v:.1f}` 分**（換算得分 **{w_pts:.1f}** / 滿分 {w_pct} 分）"
                )
            else:
                clean_v = parse_valid_score(st.session_state.get(w_key))
                st.caption("👆 請點選上方 2 個行為小題，系統將自動平均算出本項分數")
        else:
            # ---- 模式 B：主管批閱 / 加分項 / 傳統單題直接輸入 ----
            inp_col1, inp_col2 = st.columns([2.2, 1.8])
            val = inp_col1.number_input(
                label=f"評分：{it['seq']}.{it['title']}（0.0 ~ 10.0）",
                min_value=0.0,
                max_value=10.0,
                step=0.1,
                format="%.1f",
                placeholder="請輸入 0.0 ~ 10.0（稱職基準 7.0~7.9）",
                disabled=read_only,
                key=w_key,
                label_visibility="collapsed",
            )
            clean_v = parse_valid_score(val)
            if clean_v is not None:
                w_pts = excel_round(clean_v * float(it["weight"]) * 10, 1)
                inp_col2.caption(f"換算單項得分：**{w_pts:.1f}** 分（滿分 {w_pct:.0f} 分）")
            else:
                inp_col2.caption("選填加分項（未加分請留白）" if it.get("optional") else "尚未填寫")

        if clean_v is not None:
            live_scores[k] = clean_v

        # ---- 館長核定防通膨規則：>=8.0 必填亮點/特質、<=6.9 必填不足/待改善事蹟 ----
        ev_trigger = _needs_evidence_reason(clean_v) if it["section"] != "bonus" else ("HIGH8" if clean_v is not None else "")
        if ev_trigger or str(st.session_state.get(n_key, "")).strip():
            if rater_tier == "SELF":
                if ev_trigger == "HIGH9":
                    nt_lbl = f"🌟【必填｜標竿自評 {clean_v:.1f}】請舉出至少 1 件實際案例或您具備的關鍵特質："
                    nt_ph = "例：連假滿房主動協助外籍客化解房況問題獲五星好評；具備冷靜溝通特質..."
                elif ev_trigger == "HIGH8":
                    nt_lbl = f"🔵【必填｜優良自評 {clean_v:.1f}】請簡述具體表現事例或自我優勢特質（讓主管看見您的付出）："
                    nt_ph = "例：近半年帳務零誤差，且主動協助新人熟悉系統操作..."
                elif ev_trigger == "LOW6":
                    nt_lbl = f"🟠【必填｜自評 {clean_v:.1f} 需加強】請說明覺得目前最卡關的地方或希望主管怎麼協助："
                    nt_ph = "例：對旅展票券規則還不夠熟，希望有對照表可查詢..."
                else:
                    nt_lbl = "📝 本題補充說明（選填）："
                    nt_ph = ""
            else:
                if ev_trigger == "HIGH9":
                    nt_lbl = f"🌟【必填｜標竿特優 {clean_v:.1f}】請記錄具體突破事蹟（將自動彙整至最下方總評語）："
                    nt_ph = "例：主動跨組支援並建立新檢核表，明顯降低出錯率..."
                elif ev_trigger == "HIGH8":
                    nt_lbl = f"🔵【必填｜優良超出 {clean_v:.1f}】請記錄具體優良表現或特質（將自動彙整至最下方總評語）："
                    nt_ph = "例：執行細心零催促，常主動補位協助同組夥伴..."
                elif ev_trigger == "LOW6":
                    nt_lbl = f"🟠【必填｜未達稱職基準 {clean_v:.1f}】請記錄具體漏失事件或待改善行為（將自動彙整至總評語）："
                    nt_ph = "例：近兩個月兩次交班遺漏特殊備註，需加強檢核確認..."
                else:
                    nt_lbl = "📝 本題補充事蹟（將自動彙整至最下方總評語）："
                    nt_ph = ""

            nt_val = st.text_input(
                label=nt_lbl,
                placeholder=nt_ph,
                disabled=read_only,
                key=n_key,
            )
            if str(nt_val or "").strip():
                live_notes[k] = str(nt_val).strip()

    # 分區渲染：一、主要工作任務 (10 題)
    st.markdown("#### 一、主要工作任務（共 10 題，合計權重 50%）")
    for it in [x for x in items_schema if x["section"] == "task"]:
        _render_single_item(it)

    # 僅主管顯示加分項
    if rater_tier in ("L1", "L2"):
        with st.expander("➕ 主管特殊貢獻加分項（選填，權重上限 +5%，未加分請留白）", expanded=bool(saved_raw.get("TBONUS") is not None)):
            for it in [x for x in items_schema if x["section"] == "bonus"]:
                _render_single_item(it)

    # 二、核心態度指標 (4 題)
    st.markdown("#### 二、核心態度指標（共 4 題，合計權重 50%）")
    for it in [x for x in items_schema if x["section"] == "attitude"]:
        _render_single_item(it)

    # 計算即時總分並回填至「頂部吸頂狀態條」＋底部對帳條
    live_calc = calculate_tier_scores(items_schema, live_scores, allow_bonus=(rater_tier != "SELF"))
    tot_disp = f"{live_calc['total_score']:.1f} 分" if live_calc["total_score"] is not None else "—"
    t_disp = f"{live_calc['task_subtotal']:.1f}" if live_calc["task_subtotal"] is not None else "0.0"
    a_disp = f"{live_calc['att_subtotal']:.1f}" if live_calc["att_subtotal"] is not None else "0.0"
    g_disp = compute_grade(live_calc["total_score"]) if live_calc["total_score"] is not None else "—"

    # 統計需填事蹟之題數與完成度
    req_ev_items = []
    missing_ev_titles = []
    for it in items_schema:
        k = it["key"]
        sc = live_scores.get(k)
        trig = _needs_evidence_reason(sc) if it["section"] != "bonus" else ("HIGH8" if sc is not None else "")
        if trig:
            req_ev_items.append(k)
            if not live_notes.get(k):
                missing_ev_titles.append(f"{it['seq']}.{it['title']}({sc:.1f}分)")

    extra_mgr_avg_html = ""
    if rater_tier == "L2" and l1_data.get("total_score") is not None and live_calc["total_score"] is not None:
        fin_sim = compute_final_manager_summary(l1_data["total_score"], live_calc["total_score"], target_emp["l2_manager"])
        div_warn = ""
        if abs(l1_data["total_score"] - live_calc["total_score"]) >= 5.0:
            div_warn = "　<span style='color:#dc2626;font-weight:800;'>⚠️ 與第一層落差 ≥5 分（建議先與組長對焦）</span>"
        extra_mgr_avg_html = (
            f"<div style='margin-top:5px;padding-top:5px;border-top:1px dashed #cbd5e1;font-size:0.86rem;color:#0f172a;'>"
            f"🎯 <b>核定平均預覽：{fin_sim['mgr_avg']:.1f} 分（{fin_sim['grade']}）</b>"
            f"　<span style='color:#64748b;'>[ 一層 {l1_data['total_score']:.1f} ＋ 二層 {live_calc['total_score']:.1f} ÷ 2 ]</span>{div_warn}</div>"
        )

    ev_status_txt = (
        f"｜ 事蹟必填：<b>{len(req_ev_items) - len(missing_ev_titles)}/{len(req_ev_items)}</b>"
        if req_ev_items
        else ""
    )
    sticky_html = f"""
        <div class="ev-sticky-bar">
            <div style="display:flex;flex-wrap:wrap;justify-content:space-between;align-items:center;gap:8px;">
                <div>
                    <span style="font-size:0.78rem;color:#64748b;font-weight:700;">📊 即時自動加總（零人工算錯）</span>
                    <div style="font-size:1.18rem;font-weight:800;color:#1e3a8a;">
                        合計：{tot_disp} <span style="font-size:0.85rem;color:#475569;font-weight:600;">（{g_disp}）</span>
                    </div>
                </div>
                <div style="text-align:right;font-size:0.83rem;color:#334155;">
                    <div>題數進度：<b>{live_calc['req_filled']}/{live_calc['req_total']}</b> {ev_status_txt}</div>
                    <div>任務 <b>{t_disp}</b> ＋ 態度 <b>{a_disp}</b></div>
                </div>
            </div>
            {extra_mgr_avg_html}
        </div>
    """
    sticky_placeholder.markdown(sticky_html, unsafe_allow_html=True)

    # ---- 三、面談前暖身思考題（僅 SELF） 或 主管反饋自動彙整（L1 / L2） ----
    fb_cat_val = ""
    fb_txt_val = ""
    iv_qs = get_interview_questions_for_emp(target_emp, period_meta.get("cutoff_date", "2026-12-31"))
    saved_iv = parse_interview_answers(self_data)

    if rater_tier == "SELF":
        st.markdown("#### 💬 三、面談前先想想（不計分・與館長一對一面談聚焦話題）")
        st.caption("這兩題**不會計入考核分數，也不會寫入人資紙本表單**；寫下幾句您的真實想法，面談時我們可以更聚焦聊聊！")
        iv_q1_ans = st.text_area(
            f"1️⃣【{iv_qs[0]['tag']}】{iv_qs[0]['question']}",
            value=saved_iv["q1"],
            height=88,
            placeholder="寫下您最想優化的工作流程、工具或服務細節（1～3 句即可）...",
            disabled=read_only,
            key=f"{key_prefix}_{period}_{eid}_iv_q1",
        )
        iv_q2_ans = st.text_area(
            f"2️⃣【{iv_qs[1]['tag']}】{iv_qs[1]['question']}",
            value=saved_iv["q2"],
            height=88,
            placeholder="寫下日常交接、配合或團隊運作上的真實感受與想法...",
            disabled=read_only,
            key=f"{key_prefix}_{period}_{eid}_iv_q2",
        )
        fb_cat_val = "INTERVIEW_PREP"
        fb_txt_val = encode_interview_answers(iv_q1_ans, iv_q2_ans)

    if rater_tier in ("L1", "L2"):
        if allow_gm_rec and (saved_iv["q1"] or saved_iv["q2"]):
            with st.expander("💬 檢視該同仁填寫的「面談前暖身思考題」（館長參考）", expanded=False):
                st.markdown(f"- **1️⃣ {iv_qs[0]['question']}**\n  > {saved_iv['q1'] or '（尚未填寫）'}")
                st.markdown(f"- **2️⃣ {iv_qs[1]['question']}**\n  > {saved_iv['q2'] or '（尚未填寫）'}")

        st.markdown("#### 三、主管反饋（上方逐題事蹟已自動彙整於此）")
        if rater_tier == "L2" and (l1_data.get("feedback_category") or l1_data.get("feedback_comment")):
            with st.expander(f"👔 展開參考：第一層主管（{target_emp['l1_manager']}）反饋評語", expanded=True):
                st.markdown(f"**反饋類別**：`{l1_data.get('feedback_category', '未分類')}`")
                st.text(l1_data.get("feedback_comment", ""))

        # 即時條列呈現上方逐題填寫的事蹟
        auto_notes_compiled = compile_item_notes_into_summary(items_schema, live_scores, live_notes)
        if auto_notes_compiled:
            st.markdown(
                f"""
                <div style="background:#f8fafc;border:1px solid #cbd5e1;border-left:4px solid #3b82f6;border-radius:10px;padding:10px 14px;margin-bottom:10px;">
                    <div style="font-size:0.84rem;font-weight:700;color:#1e40af;margin-bottom:4px;">✨ 系統自動彙整－上方逐題具體事蹟（送出時將一併寫入最終評語與人資 Excel）</div>
                    <div style="font-size:0.85rem;color:#334155;white-space:pre-line;line-height:1.55;">{html.escape(auto_notes_compiled)}</div>
                </div>
                """,
                unsafe_allow_html=True,
            )

        saved_cat = cur_tier_data.get("feedback_category", "")
        cat_options = [""] + FEEDBACK_CATEGORIES
        cat_idx = cat_options.index(saved_cat) if saved_cat in cat_options else 0
        fb_cat_val = st.selectbox(
            "反饋類別（必選）",
            options=cat_options,
            index=cat_idx,
            format_func=lambda x: "— 請選擇反饋類別 —" if x == "" else x,
            disabled=read_only,
            key=f"{key_prefix}_{period}_{eid}_{rater_tier}_fbcat",
        )

        saved_manual, _ = split_manager_feedback(cur_tier_data.get("feedback_comment", ""))
        manual_summary_val = st.text_area(
            "主管整體總結評語（若上方已填寫逐題事蹟，此欄可補寫整體期許或簡短總結；若全數落在 7.0–7.9 則此欄必填）",
            value=saved_manual,
            height=95,
            placeholder="例如：這半年整體穩定稱職，期待明年能在跨部門主動溝通上更進一步...",
            disabled=read_only,
            key=f"{key_prefix}_{period}_{eid}_{rater_tier}_fbtxt_manual",
        )
        fb_txt_val = combine_manager_feedback(manual_summary_val, auto_notes_compiled)

    # 四、館長建議權（僅館長開放）
    gm_cat_val = gm_data.get("gm_rec_category", "")
    gm_rsn_val = gm_data.get("gm_rec_reason", "")
    if allow_gm_rec and rater_tier in ("L1", "L2"):
        st.markdown("#### 四、館長建議權－調薪／人事建議（選填，無建議請留白）")
        gm_idx = GM_REC_CATEGORIES.index(gm_cat_val) if gm_cat_val in GM_REC_CATEGORIES else 0
        gc1, gc2 = st.columns([1.2, 2.8])
        gm_cat_val = gc1.selectbox(
            "建議類別",
            options=GM_REC_CATEGORIES,
            index=gm_idx,
            format_func=lambda x: "— 無調薪/晉升建議（免填） —" if x == "" else x,
            disabled=is_period_locked,
            key=f"{key_prefix}_{period}_{eid}_gmcat",
        )
        gm_rsn_val = gc2.text_input(
            "具體建議說明",
            value=gm_rsn_val,
            placeholder="如有勾選校正薪資、晉升或特殊表現，請填寫具體說明供人資彙整...",
            disabled=is_period_locked,
            key=f"{key_prefix}_{period}_{eid}_gmrsn",
        )

    # 打包帶事蹟與小題明細之 scores 物件
    packed_scores = merge_scores_with_meta(live_scores, live_notes, live_subs if rater_tier == "SELF" else None)

    # 漏洞 #3 修復：送出前二次確認勾選防呆，杜絕手機滑動誤觸鎖死！
    if not read_only:
        confirm_submit = st.checkbox(
            "☑️ 我已核對以上各項分數與具體事蹟說明，確認無誤後準備正式送出簽核",
            value=False,
            key=f"{key_prefix}_{period}_{eid}_{rater_tier}_confirm_chk",
        )
        b_col1, b_col2 = st.columns([1, 1.4])
        if b_col1.button("💾 暫存草稿（稍後繼續）", key=f"{key_prefix}_{period}_{eid}_{rater_tier}_draft", use_container_width=True):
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
                    period=period,
                    emp_id=eid,
                    emp_name=emp_name,
                    rater_tier="GM_REC",
                    rater_id=rater_id,
                    rater_name=rater_name,
                    status="SUBMITTED",
                    gm_rec_category=gm_cat_val,
                    gm_rec_reason=gm_rsn_val,
                )
            if ok:
                st.toast(f"✅ 草稿已安全暫存（{msg}）")
                st.rerun()
            else:
                st.error(f"暫存失敗：{msg}")

        if b_col2.button(
            "✅ 確認無誤，正式送出簽核",
            type="primary",
            disabled=not confirm_submit,
            key=f"{key_prefix}_{period}_{eid}_{rater_tier}_submit",
            use_container_width=True,
        ):
            errors = []
            if not live_calc["is_complete"]:
                preview_miss = "、".join(live_calc["missing_titles"][:5])
                more_txt = f" 等共 {len(live_calc['missing_titles'])} 題" if len(live_calc["missing_titles"]) > 5 else ""
                errors.append(f"尚有必填題未完成評分：{preview_miss}{more_txt}")
            if missing_ev_titles:
                ev_miss_str = "、".join(missing_ev_titles[:5])
                ev_more = f" 等共 {len(missing_ev_titles)} 題" if len(missing_ev_titles) > 5 else ""
                errors.append(f"依站前館尺規，評分 ≥8.0 或 ≤6.9 必須填寫具體事蹟／特質，尚缺：{ev_miss_str}{ev_more}")
            if rater_tier in ("L1", "L2"):
                if not str(fb_cat_val).strip():
                    errors.append("請選擇『三、主管反饋』之反饋類別。")
                if not str(fb_txt_val).strip():
                    errors.append("請填寫『三、主管反饋』之整體總結評語或逐題事蹟說明。")
            if allow_gm_rec and gm_cat_val and not str(gm_rsn_val).strip():
                errors.append("您已選擇『館長建議類別』，請一併填寫具體建議說明。")

            if errors:
                for err in errors:
                    st.error(f"⚠️ {err}")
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
                        period=period,
                        emp_id=eid,
                        emp_name=emp_name,
                        rater_tier="GM_REC",
                        rater_id=rater_id,
                        rater_name=rater_name,
                        status="SUBMITTED",
                        gm_rec_category=gm_cat_val,
                        gm_rec_reason=gm_rsn_val,
                    )
                if ok:
                    st.balloons()
                    st.success(f"🎉 送出成功！已記錄電子簽核時間戳：{msg}")
                    st.rerun()
                else:
                    st.error(f"送出失敗，請稍後再試：{msg}")
    elif allow_gm_rec and not is_period_locked and rater_tier in ("L1", "L2"):
        if st.button("💾 更新館長調薪／晉升建議", key=f"{key_prefix}_{period}_{eid}_gmsave"):
            ok, msg = append_eval_submission(
                period=period,
                emp_id=eid,
                emp_name=emp_name,
                rater_tier="GM_REC",
                rater_id=rater_id,
                rater_name=rater_name,
                status="SUBMITTED",
                gm_rec_category=gm_cat_val,
                gm_rec_reason=gm_rsn_val,
            )
            if ok:
                st.success("✅ 已更新館長建議權紀錄！")
                st.rerun()


def render_supervisor_calibration_strip(targets: list[dict], rater_tier: str, compiled_map: dict):
    """主管自我給分校準儀表板條（顯示已完成人數、平均給分與防通膨區間提醒）"""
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
            tone = "<span style='color:#dc2626;font-weight:700;'>⚠️ 偏高（請檢視是否有分數通膨、8.0+ 是否皆有具體事蹟）</span>"
        elif avg_sc < 73.0:
            tone = "<span style='color:#d97706;font-weight:700;'>🔎 偏嚴（請確認是否符合 7.0–7.9 稱職基準）</span>"
        else:
            tone = "<span style='color:#059669;font-weight:700;'>✅ 落於健康校準區間（76–84 分）</span>"
        avg_txt = f"<b>{avg_sc:.1f} 分</b>（最高 {max(scored):.1f} ／ 最低 {min(scored):.1f}）｜ {tone}"
    else:
        avg_txt = "尚無已評分數（健康參考區間：76–84 分）"

    st.markdown(
        f"""
        <div class="ev-calib-bar">
            📊 <b>主管自我給分校準條</b>：本層已送出 <b>{done_cnt} / {len(targets)}</b> 位 ｜ 目前平均給分：{avg_txt}
        </div>
        """,
        unsafe_allow_html=True,
    )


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
    """渲染主管初評／複評待辦名單切換器、自我校準條與對應評分卡"""
    render_supervisor_calibration_strip(targets, rater_tier, compiled_map)
    done_cnt = sum(
        1 for t in targets if (compiled_map.get(t["emp_id"], {}).get(rater_tier) or {}).get("status") == "SUBMITTED"
    )
    st.progress(done_cnt / len(targets) if targets else 0.0)

    def _fmt_emp_opt(emp):
        c_emp = compiled_map.get(emp["emp_id"], {})
        my_st = (c_emp.get(rater_tier) or {}).get("status")
        self_st = (c_emp.get("SELF") or {}).get("status")
        my_tot = (c_emp.get(rater_tier) or {}).get("total_score")

        if my_st == "SUBMITTED":
            badge = f"🟢 已完評 ({my_tot:.1f}分)" if my_tot is not None else "🟢 已完評"
        elif (c_emp.get(rater_tier) or {}).get("raw_scores"):
            badge = "🟡 草稿暫存中"
        elif self_st == "SUBMITTED":
            badge = "🟠 自評已交・待您評核"
        else:
            badge = "⚪ 同仁自評未交"
        return f"{badge} ｜ {emp['dept_short']} - {emp['name']}（{emp['eval_role']} #{emp['emp_id']}）"

    sel_idx = st.selectbox(
        "請選擇欲評核或檢視之同仁：",
        options=list(range(len(targets))),
        format_func=lambda i: _fmt_emp_opt(targets[i]),
        key=f"{key_prefix}_{period_meta['period']}_{rater_tier}_target_sel",
    )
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
    """於 app.py 管理員密碼鎖之前攔截呼叫，提供零機密外洩風險之全館線上考核專區"""
    _inject_portal_css(hide_sidebar=True)

    metas = load_eval_periods_meta()
    active_metas = [m for m in metas if not m.get("is_locked")] or metas

    st.markdown(
        """
        <div class="ev-hero">
            <div class="ev-hero-title">🦌 路徒 PLUS 行旅（站前館）｜線上績效考核系統</div>
            <p class="ev-hero-sub">2 小題行為量化自評・自動加權防算錯・電子簽核加密存證</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    if not active_metas:
        st.info("📋 **目前尚未開放線上考核期別**\n\n請待館長於 `Hotel Master` 後台匯入本期考核名單並開啟填報後，再重新整理此頁面登入。")
        return

    if len(active_metas) == 1:
        cur_meta = active_metas[0]
    else:
        p_names = [m["period"] for m in active_metas]
        sel_p = st.selectbox("📅 選擇考核期別", options=p_names, index=len(p_names) - 1)
        cur_meta = next(m for m in active_metas if m["period"] == sel_p)

    period = cur_meta["period"]
    roster = load_eval_roster(period)
    if not roster:
        st.warning(f"期別「{period}」尚無受評名單資料，請聯繫館長確認。")
        return

    sess_key = f"eval_portal_auth_{period}"
    auth_user = st.session_state.get(sess_key)

    if not auth_user:
        st.markdown(f"#### 🔐 同仁與評核主管登入（期別：{period}｜{cur_meta.get('period_range', '')}）")
        with st.form("eval_portal_login_form"):
            c1, c2 = st.columns(2)
            inp_id = c1.text_input("工號／主管簽核代碼", placeholder="例：22615（總部主管如 HQ01）")
            inp_pin = c2.text_input("個人驗證碼（4 碼）", type="password", placeholder="預設為到職月日 4 碼，如 0621")
            login_btn = st.form_submit_button("🚀 登入進入考核表", use_container_width=True, type="primary")

            if login_btn:
                clean_id = clean_emp_id(inp_id).upper()
                clean_pin = str(inp_pin or "").strip()

                matched = None
                for r in roster:
                    if r["emp_id"].upper() == clean_id and str(r["pin_code"]).strip() == clean_pin:
                        matched = {
                            "login_id": r["emp_id"],
                            "name": r["name"],
                            "role_label": f"{r['dept_short']}｜{r['eval_role']}",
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
                    st.rerun()
                else:
                    st.error("❌ 工號或驗證碼不正確！預設驗證碼為您的「到職月日 4 碼（MMDD）」，如有疑問請洽館長查詢。")

        with st.expander("❓ 忘記自己的 5 碼工號？點此依部門速查工號"):
            depts = sorted(list({r["dept_short"] for r in roster}))
            q_dept = st.selectbox("選擇所屬部門", options=depts, key="lookup_dept_sel")
            dept_emps = [r for r in roster if r["dept_short"] == q_dept]
            lookup_lines = [f"- **{r['name']}**（{r['eval_role']}）👉 工號：`{r['emp_id']}`" for r in dept_emps]
            st.markdown("\n".join(lookup_lines))
        return

    top_c1, top_c2 = st.columns([3.5, 1])
    top_c1.markdown(
        f"👋 歡迎，**{auth_user['name']}**（`{auth_user['login_id']}` · {auth_user['role_label']}）｜當前考核期別：**{period}**"
    )
    if top_c2.button("🚪 安全登出", use_container_width=True):
        del st.session_state[sess_key]
        st.rerun()

    logs = load_eval_logs(period)
    compiled_map = compile_period_state(roster, logs)

    user_name = auth_user["name"]
    self_emp = next((r for r in roster if r["emp_id"] == auth_user.get("self_emp_id")), None)
    l1_targets = [r for r in roster if r["l1_manager"] == user_name]
    l2_targets = [r for r in roster if r["l2_manager"] == user_name]

    sections = []
    if self_emp:
        s_done = (compiled_map.get(self_emp["emp_id"], {}).get("SELF") or {}).get("status") == "SUBMITTED"
        sections.append(("SELF", f"📝 本人自評 {'(已送出✅)' if s_done else '(待填寫)'}"))
    if l1_targets:
        l1_done = sum(1 for t in l1_targets if (compiled_map.get(t["emp_id"], {}).get("L1") or {}).get("status") == "SUBMITTED")
        sections.append(("L1", f"👔 第一層主管初評 ({l1_done}/{len(l1_targets)})"))
    if l2_targets:
        l2_done = sum(1 for t in l2_targets if (compiled_map.get(t["emp_id"], {}).get("L2") or {}).get("status") == "SUBMITTED")
        sections.append(("L2", f"🏛️ 第二層主管複評 ({l2_done}/{len(l2_targets)})"))

    if not sections:
        st.info("您於本期名單中尚無待辦評核項目。")
        return

    if len(sections) == 1:
        sec_code = sections[0][0]
        if sec_code == "SELF":
            render_evaluation_form_card(
                period_meta=cur_meta, target_emp=self_emp, rater_tier="SELF",
                rater_id=auth_user["login_id"], rater_name=user_name,
                compiled_emp_state=compiled_map.get(self_emp["emp_id"], {}),
                allow_gm_rec=False, key_prefix="portal_single",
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
