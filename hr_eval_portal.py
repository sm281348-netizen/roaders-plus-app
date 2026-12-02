# -*- coding: utf-8 -*-
"""
hr_eval_portal.py
路徒 PLUS 行旅（站前館）隔離式電子考核填報與主管批閱專區 (?mode=eval)
====================================================================
設計重點：
1. 資安完全隔離：於主系統管理員密碼鎖前攔截，徹底隱藏側邊欄、營收與底薪資訊。
2. Mobile-First 觸控體驗：大字體卡片、0.0~10.0 空值防漏填輸入框、即時頂部加權總分預覽、48px 觸控按鈕。
3. 智慧雙重身分自動識別：組長／副組長／館長／總部主管登入後自動開啟「直屬初評／二層複評」工作台，同屏對照自評分數並自動標示 >=2.0 分認知落差。
4. 內建「忘記工號速查（僅顯示部門＋姓名對應工號，不露驗證碼與分數）」，消除現場詢問負擔。
"""

import html
import streamlit as st

from hr_eval_engine import (
    FEEDBACK_CATEGORIES,
    GM_REC_CATEGORIES,
    SCORE_ANCHORS_TEXT,
    append_eval_submission,
    calculate_tier_scores,
    clean_emp_id,
    compile_period_state,
    compute_final_manager_summary,
    compute_grade,
    encode_interview_answers,
    excel_round,
    get_interview_questions_for_emp,
    load_eval_logs,
    load_eval_periods_meta,
    load_eval_roster,
    parse_interview_answers,
    parse_valid_score,
)


def _inject_portal_css(hide_sidebar: bool = True):
    sidebar_rule = (
        """
        [data-testid="stSidebar"],
        [data-testid="collapsedControl"] {
            display: none !important;
        }
        .main .block-container {
            max-width: 820px !important;
            padding-top: 1.0rem !important;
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
    margin-bottom: 14px;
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
.ev-live-bar {{
    background: #ffffff;
    border: 1px solid #e2e8f0;
    border-top: 4px solid #3b82f6;
    border-radius: 12px;
    padding: 12px 16px;
    margin: 10px 0 16px 0;
    box-shadow: 0 2px 8px rgba(15, 23, 42, 0.05);
}}
.ev-item-card {{
    background: #ffffff;
    border: 1px solid #e2e8f0;
    border-radius: 12px;
    padding: 14px 16px 8px 16px;
    margin-bottom: 10px;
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
    font-size: 0.88rem;
    color: #475569;
    line-height: 1.5;
    margin-bottom: 6px;
}}
.ev-ref-row {{
    display: flex;
    flex-wrap: wrap;
    gap: 8px;
    margin: 6px 0 4px 0;
}}
.ev-ref-badge {{
    background: #f8fafc;
    border: 1px solid #cbd5e1;
    color: #334155;
    border-radius: 8px;
    padding: 3px 10px;
    font-size: 0.82rem;
    font-weight: 600;
}}
.ev-gap-warn {{
    background: #fef3c7;
    border: 1px solid #f59e0b;
    color: #92400e;
    border-radius: 8px;
    padding: 3px 10px;
    font-size: 0.82rem;
    font-weight: 700;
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


# ==============================================================================
# 共用單人評核表單元件（同時支援手機自評、小主管初評、館長後台批次複評）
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
    """
    渲染單一受評人在特定層級（SELF / L1 / L2）之互動評分表單。
    - 當 rater_tier == 'SELF'：自動隱藏加分項與主管反饋區。
    - 當 rater_tier in ('L1', 'L2')：同屏顯示自評（與一層）對照分數、加分項與必填反饋類別／具體事項。
    - 當 allow_gm_rec == True：底部同步開放『四、館長建議權（調薪名單建議）』。
    """
    period = period_meta["period"]
    is_period_locked = bool(period_meta.get("is_locked", False))
    blind_self_first = bool(period_meta.get("blind_self_first", True))

    eid = target_emp["emp_id"]
    emp_name = target_emp["name"]
    items_schema = target_emp.get("items_schema", [])

    cur_tier_data = compiled_emp_state.get(rater_tier) or {}
    self_data = compiled_emp_state.get("SELF") or {}
    l1_data = compiled_emp_state.get("L1") or {}
    gm_data = compiled_emp_state.get("GM_REC") or {}

    is_submitted = cur_tier_data.get("status") == "SUBMITTED"
    read_only = is_submitted or is_period_locked

    # 盲評順序卡控（若啟用，且受評人尚未送出自評，阻擋 L1/L2 先打分）
    if rater_tier in ("L1", "L2") and blind_self_first and self_data.get("status") != "SUBMITTED":
        st.warning(
            f"🔒 **盲評順序保護中**：同仁 **{emp_name}（{eid}）** 尚未正式送出自評表（目前狀態：`{'草稿暫存' if self_data.get('raw_scores') else '尚未開始'}`）。\n\n"
            "依考核規範，建議由同仁先完成自評再進行主管評分以免互相影響。若遇同仁長假等特殊情況，館長可於後台暫時關閉盲評順序鎖。"
        )
        return

    tier_label_map = {
        "SELF": "📝 本人自評",
        "L1": f"👔 第一層主管評核（{target_emp['l1_manager']}）",
        "L2": f"🏛️ 第二層主管複評（{target_emp['l2_manager']}）",
    }

    # 受評人資訊小卡
    st.markdown(
        f"""
        <div style="background:#f8fafc;border:1px solid #cbd5e1;border-radius:12px;padding:12px 16px;margin-bottom:10px;">
            <div style="display:flex;flex-wrap:wrap;justify-content:space-between;align-items:center;gap:8px;">
                <div>
                    <span style="font-size:1.1rem;font-weight:800;color:#0f172a;">{html.escape(emp_name)}</span>
                    <span style="color:#64748b;font-size:0.9rem;margin-left:6px;">#{html.escape(eid)} ｜ {html.escape(target_emp['dept'])} ｜ {html.escape(target_emp['eval_role'])}</span>
                </div>
                <div style="font-size:0.85rem;font-weight:700;color:#1e40af;background:#dbeafe;padding:4px 10px;border-radius:999px;">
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

    st.info(SCORE_ANCHORS_TEXT)

    # 主管快速輔助：一鍵將空白題先填入基準分（僅未鎖定時提供）
    saved_scores = cur_tier_data.get("raw_scores") or {}
    quick_fill_key = f"{key_prefix}_{period}_{eid}_{rater_tier}_qfill"

    if not read_only and rater_tier in ("L1", "L2"):
        qf_c1, qf_c2, qf_c3 = st.columns([2.2, 1.5, 2.3])
        qf_val = qf_c1.selectbox(
            "⚡ 主管效率輔助：將「尚未填寫」之必填題預設帶入基準分（帶入後仍可逐題微調）",
            options=[None, 7.5, 8.0, 8.5, 9.0],
            format_func=lambda x: "— 請選擇快速帶入分數 —" if x is None else f"未填項先帶入 {x:.1f} 分",
            key=f"{quick_fill_key}_sel",
        )
        if qf_c2.button("套用至空白題", key=f"{quick_fill_key}_btn", disabled=(qf_val is None)):
            for it in items_schema:
                if not it.get("optional"):
                    w_key = f"{key_prefix}_{period}_{eid}_{rater_tier}_sc_{it['key']}"
                    if st.session_state.get(w_key) is None:
                        st.session_state[w_key] = float(qf_val)
            st.rerun()

    # 收集目前畫面上每一題的輸入值
    live_scores = {}
    self_raw = self_data.get("raw_scores") or {}
    l1_raw = l1_data.get("raw_scores") or {}

    def _render_single_item(it: dict):
        k = it["key"]
        w_pct = int(round(float(it["weight"]) * 100))
        w_key = f"{key_prefix}_{period}_{eid}_{rater_tier}_sc_{k}"

        init_v = parse_valid_score(saved_scores.get(k))
        if w_key not in st.session_state and init_v is not None:
            st.session_state[w_key] = float(init_v)

        # 建立對照標籤（主管評核時顯示自評／一層分數）
        ref_badges_html = ""
        cur_v_preview = st.session_state.get(w_key, init_v)
        if rater_tier in ("L1", "L2"):
            badges = []
            s_v = parse_valid_score(self_raw.get(k))
            if s_v is not None:
                badges.append(f"<span class='ev-ref-badge'>👤 同仁自評：{s_v:.1f}</span>")
            if rater_tier == "L2":
                l1_v = parse_valid_score(l1_raw.get(k))
                if l1_v is not None:
                    badges.append(f"<span class='ev-ref-badge'>👔 第一層（{html.escape(target_emp['l1_manager'])}）：{l1_v:.1f}</span>")
            if s_v is not None and cur_v_preview is not None:
                diff = excel_round(float(cur_v_preview) - s_v, 1)
                if abs(diff) >= 2.0:
                    sign = "+" if diff > 0 else ""
                    badges.append(f"<span class='ev-gap-warn'>⚠️ 與自評落差 {sign}{diff:.1f} 分（建議於下方反饋具體說明）</span>")
            if badges:
                ref_badges_html = f"<div class='ev-ref-row'>{''.join(badges)}</div>"

        st.markdown(
            f"""
            <div class="ev-item-card">
                <div class="ev-item-head">
                    <span class="ev-item-title">{html.escape(str(it['seq']))}. {html.escape(it['title'])}</span>
                    <span class="ev-weight-pill">權重 {w_pct}%</span>
                </div>
                <div class="ev-item-desc">{html.escape(it['desc'])}</div>
                {ref_badges_html}
            </div>
            """,
            unsafe_allow_html=True,
        )

        inp_col1, inp_col2 = st.columns([2.2, 1.8])
        val = inp_col1.number_input(
            label=f"評分：{it['seq']}.{it['title']}（0.0 ~ 10.0）",
            min_value=0.0,
            max_value=10.0,
            value=init_v,
            step=0.1,
            format="%.1f",
            placeholder="請輸入 0.0 ~ 10.0（可填小數一位）",
            disabled=read_only,
            key=w_key,
            label_visibility="collapsed",
        )
        clean_v = parse_valid_score(val)
        if clean_v is not None:
            live_scores[k] = clean_v
            w_pts = excel_round(clean_v * float(it["weight"]) * 10, 1)
            inp_col2.caption(f"換算單項得分：**{w_pts:.1f}** 分（滿分 {w_pct:.0f} 分）")
        else:
            if it.get("optional"):
                inp_col2.caption("選填加分項（未加分請留白）")
            else:
                inp_col2.caption("尚未填寫")

    # 分區渲染：一、主要工作任務 (10 題)
    st.markdown("#### 一、主要工作任務（共 10 題，合計權重 50%）")
    for it in [x for x in items_schema if x["section"] == "task"]:
        _render_single_item(it)

    # 僅主管顯示加分項
    if rater_tier in ("L1", "L2"):
        with st.expander("➕ 主管特殊貢獻加分項（選填，權重上限 +5%，未加分請留白）", expanded=bool(saved_scores.get("TBONUS") is not None)):
            for it in [x for x in items_schema if x["section"] == "bonus"]:
                _render_single_item(it)

    # 二、核心態度指標 (4 題)
    st.markdown("#### 二、核心態度指標（共 4 題，合計權重 50%）")
    for it in [x for x in items_schema if x["section"] == "attitude"]:
        _render_single_item(it)

    # 即時計算本層加權得分並顯示懸浮統計卡
    live_calc = calculate_tier_scores(items_schema, live_scores, allow_bonus=(rater_tier != "SELF"))
    tot_disp = f"{live_calc['total_score']:.1f} 分" if live_calc["total_score"] is not None else "—"
    t_disp = f"{live_calc['task_subtotal']:.1f}" if live_calc["task_subtotal"] is not None else "0.0"
    a_disp = f"{live_calc['att_subtotal']:.1f}" if live_calc["att_subtotal"] is not None else "0.0"
    g_disp = compute_grade(live_calc["total_score"]) if live_calc["total_score"] is not None else "—"

    extra_mgr_avg_html = ""
    if rater_tier == "L2" and l1_data.get("total_score") is not None and live_calc["total_score"] is not None:
        fin_sim = compute_final_manager_summary(l1_data["total_score"], live_calc["total_score"], target_emp["l2_manager"])
        extra_mgr_avg_html = (
            f"<div style='margin-top:6px;padding-top:6px;border-top:1px dashed #cbd5e1;font-size:0.9rem;color:#0f172a;'>"
            f"🎯 <b>一二層主管核定平均預覽：{fin_sim['mgr_avg']:.1f} 分（等第：{fin_sim['grade']}）</b>"
            f"　<span style='color:#64748b;'>[ 第一層 {l1_data['total_score']:.1f} ＋ 第二層 {live_calc['total_score']:.1f} ÷ 2 ]</span></div>"
        )

    st.markdown(
        f"""
        <div class="ev-live-bar">
            <div style="display:flex;flex-wrap:wrap;justify-content:space-between;align-items:center;gap:10px;">
                <div>
                    <span style="font-size:0.85rem;color:#64748b;font-weight:700;">📊 即時自動加總對帳（零人工算錯）</span>
                    <div style="font-size:1.25rem;font-weight:800;color:#1e3a8a;margin-top:2px;">
                        本層合計：{tot_disp} <span style="font-size:0.9rem;color:#475569;font-weight:600;">（對應等第區間：{g_disp}）</span>
                    </div>
                </div>
                <div style="text-align:right;font-size:0.86rem;color:#334155;">
                    <div>必填進度：<b>{live_calc['req_filled']} / {live_calc['req_total']} 題</b></div>
                    <div>工作任務小計：<b>{t_disp}</b> ｜ 核心態度小計：<b>{a_disp}</b></div>
                </div>
            </div>
            {extra_mgr_avg_html}
        </div>
        """,
        unsafe_allow_html=True,
    )

    # 三、面談前暖身思考題（僅 SELF 顯示填寫；不計分、不回填人資 Excel，僅供館長一對一面談對焦）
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
            height=90,
            placeholder="寫下您最想優化的工作流程、工具或服務細節（1～3 句即可）...",
            disabled=read_only,
            key=f"{key_prefix}_{period}_{eid}_iv_q1",
        )
        iv_q2_ans = st.text_area(
            f"2️⃣【{iv_qs[1]['tag']}】{iv_qs[1]['question']}",
            value=saved_iv["q2"],
            height=90,
            placeholder="寫下日常交接、配合或團隊運作上的真實感受與想法...",
            disabled=read_only,
            key=f"{key_prefix}_{period}_{eid}_iv_q2",
        )
        fb_cat_val = "INTERVIEW_PREP"
        fb_txt_val = encode_interview_answers(iv_q1_ans, iv_q2_ans)

    # 三、主管反饋（僅 L1 / L2 顯示）
    if rater_tier in ("L1", "L2"):
        if allow_gm_rec and (saved_iv["q1"] or saved_iv["q2"]):
            with st.expander("💬 檢視該同仁填寫的「面談前暖身思考題」（館長參考）", expanded=False):
                st.markdown(f"- **1️⃣ {iv_qs[0]['question']}**\n  > {saved_iv['q1'] or '（尚未填寫）'}")
                st.markdown(f"- **2️⃣ {iv_qs[1]['question']}**\n  > {saved_iv['q2'] or '（尚未填寫）'}")
        st.markdown("#### 三、主管反饋（正式送出時為必填）")
        if rater_tier == "L2" and (l1_data.get("feedback_category") or l1_data.get("feedback_comment")):
            st.caption(
                f"💡 **第一層主管（{target_emp['l1_manager']}）反饋參考**："
                f"【{l1_data.get('feedback_category', '未分類')}】{l1_data.get('feedback_comment', '')}"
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
        fb_txt_val = st.text_area(
            "具體事項說明（請具體記述本考核期間之表現事例或改善建議）",
            value=cur_tier_data.get("feedback_comment", ""),
            height=100,
            placeholder="例如：面對客訴能冷靜處理並主動回報；建議下階段加強跨班交接明細核對...",
            disabled=read_only,
            key=f"{key_prefix}_{period}_{eid}_{rater_tier}_fbtxt",
        )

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

    # 底部操作按鈕列
    if not read_only:
        b_col1, b_col2 = st.columns([1, 1.4])
        if b_col1.button("💾 暫存草稿（稍後繼續填寫）", key=f"{key_prefix}_{period}_{eid}_{rater_tier}_draft", use_container_width=True):
            ok, msg = append_eval_submission(
                period=period,
                emp_id=eid,
                emp_name=emp_name,
                rater_tier=rater_tier,
                rater_id=rater_id,
                rater_name=rater_name,
                status="DRAFT",
                raw_scores=live_scores,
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

        if b_col2.button("✅ 確認無誤，正式送出簽核", type="primary", key=f"{key_prefix}_{period}_{eid}_{rater_tier}_submit", use_container_width=True):
            errors = []
            if not live_calc["is_complete"]:
                preview_miss = "、".join(live_calc["missing_titles"][:5])
                more_txt = f" 等共 {len(live_calc['missing_titles'])} 題" if len(live_calc["missing_titles"]) > 5 else ""
                errors.append(f"尚有必填題未填寫：{preview_miss}{more_txt}")
            if rater_tier in ("L1", "L2"):
                if not str(fb_cat_val).strip():
                    errors.append("請選擇『三、主管反饋』之反饋類別。")
                if not str(fb_txt_val).strip():
                    errors.append("請填寫『三、主管反饋』之具體事項說明。")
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
                    raw_scores=live_scores,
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
        # 若分數已送出鎖定，仍允許館長單獨更新調薪建議權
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
    """渲染主管初評／複評待辦名單切換器與對應評分卡"""
    done_cnt = sum(
        1 for t in targets if (compiled_map.get(t["emp_id"], {}).get(rater_tier) or {}).get("status") == "SUBMITTED"
    )
    st.markdown(f"##### 📋 本層待評核進度：已完成 **{done_cnt} / {len(targets)}** 位同仁")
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
            <p class="ev-hero-sub">手機直覺評分・自動加權防算錯・電子簽核加密存證</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    if not active_metas:
        st.info("📋 **目前尚未開放線上考核期別**\n\n請待館長於 `Hotel Master` 後台匯入本期考核名單並開啟填報後，再重新整理此頁面登入。")
        return

    # 期別選擇（若只有一個開放期別則自動選定）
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

    # 檢查登入狀態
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
                # 1. 比對 27 位館內受評名單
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

                # 2. 比對總部外部主管虛擬帳號 (HQ01 / HQ02...)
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

        # 貼心工號速查（僅顯示部門、姓名與 5 碼工號，絕不顯示驗證碼與任何分數）
        with st.expander("❓ 忘記自己的 5 碼工號？點此依部門速查工號"):
            depts = sorted(list({r["dept_short"] for r in roster}))
            q_dept = st.selectbox("選擇所屬部門", options=depts, key="lookup_dept_sel")
            dept_emps = [r for r in roster if r["dept_short"] == q_dept]
            lookup_lines = [f"- **{r['name']}**（{r['eval_role']}）👉 工號：`{r['emp_id']}`" for r in dept_emps]
            st.markdown("\n".join(lookup_lines))
        return

    # 已登入頂部狀態列與登出按鈕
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

    # 動態組裝此人擁有的評核任務分頁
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
                period_meta=cur_meta,
                target_emp=self_emp,
                rater_tier="SELF",
                rater_id=auth_user["login_id"],
                rater_name=user_name,
                compiled_emp_state=compiled_map.get(self_emp["emp_id"], {}),
                allow_gm_rec=False,
                key_prefix="portal_single",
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
                        period_meta=cur_meta,
                        target_emp=self_emp,
                        rater_tier="SELF",
                        rater_id=auth_user["login_id"],
                        rater_name=user_name,
                        compiled_emp_state=compiled_map.get(self_emp["emp_id"], {}),
                        allow_gm_rec=False,
                        key_prefix="portal_multi",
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
