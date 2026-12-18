# -*- coding: utf-8 -*-
"""
hr_eval_dashboard.py
路徒 PLUS 行旅（站前館）人事概況 — 績效考核統計分析與歷年建檔中樞
====================================================================
遵循 hotel-ui-ux-module 規範：
1. 深色高對比 Hero Banner (#1e293b -> #0f172a) 配小鹿金橘色條 (#f59e0b)。
2. 頂部可收合「期別管理、人資 Excel 雙向匯入與專屬連結發送控制台」。
3. 4 欄 Executive 語意色條 KPI 卡（完評進度／核定均分／等第分布／調薪與獎金母體）。
4. 五大戰略子分頁：
   - 🚦 即時催繳進度與誤送退回解鎖
   - ✍️ 館長直屬初評與全館複評工作台
   - 📊 部門分布與「自評 vs 核定」四象限認知落差雷達
   - 🗂️ 員工個人歷年考核檔案櫃（跨期成長曲線 + 14 題逐項強弱剖析）
   - 💰 獎金池一鍵同步 & 總部人資原版 .xlsx 無損回填匯出
"""

import datetime
import html
import importlib
import re
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

import hr_eval_engine as _hr_eval_engine_mod

if getattr(_hr_eval_engine_mod, "_ENGINE_V5_TAG", "") != "v5.0":
    _hr_eval_engine_mod = importlib.reload(_hr_eval_engine_mod)

from hr_eval_engine import (
    EMPLOYEE_ROSTER_COLS,
    analyze_employee_talent_profile,
    append_eval_submission,
    archive_period_results,
    build_period_analytics_df,
    clean_emp_id,
    clear_eval_caches,
    compile_period_state,
    compute_final_manager_summary,
    excel_round,
    export_filled_hr_workbook,
    extract_item_notes,
    extract_sub_scores,
    get_interview_questions_for_emp,
    get_original_xlsx_for_period,
    initialize_or_import_period_from_xlsx,
    load_eval_archive,
    load_eval_logs,
    load_eval_periods_meta,
    load_eval_roster,
    parse_interview_answers,
    parse_valid_score,
    save_employees_dataframe,
    sync_eval_to_bonus_config,
    update_period_settings,
)
import hr_eval_portal as _hr_eval_portal_mod

if getattr(_hr_eval_portal_mod, "_PORTAL_V5_TAG", "") != "v5.3":
    _hr_eval_portal_mod = importlib.reload(_hr_eval_portal_mod)

import hr_eval_rpg as _hr_eval_rpg_mod

if getattr(_hr_eval_rpg_mod, "_RPG_UI_VERSION", "") != "v4.2":
    _hr_eval_rpg_mod = importlib.reload(_hr_eval_rpg_mod)

from hr_eval_portal import (
    render_evaluation_form_card,
    render_four_tier_score_banner,
    render_supervisor_calibration_strip,
)
from hr_eval_rpg import (
    compute_employee_rpg_profile,
    compute_guild_distribution,
    render_guild_codex_html,
    render_mmorpg_character_sheet_html,
)
from hr_eval_subitems import get_subitems_for_kpi


def _detect_current_base_url() -> str:
    """優先透過瀏覽器端 st.context.url 精準擷取真實 .streamlit.app 公開網址（自動剝除內部 /~/+ 路徑）"""
    try:
        ctx = getattr(st, "context", None)
        raw_url = getattr(ctx, "url", None) if ctx is not None else None
        if raw_url:
            u = str(raw_url).split("?")[0].split("#")[0].rstrip("/")
            u = re.sub(r"/~/\+.*$", "", u).rstrip("/")
            if u.startswith("http") and "localhost" not in u and "127.0.0.1" not in u:
                return u

        headers = ctx.headers if ctx is not None else None
        if headers:
            origin = headers.get("Origin") or headers.get("Referer") or headers.get("origin") or headers.get("referer") or ""
            if origin and "streamlit.app" in str(origin):
                u = str(origin).split("?")[0].split("#")[0].rstrip("/")
                u = re.sub(r"/~/\+.*$", "", u).rstrip("/")
                return u

            host = headers.get("X-Forwarded-Host") or headers.get("Host") or ""
            host = str(host).split(",")[0].strip()
            if host and "localhost" not in host and "127.0.0.1" not in host:
                return f"https://{host}"
    except Exception:
        pass
    return "請貼上您平常開啟 Hotel Master 的網址"


def _inject_dashboard_css():
    st.markdown(
        """
<style>
.hrd-banner {
    background: linear-gradient(135deg, #1e293b 0%, #0f172a 100%);
    border-left: 5px solid #f59e0b;
    border-radius: 14px;
    padding: 18px 22px;
    color: #f8fafc;
    margin-bottom: 14px;
    box-shadow: 0 6px 18px rgba(15, 23, 42, 0.14);
}
.hrd-banner-title {
    font-size: 1.3rem;
    font-weight: 800;
    margin: 0 0 4px 0;
}
.hrd-banner-sub {
    font-size: 0.88rem;
    color: #cbd5e1;
    margin: 0;
}
.hrd-kpi {
    background: #ffffff;
    border: 1px solid #e2e8f0;
    border-radius: 12px;
    padding: 14px 16px;
    box-shadow: 0 2px 8px rgba(15, 23, 42, 0.04);
    height: 100%;
}
.hrd-kpi-label {
    font-size: 0.82rem;
    font-weight: 700;
    color: #64748b;
    margin-bottom: 4px;
}
.hrd-kpi-val {
    font-size: 1.45rem;
    font-weight: 800;
    color: #0f172a;
    font-variant-numeric: tabular-nums;
}
.hrd-kpi-sub {
    font-size: 0.8rem;
    color: #475569;
    margin-top: 4px;
}
</style>
        """,
        unsafe_allow_html=True,
    )


def render_hr_evaluation_dashboard(employees_df: pd.DataFrame | None = None):
    """對外主入口：掛載於『👥 人事概況』子頁籤中"""
    _inject_dashboard_css()

    metas = load_eval_periods_meta()
    archive_df = load_eval_archive()

    cur_p_label = metas[-1]["period"] if metas else "尚未建立期別"
    cur_r_label = metas[-1].get("period_range", "") if metas else "請先於下方控制台上傳總部人資考核表 .xlsx 初始化"

    st.markdown(
        f"""
        <div class="hrd-banner">
            <div class="hrd-banner-title">📝 站前館電子化績效考核與人才分析中樞</div>
            <p class="hrd-banner-sub">當前最新期別：{html.escape(cur_p_label)}（{html.escape(cur_r_label)}）｜前端隔離填報・gspread 原子防覆蓋・無損回填人資 Excel・直通獎金試算池</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # ==========================================================================
    # 頂部可收合控制台：上傳/吸回人資 .xlsx、期別切換、連結與驗證碼管理
    # ==========================================================================
    with st.expander("⚙️ 期別初始化／匯入人資 Excel（含總部填回檔差額吸回）＆ 填報入口連結管理", expanded=(len(metas) == 0)):
        up_c1, up_c2 = st.columns([1.6, 1.4])
        with up_c1:
            st.markdown("##### 📤 上傳總部人資考核表（`.xlsx`）")
            st.caption("支援：① 期初上傳空白表一鍵建立 27 人題庫與預設驗證碼；② 期中將總部二層主管填回之 `.xlsx` 拖入自動差額吸回成績；③ 匯入歷年（如上半年）已完成考核表建檔。")
            up_xlsx = st.file_uploader("選擇人資考核表 Excel 檔", type=["xlsx"], key="hr_eval_xlsx_uploader")
            ov_c1, ov_c2 = st.columns(2)
            ov_period = ov_c1.text_input("指定期別名稱（留白則自動讀取表內 B8 期別）", value="", placeholder="例：2026下半年")
            ov_blind = ov_c2.checkbox("啟用盲評順序（同仁送出自評後主管始可評分）", value=True, key="hr_eval_init_blind")
            if st.button("🚀 解析並寫入雲端考核題庫／吸回成績", type="primary", disabled=(up_xlsx is None), key="hr_eval_init_btn"):
                with st.spinner("正在解析 30 個頁籤題綱、權重與評核紀錄並同步至 Google Sheets..."):
                    ok, msg, _ = initialize_or_import_period_from_xlsx(
                        xlsx_bytes=up_xlsx.getvalue(),
                        override_period=ov_period.strip(),
                        blind_self_first=ov_blind,
                        import_prefilled_scores=True,
                        only_import_missing_or_newer=True,
                    )
                if ok:
                    st.success(f"✅ {msg}")
                    st.rerun()
                else:
                    st.error(f"❌ {msg}")

        with up_c2:
            st.markdown("##### 🔗 同仁與小主管專屬考核入口（免管理員密碼）")
            auto_url = _detect_current_base_url()
            base_url = st.text_input(
                "系統基準網址（已自動偵測您當前的真實網址）",
                value=auto_url,
                key=f"hr_eval_base_url_{auto_url}",
            ).rstrip("/")
            portal_url = f"{base_url}/?mode=eval"
            st.code(portal_url, language="text")
            st.caption("⚠️ **首次開放必看**：若手機點開顯示 `You do not have access to this app`，請至 `share.streamlit.io` 後台 → 本專案右側 `⋮` → `Settings` → `Sharing` → 改勾選 **This app is public** 儲存即可（主系統仍有管理員密碼鎖保護，安全無虞）。")
            line_msg = (
                f"【🦌 路徒 PLUS 站前館｜{cur_p_label} 線上績效考核通知】\n"
                f"請全體同仁點擊下方專屬連結完成本期線上自評（手機可直接填寫，系統自動加總）：\n"
                f"👉 {portal_url}\n\n"
                f"🔑 登入帳號：您的 5 碼工號（忘記工號可於登入頁下方依部門速查）\n"
                f"🔐 預設驗證碼：您的「到職月日 4 碼」（例：6月21日到職請輸入 0621）\n"
                f"⚠️ 確認 14 題皆填妥後請點擊「正式送出簽核」才算完成喔！"
            )
            st.text_area("📢 一鍵複製 LINE 群組發布文案：", value=line_msg, height=138, key="hr_eval_line_announce")
            if st.button("🔄 強制重新整理雲端最新填報數據", key="hr_eval_force_refresh"):
                clear_eval_caches()
                st.toast("已重新同步雲端最新考核數據！")
                st.rerun()

    if not metas:
        st.info("💡 **尚未建立任何電子考核期別**：請展開上方控制台，上傳 `15_路徒PLUS行旅站前館_2026下半年考核表.xlsx` 即可於 5 秒內完成全館 27 人建檔！")
        return

    # 期別選擇列與全域規則切換
    p_list = [m["period"] for m in metas]
    ctrl_c1, ctrl_c2, ctrl_c3 = st.columns([1.4, 1.3, 1.3])
    sel_period = ctrl_c1.selectbox("📅 檢視／管理考核期別", options=p_list, index=len(p_list) - 1, key="hr_eval_active_period_sel")
    cur_meta = next(m for m in metas if m["period"] == sel_period)

    new_blind = ctrl_c2.toggle(
        "🔒 強制同仁先完成自評（盲評順序鎖）",
        value=bool(cur_meta.get("blind_self_first", True)),
        key=f"hr_eval_blind_toggle_{sel_period}",
    )
    if new_blind != bool(cur_meta.get("blind_self_first", True)):
        update_period_settings(sel_period, blind_self_first=new_blind)
        st.toast(f"已{'開啟' if new_blind else '關閉'}盲評順序保護")
        st.rerun()

    new_lock = ctrl_c3.toggle(
        "🔐 鎖定本期填報入口（結算封存防異動）",
        value=bool(cur_meta.get("is_locked", False)),
        key=f"hr_eval_lock_toggle_{sel_period}",
    )
    if new_lock != bool(cur_meta.get("is_locked", False)):
        update_period_settings(sel_period, is_locked=new_lock)
        st.toast(f"已{'鎖定封存' if new_lock else '重新開放'}本期填報入口")
        st.rerun()

    roster = load_eval_roster(sel_period)
    logs = load_eval_logs(sel_period)
    compiled_map = compile_period_state(roster, logs)
    df_ana = build_period_analytics_df(roster, compiled_map)

    # 與現有 employees 表自動雙向對帳提示
    if employees_df is not None and not employees_df.empty and not df_ana.empty:
        emp_sys_names = set(employees_df["name"].astype(str).str.strip()) if "name" in employees_df.columns else set()
        eval_names = set(df_ana["name"].astype(str).str.strip())
        missing_in_sys = sorted(list(eval_names - emp_sys_names))
        if missing_in_sys:
            st.caption(
                f"🔍 **人事編制自動對帳提醒**：本期考核表中有 **{len(missing_in_sys)} 位** 同仁尚未登錄於『員工編制表』中（`{', '.join(missing_in_sys)}`），若需參與獎金試算請記得至員工編制頁籤補登月薪與資訊。"
            )

    # ==========================================================================
    # 4 欄 Executive KPI 卡片
    # ==========================================================================
    n_total = len(df_ana)
    n_all_done = int((df_ana["stage"] == "🟢 已完評").sum()) if n_total else 0
    n_self_done = int((df_ana["self_status"] == "已送出").sum()) if n_total else 0
    n_l1_done = int((df_ana["l1_status"] == "已送出").sum()) if n_total else 0
    n_l2_done = int(df_ana["l2_status"].isin(["已送出", "免評"]).sum()) if n_total else 0

    valid_mgr = df_ana["mgr_avg"].dropna()
    valid_self = df_ana["self_total"].dropna()
    avg_mgr_str = f"{valid_mgr.mean():.1f} 分" if not valid_mgr.empty else "—"
    avg_self_str = f"{valid_self.mean():.1f}" if not valid_self.empty else "—"
    valid_gap = df_ana["self_mgr_gap"].dropna()
    avg_gap_str = f"{valid_gap.mean():+.1f} 分" if not valid_gap.empty else "—"

    g_counts = df_ana["grade"].value_counts().to_dict()
    g_u = g_counts.get("優等", 0)
    g_a = g_counts.get("甲等", 0)
    g_b = g_counts.get("乙等", 0)
    g_c = g_counts.get("丙等", 0)

    n_gm_rec = int((df_ana["gm_rec_cat"].astype(str).str.strip() != "").sum()) if n_total else 0
    cutoff_dt_str = cur_meta.get("cutoff_date") or "2026-12-31"
    try:
        cutoff_dt_default = datetime.date.fromisoformat(cutoff_dt_str[:10])
    except Exception:
        cutoff_dt_default = datetime.date(2026, 12, 31)

    eligible_cnt = 0
    for _, r in df_ana.iterrows():
        if r["name"] == "余冠傑":
            continue
        hd = pd.to_datetime(r["hire_date"], errors="coerce")
        if pd.isna(hd) or (pd.to_datetime(cutoff_dt_default) - hd).days >= 180:
            eligible_cnt += 1

    k1, k2, k3, k4 = st.columns(4)
    k1.markdown(
        f"""
        <div class="hrd-kpi" style="border-top:4px solid #3b82f6;">
            <div class="hrd-kpi-label">全館三層完評進度</div>
            <div class="hrd-kpi-val">{n_all_done} / {n_total} 人</div>
            <div class="hrd-kpi-sub">自評 {n_self_done} ｜ 一層 {n_l1_done} ｜ 二層 {n_l2_done}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    k2.markdown(
        f"""
        <div class="hrd-kpi" style="border-top:4px solid #f59e0b;">
            <div class="hrd-kpi-label">全館主管核定平均分</div>
            <div class="hrd-kpi-val">{avg_mgr_str}</div>
            <div class="hrd-kpi-sub">同仁自評均分 {avg_self_str} ｜ 平均落差 {avg_gap_str}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    k3.markdown(
        f"""
        <div class="hrd-kpi" style="border-top:4px solid #10b981;">
            <div class="hrd-kpi-label">績效等第結構分布</div>
            <div class="hrd-kpi-val">優 {g_u} · 甲 {g_a} · 乙 {g_b} · 丙 {g_c}</div>
            <div class="hrd-kpi-sub">優等(≥90) ｜ 甲等(80-89.9) ｜ 乙等(70-79.9)</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    k4.markdown(
        f"""
        <div class="hrd-kpi" style="border-top:4px solid #8b5cf6;">
            <div class="hrd-kpi-label">調薪建議 ＆ 獎金合格母體</div>
            <div class="hrd-kpi-val">{n_gm_rec} 人建議 ／ {eligible_cnt} 人入池</div>
            <div class="hrd-kpi-sub">基準日 {cutoff_dt_default} 任職滿 180 天合格數</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown("<div style='height:12px'></div>", unsafe_allow_html=True)

    # ==========================================================================
    # 五大核心管理子分頁
    # ==========================================================================
    t_prog, t_gm_grade, t_analytics, t_dossier, t_export = st.tabs([
        "🚦 催繳進度與帳密解鎖",
        "✍️ 館長初評／複評工作台",
        "📊 9宮格調性、特質與落差雷達",
        "🗂️ 個人檔案櫃與面談引導卡",
        "💰 獎金池連動 ＆ 人資 Excel 匯出",
    ])

    # --------------------------------------------------------------------------
    # Tab 1: 催繳進度、LINE 催繳文案與誤送退回解鎖
    # --------------------------------------------------------------------------
    with t_prog:
        f_c1, f_c2, f_c3 = st.columns([1.2, 1.2, 1.6])
        dept_opts = ["全部部門"] + sorted(df_ana["dept_short"].unique().tolist())
        sel_d = f_c1.selectbox("篩選部門", options=dept_opts, key="hrd_filt_dept")
        stage_opts = ["全部狀態", "⚪ 自評未交", "🟡 填寫草稿中", "🟠 待一層初評", "🔵 待二層複評", "🟢 已完評"]
        sel_st = f_c2.selectbox("篩選進度燈號", options=stage_opts, key="hrd_filt_stage")
        kw_q = f_c3.text_input("🔍 搜尋姓名、工號或主管", key="hrd_filt_kw")

        view_df = df_ana.copy()
        if sel_d != "全部部門":
            view_df = view_df[view_df["dept_short"] == sel_d]
        if sel_st != "全部狀態":
            view_df = view_df[view_df["stage"] == sel_st]
        if kw_q.strip():
            q = kw_q.strip()
            view_df = view_df[
                view_df["name"].str.contains(q, case=False, na=False)
                | view_df["emp_id"].str.contains(q, case=False, na=False)
                | view_df["l1_manager"].str.contains(q, case=False, na=False)
                | view_df["l2_manager"].str.contains(q, case=False, na=False)
            ]

        cliff_df = df_ana[df_ana["cliff_warning"].astype(str).str.strip() != ""]
        if not cliff_df.empty:
            c_items = [f"**{r['name']}**（{r['mgr_avg']:.1f} 分，{r['cliff_warning']}）" for _, r in cliff_df.iterrows()]
            st.warning(f"🔔 **等第懸崖提醒（共 {len(cliff_df)} 位）**：" + "、".join(c_items) + " — 建議於複評定案前確認是否微調跨線。")

        disp_cols = [
            "seq", "stage", "dept_short", "emp_id", "name", "eval_role",
            "self_status", "self_total", "l1_manager", "l1_status", "l1_total",
            "l2_manager", "l2_status", "l2_total", "mgr_avg", "official_status", "grade", "cliff_warning", "gm_rec_cat",
        ]
        st.dataframe(
            view_df[disp_cols],
            use_container_width=True,
            hide_index=True,
            column_config={
                "seq": st.column_config.NumberColumn("序", width="small"),
                "stage": st.column_config.TextColumn("目前進度"),
                "dept_short": st.column_config.TextColumn("部門", width="small"),
                "emp_id": st.column_config.TextColumn("工號", width="small"),
                "name": st.column_config.TextColumn("姓名", width="small"),
                "eval_role": st.column_config.TextColumn("考核職位"),
                "self_status": st.column_config.TextColumn("自評狀態", width="small"),
                "self_total": st.column_config.NumberColumn("① 自評分", format="%.1f"),
                "l1_manager": st.column_config.TextColumn("第一層主管", width="small"),
                "l1_status": st.column_config.TextColumn("一層狀態", width="small"),
                "l1_total": st.column_config.NumberColumn("② 一層分", format="%.1f"),
                "l2_manager": st.column_config.TextColumn("第二層主管", width="small"),
                "l2_status": st.column_config.TextColumn("二層狀態", width="small"),
                "l2_total": st.column_config.NumberColumn("③ 二層分", format="%.1f"),
                "mgr_avg": st.column_config.NumberColumn("④ 現場正式分數(一二層均)", format="%.1f"),
                "official_status": st.column_config.TextColumn("正式定案", width="small"),
                "grade": st.column_config.TextColumn("等第", width="small"),
                "cliff_warning": st.column_config.TextColumn("等第臨界提醒"),
                "gm_rec_cat": st.column_config.TextColumn("館長建議"),
            },
        )

        sub_c1, sub_c2 = st.columns(2)
        with sub_c1:
            st.markdown("##### 📢 未完成名單一鍵催繳文案")
            unsubmitted_self = df_ana[df_ana["self_status"] != "已送出"]
            pending_l1 = df_ana[(df_ana["self_status"] == "已送出") & (df_ana["l1_status"] != "已送出")]
            remind_lines = [f"【⏰ {sel_period} 線上考核進度提醒】"]
            if not unsubmitted_self.empty:
                by_d = unsubmitted_self.groupby("dept_short")["name"].apply(list).to_dict()
                remind_lines.append("📌 尚未送出「本人自評」同仁：")
                for d_k, nms in by_d.items():
                    remind_lines.append(f"  ・{d_k}：{'、'.join(nms)}")
            else:
                remind_lines.append("🎉 全館同仁「本人自評」皆已 100% 送出完畢！")
            if not pending_l1.empty:
                by_m1 = pending_l1.groupby("l1_manager")["name"].apply(list).to_dict()
                remind_lines.append("📌 待「第一層主管」初評：")
                for m_k, nms in by_m1.items():
                    remind_lines.append(f"  ・{m_k}（待評 {len(nms)} 人）：{'、'.join(nms)}")
            st.text_area("複製貼至群組：", value="\n".join(remind_lines), height=150, key="hrd_remind_box")

        with sub_c2:
            st.markdown("##### 🔓 誤送退回重填（保留原填分數，解除鎖定）")
            st.caption("當同仁或小主管按出「正式送出」後發現填錯題，可在此幫他解鎖退回草稿狀態修改。")
            ul_c1, ul_c2 = st.columns(2)
            ul_emp_idx = ul_c1.selectbox(
                "選擇受評同仁",
                options=list(range(len(roster))),
                format_func=lambda i: f"{roster[i]['dept_short']} - {roster[i]['name']} (#{roster[i]['emp_id']})",
                key="hrd_unlock_emp",
            )
            ul_tier = ul_c2.selectbox(
                "選擇要解鎖的評核層級",
                options=["SELF", "L1", "L2"],
                format_func=lambda x: {"SELF": "本人自評 (SELF)", "L1": "第一層主管 (L1)", "L2": "第二層主管 (L2)"}[x],
                key="hrd_unlock_tier",
            )
            target_ul_emp = roster[ul_emp_idx]
            cur_ul_state = (compiled_map.get(target_ul_emp["emp_id"], {}).get(ul_tier) or {}).get("status", "未填")
            if st.button(f"🔓 解鎖退回草稿（目前狀態：{cur_ul_state}）", disabled=(cur_ul_state != "SUBMITTED"), key="hrd_unlock_btn"):
                ok, msg = append_eval_submission(
                    period=sel_period,
                    emp_id=target_ul_emp["emp_id"],
                    emp_name=target_ul_emp["name"],
                    rater_tier=ul_tier,
                    rater_id="ADMIN",
                    rater_name="館長後台解鎖",
                    status="UNLOCKED",
                )
                if ok:
                    st.success(f"已解鎖 {target_ul_emp['name']} 之 {ul_tier} 表單，原填寫內容已完整保留為草稿！")
                    st.rerun()

        # 帳密管理摺疊面板
        with st.expander("🔑 檢視／微調全館同仁與總部主管 4 碼驗證碼（PIN 碼管理）"):
            st.caption("可直接於表格『4碼驗證碼』欄位雙擊修改，完成後點擊下方儲存按鈕生效。")
            pin_edit_df = df_ana[["emp_id", "name", "dept_short", "eval_role", "hire_date", "pin_code"]].copy()
            edited_pins = st.data_editor(
                pin_edit_df,
                disabled=["emp_id", "name", "dept_short", "eval_role", "hire_date"],
                hide_index=True,
                use_container_width=True,
                column_config={
                    "emp_id": "工號",
                    "name": "姓名",
                    "dept_short": "部門",
                    "eval_role": "考核職位",
                    "hire_date": "到職日",
                    "pin_code": st.column_config.TextColumn("🔐 4碼驗證碼 (可雙擊修改)"),
                },
                key=f"hrd_pin_editor_{sel_period}",
            )
            hq_accs = cur_meta.get("hq_accounts", [])
            edited_hq = hq_accs
            if hq_accs:
                st.markdown("**🏛️ 總部評核主管專屬線上登入代碼（若總部採線上點選時提供）：**")
                hq_df = pd.DataFrame(hq_accs)
                edited_hq_df = st.data_editor(
                    hq_df,
                    disabled=["login_id", "name", "role_label"],
                    hide_index=True,
                    column_config={
                        "login_id": "登入代碼",
                        "name": "主管姓名",
                        "pin_code": "🔐 驗證碼 (可修改)",
                        "role_label": "角色說明",
                    },
                    key=f"hrd_hq_pin_editor_{sel_period}",
                )
                edited_hq = edited_hq_df.to_dict("records")

            if st.button("💾 儲存驗證碼變更", key=f"hrd_save_pins_{sel_period}"):
                pin_map = {
                    clean_emp_id(r["emp_id"]): str(r["pin_code"]).strip()
                    for _, r in edited_pins.iterrows()
                }
                ok, msg = update_period_settings(sel_period, pin_updates=pin_map, hq_accounts=edited_hq)
                if ok:
                    st.success("✅ 驗證碼設定已更新！")
                    st.rerun()
                else:
                    st.error(f"更新失敗：{msg}")

    # --------------------------------------------------------------------------
    # Tab 2: 館長直屬初評、複評與後台代登工作台
    # --------------------------------------------------------------------------
    with t_gm_grade:
        gm_emp = next((r for r in roster if r["eval_role"] == "館長"), None)
        gm_name = gm_emp["name"] if gm_emp else "余冠傑"
        gm_id = gm_emp["emp_id"] if gm_emp else "GM"

        # ⚖️ 跨部門一層主管寬嚴度與現場正式均分校準表（協助館長複評前對齊各組給分標準）
        with st.expander("⚖️ 跨部門一層主管寬嚴度與「現場正式核定均分」校準表（點擊展開）", expanded=False):
            cal_rows = []
            for l1_mgr, grp in df_ana.groupby("l1_manager"):
                l1_s = grp["l1_total"].dropna()
                l2_s = grp["l2_total"].dropna()
                off_s = grp["mgr_avg"].dropna()
                fin_s = grp[grp["is_final"] == True]
                a_plus_cnt = int((off_s >= 80.0).sum()) if not off_s.empty else 0
                cal_rows.append({
                    "第一層主管": l1_mgr,
                    "管轄部門": "／".join(sorted(grp["dept_short"].unique().tolist())),
                    "受評人數": len(grp),
                    "一層已評": f"{len(l1_s)}/{len(grp)}",
                    "一層均分": round(float(l1_s.mean()), 1) if not l1_s.empty else None,
                    "二層均分": round(float(l2_s.mean()), 1) if not l2_s.empty else None,
                    "現場正式均分": round(float(off_s.mean()), 1) if not off_s.empty else None,
                    "已正式定案": f"{len(fin_s)}/{len(grp)}",
                    "甲等以上占比": f"{a_plus_cnt}/{len(off_s)} ({round(a_plus_cnt / len(off_s) * 100)}%)" if not off_s.empty else "—",
                })
            if cal_rows:
                st.dataframe(
                    pd.DataFrame(cal_rows),
                    use_container_width=True,
                    hide_index=True,
                    column_config={
                        "一層均分": st.column_config.NumberColumn("一層均分", format="%.1f"),
                        "二層均分": st.column_config.NumberColumn("二層均分", format="%.1f"),
                        "現場正式均分": st.column_config.NumberColumn("現場正式均分", format="%.1f"),
                    },
                )
                st.caption("💡 複評前可比對蔡彤妤（房務）、陳美蓁（櫃檯）、李玉涵（餐飲）三組的一層均分落差，利用下方「目標正式分數反推配分器」拉齊全館公平基準。")

        def _fmt_emp_option_4tier(emp_d: dict, tier_chk: str) -> str:
            c_e = compiled_map.get(emp_d["emp_id"], {})
            st_ok = (c_e.get(tier_chk) or {}).get("status") == "SUBMITTED"
            s_t = (c_e.get("SELF") or {}).get("total_score")
            l1_t = (c_e.get("L1") or {}).get("total_score")
            l2_t = (c_e.get("L2") or {}).get("total_score")
            fin_e = compute_final_manager_summary(l1_t, l2_t, emp_d.get("l2_manager", ""))
            s_tx = f"{s_t:.1f}" if s_t is not None else "—"
            l1_tx = f"{l1_t:.1f}" if l1_t is not None else "—"
            l2_tx = f"{l2_t:.1f}" if l2_t is not None else "—"
            off_tx = f"{fin_e['mgr_avg']:.1f}({fin_e['grade']})" if fin_e["mgr_avg"] is not None else "—"
            badge = "🟢已評" if st_ok else ("🔵待複評" if tier_chk == "L2" else "🟠待評")
            return f"{badge} ｜ {emp_d['dept_short']} - {emp_d['name']}（{emp_d['eval_role']}）｜ 自評 {s_tx} · 一層 {l1_tx} · 二層 {l2_tx} · 正式 {off_tx}"

        mode_opts = [
            f"👔 館長擔任「第一層主管」初評（直屬同仁）",
            f"🏛️ 館長擔任「第二層主管」複評（跨組複評＋調薪建議）",
            f"📝 館長本人自評表（{gm_name}）",
            "🛠️ 管理員全館檢視／代登模式（可切換任意同仁與層級）",
        ]
        gm_work_mode = st.radio("選擇批閱模式：", options=mode_opts, horizontal=True, key="hrd_gm_work_mode")

        if gm_work_mode == mode_opts[0]:
            t_list = [r for r in roster if r["l1_manager"] == gm_name]
            if not t_list:
                st.info("本期無設定館長為第一層主管之同仁。")
            else:
                render_supervisor_calibration_strip(t_list, "L1", compiled_map)
                sel_i = st.selectbox(
                    f"選擇直屬受評同仁（共 {len(t_list)} 人）：",
                    options=list(range(len(t_list))),
                    format_func=lambda i: _fmt_emp_option_4tier(t_list[i], "L1"),
                    key="hrd_gm_l1_sel",
                )
                render_evaluation_form_card(
                    cur_meta, t_list[sel_i], "L1", gm_id, gm_name,
                    compiled_map.get(t_list[sel_i]["emp_id"], {}),
                    allow_gm_rec=True, key_prefix="hrd_gml1",
                )

        elif gm_work_mode == mode_opts[1]:
            t_list = [r for r in roster if r["l2_manager"] == gm_name]
            if not t_list:
                st.info("本期無設定館長為第二層主管之同仁。")
            else:
                render_supervisor_calibration_strip(t_list, "L2", compiled_map)
                sel_i = st.selectbox(
                    f"選擇跨組複評同仁（共 {len(t_list)} 人）：",
                    options=list(range(len(t_list))),
                    format_func=lambda i: _fmt_emp_option_4tier(t_list[i], "L2"),
                    key="hrd_gm_l2_sel",
                )
                render_evaluation_form_card(
                    cur_meta, t_list[sel_i], "L2", gm_id, gm_name,
                    compiled_map.get(t_list[sel_i]["emp_id"], {}),
                    allow_gm_rec=True, key_prefix="hrd_gml2",
                )

        elif gm_work_mode == mode_opts[2]:
            if gm_emp:
                render_evaluation_form_card(
                    cur_meta, gm_emp, "SELF", gm_id, gm_name,
                    compiled_map.get(gm_emp["emp_id"], {}),
                    allow_gm_rec=False, key_prefix="hrd_gmself",
                    full_roster=roster, full_compiled_map=compiled_map,
                )
            else:
                st.info("本期受評名單中未包含館長分頁。")

        else:
            adm_c1, adm_c2 = st.columns([2, 1.2])
            adm_i = adm_c1.selectbox(
                "選擇任意受評同仁：",
                options=list(range(len(roster))),
                format_func=lambda i: f"{roster[i]['seq']:02d}. {roster[i]['dept_short']} - {roster[i]['name']}（{roster[i]['eval_role']}）",
                key="hrd_adm_emp_sel",
            )
            adm_tier = adm_c2.selectbox(
                "檢視／代登層級：",
                options=["SELF", "L1", "L2"],
                format_func=lambda x: {
                    "SELF": f"本人自評（{roster[adm_i]['name']}）",
                    "L1": f"第一層主管（{roster[adm_i]['l1_manager']}）",
                    "L2": f"第二層主管（{roster[adm_i]['l2_manager']}）",
                }[x],
                key="hrd_adm_tier_sel",
            )
            t_emp = roster[adm_i]
            r_nm = t_emp["name"] if adm_tier == "SELF" else (t_emp["l1_manager"] if adm_tier == "L1" else t_emp["l2_manager"])
            render_evaluation_form_card(
                cur_meta, t_emp, adm_tier, "ADMIN", r_nm,
                compiled_map.get(t_emp["emp_id"], {}),
                allow_gm_rec=True, key_prefix="hrd_adm_proxy",
                full_roster=roster, full_compiled_map=compiled_map,
            )

    # --------------------------------------------------------------------------
    # Tab 3: 9 宮格人才調性、團隊特質地圖、一二層分歧警示與認知落差雷達
    # --------------------------------------------------------------------------
    with t_analytics:
        cutoff_str = cur_meta.get("cutoff_date", "2026-12-31")
        rpg_map = {}
        for r_emp in roster:
            rp = compute_employee_rpg_profile(r_emp, (compiled_map.get(r_emp["emp_id"]) or {}).get("SELF"), cutoff_str)
            rpg_map[r_emp["emp_id"]] = f"{rp['class_name']} (Lv.{rp['level']})" if rp else "尚未解鎖"

        guild_info = compute_guild_distribution(roster, compiled_map, cutoff_str)
        preview_all_color = st.toggle(
            "顯示 8 大職業全彩立繪預覽（未解鎖職業預設呈現灰階剪影）",
            value=(guild_info["unlocked_total"] == 0),
            key="hrd_guild_color_preview",
        )
        if preview_all_color:
            preview_guild = {
                **guild_info,
                "rows": [{**r, "count": max(1, r["count"])} for r in guild_info["rows"]],
            }
            # 仍保留真實人數標籤，僅將預覽切換為全彩立繪
            for orig_r, prev_r in zip(guild_info["rows"], preview_guild["rows"]):
                prev_r["_force_color"] = True
                prev_r["count"] = orig_r["count"]
            st.markdown(render_guild_codex_html(preview_guild), unsafe_allow_html=True)
        else:
            st.markdown(render_guild_codex_html(guild_info), unsafe_allow_html=True)
        st.divider()

        scored_df = df_ana.dropna(subset=["self_total", "mgr_avg"], how="all").copy()
        if scored_df.empty:
            st.info("📊 尚無已填寫之評核分數，待同仁或主管送出後將自動生成 9 宮格調性圖、團隊特質地圖與部門標準差分析。")
        else:
            # 🚨 一二層雙主管分歧警示橫幅 (|L1 - L2| >= 5.0)
            div_df = df_ana[df_ana["mgr_div_flag"].astype(str).str.strip() != ""]
            if not div_df.empty:
                div_lines = [
                    f"- **{r['dept_short']}｜{r['name']}**：一層（{r['l1_manager']}）`{r['l1_total']:.1f}` vs 二層（{r['l2_manager']}）`{r['l2_total']:.1f}` → {r['mgr_div_flag']}"
                    for _, r in div_df.iterrows()
                ]
                st.error(
                    f"🚨 **偵測到 {len(div_df)} 位同仁出現「一二層雙主管評分分歧（≥ 5.0 分）」**（建議先與第一層主管對焦 5 分鐘再約談同仁）：\n\n"
                    + "\n".join(div_lines)
                )

            # ---- 第一排：9 宮格人才調性互動散佈圖 (任務 0-10 × 態度 0-10，切線 7.0 & 8.0) ----
            nb_df = df_ana.dropna(subset=["task_avg_10", "att_avg_10"]).copy()
            if not nb_df.empty:
                nb_df["rpg_role"] = nb_df["emp_id"].map(rpg_map).fillna("尚未解鎖")
                st.markdown("##### 🧩 全館 9 宮格人才調性矩陣（任務執行力 × 核心態度｜切線：≥8.0 高 · 7.0–7.9 中 · ≤6.9 低）")
                fig_nb = px.scatter(
                    nb_df,
                    x="att_avg_10",
                    y="task_avg_10",
                    color="nine_box_label",
                    text="name",
                    hover_data=["dept_short", "eval_role", "rpg_role", "mgr_avg", "top2_strengths", "team_usage", "awareness_tag"],
                    labels={
                        "att_avg_10": "核心態度加權均分（0–10，含配合度20%）",
                        "task_avg_10": "工作任務加權均分（0–10）",
                        "nine_box_label": "9宮格調性",
                    },
                )
                fig_nb.update_traces(textposition="top center", marker=dict(size=13, line=dict(width=1, color="#0f172a")))
                fig_nb.add_vline(x=7.0, line_dash="dash", line_color="#f59e0b", annotation_text="態度7.0")
                fig_nb.add_vline(x=8.0, line_dash="dash", line_color="#10b981", annotation_text="態度8.0")
                fig_nb.add_hline(y=7.0, line_dash="dash", line_color="#f59e0b", annotation_text="任務7.0")
                fig_nb.add_hline(y=8.0, line_dash="dash", line_color="#10b981", annotation_text="任務8.0")
                fig_nb.update_layout(
                    height=430,
                    xaxis_range=[5.0, 10.2],
                    yaxis_range=[5.0, 10.2],
                    margin=dict(l=20, r=20, t=25, b=20),
                    legend=dict(orientation="h", y=1.12),
                )
                st.plotly_chart(fig_nb, use_container_width=True)

                # 9 宮格 × 團隊可運用特質交叉對照總表（支援按調性篩選）
                st.markdown("##### 🎯 全館團隊可運用特質交叉對照總表（一目了然誰能扛事、誰能帶人、誰要關心）")
                nb_opts = ["全部調性"] + sorted(nb_df["nine_box_label"].unique().tolist())
                sel_nb = st.selectbox("依 9 宮格調性篩選名單：", options=nb_opts, key="hrd_nb_filter")
                nb_show = nb_df if sel_nb == "全部調性" else nb_df[nb_df["nine_box_label"] == sel_nb]
                st.dataframe(
                    nb_show[[
                        "dept_short", "name", "eval_role", "rpg_role", "nine_box_label", "task_avg_10", "att_avg_10",
                        "mgr_avg", "top2_strengths", "weak1_area", "team_usage", "awareness_tag", "mgr_div_flag",
                    ]].sort_values(by="mgr_avg", ascending=False),
                    use_container_width=True,
                    hide_index=True,
                    column_config={
                        "dept_short": "部門",
                        "name": "姓名",
                        "eval_role": "職位",
                        "rpg_role": "🛡️ 冒險者職業",
                        "nine_box_label": "9宮格調性",
                        "task_avg_10": st.column_config.NumberColumn("任務(0-10)", format="%.1f"),
                        "att_avg_10": st.column_config.NumberColumn("態度(0-10)", format="%.1f"),
                        "mgr_avg": st.column_config.NumberColumn("核定總分", format="%.1f"),
                        "top2_strengths": "💪 Top 2 可運用優勢特質",
                        "weak1_area": "🔧 優先補強項",
                        "team_usage": "🧭 建議團隊運用方式",
                        "awareness_tag": "🎯 自我覺察",
                        "mgr_div_flag": "⚠️ 雙主管分歧警示",
                    },
                )
                st.divider()

            ch_c1, ch_c2 = st.columns([1.35, 1.0])

            with ch_c1:
                st.markdown("##### 🎯 自評總分 vs 主管核定平均「認知落差雷達」")
                both_df = df_ana.dropna(subset=["self_total", "mgr_avg"]).copy()
                if both_df.empty:
                    st.caption("需至少 1 位同仁同時具備「自評分數」與「主管評分」方可繪製散佈圖。")
                else:
                    def _quad_label(row):
                        s, m = row["self_total"], row["mgr_avg"]
                        if s >= 80 and m >= 80:
                            return "🌟 高自評×高核定（共識優秀）"
                        if s < 80 and m >= 80:
                            return "💎 低自評×高核定（謙遜骨幹）"
                        if s >= 80 and m < 80:
                            return "⚠️ 高自評×低核定（認知落差大）"
                        return "🔧 低自評×低核定（重點輔導）"

                    both_df["象限分類"] = both_df.apply(_quad_label, axis=1)
                    fig_q = px.scatter(
                        both_df,
                        x="self_total",
                        y="mgr_avg",
                        color="dept_short",
                        text="name",
                        hover_data=["eval_role", "l1_total", "l2_total", "self_mgr_gap", "grade", "象限分類"],
                        labels={
                            "self_total": "同仁自評總分",
                            "mgr_avg": "主管核定平均分",
                            "dept_short": "部門",
                            "self_mgr_gap": "自評-主管落差",
                        },
                    )
                    fig_q.update_traces(textposition="top center", marker=dict(size=12, line=dict(width=1, color="#0f172a")))
                    min_ax = min(65.0, float(both_df[["self_total", "mgr_avg"]].min().min()) - 3)
                    max_ax = max(100.0, float(both_df[["self_total", "mgr_avg"]].max().max()) + 3)
                    # 對角等分線（自評 == 主管核定）與 80 分象限十字線
                    fig_q.add_shape(type="line", x0=min_ax, y0=min_ax, x1=max_ax, y1=max_ax, line=dict(color="#94a3b8", dash="dot", width=1.5))
                    fig_q.add_hline(y=80, line_dash="dash", line_color="#cbd5e1")
                    fig_q.add_vline(x=80, line_dash="dash", line_color="#cbd5e1")
                    fig_q.update_layout(height=420, margin=dict(l=20, r=20, t=20, b=20), legend=dict(orientation="h", y=1.1))
                    st.plotly_chart(fig_q, use_container_width=True)
                    st.caption("💡 虛線斜線上方代表「主管給分高於自評（同仁謙虛）」；斜線下方距離越遠代表「自評明顯高於主管認定（面談需優先對焦）」。")

            with ch_c2:
                st.markdown("##### 🏢 各部門主管評分分布與寬嚴度檢視")
                mgr_only = df_ana.dropna(subset=["mgr_avg"]).copy()
                if mgr_only.empty:
                    st.caption("尚無主管評分數據。")
                else:
                    dept_stat = (
                        mgr_only.groupby("dept_short", as_index=False)
                        .agg(
                            人數=("emp_id", "count"),
                            核定均分=("mgr_avg", lambda s: round(s.mean(), 1)),
                            最高分=("mgr_avg", "max"),
                            最低分=("mgr_avg", "min"),
                            標準差=("mgr_avg", lambda s: round(s.std(ddof=0), 1)),
                        )
                        .sort_values("核定均分", ascending=False)
                    )
                    fig_d = px.bar(
                        dept_stat,
                        x="dept_short",
                        y="核定均分",
                        color="dept_short",
                        text="核定均分",
                        labels={"dept_short": "部門", "核定均分": "主管核定平均分"},
                    )
                    fig_d.update_traces(texttemplate="%{text:.1f}", textposition="outside")
                    fig_d.update_layout(height=250, showlegend=False, margin=dict(l=15, r=15, t=25, b=15), yaxis_range=[60, 105])
                    st.plotly_chart(fig_d, use_container_width=True)
                    st.dataframe(dept_stat, use_container_width=True, hide_index=True)

            # 認知落差與主管評語彙整表
            st.markdown("##### 📋 全館評核分數落差與一二層主管具體反饋總覽")
            fb_view = df_ana[[
                "dept_short", "name", "eval_role", "self_total", "l1_total", "l2_total",
                "mgr_avg", "self_mgr_gap", "grade", "l1_feedback_cat", "l1_feedback_text",
                "l2_feedback_cat", "l2_feedback_text", "gm_rec_cat", "gm_rec_reason",
            ]].sort_values(by="self_mgr_gap", ascending=False, na_position="last")
            st.dataframe(
                fb_view,
                use_container_width=True,
                hide_index=True,
                column_config={
                    "dept_short": "部門",
                    "name": "姓名",
                    "eval_role": "考核職位",
                    "self_total": st.column_config.NumberColumn("自評總分", format="%.1f"),
                    "l1_total": st.column_config.NumberColumn("一層總分", format="%.1f"),
                    "l2_total": st.column_config.NumberColumn("二層總分", format="%.1f"),
                    "mgr_avg": st.column_config.NumberColumn("核定均分", format="%.1f"),
                    "self_mgr_gap": st.column_config.NumberColumn("自評-主管差", format="%+.1f"),
                    "grade": "等第",
                    "l1_feedback_cat": "一層反饋類別",
                    "l1_feedback_text": "一層具體事項",
                    "l2_feedback_cat": "二層反饋類別",
                    "l2_feedback_text": "二層具體事項",
                    "gm_rec_cat": "館長建議類別",
                    "gm_rec_reason": "館長建議說明",
                },
            )

            # 全館面談前思考題意見牆
            st.divider()
            st.markdown("##### 💡 全館同仁「面談前暖身思考題」意見牆（2027 營運優化提案彙整）")
            iv_wall = df_ana[(df_ana["interview_q1"].astype(str).str.strip() != "") | (df_ana["interview_q2"].astype(str).str.strip() != "")].copy()
            if iv_wall.empty:
                st.caption("目前尚無同仁填寫面談前思考題；待同仁送出自評後，所有現場改善提案與跨部門卡點將自動彙整於此。")
            else:
                st.dataframe(
                    iv_wall[["dept_short", "name", "eval_role", "interview_q1", "interview_q2"]],
                    use_container_width=True,
                    hide_index=True,
                    column_config={
                        "dept_short": "部門",
                        "name": "姓名",
                        "eval_role": "職位",
                        "interview_q1": "1️⃣ 明年最想先解決／優化的一件事",
                        "interview_q2": "2️⃣ 專屬角色／跨部門思考回饋",
                    },
                )

    # --------------------------------------------------------------------------
    # Tab 4: 員工個人歷年考核檔案櫃（一頁式面談引導卡 + 私密筆記 + 14 題強弱剖析）
    # --------------------------------------------------------------------------
    with t_dossier:
        dos_idx = st.selectbox(
            "👤 選擇欲調閱人事考核檔案之同仁：",
            options=list(range(len(roster))),
            format_func=lambda i: f"{roster[i]['dept_short']} - {roster[i]['name']}（#{roster[i]['emp_id']} · {roster[i]['eval_role']} · 到職 {roster[i]['hire_date']}）",
            key="hrd_dossier_emp_sel",
        )
        d_emp = roster[dos_idx]
        d_eid = d_emp["emp_id"]
        d_state = compiled_map.get(d_eid, {})
        d_prof = analyze_employee_talent_profile(d_emp, d_state)
        d_rpg = compute_employee_rpg_profile(d_emp, d_state.get("SELF"), cur_meta.get("cutoff_date", "2026-12-31"))
        d_iv_qs = get_interview_questions_for_emp(d_emp, cur_meta.get("cutoff_date", "2026-12-31"))
        d_iv_ans = parse_interview_answers(d_state.get("SELF"))
        d_self_notes = extract_item_notes((d_state.get("SELF") or {}).get("raw_scores"))
        d_self_subs = extract_sub_scores((d_state.get("SELF") or {}).get("raw_scores"))

        # 0. 四層計分明確看板（自評 / 一層 / 二層 / 現場正式核定平均分＋獎金點數預估）
        st.markdown(
            render_four_tier_score_banner(
                target_emp=d_emp,
                self_total=(d_state.get("SELF") or {}).get("total_score"),
                l1_total=(d_state.get("L1") or {}).get("total_score"),
                l2_total=(d_state.get("L2") or {}).get("total_score"),
                self_status=("已送出" if (d_state.get("SELF") or {}).get("status") == "SUBMITTED" else "未交"),
                l1_status=("已送出" if (d_state.get("L1") or {}).get("status") == "SUBMITTED" else "待評"),
                l2_status=("已送出" if (d_state.get("L2") or {}).get("status") == "SUBMITTED" else "待評"),
                hide_l2=False,
                cutoff_date_str=cur_meta.get("cutoff_date", "2026-12-31"),
                show_bonus_hint=True,
            ),
            unsafe_allow_html=True,
        )

        # 1. 一頁式「1-on-1 面談引導簡報卡（One-Page Briefing）」
        if d_prof["mgr_div_flag"]:
            st.error(f"🚨 **面談前必讀警示**：{d_prof['mgr_div_flag']}")

        top_gaps_html = ""
        gap_items = [x for x in d_prof["scored_items"] if x.get("gap") is not None]
        if gap_items:
            top3_gaps = sorted(gap_items, key=lambda x: abs(x["gap"]), reverse=True)[:3]
            gap_li = []
            for gi in top3_gaps:
                sn = d_self_notes.get(gi["key"], "")
                sn_part = f"<br/><span style='color:#92400e;'>✨ 同仁自舉案例：{html.escape(sn)}</span>" if sn else ""
                gap_li.append(
                    f"<li><b>{gi['seq']}.{html.escape(gi['title'])}</b>：同仁自評 <b>{gi['self_val']:.1f}</b> vs 主管均分 <b>{gi['mgr_avg']:.1f}</b>（差距 <b>{gi['gap']:+.1f}</b>）{sn_part}</li>"
                )
            top_gaps_html = f"<ul style='margin:4px 0 0 18px;padding:0;font-size:0.86rem;color:#334155;'>{''.join(gap_li)}</ul>"
        else:
            top_gaps_html = "<div style='font-size:0.85rem;color:#94a3b8;'>（待同仁自評與主管評分皆完成後自動列出落差最大前 3 題）</div>"

        t10_txt = f"{d_prof['task_avg_10']:.1f}" if d_prof["task_avg_10"] is not None else "—"
        a10_txt = f"{d_prof['att_avg_10']:.1f}" if d_prof["att_avg_10"] is not None else "—"
        rpg_badge_html = (
            f"<span style='background:#f3e8ff;color:#6b21a8;padding:3px 10px;border-radius:999px;font-size:0.82rem;font-weight:700;'>"
            f"🛡️ {html.escape(d_rpg['class_name'])} · Lv.{d_rpg['level']}</span>"
            if d_rpg
            else ""
        )

        st.markdown(
            f"""
            <div style="background:#ffffff;border:1px solid #cbd5e1;border-top:5px solid #f59e0b;border-radius:14px;padding:16px 20px;margin:8px 0 12px 0;box-shadow:0 4px 12px rgba(15,23,42,0.06);">
                <div style="display:flex;flex-wrap:wrap;justify-content:space-between;align-items:center;gap:8px;margin-bottom:10px;">
                    <div style="font-size:1.05rem;font-weight:800;color:#0f172a;">
                        📋 一頁式 1-on-1 面談引導卡｜{html.escape(d_emp['name'])}（{html.escape(d_emp['dept_short'])}・{html.escape(d_emp['eval_role'])}）
                    </div>
                    <div style="display:flex;flex-wrap:wrap;gap:6px;">
                        {rpg_badge_html}
                        <span style="background:#fef3c7;color:#92400e;padding:3px 10px;border-radius:999px;font-size:0.82rem;font-weight:800;">{html.escape(d_prof['nine_box_label'])}</span>
                        <span style="background:#eff6ff;color:#1d4ed8;padding:3px 10px;border-radius:999px;font-size:0.82rem;font-weight:700;">{html.escape(d_prof['awareness_tag'])}</span>
                    </div>
                </div>
                <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(240px,1fr));gap:10px;margin-bottom:12px;">
                    <div style="background:#f8fafc;border-radius:10px;padding:10px 12px;border:1px solid #e2e8f0;">
                        <div style="font-size:0.8rem;color:#64748b;font-weight:700;">🧭 團隊運用建議（任務 {t10_txt} × 態度 {a10_txt}）</div>
                        <div style="font-size:0.88rem;color:#0f172a;font-weight:600;margin-top:3px;">{html.escape(d_prof['team_usage'])}</div>
                    </div>
                    <div style="background:#f0fdf4;border-radius:10px;padding:10px 12px;border:1px solid #bbf7d0;">
                        <div style="font-size:0.8rem;color:#166534;font-weight:700;">💪 團隊可運用 Top 2 優勢 ／ 🔧 優先補強</div>
                        <div style="font-size:0.86rem;color:#0f172a;margin-top:3px;"><b>強項：</b>{html.escape(d_prof['top2_strengths'] or '—')}<br/><b>補強：</b>{html.escape(d_prof['weak1_area'] or '—')}</div>
                    </div>
                </div>
                <div style="margin-bottom:10px;">
                    <div style="font-size:0.85rem;font-weight:700;color:#1e293b;">🔍 面談對焦點：認知落差最大前 3 題（含同仁自舉案例）</div>
                    {top_gaps_html}
                </div>
                <div style="background:#fffbeb;border:1px solid #fde68a;border-radius:10px;padding:10px 14px;">
                    <div style="font-size:0.85rem;font-weight:800;color:#92400e;margin-bottom:4px;">💬 同仁自填「1＋1 面談前思考題」</div>
                    <div style="font-size:0.84rem;color:#78350f;"><b>1️⃣ {html.escape(d_iv_qs[0]['question'])}</b></div>
                    <div style="font-size:0.88rem;color:#1e293b;margin:2px 0 6px 0;">👉 {html.escape(d_iv_ans['q1']) if d_iv_ans['q1'] else '<span style="color:#94a3b8;">（尚未填寫）</span>'}</div>
                    <div style="font-size:0.84rem;color:#78350f;"><b>2️⃣【{html.escape(d_iv_qs[1]['tag'])}】{html.escape(d_iv_qs[1]['question'])}</b></div>
                    <div style="font-size:0.88rem;color:#1e293b;margin-top:2px;">👉 {html.escape(d_iv_ans['q2']) if d_iv_ans['q2'] else '<span style="color:#94a3b8;">（尚未填寫）</span>'}</div>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

        # 🛡️ 檢視同仁專屬 MMORPG 冒險者角色介面（方便館長面談破冰與全館角色圖鑑預覽）
        if d_rpg:
            with st.expander(f"🛡️ 展開檢視：{d_emp['name']} 的專屬冒險者角色介面（{d_rpg['class_name']} · Lv.{d_rpg['level']}）", expanded=False):
                st.markdown(render_mmorpg_character_sheet_html(sel_period, d_emp, d_rpg), unsafe_allow_html=True)

        # 🔒 館長專屬「私密面談筆記欄」（絕不外流、不寫入人資 Excel，僅館長後台可見）
        with st.expander(f"🔒 館長專屬私密面談筆記（僅館長可見・不進人資 Excel｜{d_emp['name']}）", expanded=bool((d_state.get("GM_NOTE") or {}).get("feedback_comment"))):
            cur_gm_note = str((d_state.get("GM_NOTE") or {}).get("feedback_comment") or "")
            gm_note_input = st.text_area(
                "記錄面談當下的真實觀察、留才／加薪承諾或下季追蹤備忘：",
                value=cur_gm_note,
                height=90,
                placeholder="例：面談時表達明年想學習排班與庫存管理；情緒已安撫，3 月追蹤跨組溝通狀況...",
                key=f"hrd_gm_private_note_{sel_period}_{d_eid}",
            )
            if st.button("💾 儲存館長私密面談筆記", key=f"hrd_save_gm_note_{sel_period}_{d_eid}"):
                ok_n, msg_n = append_eval_submission(
                    period=sel_period,
                    emp_id=d_eid,
                    emp_name=d_emp["name"],
                    rater_tier="GM_NOTE",
                    rater_id="GM",
                    rater_name="館長私密筆記",
                    status="SUBMITTED",
                    feedback_category="GM_PRIVATE",
                    feedback_comment=gm_note_input,
                )
                if ok_n:
                    st.success(f"✅ 已加密保存 {d_emp['name']} 之私密面談筆記（{msg_n}）")
                    st.rerun()
                else:
                    st.error(f"儲存失敗：{msg_n}")

        # 檢視同仁全部自舉高分／低分案例與 2 小題明細（方便面談逐題對焦）
        if d_self_notes or d_self_subs:
            with st.expander(f"✨ 展開檢視：{d_emp['name']} 全部自評 2 小題明細與自舉案例", expanded=False):
                for it in d_emp.get("items_schema", []):
                    if it["section"] == "bonus":
                        continue
                    k = it["key"]
                    sn = d_self_notes.get(k, "")
                    ss = d_self_subs.get(k) if isinstance(d_self_subs.get(k), dict) else {}
                    if sn or ss:
                        sdefs = get_subitems_for_kpi(d_emp["eval_role"], it["title"])
                        sub_s_txt = " ＋ ".join(
                            f"{sd['label']}:{ss.get(sd['sub_key'])}" for sd in sdefs if ss.get(sd["sub_key"]) is not None
                        )
                        st.markdown(f"- **{it['seq']}.{it['title']}** `{sub_s_txt}`" + (f"\n  > ✨ 自舉說明：{sn}" if sn else ""))

        # 1. 跨期成長曲線（結合 eval_final_archive 歷史期別 + 當期即時成績）
        hist_rows = []
        if not archive_df.empty and "emp_id" in archive_df.columns:
            sub_arc = archive_df[(archive_df["emp_id"] == d_eid) & (archive_df["period"] != sel_period)]
            for _, ar in sub_arc.iterrows():
                hist_rows.append({
                    "期別": str(ar["period"]),
                    "自評總分": ar.get("self_total"),
                    "第一層總分": ar.get("l1_total"),
                    "第二層總分": ar.get("l2_total"),
                    "主管核定均分": ar.get("final_mgr_avg"),
                    "等第": ar.get("grade", ""),
                    "一層反饋": f"【{ar.get('l1_feedback_cat', '')}】{ar.get('l1_feedback_text', '')}".strip("【】"),
                    "二層反饋": f"【{ar.get('l2_feedback_cat', '')}】{ar.get('l2_feedback_text', '')}".strip("【】"),
                    "館長建議": f"{ar.get('gm_rec_cat', '')} {ar.get('gm_rec_reason', '')}".strip(),
                })

        cur_row_df = df_ana[df_ana["emp_id"] == d_eid]
        if not cur_row_df.empty:
            cr = cur_row_df.iloc[0]
            hist_rows.append({
                "期別": sel_period,
                "自評總分": cr["self_total"],
                "第一層總分": cr["l1_total"],
                "第二層總分": cr["l2_total"],
                "主管核定均分": cr["mgr_avg"],
                "等第": cr["grade"],
                "一層反饋": f"【{cr['l1_feedback_cat']}】{cr['l1_feedback_text']}".strip("【】"),
                "二層反饋": f"【{cr['l2_feedback_cat']}】{cr['l2_feedback_text']}".strip("【】"),
                "館長建議": f"{cr['gm_rec_cat']} {cr['gm_rec_reason']}".strip(),
            })

        hist_df = pd.DataFrame(hist_rows).sort_values("期別")

        dc1, dc2 = st.columns([1.15, 1.35])
        with dc1:
            st.markdown(f"##### 📈 {d_emp['name']} 歷期考核成績演進紀錄")
            st.dataframe(hist_df[["期別", "自評總分", "第一層總分", "第二層總分", "主管核定均分", "等第", "館長建議"]], use_container_width=True, hide_index=True)
            if len(hist_df) >= 2:
                fig_h = go.Figure()
                fig_h.add_trace(go.Scatter(x=hist_df["期別"], y=hist_df["主管核定均分"], mode="lines+markers+text", name="主管核定均分", line=dict(color="#2563eb", width=3)))
                fig_h.add_trace(go.Scatter(x=hist_df["期別"], y=hist_df["自評總分"], mode="lines+markers", name="本人自評總分", line=dict(color="#f59e0b", width=2, dash="dash")))
                fig_h.update_layout(height=260, margin=dict(l=15, r=15, t=20, b=15), legend=dict(orientation="h", y=1.15))
                st.plotly_chart(fig_h, use_container_width=True)
            else:
                st.caption("💡 目前建檔為第 1 期數據；若您上傳匯入『2026上半年』Excel 並歸檔後，此處將自動繪出跨期成長折線圖！")

            for _, hr in hist_df.iloc[::-1].iterrows():
                with st.expander(f"💬 {hr['期別']} 主管質性評語紀錄（等第：{hr['等第']}）", expanded=(hr["期別"] == sel_period)):
                    st.markdown(f"- **第一層主管反饋**：{hr['一層反饋'] or '（尚未填寫）'}")
                    st.markdown(f"- **第二層主管反饋**：{hr['二層反饋'] or '（尚未填寫）'}")
                    if hr["館長建議"]:
                        st.markdown(f"- **🌟 館長調薪／晉升建議**：`{hr['館長建議']}`")

        with dc2:
            st.markdown(f"##### 🔍 本期（{sel_period}）14 項指標逐題三方對照剖析（面談專用）")
            s_sc = (d_state.get("SELF") or {}).get("raw_scores") or {}
            l1_sc = (d_state.get("L1") or {}).get("raw_scores") or {}
            l2_sc = (d_state.get("L2") or {}).get("raw_scores") or {}

            item_rows = []
            for it in d_emp.get("items_schema", []):
                if it["section"] == "bonus" and not (l1_sc.get("TBONUS") or l2_sc.get("TBONUS")):
                    continue
                k = it["key"]
                sv = parse_valid_score(s_sc.get(k))
                v1 = parse_valid_score(l1_sc.get(k))
                v2 = parse_valid_score(l2_sc.get(k))
                m_vals = [x for x in (v1, v2) if x is not None]
                m_avg = excel_round(sum(m_vals) / len(m_vals), 1) if m_vals else None
                item_rows.append({
                    "題號指標": f"{it['seq']}.{it['title']}",
                    "權重": f"{int(round(float(it['weight']) * 100))}%",
                    "自評(0-10)": sv,
                    "一層(0-10)": v1,
                    "二層(0-10)": v2,
                    "主管均分": m_avg,
                    "認知差距": excel_round(sv - m_avg, 1) if (sv is not None and m_avg is not None) else None,
                })
            idf = pd.DataFrame(item_rows)
            if idf[["自評(0-10)", "主管均分"]].dropna(how="all").empty:
                st.caption("該員本期尚無逐題評分紀錄。")
            else:
                fig_bar = go.Figure()
                if idf["主管均分"].notna().any():
                    fig_bar.add_trace(go.Bar(y=idf["題號指標"], x=idf["主管均分"], name="主管均分", orientation="h", marker_color="#3b82f6"))
                if idf["自評(0-10)"].notna().any():
                    fig_bar.add_trace(go.Bar(y=idf["題號指標"], x=idf["自評(0-10)"], name="本人自評", orientation="h", marker_color="#f59e0b"))
                fig_bar.update_layout(
                    barmode="group",
                    height=420,
                    yaxis=dict(autorange="reversed"),
                    xaxis=dict(range=[0, 10.5], title="單題原始分 (0–10)"),
                    margin=dict(l=10, r=15, t=15, b=15),
                    legend=dict(orientation="h", y=1.08),
                )
                st.plotly_chart(fig_bar, use_container_width=True)
            st.dataframe(idf, use_container_width=True, hide_index=True)

    # --------------------------------------------------------------------------
    # Tab 5: 獎金池一鍵同步、歷年封存歸檔 & 原版人資 Excel 無損回填匯出
    # --------------------------------------------------------------------------
    with t_export:
        # ✅ 匯出總部前 5 項防呆體檢清單（Pre-Flight Audit Checklist）
        n_tot_r = len(df_ana)
        n_all_done = int((df_ana["stage"] == "🟢 已完評").sum())
        div_list_ex = df_ana[df_ana["mgr_div_flag"].astype(str).str.strip() != ""]["name"].tolist()
        cliff_list_ex = [f"{r['name']}({r['mgr_avg']:.1f})" for _, r in df_ana[df_ana["cliff_warning"].astype(str).str.strip() != ""].iterrows()]
        miss_fb_l1 = df_ana[(df_ana["l1_status"] == "已送出") & (df_ana["l1_feedback_cat"].astype(str).str.strip() == "")]["name"].tolist()
        miss_fb_l2 = df_ana[(df_ana["l2_status"] == "已送出") & (df_ana["l2_feedback_cat"].astype(str).str.strip() == "")]["name"].tolist()
        miss_fb_all = sorted(list(set(miss_fb_l1 + miss_fb_l2)))

        pf_lines = [
            f"- {'✅' if n_all_done == n_tot_r else '⏳'} **全館三層完評進度**：`{n_all_done} / {n_tot_r}` 位已正式定案" + ("" if n_all_done == n_tot_r else "（尚有未完評同仁，若要給總部補填二層仍可先下載半成品）"),
            f"- {'✅' if not div_list_ex else '🚨'} **一二層分歧檢核（≥ 5.0 分）**：" + ("全館無重大分歧" if not div_list_ex else f"共 {len(div_list_ex)} 位需先與一層主管對焦（{'、'.join(div_list_ex)}）"),
            f"- {'✅' if not cliff_list_ex else '🔔'} **等第懸崖邊界檢核（69.5/79.5/89.5）**：" + ("無同仁落於等第臨界懸崖" if not cliff_list_ex else f"共 {len(cliff_list_ex)} 位差 0.1–0.5 分跨等第（{'、'.join(cliff_list_ex)}）"),
            f"- {'✅' if not miss_fb_all else '⚠️'} **主管反饋類別完整度**：" + ("所有已送出主管紀錄皆具反饋類別" if not miss_fb_all else f"以下紀錄缺反饋類別：{'、'.join(miss_fb_all)}"),
            f"- {'✅' if n_all_done > 0 else '💡'} **獎金試算池同步**：全館完評定案後，請點擊右側「一鍵推送至獎金發放與試算系統」對齊最新現場正式核定分數。",
        ]
        with st.expander(f"✅ 匯出總部前 5 項防呆體檢清單（完評 {n_all_done}/{n_tot_r}｜分歧 {len(div_list_ex)}｜懸崖 {len(cliff_list_ex)}）", expanded=True):
            st.markdown("\n".join(pf_lines))

        ex_c1, ex_c2 = st.columns(2)

        with ex_c1:
            st.markdown("##### 📥 一鍵無損匯出總部人資原版 Excel（`.xlsx`）")
            st.caption("自動將目前雲端收集之自評、第一層、第二層分數、主管反饋與館長建議權寫回原版 `.xlsx` 黃底儲存格，100% 保留全部公式與『匯出』66 欄分頁。")
            inc_sig = st.checkbox("於第 39 列簽名格自動帶入姓名與完評日（如：余冠傑(2026-12-18)）", value=True, key="hrd_exp_sig")
            orig_bytes = get_original_xlsx_for_period(sel_period)
            filled_xlsx_bytes = export_filled_hr_workbook(
                original_xlsx_bytes=orig_bytes,
                roster=roster,
                compiled_map=compiled_map,
                write_signatures=inc_sig,
            )
            st.download_button(
                label=f"📥 下載《路徒PLUS行旅站前館_{sel_period}考核表_系統彙整版.xlsx》",
                data=filled_xlsx_bytes,
                file_name=f"15_路徒PLUS行旅站前館_{sel_period}考核表_系統彙整.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
            )
            st.caption("💡 **總部雙軌工作流提示**：若總部二層主管（江佩如／許祥誌）習慣以 Excel 評分，可先點此下載半成品傳給總部；待總部填畢回傳後，展開最上方控制台重新上傳該檔，系統會 1 秒自動吸回二層分數與評語！")

            st.divider()
            st.markdown("##### 🗄️ 期末結算寫入「歷年人事考核檔案櫃」")
            lock_on_arc = st.checkbox("歸檔同時鎖定本期填報入口（防止同仁或小主管事後更動）", value=True, key="hrd_arc_lock")
            if st.button(f"🗄️ 將「{sel_period}」成績與評語正式寫入歷年檔案櫃", use_container_width=True, key="hrd_arc_btn"):
                ok, msg = archive_period_results(sel_period, df_ana, lock_period=lock_on_arc)
                if ok:
                    st.success(f"✅ {msg}")
                    st.rerun()
                else:
                    st.error(msg)

        with ex_c2:
            st.markdown("##### 💰 一鍵同步核定分數至『獎金發放與試算系統』")
            st.caption("直接以工號／姓名對齊寫入 `bonus_config`，徹底取代過往手動輸入或上傳 PDF 擷取，無縫連動純點數積分獎金模型！")

            bc1, bc2 = st.columns(2)
            sync_cutoff = bc1.date_input("年資門檻計算截止日", value=cutoff_dt_default, key="hrd_bonus_cutoff")
            min_days = bc2.number_input("獎金資格最低年資天數", min_value=0, max_value=365, value=180, step=30, key="hrd_bonus_mindays")

            # 預覽將同步之清單與排除原因
            preview_rows = []
            for _, r in df_ana.iterrows():
                hd = pd.to_datetime(r["hire_date"], errors="coerce")
                t_days = int((pd.to_datetime(sync_cutoff) - hd).days) if pd.notna(hd) else 365
                if r["name"] == "余冠傑":
                    elig = "⚪ 管理職排除"
                elif t_days < min_days:
                    elig = f"🔴 未滿 {min_days} 天 ({t_days}天)"
                else:
                    elig = "🟢 符合資格"
                preview_rows.append({
                    "資格狀態": elig,
                    "工號": r["emp_id"],
                    "姓名": r["name"],
                    "部門": r["dept_short"],
                    "到職天數": t_days,
                    "帶入考核分": r["mgr_avg"] if pd.notna(r["mgr_avg"]) and r["mgr_avg"] is not None else 80.0,
                    "分數來源": "核定均分" if r["is_final"] else ("單層暫估" if pd.notna(r["mgr_avg"]) else "未評預設80"),
                })
            st.dataframe(pd.DataFrame(preview_rows), use_container_width=True, hide_index=True, height=260)

            if st.button("🚀 將合格同仁考核分數一鍵推送至『獎金發放與試算系統』", type="primary", use_container_width=True, key="hrd_sync_bonus_btn"):
                ok, msg, _ = sync_eval_to_bonus_config(
                    analytics_df=df_ana,
                    employees_df=employees_df if employees_df is not None else pd.DataFrame(),
                    cutoff_date=sync_cutoff,
                    min_tenure_days=int(min_days),
                )
                if ok:
                    st.success(f"🎉 {msg}\n\n請直接切換至隔壁『💰 獎金發放與試算系統』頁籤即可立即試算發放金額！")
                else:
                    st.error(msg)


# ==============================================================================
# 升級版「📋 員工編制與薪資總覽」模組（支援正職/PT/留停分離、4 大進階欄位與雙擊編輯）
# ==============================================================================
def render_hr_employee_roster(df_emp: pd.DataFrame, clear_emp_cache_fn=None):
    """獨立模組化員工名冊介面（取代 app.py 舊版靜態列表，避免主程式膨脹）"""
    _inject_dashboard_css()

    work_df = df_emp.copy() if (df_emp is not None and not df_emp.empty) else pd.DataFrame(columns=EMPLOYEE_ROSTER_COLS)
    for col in EMPLOYEE_ROSTER_COLS:
        if col not in work_df.columns:
            work_df[col] = ""

    work_df["employee_id"] = work_df["employee_id"].apply(clean_emp_id)
    work_df = work_df[work_df["employee_id"] != ""].copy()

    # 強制正規化所有文字欄位為乾淨字串，避免 Google Sheets 讀入之 int64/float64 (如 start_date=20240815 或全空欄 NaN) 觸發 st.data_editor TextColumn 型別衝突
    def _clean_text_cell(v) -> str:
        if pd.isna(v) or v is None:
            return ""
        s = str(v).strip()
        if s.lower() in ("nan", "none"):
            return ""
        return s

    def _clean_date_str(v) -> str:
        s = _clean_text_cell(v)
        if re.fullmatch(r"\d+\.0+", s):
            return s.split(".", 1)[0]
        return s

    for _tc in ("name", "dept", "position", "official_title", "l1_manager", "l2_manager", "employment_type"):
        work_df[_tc] = work_df[_tc].apply(_clean_text_cell).astype(str)
    work_df["start_date"] = work_df["start_date"].apply(_clean_date_str).astype(str)

    work_df["salary_num"] = pd.to_numeric(
        work_df["salary"].astype(str).str.replace(",", "", regex=False), errors="coerce"
    ).fillna(0).astype(int)

    # 補齊 employment_type 預設推論（相容舊資料）
    def _infer_emp_type(row):
        et = str(row.get("employment_type") or "").strip()
        if et in ("正職", "PT", "留停"):
            return et
        pos = str(row.get("position") or "").upper()
        if "PT" in pos or (0 < row["salary_num"] < 1000):
            return "PT"
        return "正職"

    work_df["employment_type"] = work_df.apply(_infer_emp_type, axis=1)

    # 統計 KPI：僅將「正職（在職）」納入每月正職薪資總支出，自動排除 PT 與留停（如育嬰假）
    ft_active = work_df[work_df["employment_type"] == "正職"]
    on_leave = work_df[work_df["employment_type"] == "留停"]
    pt_staff = work_df[work_df["employment_type"] == "PT"]
    total_ft_salary = int(ft_active["salary_num"].sum())

    # 檢查待補月薪的正職同仁（如新進建檔或 PT 轉正未補月薪）
    need_sal = ft_active[ft_active["salary_num"] < 10000]["name"].tolist()

    k1, k2, k3, k4 = st.columns(4)
    k1.markdown(
        f"""
        <div class="hrd-kpi" style="border-top:4px solid #10b981;">
            <div class="hrd-kpi-label">💰 在職正職每月薪資總支出</div>
            <div class="hrd-kpi-val">NT$ {total_ft_salary:,}</div>
            <div class="hrd-kpi-sub">已自動排除兼職 PT 與留停（育嬰假）人員</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    k2.markdown(
        f"""
        <div class="hrd-kpi" style="border-top:4px solid #3b82f6;">
            <div class="hrd-kpi-label">👥 在職正職編制</div>
            <div class="hrd-kpi-val">{len(ft_active)} 人</div>
            <div class="hrd-kpi-sub">含館長、組長、副組長、職代與一線同仁</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    k3.markdown(
        f"""
        <div class="hrd-kpi" style="border-top:4px solid #f59e0b;">
            <div class="hrd-kpi-label">⏸️ 留職停薪（如育嬰假）</div>
            <div class="hrd-kpi-val">{len(on_leave)} 人</div>
            <div class="hrd-kpi-sub">{'、'.join(on_leave['name'].tolist()) if not on_leave.empty else '目前無留停人員'}（暫不計入月薪）</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    k4.markdown(
        f"""
        <div class="hrd-kpi" style="border-top:4px solid #8b5cf6;">
            <div class="hrd-kpi-label">⏱️ 時薪兼職（PT）</div>
            <div class="hrd-kpi-val">{len(pt_staff)} 人</div>
            <div class="hrd-kpi-sub">{'、'.join(pt_staff['name'].tolist()) if not pt_staff.empty else '目前無 PT 人員'}（不列入正職考核）</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    if need_sal:
        st.warning(
            f"💡 **月薪待補提醒**：以下在職正職同仁的月薪目前為 `0` 或仍為時薪數值，請直接於下方表格雙擊「月薪／時薪」欄位補填後按儲存：**{'、'.join(need_sal)}**"
        )

    st.markdown("<div style='height:8px'></div>", unsafe_allow_html=True)

    # 新增新進員工表單（含 4 個升級欄位）
    with st.expander("➕ 新增新進員工資訊", expanded=False):
        with st.form("add_employee_form_v2", clear_on_submit=True):
            c1, c2, c3, c4 = st.columns(4)
            new_id = c1.text_input("員工編號 (必填)")
            new_name = c2.text_input("姓名 (必填)")
            new_dept = c3.selectbox("所屬部門", ["路徒PLUS行旅站前館", "櫃檯", "房務", "工務", "The Peak"])
            new_type = c4.selectbox("聘僱狀態", ["正職", "PT", "留停"])

            c5, c6, c7, c8 = st.columns(4)
            new_pos = c5.text_input("實務職位（獎金計點基準）", placeholder="例：櫃台員 / 副組長 / 職代")
            new_otitle = c6.text_input("集團正式職稱", placeholder="例：高等專員 / 副房務長(副組長)")
            new_salary = c7.number_input("月薪／時薪 (NT$)", min_value=0, step=1000)
            new_start = c8.date_input("到職日", value=datetime.date.today())

            c9, c10 = st.columns(2)
            new_l1 = c9.text_input("第一層主管", placeholder="例：陳美蓁 / 蔡彤妤 / 余冠傑")
            new_l2 = c10.text_input("第二層主管", placeholder="例：余冠傑 / 江佩如")

            if st.form_submit_button("✅ 確認新增至雲端名冊", type="primary"):
                nid = clean_emp_id(new_id)
                if not nid or not new_name.strip():
                    st.error("❌ 請填寫員工編號與姓名！")
                elif nid in work_df["employee_id"].values:
                    st.error("❌ 員工編號已存在，請檢查是否重覆。")
                else:
                    new_row = pd.DataFrame([{
                        "employee_id": nid,
                        "name": new_name.strip(),
                        "dept": new_dept,
                        "position": new_pos.strip(),
                        "salary": int(new_salary),
                        "start_date": new_start.strftime("%Y%m%d"),
                        "official_title": new_otitle.strip() or new_pos.strip(),
                        "l1_manager": new_l1.strip(),
                        "l2_manager": new_l2.strip(),
                        "employment_type": new_type,
                    }])
                    merged = pd.concat([work_df[EMPLOYEE_ROSTER_COLS], new_row], ignore_index=True)
                    ok, msg = save_employees_dataframe(merged)
                    if ok:
                        if clear_emp_cache_fn:
                            clear_emp_cache_fn()
                        st.success(f"✅ 已新增同仁：{new_name.strip()}")
                        st.rerun()
                    else:
                        st.error(msg)

    # 篩選與雙擊即時編修員工總表
    f1, f2, f3 = st.columns([1.2, 1.2, 1.6])
    dept_list = ["全部部門"] + sorted(work_df["dept"].astype(str).unique().tolist())
    sel_dept = f1.selectbox("篩選部門", options=dept_list, key="emp_roster_dept_f")
    sel_et = f2.selectbox("篩選聘僱狀態", options=["全部狀態", "正職", "留停", "PT"], key="emp_roster_type_f")
    q_kw = f3.text_input("🔍 搜尋姓名、工號或職稱", key="emp_roster_kw_f")

    is_filtered = (sel_dept != "全部部門") or (sel_et != "全部狀態") or bool(q_kw.strip())
    edit_source = work_df[EMPLOYEE_ROSTER_COLS].copy()
    edit_source["salary"] = work_df["salary_num"].astype(int)
    for _tc in ("employee_id", "name", "dept", "position", "official_title", "start_date", "l1_manager", "l2_manager", "employment_type"):
        edit_source[_tc] = edit_source[_tc].fillna("").astype(str)

    dept_options = ["路徒PLUS行旅站前館", "櫃檯", "房務", "工務", "The Peak"]
    for _d in work_df["dept"].unique().tolist():
        if _d and _d not in dept_options:
            dept_options.append(_d)

    if sel_dept != "全部部門":
        edit_source = edit_source[edit_source["dept"] == sel_dept]
    if sel_et != "全部狀態":
        edit_source = edit_source[edit_source["employment_type"] == sel_et]
    if q_kw.strip():
        q = q_kw.strip()
        edit_source = edit_source[
            edit_source["name"].astype(str).str.contains(q, case=False, na=False)
            | edit_source["employee_id"].astype(str).str.contains(q, case=False, na=False)
            | edit_source["official_title"].astype(str).str.contains(q, case=False, na=False)
        ]

    st.caption("✏️ **支援雙擊表格直接修改**：可直接修改月薪、職位、正式職稱、直屬主管或切換「正職／留停／PT」（刪除列請取消篩選後於最左側勾選按 Delete），改完點擊下方儲存按鈕即同步至 Google Sheets。")
    edited_roster = st.data_editor(
        edit_source,
        use_container_width=True,
        hide_index=True,
        num_rows="fixed" if is_filtered else "dynamic",
        column_config={
            "employee_id": st.column_config.TextColumn("工號", width="small"),
            "name": st.column_config.TextColumn("姓名", width="small"),
            "dept": st.column_config.SelectboxColumn("部門", options=dept_options),
            "position": st.column_config.TextColumn("實務職位(獎金基準)"),
            "official_title": st.column_config.TextColumn("集團正式職稱"),
            "salary": st.column_config.NumberColumn("月薪／時薪 (NT$)", format="NT$ %d", min_value=0, step=500),
            "start_date": st.column_config.TextColumn("到職日 (YYYYMMDD)", width="small"),
            "l1_manager": st.column_config.TextColumn("第一層主管", width="small"),
            "l2_manager": st.column_config.TextColumn("第二層主管", width="small"),
            "employment_type": st.column_config.SelectboxColumn("狀態", options=["正職", "留停", "PT"], width="small"),
        },
        key="hr_emp_roster_editor",
    )

    if st.button("💾 儲存員工名冊變更至雲端資料庫", type="primary", key="hr_emp_roster_save_btn"):
        if is_filtered:
            # 局部篩選編輯：僅合併更新被篩選出的 employee_id 列，保留其餘未顯示同仁
            full_df = work_df[EMPLOYEE_ROSTER_COLS].copy()
            full_df["salary"] = work_df["salary_num"]
            upd_map = edited_roster.set_index("employee_id").to_dict("index")
            for idx_r, row_r in full_df.iterrows():
                eid_r = row_r["employee_id"]
                if eid_r in upd_map:
                    for c_k, v_k in upd_map[eid_r].items():
                        full_df.at[idx_r, c_k] = v_k
            to_save = full_df
        else:
            to_save = edited_roster.copy()

        ok, msg = save_employees_dataframe(to_save)
        if ok:
            if clear_emp_cache_fn:
                clear_emp_cache_fn()
            st.success(f"✅ {msg}")
            st.rerun()
        else:
            st.error(msg)
