# -*- coding: utf-8 -*-
"""
hr_eval_rpg.py
路徒 PLUS 行旅（站前館）考核專屬「冒險者職業系統（類 MBTI 趣味報告）」與個人存檔產生器
===================================================================================
設計原則：
1. 100% 正向鼓勵角色（8 大經典 RPG 職業），絕無貶義標籤。
2. 綜合判定 4 大真實量化維度：部門與職位、到職年資等級 (Lv)、任務/態度分數落點、14 項指標相對最強技能樹。
3. 提供「全館冒險者公會各職業人數統計」（僅彙總人數、絕不揭露他人姓名與分數，保障隱私）。
4. 提供「雙版本複製／存檔」：① 群組趣味分享卡（隱藏分數）；② 個人完整戰績存檔（含自評分、綜合核定分與明細）。
"""

import datetime
import pandas as pd

from hr_eval_engine import (
    compute_final_manager_summary,
    excel_round,
    extract_item_notes,
    extract_sub_scores,
    parse_interview_answers,
    parse_valid_score,
)
from hr_eval_subitems import get_subitems_for_kpi


# 8 大經典正向 RPG 職業定義（全館一致順序，便於公會人數看板顯示）
RPG_CLASSES = [
    {
        "id": "PALADIN",
        "name": "聖殿騎士",
        "en": "Paladin",
        "code": "LDR-S",
        "tagline": "團隊最穩固的前排盾牌，扛得住大場面，也守得住夥伴節奏。",
        "trait": "統籌協調、守護團隊與責任擔當",
    },
    {
        "id": "ARCHMAGE",
        "name": "大魔導師",
        "en": "Archmage",
        "code": "INT-A",
        "tagline": "以邏輯與精準度掌控全場，複雜報表與系統難題到你手上皆迎刃而解。",
        "trait": "數據分析、帳務精準與流程規劃",
    },
    {
        "id": "BARD",
        "name": "吟遊詩人",
        "en": "Bard",
        "code": "CHA-S",
        "tagline": "自帶親切氣場的氣氛魔法師，擅長拉近旅客距離並感染團隊士氣。",
        "trait": "客務互動、銷售魅力與正向溝通",
    },
    {
        "id": "HEALER",
        "name": "光耀補師",
        "en": "Healer",
        "code": "SUP-H",
        "tagline": "哪裡吃緊就出現在哪裡的神隊友，有你在的班別大家都特別安心。",
        "trait": "高配合度、跨組支援與團隊向心力",
    },
    {
        "id": "BERSERKER",
        "name": "烈焰狂戰士",
        "en": "Berserker",
        "code": "ATK-B",
        "tagline": "越到滿房尖峰越熱血，專挑高壓硬仗打的高輸出破關主力。",
        "trait": "高壓抗壓、危機排解與爆發執行力",
    },
    {
        "id": "NINJA",
        "name": "暗影忍者",
        "en": "Ninja",
        "code": "DEX-N",
        "tagline": "靜悄悄就把所有細節與隱患處理完畢，讓旅客處處感受無形用心。",
        "trait": "細節潔癖、巡檢敏銳與靜默高效",
    },
    {
        "id": "SAMURAI",
        "name": "疾風武士",
        "en": "Samurai",
        "code": "PRO-K",
        "tagline": "一招一式皆有章法，憑藉深厚基本功與紀律撐起站前館的品質上限。",
        "trait": "工藝職人、穩定精準與資深典範",
    },
    {
        "id": "VANGUARD",
        "name": "星辰勇者",
        "en": "Vanguard",
        "code": "NEW-V",
        "tagline": "裝備快速升級中的新生代主角，學習曲線亮眼、充滿無限潛力。",
        "trait": "快速成長、正向積極與全能潛力",
    },
]

RPG_CLASS_MAP = {c["id"]: c for c in RPG_CLASSES}


def _calc_tenure_years(hire_date_str: str, cutoff_str: str = "2026-12-31") -> float:
    hd = pd.to_datetime(hire_date_str, errors="coerce")
    cd = pd.to_datetime(cutoff_str or "2026-12-31", errors="coerce")
    if pd.isna(hd) or pd.isna(cd):
        return 1.0
    return max(0.1, round((cd - hd).days / 365.25, 2))


def _calc_rpg_level(tenure_years: float) -> int:
    """依真實到職年資換算冒險者等級（Lv.10 ~ Lv.99，每滿一年約 +10 等）"""
    return max(10, min(99, int(round(10 + tenure_years * 10))))


def compute_employee_rpg_profile(
    emp: dict,
    self_tier_data: dict | None,
    cutoff_date_str: str = "2026-12-31",
) -> dict | None:
    """
    依受評同仁之部門職位、到職年資、自評 14 項指標加權分數與相對強項技能樹，
    計算專屬 8 選 1 正向 RPG 職業稱號與 4 維能力數值。
    """
    if not self_tier_data or self_tier_data.get("status") != "SUBMITTED":
        return None

    raw_sc = self_tier_data.get("raw_scores") or {}
    items_schema = emp.get("items_schema", [])
    dept = str(emp.get("dept_short") or "")
    role = str(emp.get("eval_role") or "")
    tenure_y = _calc_tenure_years(emp.get("hire_date", ""), cutoff_date_str)
    level = _calc_rpg_level(tenure_y)

    # 1. 收集 14 項分數與各領域技能加權
    task_vals, att_vals = [], []
    scored_list = []

    # 8 職業傾向積分（結合職位基因 + 指標量化分數 + 年資）
    affinity = {c["id"]: 0.0 for c in RPG_CLASSES}

    # 基礎職位／年資親和度（微調加權，最終由個人實際量化分數決定勝負）
    if any(k in role for k in ("館長", "主管", "副組長")):
        affinity["PALADIN"] += 2.2
    if "助理" in role:
        affinity["ARCHMAGE"] += 2.0
    if dept == "工務":
        affinity["SAMURAI"] += 1.4
        affinity["ARCHMAGE"] += 1.0
        affinity["NINJA"] += 1.0
    elif dept == "房務":
        affinity["NINJA"] += 1.6
        affinity["SAMURAI"] += 1.1
        affinity["HEALER"] += 1.0
    elif dept == "餐飲":
        affinity["BERSERKER"] += 1.4
        affinity["SAMURAI"] += 1.2
        affinity["BARD"] += 1.0
    elif dept == "櫃檯":
        affinity["BARD"] += 1.5
        affinity["ARCHMAGE"] += 1.2
        affinity["BERSERKER"] += 1.0

    if tenure_y < 1.0 and not any(k in role for k in ("館長", "主管", "副組長")):
        affinity["VANGUARD"] += 4.5
    elif tenure_y < 1.35 and not any(k in role for k in ("館長", "主管", "副組長")):
        affinity["VANGUARD"] += 2.2
    elif tenure_y >= 2.5:
        affinity["SAMURAI"] += 1.4
        affinity["PALADIN"] += 0.6

    # 關鍵字技能樹映射（依各職業關鍵字密度校準權重，確保 8 大職業皆具真實辨識度）
    kw_rules = [
        ("PALADIN", 0.50, ("人員管理", "部屬關係", "團隊建立", "督導", "人員監督", "工作安排", "職務代理", "政策與推動")),
        ("ARCHMAGE", 0.48, ("報表", "帳務", "訂單", "盤點", "請購", "採購", "庫存", "維護規劃", "資料蒐集", "行政", "營運輔助", "毛布巾")),
        ("BARD", 0.44, ("客務", "服務態度", "客戶服務", "RPG", "旅展", "顧客關係", "文案", "美編", "溝通協調", "用餐服務", "教育訓練", "傳授")),
        ("HEALER", 0.46, ("配合度", "團隊精神", "跨部門", "支援", "正向樂觀", "協助客房", "會議召集")),
        ("BERSERKER", 0.62, ("緊急", "客訴", "問題解決", "壓力容忍", "製作餐點", "送餐", "跨館支援", "專案活動", "故障")),
        ("NINJA", 0.45, ("清潔", "衛生", "環境安全", "保養", "公區", "公共區域", "巡視", "維修", "遺留物", "回收")),
        ("SAMURAI", 0.56, ("品質", "菜單", "表單", "交班", "正直誠實", "撙節", "法律遵循", "安全維護", "餐前準備")),
        ("VANGUARD", 0.35, ("正向樂觀", "服務態度", "學習", "支援")),
    ]

    for it in items_schema:
        if it["section"] == "bonus":
            continue
        k = it["key"]
        sv = parse_valid_score(raw_sc.get(k))
        if sv is None:
            continue
        title = str(it.get("title") or "")
        if it["section"] == "task":
            task_vals.append(sv)
        else:
            att_vals.append(sv)
        scored_list.append((title, sv))

        # 分數越高對該技能樹貢獻越大（特別拉開 8.0+ 與 7.0 的辨識度）
        boost = max(0.0, sv - 6.0) * (1.25 if it["key"] == "A1" else 1.0)
        for cls_id, coef, kws in kw_rules:
            if any(kw in title for kw in kws):
                affinity[cls_id] += boost * coef

    task_avg = excel_round(sum(task_vals) / len(task_vals), 1) if task_vals else 7.5
    att_avg = excel_round(sum(att_vals) / len(att_vals), 1) if att_vals else 7.5
    self_tot = self_tier_data.get("total_score") or excel_round(task_avg * 5 + att_avg * 5, 1)

    # 依任務 vs 態度平衡進一步微調角色精準度
    if att_avg >= task_avg + 0.4:
        affinity["HEALER"] += 1.4
    if task_avg >= att_avg + 0.4:
        affinity["BERSERKER"] += 1.3
        affinity["ARCHMAGE"] += 0.5
    if abs(task_avg - att_avg) <= 0.3 and self_tot >= 79.0:
        affinity["SAMURAI"] += 1.0
    if self_tot >= 85.0 and tenure_y >= 2.0:
        affinity["SAMURAI"] += 0.9
        affinity["PALADIN"] += 0.6

    # 若為極高張力平均表現的新人則優先勇者，否則取最高積分職業
    chosen_id = max(affinity.items(), key=lambda kv: kv[1])[0]
    cls_info = RPG_CLASS_MAP[chosen_id]

    # Top 2 強項技能
    top2 = [t for t, _ in sorted(scored_list, key=lambda x: x[1], reverse=True)[:2]]

    # 4 維能力指標 (0-100 視覺化條)
    coop_v = parse_valid_score(raw_sc.get("A1")) or att_avg
    team_v = parse_valid_score(raw_sc.get("A2")) or att_avg
    res_v = parse_valid_score(raw_sc.get("A3")) or att_avg
    stats = {
        "實戰執行": int(min(100, round(task_avg * 10))),
        "團隊支援": int(min(100, round(((coop_v + team_v) / 2.0) * 10))),
        "穩定韌性": int(min(100, round(((att_avg + res_v) / 2.0) * 10))),
        "綜合戰力": int(min(100, round(float(self_tot)))),
    }

    return {
        "class_id": cls_info["id"],
        "class_name": cls_info["name"],
        "class_en": cls_info["en"],
        "class_code": cls_info["code"],
        "tagline": cls_info["tagline"],
        "trait": cls_info["trait"],
        "level": level,
        "tenure_years": tenure_y,
        "top2_skills": top2,
        "stats": stats,
        "self_total": self_tot,
    }


def compute_guild_distribution(
    roster: list[dict],
    compiled_map: dict,
    cutoff_date_str: str = "2026-12-31",
) -> dict:
    """
    彙整全館已完成自評同仁的冒險者公會角色人數分布（完全去識別化，僅統計各職業人數）。
    """
    counts = {c["id"]: 0 for c in RPG_CLASSES}
    unlocked_total = 0
    for emp in roster:
        s_d = (compiled_map.get(emp["emp_id"]) or {}).get("SELF")
        prof = compute_employee_rpg_profile(emp, s_d, cutoff_date_str)
        if prof:
            counts[prof["class_id"]] += 1
            unlocked_total += 1

    rows = []
    for c in RPG_CLASSES:
        rows.append({
            "class_id": c["id"],
            "class_name": c["name"],
            "class_en": c["en"],
            "class_code": c["code"],
            "count": counts[c["id"]],
        })
    return {
        "unlocked_total": unlocked_total,
        "roster_total": len(roster),
        "rows": rows,
    }


def build_line_share_card_text(period: str, emp: dict, rpg_profile: dict) -> str:
    """產出適合貼到 LINE 群組趣味互動的角色卡（隱藏個人分數，零尷尬）"""
    skills_txt = "、".join(rpg_profile["top2_skills"]) if rpg_profile["top2_skills"] else "全能實戰"
    return (
        f"【路徒 Plus 站前館｜{period} 冒險者角色解鎖】\n"
        f"冒險者：{emp['name']}（{emp['dept_short']} · Lv.{rpg_profile['level']}）\n"
        f"專屬職業：{rpg_profile['class_name']}（{rpg_profile['class_en']} / {rpg_profile['class_code']}）\n"
        f"角色定位：{rpg_profile['tagline']}\n"
        f"代表強項：{skills_txt}"
    )


def build_personal_archive_text(
    period: str,
    period_range: str,
    emp: dict,
    compiled_emp_state: dict,
    rpg_profile: dict | None,
    is_period_locked: bool = False,
) -> str:
    """產出同仁個人完整存檔（可貼至 LINE Keep 記事本或下載 .txt，含自評明細與已完評之綜合核定分數）"""
    s_d = compiled_emp_state.get("SELF") or {}
    l1_d = compiled_emp_state.get("L1") or {}
    l2_d = compiled_emp_state.get("L2") or {}

    s_tot = s_d.get("total_score")
    l1_tot = l1_d.get("total_score")
    l2_tot = l2_d.get("total_score")
    fin = compute_final_manager_summary(l1_tot, l2_tot, emp.get("l2_manager", ""))

    # 僅在主管雙層皆完評（或已鎖定結算）時顯示綜合核定總分，避免評核途中誤解
    if fin["is_final"] or is_period_locked:
        final_score_line = f"主管綜合核定分數：{fin['mgr_avg']:.1f} 分（等第：{fin['grade']}）" if fin["mgr_avg"] is not None else "主管綜合核定分數：尚無資料"
    else:
        final_score_line = "主管綜合核定分數：評核進行中（待主管完評後重新登入即可查閱）"

    lines = [
        f"路徒 Plus 行旅站前館｜{period} 個人績效考核留存檔",
        f"考核期間：{period_range}",
        f"姓名：{emp['name']}（工號：{emp['emp_id']}｜{emp['dept_short']} · {emp['eval_role']}）",
        f"自評送出時間：{s_d.get('submitted_at', '—')}",
        "----------------------------------------",
        f"本人自評總分：{f'{s_tot:.1f} 分' if s_tot is not None else '—'}",
        final_score_line,
    ]

    if rpg_profile:
        lines.extend([
            "----------------------------------------",
            f"專屬角色：{rpg_profile['class_name']}（{rpg_profile['class_en']} / {rpg_profile['class_code']} · Lv.{rpg_profile['level']}）",
            f"角色特質：{rpg_profile['tagline']}",
            f"最強技能：{'、'.join(rpg_profile['top2_skills'])}",
        ])

    lines.append("----------------------------------------")
    lines.append("【本人各項指標自評明細】")
    raw_sc = s_d.get("raw_scores") or {}
    s_notes = extract_item_notes(raw_sc)
    s_subs = extract_sub_scores(raw_sc)

    for it in emp.get("items_schema", []):
        if it["section"] == "bonus":
            continue
        k = it["key"]
        sv = parse_valid_score(raw_sc.get(k))
        sc_txt = f"{sv:.1f}" if sv is not None else "—"
        sub_part = ""
        if isinstance(s_subs.get(k), dict):
            sdefs = get_subitems_for_kpi(emp.get("eval_role", ""), it["title"])
            ps = [f"{sd['label']}:{int(round(float(s_subs[k][sd['sub_key']])))}" for sd in sdefs if s_subs[k].get(sd["sub_key"]) is not None]
            if ps:
                sub_part = f"（{' / '.join(ps)}）"
        lines.append(f"{it['seq']}. {it['title']}：{sc_txt} 分{sub_part}")
        if s_notes.get(k):
            lines.append(f"   說明：{s_notes[k]}")

    iv = parse_interview_answers(s_d)
    if iv["q1"] or iv["q2"]:
        lines.append("----------------------------------------")
        lines.append("【面談前思考備忘】")
        if iv["q1"]:
            lines.append(f"1. 明年最想優化的事：{iv['q1']}")
        if iv["q2"]:
            lines.append(f"2. 專屬思考回饋：{iv['q2']}")

    return "\n".join(lines)
