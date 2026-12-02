# -*- coding: utf-8 -*-
"""
hr_eval_rpg.py
路徒 PLUS 行旅（站前館）考核專屬「冒險者職業系統（MMORPG 角色介面＋公會圖鑑）」與存檔產生器
===================================================================================
設計原則：
1. 100% 正向鼓勵角色（8 大經典 RPG 職業），搭配專屬繪製立繪（assets/rpg_classes/*.webp）。
2. 綜合判定 4 大真實量化維度：部門與職位、到職年資等級 (Lv)、任務/態度分數落點、14 項指標相對最強技能樹。
3. 提供「全館冒險者公會立繪圖鑑與人數統計」（僅彙總人數、絕不揭露他人姓名與分數，保障隱私）。
4. 提供「雙版本複製／存檔」：① 群組趣味分享卡（隱藏分數）；② 個人完整戰績存檔（含自評分、綜合核定分與明細）。
"""

import base64
import functools
import html
import os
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


_ASSET_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets", "rpg_classes")

# 8 大經典正向 RPG 職業定義（含立繪檔案代號、專屬色光、武裝與職業天賦）
RPG_CLASSES = [
    {
        "id": "PALADIN",
        "slug": "paladin",
        "name": "聖殿騎士",
        "en": "Paladin",
        "code": "LDR-S",
        "accent": "#e5b85c",
        "weapon": "聖光長劍・守望之盾",
        "passive": "不動壁壘",
        "tagline": "團隊最穩固的前排盾牌，扛得住大場面，也守得住夥伴節奏。",
        "trait": "統籌協調、守護團隊與責任擔當",
    },
    {
        "id": "ARCHMAGE",
        "slug": "archmage",
        "name": "大魔導師",
        "en": "Archmage",
        "code": "INT-A",
        "accent": "#60a5fa",
        "weapon": "星象儀・祕法典籍",
        "passive": "精密推演",
        "tagline": "以邏輯與精準度掌控全場，複雜報表與系統難題到你手上皆迎刃而解。",
        "trait": "數據分析、帳務精準與流程規劃",
    },
    {
        "id": "BARD",
        "slug": "bard",
        "name": "吟遊詩人",
        "en": "Bard",
        "code": "CHA-S",
        "accent": "#f472b6",
        "weapon": "金紋魯特琴・晨光羽帽",
        "passive": "士氣詠唱",
        "tagline": "自帶親切氣場的氣氛魔法師，擅長拉近旅客距離並感染團隊士氣。",
        "trait": "客務互動、銷售魅力與正向溝通",
    },
    {
        "id": "HEALER",
        "slug": "healer",
        "name": "光耀補師",
        "en": "Healer",
        "code": "SUP-H",
        "accent": "#34d399",
        "weapon": "翡翠晶石提燈杖",
        "passive": "治癒共鳴",
        "tagline": "哪裡吃緊就出現在哪裡的神隊友，有你在的班別大家都特別安心。",
        "trait": "高配合度、跨組支援與團隊向心力",
    },
    {
        "id": "BERSERKER",
        "slug": "berserker",
        "name": "烈焰狂戰士",
        "en": "Berserker",
        "code": "ATK-B",
        "accent": "#fb923c",
        "weapon": "烈焰鍛造巨劍",
        "passive": "破陣狂潮",
        "tagline": "越到滿房尖峰越熱血，專挑高壓硬仗打的高輸出破關主力。",
        "trait": "高壓抗壓、危機排解與爆發執行力",
    },
    {
        "id": "NINJA",
        "slug": "ninja",
        "name": "暗影忍者",
        "en": "Ninja",
        "code": "DEX-N",
        "accent": "#a78bfa",
        "weapon": "月影雙短刃",
        "passive": "無聲洞察",
        "tagline": "靜悄悄就把所有細節與隱患處理完畢，讓旅客處處感受無形用心。",
        "trait": "細節潔癖、巡檢敏銳與靜默高效",
    },
    {
        "id": "SAMURAI",
        "slug": "samurai",
        "name": "疾風武士",
        "en": "Samurai",
        "code": "PRO-K",
        "accent": "#2dd4bf",
        "weapon": "疾風名刀・金紋羽織",
        "passive": "職人劍意",
        "tagline": "一招一式皆有章法，憑藉深厚基本功與紀律撐起站前館的品質上限。",
        "trait": "工藝職人、穩定精準與資深典範",
    },
    {
        "id": "VANGUARD",
        "slug": "vanguard",
        "name": "星辰勇者",
        "en": "Vanguard",
        "code": "NEW-V",
        "accent": "#38bdf8",
        "weapon": "星辰領航之劍",
        "passive": "星火啟程",
        "tagline": "裝備快速升級中的新生代主角，學習曲線亮眼、充滿無限潛力。",
        "trait": "快速成長、正向積極與全能潛力",
    },
]

RPG_CLASS_MAP = {c["id"]: c for c in RPG_CLASSES}


@functools.lru_cache(maxsize=32)
def get_rpg_portrait_bytes(class_id: str, thumb: bool = False) -> bytes | None:
    cls_info = RPG_CLASS_MAP.get(class_id)
    if not cls_info:
        return None
    slug = cls_info["slug"]
    fname = f"thumb_{slug}.webp" if thumb else f"{slug}.webp"
    fpath = os.path.join(_ASSET_DIR, fname)
    if not os.path.exists(fpath):
        return None
    with open(fpath, "rb") as f:
        return f.read()


@functools.lru_cache(maxsize=32)
def get_rpg_portrait_data_uri(class_id: str, thumb: bool = False) -> str:
    raw = get_rpg_portrait_bytes(class_id, thumb=thumb)
    if not raw:
        return ""
    b64 = base64.b64encode(raw).decode("ascii")
    return f"data:image/webp;base64,{b64}"


def _calc_tenure_years(hire_date_str: str, cutoff_str: str = "2026-12-31") -> float:
    hd = pd.to_datetime(hire_date_str, errors="coerce")
    cd = pd.to_datetime(cutoff_str or "2026-12-31", errors="coerce")
    if pd.isna(hd) or pd.isna(cd):
        return 1.0
    return max(0.1, round((cd - hd).days / 365.25, 2))


def _calc_rpg_level(tenure_years: float) -> tuple[int, int]:
    """依真實到職年資換算冒險者等級（Lv.10 ~ Lv.99）與升級 EXP 進度百分比"""
    raw_lv = 10.0 + tenure_years * 10.0
    lv = max(10, min(99, int(raw_lv)))
    if lv >= 99:
        return 99, 100
    exp_pct = max(5, min(98, int(round((raw_lv - int(raw_lv)) * 100))))
    return lv, exp_pct


def _stat_rank_letter(val: int) -> str:
    if val >= 88:
        return "S"
    if val >= 82:
        return "A+"
    if val >= 76:
        return "A"
    return "B+"


def compute_employee_rpg_profile(
    emp: dict,
    self_tier_data: dict | None,
    cutoff_date_str: str = "2026-12-31",
) -> dict | None:
    """
    依受評同仁之部門職位、到職年資、自評 14 項指標加權分數與相對強項技能樹，
    計算專屬 8 選 1 正向 RPG 職業稱號與遊戲能力面板數值。
    """
    if not self_tier_data or self_tier_data.get("status") != "SUBMITTED":
        return None

    raw_sc = self_tier_data.get("raw_scores") or {}
    items_schema = emp.get("items_schema", [])
    dept = str(emp.get("dept_short") or "")
    role = str(emp.get("eval_role") or "")
    tenure_y = _calc_tenure_years(emp.get("hire_date", ""), cutoff_date_str)
    level, exp_pct = _calc_rpg_level(tenure_y)

    # 1. 收集 14 項分數與各領域技能加權
    task_vals, att_vals = [], []
    scored_list = []

    affinity = {c["id"]: 0.0 for c in RPG_CLASSES}

    # 基礎職位／年資親和度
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

    # 關鍵字技能樹映射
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

        boost = max(0.0, sv - 6.0) * (1.25 if it["key"] == "A1" else 1.0)
        for cls_id, coef, kws in kw_rules:
            if any(kw in title for kw in kws):
                affinity[cls_id] += boost * coef

    task_avg = excel_round(sum(task_vals) / len(task_vals), 1) if task_vals else 7.5
    att_avg = excel_round(sum(att_vals) / len(att_vals), 1) if att_vals else 7.5
    self_tot = self_tier_data.get("total_score") or excel_round(task_avg * 5 + att_avg * 5, 1)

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

    chosen_id = max(affinity.items(), key=lambda kv: kv[1])[0]
    cls_info = RPG_CLASS_MAP[chosen_id]

    top2 = [t for t, _ in sorted(scored_list, key=lambda x: x[1], reverse=True)[:2]]

    coop_v = parse_valid_score(raw_sc.get("A1")) or att_avg
    team_v = parse_valid_score(raw_sc.get("A2")) or att_avg
    res_v = parse_valid_score(raw_sc.get("A3")) or att_avg

    atk_v = int(min(100, round(task_avg * 10)))
    sup_v = int(min(100, round(((coop_v + team_v) / 2.0) * 10)))
    def_v = int(min(100, round(((att_avg + res_v) / 2.0) * 10)))
    pwr_v = int(min(100, round(float(self_tot))))

    stats = {
        "實戰執行": atk_v,
        "團隊支援": sup_v,
        "穩定韌性": def_v,
        "綜合戰力": pwr_v,
    }
    stat_items = [
        {"code": "ATK", "label": "實戰執行", "val": atk_v, "rank": _stat_rank_letter(atk_v)},
        {"code": "SUP", "label": "團隊支援", "val": sup_v, "rank": _stat_rank_letter(sup_v)},
        {"code": "DEF", "label": "穩定韌性", "val": def_v, "rank": _stat_rank_letter(def_v)},
        {"code": "PWR", "label": "綜合戰力", "val": pwr_v, "rank": _stat_rank_letter(pwr_v)},
    ]

    return {
        "class_id": cls_info["id"],
        "slug": cls_info["slug"],
        "class_name": cls_info["name"],
        "class_en": cls_info["en"],
        "class_code": cls_info["code"],
        "accent": cls_info["accent"],
        "weapon": cls_info["weapon"],
        "passive": cls_info["passive"],
        "tagline": cls_info["tagline"],
        "trait": cls_info["trait"],
        "level": level,
        "exp_pct": exp_pct,
        "tenure_years": tenure_y,
        "top2_skills": top2,
        "stats": stats,
        "stat_items": stat_items,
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
            "slug": c["slug"],
            "class_name": c["name"],
            "class_en": c["en"],
            "class_code": c["code"],
            "accent": c["accent"],
            "count": counts[c["id"]],
        })
    return {
        "unlocked_total": unlocked_total,
        "roster_total": len(roster),
        "rows": rows,
    }


def render_mmorpg_character_sheet_html(period: str, emp: dict, rpg_prof: dict) -> str:
    """
    產出 AAA 網路遊戲「角色資訊介面 (CHARACTER STATUS)」HTML（支援手機單欄 / 桌機雙欄響應式，含專屬立繪、等級 EXP、武裝、主動技能槽與四維能力條）
    """
    accent = rpg_prof["accent"]
    img_uri = get_rpg_portrait_data_uri(rpg_prof["class_id"], thumb=False)
    img_tag = (
        f"<img src='{img_uri}' alt='{html.escape(rpg_prof['class_name'])}' "
        f"style='width:100%;height:100%;object-fit:cover;object-position:center 15%;display:block;'/>"
        if img_uri
        else ""
    )

    skills = rpg_prof.get("top2_skills") or ["全能實戰", "團隊協作"]
    skill_slots_html = []
    for idx_sk, sk_nm in enumerate(skills[:2]):
        skill_slots_html.append(
            f"<div style='background:rgba(255,255,255,0.04);border:1px solid rgba(255,255,255,0.1);border-left:2px solid {accent};"
            f"border-radius:7px;padding:7px 10px;'>"
            f"<div style='font-size:0.68rem;letter-spacing:0.8px;color:{accent};font-weight:700;'>ACTIVE SKILL 0{idx_sk + 1}</div>"
            f"<div style='font-size:0.84rem;color:#f1f5f9;font-weight:600;margin-top:2px;'>{html.escape(sk_nm)}</div>"
            f"</div>"
        )

    stat_bars_html = []
    for st_it in rpg_prof["stat_items"]:
        pct = max(10, min(100, int(st_it["val"])))
        stat_bars_html.append(
            f"<div style='display:grid;grid-template-columns:34px 62px 1fr 30px 24px;align-items:center;gap:6px;margin:6px 0;'>"
            f"<span style='font-size:0.7rem;font-weight:800;letter-spacing:0.6px;color:{accent};'>{st_it['code']}</span>"
            f"<span style='font-size:0.78rem;color:#cbd5e1;'>{html.escape(st_it['label'])}</span>"
            f"<div style='height:7px;border-radius:999px;background:rgba(255,255,255,0.1);overflow:hidden;'>"
            f"<div style='height:100%;width:{pct}%;border-radius:999px;background:linear-gradient(90deg,{accent}99,{accent});box-shadow:0 0 8px {accent}66;'></div>"
            f"</div>"
            f"<span style='font-size:0.8rem;font-weight:700;color:#f8fafc;text-align:right;'>{st_it['val']}</span>"
            f"<span style='font-size:0.72rem;font-weight:800;color:{accent};text-align:center;background:rgba(255,255,255,0.06);border-radius:4px;padding:1px 0;'>{st_it['rank']}</span>"
            f"</div>"
        )

    return f"""
    <div style="background:linear-gradient(155deg,#090f1d 0%,#121c30 58%,#0b1324 100%);
                border:1px solid rgba(229,184,92,0.42);border-radius:16px;padding:16px;margin:10px 0 14px 0;
                box-shadow:0 14px 36px rgba(0,0,0,0.45), inset 0 1px 0 rgba(255,255,255,0.08);color:#f8fafc;">
        <!-- Top MMORPG Window Bar -->
        <div style="display:flex;justify-content:space-between;align-items:center;padding-bottom:10px;margin-bottom:14px;
                    border-bottom:1px solid rgba(229,184,92,0.22);font-size:0.74rem;letter-spacing:1.2px;">
            <span style="color:#e5b85c;font-weight:700;">CHARACTER STATUS · 站前館公會</span>
            <span style="color:#94a3b8;">{html.escape(period)}</span>
        </div>

        <!-- Responsive 2-Column Character Body -->
        <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(230px,1fr));gap:16px;align-items:stretch;">
            <!-- Left: Character Portrait Stage -->
            <div style="position:relative;border-radius:12px;overflow:hidden;aspect-ratio:3/4;max-height:390px;width:100%;
                        border:1px solid {accent}88;background:#0b1120;box-shadow:0 0 22px {accent}28;">
                {img_tag}
                <!-- Top Floating Badges -->
                <div style="position:absolute;top:10px;left:10px;right:10px;display:flex;justify-content:space-between;align-items:center;">
                    <span style="background:rgba(9,15,29,0.82);backdrop-filter:blur(6px);border:1px solid {accent};
                                 color:#f8fafc;font-size:0.82rem;font-weight:800;padding:3px 10px;border-radius:999px;">
                        Lv.{rpg_prof['level']}
                    </span>
                    <span style="background:rgba(9,15,29,0.82);backdrop-filter:blur(6px);border:1px solid rgba(255,255,255,0.22);
                                 color:{accent};font-size:0.72rem;font-weight:700;letter-spacing:1px;padding:3px 9px;border-radius:999px;">
                        {html.escape(rpg_prof['class_code'])}
                    </span>
                </div>
                <!-- Bottom Nameplate & EXP Bar Overlay -->
                <div style="position:absolute;left:0;right:0;bottom:0;padding:28px 12px 10px 12px;
                            background:linear-gradient(180deg,rgba(9,15,29,0) 0%,rgba(9,15,29,0.88) 45%,rgba(9,15,29,0.97) 100%);">
                    <div style="display:flex;justify-content:space-between;align-items:baseline;">
                        <span style="font-size:1.1rem;font-weight:800;color:#ffffff;">{html.escape(emp['name'])}</span>
                        <span style="font-size:0.75rem;color:#cbd5e1;">{html.escape(emp['dept_short'])} · {html.escape(emp['eval_role'])}</span>
                    </div>
                    <div style="display:flex;justify-content:space-between;font-size:0.68rem;color:#94a3b8;margin-top:6px;">
                        <span>EXP 資歷累積（{rpg_prof['tenure_years']:.1f} 年）</span>
                        <span style="color:{accent};font-weight:700;">{rpg_prof['exp_pct']}%</span>
                    </div>
                    <div style="height:4px;border-radius:999px;background:rgba(255,255,255,0.14);margin-top:3px;overflow:hidden;">
                        <div style="height:100%;width:{rpg_prof['exp_pct']}%;background:{accent};border-radius:999px;"></div>
                    </div>
                </div>
            </div>

            <!-- Right: Class Info, Equipment, Skills & Attributes -->
            <div style="display:flex;flex-direction:column;justify-content:space-between;gap:12px;">
                <div>
                    <div style="font-size:0.72rem;letter-spacing:1.4px;color:{accent};font-weight:700;text-transform:uppercase;">
                        {html.escape(rpg_prof['class_en'])} CLASS
                    </div>
                    <div style="font-size:1.55rem;font-weight:800;color:#ffffff;line-height:1.2;margin-top:2px;">
                        {html.escape(rpg_prof['class_name'])}
                    </div>
                    <div style="font-size:0.84rem;color:#cbd5e1;line-height:1.5;margin-top:6px;padding-left:10px;border-left:2px solid {accent};">
                        {html.escape(rpg_prof['tagline'])}
                    </div>
                </div>

                <!-- Equipment & Passive -->
                <div style="background:rgba(255,255,255,0.035);border:1px solid rgba(255,255,255,0.1);border-radius:10px;padding:10px 12px;">
                    <div style="font-size:0.7rem;letter-spacing:1px;color:#94a3b8;font-weight:700;margin-bottom:6px;">EQUIPMENT &amp; PASSIVE</div>
                    <div style="font-size:0.82rem;color:#e2e8f0;margin-bottom:4px;">
                        <span style="color:#94a3b8;">專屬武裝：</span><b>{html.escape(rpg_prof['weapon'])}</b>
                    </div>
                    <div style="font-size:0.82rem;color:#e2e8f0;">
                        <span style="color:#94a3b8;">職業天賦：</span><b style="color:{accent};">【{html.escape(rpg_prof['passive'])}】</b>{html.escape(rpg_prof['trait'])}
                    </div>
                </div>

                <!-- Equipped Top-2 Skills -->
                <div>
                    <div style="font-size:0.7rem;letter-spacing:1px;color:#94a3b8;font-weight:700;margin-bottom:6px;">EQUIPPED SKILLS · 個人最強雙技能</div>
                    <div style="display:grid;grid-template-columns:1fr;gap:6px;">
                        {''.join(skill_slots_html)}
                    </div>
                </div>

                <!-- 4-Axis Attributes -->
                <div style="background:rgba(255,255,255,0.03);border:1px solid rgba(255,255,255,0.09);border-radius:10px;padding:10px 12px;">
                    <div style="font-size:0.7rem;letter-spacing:1px;color:#94a3b8;font-weight:700;margin-bottom:4px;">ATTRIBUTES · 角色能力面板</div>
                    {''.join(stat_bars_html)}
                </div>
            </div>
        </div>
    </div>
    """


def render_guild_codex_html(guild_info: dict, my_class_id: str = "") -> str:
    """
    產出「全館冒險者公會立繪圖鑑 (GUILD CODEX)」HTML（顯示 8 職業縮圖頭像與即時解鎖人數，零個人隱私外洩）
    """
    cards = []
    for r in guild_info["rows"]:
        cid = r["class_id"]
        cnt = int(r["count"])
        accent = r["accent"]
        is_me = (cid == my_class_id and my_class_id != "")
        thumb_uri = get_rpg_portrait_data_uri(cid, thumb=True)

        is_lit = (cnt > 0) or bool(r.get("_force_color"))
        border_css = f"2px solid {accent}" if is_me else (f"1px solid {accent}66" if is_lit else "1px solid rgba(148,163,184,0.22)")
        glow_css = f"box-shadow:0 0 14px {accent}44;" if is_me else ""
        img_filter = "" if is_lit else "filter:grayscale(88%) brightness(0.5);"
        me_badge = (
            f"<span style='position:absolute;top:5px;left:5px;background:{accent};color:#090f1d;"
            f"font-size:0.62rem;font-weight:800;padding:1px 6px;border-radius:999px;'>YOURS</span>"
            if is_me
            else ""
        )
        cnt_color = accent if cnt > 0 else "#64748b"
        img_tag = (
            f"<img src='{thumb_uri}' alt='{html.escape(r['class_name'])}' "
            f"style='width:100%;height:100%;object-fit:cover;object-position:center 15%;display:block;{img_filter}'/>"
            if thumb_uri
            else ""
        )

        cards.append(
            f"<div style='background:#0d1526;border:{border_css};border-radius:11px;overflow:hidden;{glow_css}'>"
            f"  <div style='position:relative;aspect-ratio:1/1;background:#090f1d;overflow:hidden;'>"
            f"    {img_tag}{me_badge}"
            f"    <span style='position:absolute;bottom:5px;right:5px;background:rgba(9,15,29,0.84);"
            f"          border:1px solid rgba(255,255,255,0.16);color:{cnt_color};font-size:0.74rem;font-weight:800;"
            f"          padding:2px 7px;border-radius:999px;'>{cnt} 人</span>"
            f"  </div>"
            f"  <div style='padding:7px 9px;'>"
            f"    <div style='font-size:0.83rem;font-weight:700;color:#f1f5f9;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;'>{html.escape(r['class_name'])}</div>"
            f"    <div style='font-size:0.68rem;color:#94a3b8;letter-spacing:0.5px;'>{html.escape(r['class_en'])} · {html.escape(r['class_code'])}</div>"
            f"  </div>"
            f"</div>"
        )

    return f"""
    <div style="background:linear-gradient(180deg,#0b1120 0%,#0f172a 100%);border:1px solid rgba(229,184,92,0.28);
                border-radius:14px;padding:14px 14px 16px 14px;margin:10px 0 12px 0;color:#f8fafc;">
        <div style="display:flex;justify-content:space-between;align-items:baseline;margin-bottom:10px;">
            <span style="font-size:0.88rem;font-weight:800;color:#e5b85c;letter-spacing:0.6px;">GUILD CODEX · 全館冒險者公會圖鑑</span>
            <span style="font-size:0.78rem;color:#cbd5e1;">已集結 <b>{guild_info['unlocked_total']}</b> / {guild_info['roster_total']} 位</span>
        </div>
        <div style="display:grid;grid-template-columns:repeat(auto-fill,minmax(130px,1fr));gap:10px;">
            {''.join(cards)}
        </div>
    </div>
    """


def build_line_share_card_text(period: str, emp: dict, rpg_profile: dict) -> str:
    """產出適合貼到 LINE 群組趣味互動的角色卡（隱藏個人分數，零尷尬）"""
    skills_txt = "、".join(rpg_profile["top2_skills"]) if rpg_profile["top2_skills"] else "全能實戰"
    return (
        f"【路徒 Plus 站前館｜{period} 冒險者角色解鎖】\n"
        f"冒險者：{emp['name']}（{emp['dept_short']} · Lv.{rpg_profile['level']}）\n"
        f"專屬職業：{rpg_profile['class_name']}（{rpg_profile['class_en']} / {rpg_profile['class_code']}）\n"
        f"專屬武裝：{rpg_profile['weapon']}\n"
        f"職業天賦：【{rpg_profile['passive']}】{rpg_profile['trait']}\n"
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
            f"專屬武裝：{rpg_profile['weapon']}",
            f"職業天賦：【{rpg_profile['passive']}】{rpg_profile['trait']}",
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
