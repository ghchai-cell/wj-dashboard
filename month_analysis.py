# -*- coding: utf-8 -*-
"""
월간 손익분석 — 대시보드 '월간 손익분석' 탭용 서술 생성.

대시보드가 이미 만든 데이터(bc / channels / anomalies / target_rows / seg_monthly)에서
당월(기본 최근월) 손익을 분석해 불렛 서술을 생성. (수치는 모두 실제 집계 기반)
 - 전사 공헌이익률 (전월·직전3개월 대비, 주요 동인)
 - 목표 대비 이상치 + 근거 (최근 3~4개월 매출대비 비중 급변)
 - 비중 급변 항목 + **원인 귀인**(어느 브랜드·국가·거래처가 끌었는지: 율 변화 vs 매출 mix)
 - 브랜드별: 매출·공헌이익률 수준변화(3M 대비) + 비중 급변 항목 귀인 + 주요 채널/국가
"""
from __future__ import annotations
import collections
from typing import Dict, List, Optional

COST_CATS = ["원가", "판매수수료", "광고선전비", "판매촉진비", "운반비", "지급임차료"]
COST_LABEL = {c: c for c in COST_CATS}
CATS = ["매출액"] + COST_CATS
M = 1_000_000


def _eok(v: float) -> str:
    return f"{v/1e8:,.1f}억"


def _amt(v: float) -> str:
    """금액 간결 표기. 5백만 미만은 '0'(≈0 표시 시 '0.0억' 어색함 방지)."""
    if abs(v) < 5_000_000:
        return "0"
    return _eok(v)


def _pct(r: float) -> str:
    return f"{r*100:.1f}%"


def _ppv(d_pp: float) -> str:
    return f"{d_pp:+.1f}pp".replace("-", "−")


def _seg_name(s, with_brand: bool) -> str:
    b, c, v = s
    if v == "기타":
        base = f"{c} 기타(채널미귀속)"
    else:
        base = f"{c}·{v}"
    return f"{b} {base}" if with_brand else base


def compute_month_analysis(bc: Dict, channels_by_brand: Dict, anomalies: List[Dict],
                           target_rows: List[Dict], months: List[str], cur: Optional[str] = None,
                           seg_monthly: Optional[Dict] = None) -> Dict:
    seg_monthly = seg_monthly or {}
    sel = [m for m in months if m.startswith("2026-")]
    cur = cur or (sel[-1] if sel else months[-1])
    idx = months.index(cur)
    prevm = months[idx - 1] if idx > 0 else None
    prior3 = months[max(0, idx - 3):idx] or [months[max(0, idx - 1)]]

    # ---------- 전사 P&L ----------
    def company_pl(ym):
        rev = 0.0
        costs = {cat: 0.0 for cat in COST_CATS}
        for (b, c), mm in bc.items():
            cell = mm.get(ym, {})
            rev += cell.get("매출액", 0.0)
            for cat in COST_CATS:
                costs[cat] += cell.get(cat, 0.0)
        return rev, costs, rev - sum(costs.values())

    cur_rev, cur_costs, cur_ci = company_pl(cur)
    cur_rate = cur_ci / cur_rev if cur_rev else 0.0
    p3 = [company_pl(m) for m in prior3]
    avg_rev = sum(r for r, _, _ in p3) / len(p3) if p3 else 0.0
    avg_costs = {cat: sum(c[cat] for _, c, _ in p3) / len(p3) for cat in COST_CATS}
    avg_rate = (sum(ci / r for r, _, ci in p3 if r) / len([1 for r, _, _ in p3 if r])) if any(r for r, _, _ in p3) else None
    prev_rate = None
    if prevm:
        r, _, ci = company_pl(prevm)
        prev_rate = ci / r if r else None

    cur_ratio = {cat: (cur_costs[cat] / cur_rev if cur_rev else 0) for cat in COST_CATS}
    avg3_ratio = {cat: (avg_costs[cat] / avg_rev if avg_rev else 0) for cat in COST_CATS}
    shifts = sorted(((cat, cur_ratio[cat] - avg3_ratio[cat]) for cat in COST_CATS), key=lambda x: -abs(x[1]))

    # ---------- 세그먼트(채널) cur/avg ----------
    def seg_val(s, cat, ym):
        return seg_monthly.get(s, {}).get(ym, {}).get(cat, 0.0)

    def seg_cur_avg(s, cat):
        c_cur = seg_val(s, cat, cur)
        c_avg = sum(seg_val(s, cat, m) for m in prior3) / len(prior3)
        return c_cur, c_avg

    def attribute(cat, direction, seg_keys=None, Rcur=None, Ravg=None, overall_rate=None, max_n=2):
        """비중 변화(direction 부호)를 끈 상위 세그먼트 → 사유 문구 리스트."""
        keys = seg_keys if seg_keys is not None else list(seg_monthly.keys())
        Rcur = cur_rev if Rcur is None else Rcur
        Ravg = avg_rev if Ravg is None else Ravg
        overall_rate = (cur_ratio[cat] if overall_rate is None else overall_rate)
        with_brand = seg_keys is None
        rows = []
        for s in keys:
            c_cur, c_avg = seg_cur_avg(s, cat)
            t = (c_cur / Rcur if Rcur else 0) - (c_avg / Ravg if Ravg else 0)
            if t == 0 or (t > 0) != (direction > 0):
                continue
            r_cur, r_avg = seg_cur_avg(s, "매출액")
            rows.append((s, abs(t), c_cur, c_avg, r_cur, r_avg))
        rows.sort(key=lambda x: -x[1])
        if not rows:
            return []
        top_t = rows[0][1]
        cl = COST_LABEL[cat]
        out = []
        for s, t, c_cur, c_avg, r_cur, r_avg in rows:
            if len(out) >= max_n:
                break
            if out and t < 0.30 * top_t:   # 마이너 기여(1순위의 30% 미만) 중단
                break
            nm = _seg_name(s, with_brand)
            rate_cur = c_cur / r_cur if abs(r_cur) > 10 * M else None   # 율은 매출 1천만↑일 때만
            rate_avg = c_avg / r_avg if abs(r_avg) > 10 * M else None
            phrase = None
            # mix(매출 증감) 서술이 직관적으로 방향과 맞는지: 고율채널↑/저율채널↓ → 비중↑ 등
            intuitive_mix = (rate_cur is not None and
                             (rate_cur - overall_rate) * (r_cur - r_avg) * direction > 0)
            if rate_cur is not None and rate_avg is not None:           # 기존 채널 (율 또는 mix)
                rate_eff = abs(rate_cur - rate_avg) * max(abs(r_cur), abs(r_avg))
                mix_eff = abs(rate_avg) * abs(r_cur - r_avg)
                if rate_cur < 0:
                    phrase = f"{nm} {cl} 순환입 전환({cl}율 {_pct(rate_avg)}→환입)"
                elif mix_eff > rate_eff and abs(r_cur - r_avg) >= 0.10 * max(abs(r_avg), 1) and intuitive_mix:
                    ud = "증가" if r_cur > r_avg else "감소"
                    hl = "높은" if rate_cur > overall_rate else "낮은"
                    phrase = f"{cl}율 {hl} {nm} 매출 {ud}({_amt(r_avg)}→{_amt(r_cur)})"
                else:
                    phrase = f"{nm} {cl}율 {_pct(rate_avg)}→{_pct(rate_cur)}"
            elif rate_cur is not None:                                   # 신규/급증 채널 (직관적일 때만)
                if (rate_cur - overall_rate) * direction > 0:
                    hl = "높은" if rate_cur > overall_rate else "낮은"
                    phrase = f"{cl}율 {hl} {nm} 매출 신규(0→{_amt(r_cur)})"
                else:
                    continue
            elif rate_avg is not None:                                   # 급감/이탈 채널
                hl = "높은" if rate_avg > overall_rate else "낮은"
                phrase = f"{cl}율 {hl} {nm} 매출 급감({_amt(r_avg)}→{_amt(r_cur)})"
            else:                                                        # 비귀속/소액 — 변화 미미하면 생략
                if abs(c_cur - c_avg) < 5 * M:
                    continue
                ud = "증가" if c_cur > c_avg else "감소"
                phrase = f"{nm} {cl} {_amt(c_avg)}→{_amt(c_cur)}({ud})"
            if phrase:
                out.append(phrase)
        return out

    sections = []

    # ===== 1. 전사 공헌이익률 =====
    b1 = [f"<b>{cur}</b> 전사 매출 <b>{_eok(cur_rev)}</b>, 공헌이익 <b>{_eok(cur_ci)}</b>, 공헌이익률 <b>{_pct(cur_rate)}</b>."]
    comp = []
    if prev_rate is not None:
        comp.append(f"전월 {_pct(prev_rate)} 대비 <b>{_ppv((cur_rate-prev_rate)*100)}</b>")
    if avg_rate is not None:
        comp.append(f"직전 3개월 평균 {_pct(avg_rate)} 대비 <b>{_ppv((cur_rate-avg_rate)*100)}</b>")
    if comp:
        rates = [company_pl(m)[2] / company_pl(m)[0] for m in sel if company_pl(m)[0]]
        best = " — 2026년 중 <b>최고</b>" if rates and abs(max(rates) - cur_rate) < 1e-9 else ""
        b1.append("공헌이익률은 " + ", ".join(comp) + best + ".")
    drv = []
    for cat, d in shifts:
        if d < -0.003:
            drv.append(f"{COST_LABEL[cat]} 비중 {_ppv(d*100)}(개선)")
        elif d > 0.003:
            drv.append(f"{COST_LABEL[cat]} 비중 {_ppv(d*100)}(악화)")
    if drv:
        b1.append("주요 동인(매출 대비 비중, 직전 3개월 평균 대비): " + ", ".join(drv[:4]) + ".")
    sections.append({"title": "전사 공헌이익률", "icon": "📊", "bullets": b1})

    # ===== 2. 목표 대비 이상치 (근거) =====
    b2 = []
    t_rev_plan = t_rev_act = t_ci_plan = t_ci_act = 0.0
    for r in (target_rows or []):
        if r.get("level") == "브랜드":
            cc = r.get("cur", {})
            t_rev_plan += cc.get("매출목표", 0) or 0
            t_rev_act += cc.get("매출달성", 0) or 0
            t_ci_plan += cc.get("공헌이익목표", 0) or 0
            t_ci_act += cc.get("공헌이익달성", 0) or 0
    if t_rev_plan:
        b2.append(f"전사 매출 목표 대비 달성률 <b>{t_rev_act/t_rev_plan*100:.0f}%</b>"
                  + (f", 공헌이익 목표 대비 <b>{t_ci_act/t_ci_plan*100:.0f}%</b>" if t_ci_plan else "")
                  + f" (목표 매출 {_eok(t_rev_plan)} · 실적 {_eok(t_rev_act)}).")

    def bc_cost_shift(brand, country):
        mm = bc.get((brand, country))
        if not mm:
            return None
        cur_s = mm.get(cur, {}).get("매출액", 0.0)
        avg_s = sum(mm.get(m, {}).get("매출액", 0.0) for m in prior3) / len(prior3)
        if abs(cur_s) < 1e-6 or abs(avg_s) < 1e-6:
            return None
        best = None
        for cat in COST_CATS:
            cr = mm.get(cur, {}).get(cat, 0.0) / cur_s
            ar = sum(mm.get(m, {}).get(cat, 0.0) for m in prior3) / len(prior3) / avg_s
            d = cr - ar
            if best is None or abs(d) > abs(best[1]):
                best = (cat, d, ar, cr)
        return best

    for a in (anomalies or [])[:4]:
        brand, country = a["브랜드"], a["국가"]
        gap = a["편차"]
        direction = "상회" if gap >= 0 else "하회"
        line = (f"<b>{brand} {country}</b>: 공헌이익률 {_pct(a['률'])} (목표 {_pct(a['계획률'])} 대비 "
                f"<b>{_ppv(gap)} {direction}</b>, 매출 {a['매출백만']:.0f}백만)")
        ev = bc_cost_shift(brand, country)
        if ev:
            cat, d, ar, cr = ev
            if cr < 0:
                line += f" · 근거: {COST_LABEL[cat]} 당월 순환입(환불·역분개>지출)으로 마진 급등"
            elif cr > 1.5:
                line += f" · 근거: {COST_LABEL[cat]}가 매출 초과({_pct(cr)}) — 적자 주원인"
            else:
                line += f" · 근거: {COST_LABEL[cat]} 비중 직전3M {_pct(ar)}→당월 {_pct(cr)}({_ppv(d*100)})"
        b2.append(line + ".")
    if not b2:
        b2.append("당월 목표 대비 유의미한 이상치가 없습니다.")
    sections.append({"title": "목표 대비 이상치 (근거 포함)", "icon": "🎯", "bullets": b2})

    # ===== 3. 비중 급변 항목 + 원인 귀인 =====
    b3 = []
    for cat, d in shifts[:4]:
        if abs(d) < 0.003:
            continue
        arrow = "상승" if d > 0 else "하락"
        impact = "공헌이익률 악화" if d > 0 else "공헌이익률 개선"
        line = (f"{COST_LABEL[cat]} 매출대비 비중 {_pct(avg3_ratio[cat])}→{_pct(cur_ratio[cat])} "
                f"(<b>{_ppv(d*100)} {arrow}</b> → {impact})")
        why = attribute(cat, d)
        if why:
            line += " — <b>원인</b>: " + ", ".join(why)
        b3.append(line + ".")
    if not b3:
        b3.append("최근 3개월 평균 대비 비중이 크게 달라진 비용 항목이 없습니다(안정적).")
    sections.append({"title": "최근 3~4개월 대비 매출비중 급변 항목 (원인 포함)", "icon": "📈", "bullets": b3})

    # ===== 4~6. 브랜드별 =====
    def brand_monthly(brand):
        out = collections.defaultdict(lambda: collections.defaultdict(float))
        for (b, c), mm in bc.items():
            if b != brand:
                continue
            for ym, cell in mm.items():
                for cat in CATS:
                    out[ym][cat] += cell.get(cat, 0.0)
        return out

    def brand_level_bullets(brand):
        bm = brand_monthly(brand)
        rev_cur = bm.get(cur, {}).get("매출액", 0.0)
        rev_avg = sum(bm.get(m, {}).get("매출액", 0.0) for m in prior3) / len(prior3)
        if abs(rev_cur) < 1:
            return []
        ci_cur = rev_cur - sum(bm.get(cur, {}).get(cat, 0.0) for cat in COST_CATS)
        rate_cur = ci_cur / rev_cur if rev_cur else 0
        rates = []
        for m in prior3:
            rv = bm.get(m, {}).get("매출액", 0.0)
            if rv:
                rates.append((rv - sum(bm.get(m, {}).get(cat, 0.0) for cat in COST_CATS)) / rv)
        rate_avg = sum(rates) / len(rates) if rates else None
        revchg = (rev_cur - rev_avg) / rev_avg * 100 if rev_avg else 0
        out = [f"최근 3M 대비: 매출 <b>{_eok(rev_cur)}</b>(3M평균 {_eok(rev_avg)} 대비 <b>{revchg:+.0f}%</b>), "
               f"공헌이익률 <b>{_pct(rate_cur)}</b>"
               + (f"(3M평균 {_pct(rate_avg)} 대비 <b>{_ppv((rate_cur-rate_avg)*100)}</b>)" if rate_avg is not None else "") + "."]
        # 브랜드 비용 비중 급변 항목 + 귀인
        brand_keys = [s for s in seg_monthly if s[0] == brand]
        bshift = []
        for cat in COST_CATS:
            cr = bm.get(cur, {}).get(cat, 0.0) / rev_cur if rev_cur else 0
            ar = (sum(bm.get(m, {}).get(cat, 0.0) for m in prior3) / len(prior3)) / rev_avg if rev_avg else 0
            bshift.append((cat, cr - ar, ar, cr))
        bshift.sort(key=lambda x: -abs(x[1]))
        cat, d, ar, cr = bshift[0]
        if abs(d) >= 0.005:
            arrow = "상승" if d > 0 else "하락"
            line = f"비중 급변: {COST_LABEL[cat]} 매출비중 {_pct(ar)}→{_pct(cr)}(<b>{_ppv(d*100)} {arrow}</b>)"
            why = attribute(cat, d, seg_keys=brand_keys, Rcur=rev_cur, Ravg=rev_avg, overall_rate=cr)
            if why:
                line += " — 주로 " + ", ".join(why)
            out.append(line + ".")
        return out

    def brand_country_rev(brand, country):
        mm = bc.get((brand, country), {})
        rev = mm.get(cur, {}).get("매출액", 0.0)
        ci = rev - sum(mm.get(cur, {}).get(cat, 0.0) for cat in COST_CATS)
        return rev, (ci / rev if rev else 0.0)

    def top_channels(brand, country_filter, n=5, only_overseas=False):
        chs = channels_by_brand.get(brand, []) if channels_by_brand else []
        out = []
        for ch in chs:
            c = ch.get("국가", "")
            if only_overseas:
                if c == "한국":
                    continue
            elif country_filter and c != country_filter:
                continue
            out.append(ch)
        out.sort(key=lambda x: -x.get("매출", 0))
        return out[:n]

    def overseas_countries(brand, n=3):
        rows = []
        for (b, c), mm in bc.items():
            if b != brand or c in ("한국", "한국자사몰"):
                continue
            rev = mm.get(cur, {}).get("매출액", 0.0)
            if rev <= 0:
                continue
            ci = rev - sum(mm.get(cur, {}).get(cat, 0.0) for cat in COST_CATS)
            rows.append((c, rev, ci / rev if rev else 0))
        rows.sort(key=lambda x: -x[1])
        return rows[:n]

    # 그라펜 — 국내 주요 채널 + 자사몰
    bg = brand_level_bullets("그라펜")
    g_rev, g_rate = brand_country_rev("그라펜", "한국")
    gj_rev = bc.get(("그라펜", "한국자사몰"), {}).get(cur, {}).get("매출액", 0.0)
    bg.append(f"국내(한국) 매출 <b>{_eok(g_rev)}</b>, 공헌이익률 {_pct(g_rate)}"
              + (f" · 자사몰 매출 <b>{_eok(gj_rev)}</b>" if gj_rev else "") + ".")
    gall = top_channels("그라펜", "한국", n=99)
    tot_g = sum(c.get("매출", 0) for c in gall) or 1
    gch = gall[:5]
    if gch:
        parts = []
        for c in gch:
            tag = " <b>[자사몰]</b>" if "자사몰" in str(c["채널"]) else ""
            parts.append(f"{c['채널']}{tag} 매출 {_eok(c['매출'])}(국내 매출비중 {c['매출']/tot_g*100:.0f}%·공헌이익률 {_pct(c['률'])})")
        bg.append("주요 채널: " + ", ".join(parts) + ".")
    sections.append({"title": "그라펜 — 국내 주요 채널 + 자사몰", "icon": "🟦", "bullets": bg})

    # 줄라이미 — 해외 주요 국가·매출처
    bj = brand_level_bullets("줄라이미")
    jc = overseas_countries("줄라이미", 3)
    if jc:
        bj.append("해외 주요 국가: " + ", ".join(f"{c} 매출 {_eok(rev)}(공헌이익률 {_pct(rt)})" for c, rev, rt in jc) + ".")
    jch = top_channels("줄라이미", None, n=4, only_overseas=True)
    if jch:
        bj.append("해외 주요 매출처: " + ", ".join(f"{c['국가']}·{c['채널']} 매출 {_eok(c['매출'])}(공헌이익률 {_pct(c['률'])})" for c in jch) + ".")
    sections.append({"title": "줄라이미 — 해외 주요 국가·매출처", "icon": "🟧", "bullets": bj})

    # 스탠다드서울 — 해외 주요 국가 + 자사몰
    bs = brand_level_bullets("스탠다드서울")
    sc = overseas_countries("스탠다드서울", 3)
    if sc:
        bs.append("해외 주요 국가: " + ", ".join(f"{c} 매출 {_eok(rev)}(공헌이익률 {_pct(rt)})" for c, rev, rt in sc) + ".")
    sch = top_channels("스탠다드서울", None, n=4, only_overseas=True)
    if sch:
        bs.append("해외 주요 매출처: " + ", ".join(f"{c['국가']}·{c['채널']} 매출 {_eok(c['매출'])}(공헌이익률 {_pct(c['률'])})" for c in sch) + ".")
    sj_rev = bc.get(("스탠다드서울", "한국자사몰"), {}).get(cur, {}).get("매출액", 0.0)
    sjj = None
    for ch in (channels_by_brand.get("스탠다드서울", []) if channels_by_brand else []):
        if "자사몰" in str(ch.get("채널", "")):
            sjj = ch
            break
    if sjj and sjj["매출"] >= 10 * M:
        bs.append(f"자사몰(국내): 매출 {_eok(sjj['매출'])}, 공헌이익률 <b>{_pct(sjj['률'])}</b>.")
    elif sj_rev >= 10 * M:
        bs.append(f"자사몰(국내): 매출 {_eok(sj_rev)}.")
    else:
        bs.append("자사몰(국내) 매출은 당월 1천만 미만으로 미미.")
    sections.append({"title": "스탠다드서울 — 해외 주요 국가 + 자사몰", "icon": "🟪", "bullets": bs})

    return {
        "month": cur,
        "kpi": {
            "매출": round(cur_rev), "공헌이익": round(cur_ci), "률": round(cur_rate, 4),
            "전월률": round(prev_rate, 4) if prev_rate is not None else None,
            "직전3M률": round(avg_rate, 4) if avg_rate is not None else None,
        },
        "sections": sections,
        "note": "용어: 공헌이익률=공헌이익÷매출, 매출비중=해당 묶음 내 채널 매출 비중, ○○율(예 광고선전비율)=해당 비용÷매출, 'pp'=퍼센트포인트, 직전3M=직전 3개월 평균. "
                "수치는 contribution_report(회사 공식 안분) 기준. 전사=그라펜·줄라이미·스탠다드서울(대시보드 분석 대상 3개 브랜드). 원인 귀인은 채널(거래처) 단위 비중기여 분해.",
    }
