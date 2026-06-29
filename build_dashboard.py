"""
공헌이익 경영진 대시보드 (자체 HTML 생성).

파이프라인과 동일한 방식으로 데이터를 재집계하여, plotly.js를 인라인 임베드한
단일 HTML 파일을 생성한다. 인터넷·로그인·설치 불필요 — 더블클릭으로 브라우저에서 열림.

사용:
    python scripts/build_dashboard.py
산출:
    output/dashboard_<현월>.html

main.py 에서도 마지막 단계로 호출된다 (build_dashboard_from_pipeline).
"""
from __future__ import annotations

import json
import sys
import collections
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))

import openpyxl
from plotly.offline import get_plotlyjs

INPUT_DIR = Path("./input")
OUTPUT_DIR = Path("./output")

CATS = ["매출액", "원가", "판매수수료", "광고선전비", "판매촉진비", "운반비", "지급임차료"]
COST_CATS = ["원가", "판매수수료", "광고선전비", "판매촉진비", "운반비", "지급임차료"]
AD_SUB = ["광고선전비_PPL/모델료", "광고선전비_매체광고", "광고선전비_인플루언서",
          "광고선전비_컨텐츠제작", "광고선전비_플랫폼광고비", "광고선전비_기타"]
BRANDS_ORDER = ["그라펜", "스탠다드서울", "줄라이미", "모어브이", "노볼트", "미디어사업"]
# 채널 표준 정렬(드롭다운/그래프 일치용). 미등록 채널은 뒤(99)에서 매출순.
CHANNEL_ORDER = [
    "올리브영", "쿠팡", "무신사", "스마트스토어", "카카오 선물하기", "한국 자사몰",
    "29CM", "에이블리", "G마켓", "SSG", "SSF몰", "옥션", "십일번가", "신세계", "호텔신라", "세이션글로벌리테일",
    "Shopee_SG", "Shopee_PH", "Shopee_MY", "Shopee_TW", "Shopee_VN", "Shopee_TH",
    "Qoo10_JP", "Amazon_JP", "Amazon_US", "Rakuten_JP", "Lazada_SG", "Lazada_MY",
]
CHANNEL_PRIO = {c: i for i, c in enumerate(CHANNEL_ORDER)}
def _chan_prio(v):
    return CHANNEL_PRIO.get(v, 99)
EXCLUDED_BRANDS = {"모어브이", "노볼트", "미디어사업"}  # 대시보드 전체에서 제외 (사용자 요청)
CHANNEL_MIN_REV = 50_000_000  # 채널별 차트: 당월 매출 5천만원 이하 채널 제외
STRATEGIC_CHANNELS = {"한국 자사몰"}  # 매출 미달이어도 채널 차트에 항상 노출 (전략 채널)


def _prev_n(cur: str, n: int):
    """cur 기준 직전 n개월 (역순)."""
    y, m = map(int, cur.split("-"))
    out = []
    for _ in range(n):
        m -= 1
        if m == 0:
            y -= 1
            m = 12
        out.append(f"{y}-{m:02d}")
    return out


def region_of(country: str) -> str:
    if country in ("한국", "한국자사몰"):
        return "국내"
    if country == "해외B2B":
        return "해외B2B"
    return "해외"


def _contribution(cell: dict) -> float:
    rev = cell.get("매출액", 0.0)
    cost = sum(cell.get(c, 0.0) for c in COST_CATS)
    return rev - cost


# ---------------------------------------------------------------------------
# 데이터 재집계 (add_target_sheets_only.py 와 동일 흐름)
# ---------------------------------------------------------------------------
def reconstruct_pipeline_data(log=print):
    from scan_files import scan_input_folder
    from parse_ledger import parse_ledger
    from parse_cost import (parse_cost_file, aggregate_cost_to_brand_country_month,
                            aggregate_cost_to_brand_country_vendor_month)
    from calculate_contribution import (aggregate_sheet1, aggregate_sheet2,
                                        write_cost_to_sheet1, write_cost_to_sheet2,
                                        get_monthly_revenue_by_bc, get_monthly_revenue_by_bcv)
    from accumulate_ledger import scan_raw_files, accumulate
    from redistribute_scheme import load_scheme, apply_scheme
    from memo_router import load_rules as load_memo_rules, apply_rules as apply_memo_rules

    scan = scan_input_folder(str(INPUT_DIR))
    rows = []
    for L in scan["ledger"]:
        rows.extend(parse_ledger(L["path"], L["sheet"], L["header_row"]))
    raw_files = scan_raw_files(INPUT_DIR)
    if raw_files:
        rows, _ = accumulate(rows, raw_files, log=lambda *a, **k: None)
    months = sorted({r["년월"] for r in rows})

    memo_rules = load_memo_rules(INPUT_DIR / "memo_router_rules.xlsx")
    if memo_rules:
        rows, _ = apply_memo_rules(rows, memo_rules)
    scheme = load_scheme(INPUT_DIR / "재분배 scheme.xlsx")
    filtered, _ = apply_scheme(rows, scheme, months)

    cost_rows = []
    for c in scan["cost"]:
        cost_rows.extend(parse_cost_file(c["path"], c["sheet"], c["header_row"], c["is_overseas"]))
    rev_bc = get_monthly_revenue_by_bc(filtered)
    rev_bcv = get_monthly_revenue_by_bcv(filtered)
    cbcm = {k: v for k, v in aggregate_cost_to_brand_country_month(cost_rows, rev_bc).items() if k[2] in months}
    cbcvm = {k: v for k, v in aggregate_cost_to_brand_country_vendor_month(cost_rows, rev_bcv).items() if k[3] in months}
    # 원가 override: 별도 원가 파일(리포트와 동일) 우선
    try:
        from load_cost_from_report import find_cost_report, load_cost_from_report
        from vendor_xwalk import load_manual_map
        cr = find_cost_report(INPUT_DIR)
        if cr:
            cbcm, cbcvm = load_cost_from_report(cr, months, rev_by_bcv=rev_bcv,
                                                manual_map=load_manual_map(str(INPUT_DIR)), log=lambda *a, **k: None)
    except Exception as e:
        log(f"   [경고] 원가 override 실패(원가표 유지): {e}")
    s1 = aggregate_sheet1(filtered, months)
    s2 = aggregate_sheet2(filtered, months)
    write_cost_to_sheet1(s1, cbcm)
    write_cost_to_sheet2(s2, cbcvm)
    return months, s1, s2, filtered


# ---------------------------------------------------------------------------
# 2025 = 최종 리포트(contribution_report_2025-01_2025-12.xlsx)에서 직접 반영
# ---------------------------------------------------------------------------
_ROW_CATS = ["매출액", "원가", "판매수수료", "광고선전비",
             "광고선전비_PPL/모델료", "광고선전비_기타", "광고선전비_매체광고",
             "광고선전비_인플루언서", "광고선전비_컨텐츠제작", "광고선전비_플랫폼광고비",
             "판매촉진비", "운반비", "지급임차료"]


def load_report_year_sheets(path, year):
    """contribution_report 형식 엑셀의 {year}_시트1/시트2 를 values dict 로 읽음.
    return (s1v, s2v): {col: {cat: {ym: val}}}. 월별 블록(라벨 YYYY-MM)만 읽고 '누적' 제외."""
    import re
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    out = {}
    pat = re.compile(rf"^{year}-\d\d$")
    for skey, sheetcand in (("s1", f"{year}_시트1_브랜드×국가"),
                            ("s2", f"{year}_시트2_브랜드×국가×거래처")):
        sv = collections.defaultdict(lambda: collections.defaultdict(dict))
        if sheetcand not in wb.sheetnames:
            out[skey] = sv
            continue
        ws = wb[sheetcand]
        rows = list(ws.iter_rows(values_only=True))
        header = [str(v).strip() if v is not None else "" for v in rows[0]]
        i = 0
        while i < len(rows):
            lab = rows[i][0]
            if isinstance(lab, str) and pat.match(lab.strip()):
                ym = lab.strip()
                j = i + 1
                while j < len(rows):
                    cat = rows[j][0]
                    if cat is None or not str(cat).strip():
                        break
                    cat = str(cat).strip()
                    if isinstance(cat, str) and pat.match(cat):
                        break
                    if cat in _ROW_CATS:
                        for ci in range(1, len(header)):
                            col = header[ci]
                            if not col or col in ("항목", "합계"):
                                continue
                            if col.endswith("_전체") or col.endswith("_해외"):
                                continue  # 지역 SUM 컬럼 제외 (이중계산 방지; _해외B2B 는 유지)
                            v = rows[j][ci]
                            if isinstance(v, (int, float)) and v:
                                sv[col][cat][ym] = sv[col][cat].get(ym, 0.0) + float(v)
                    j += 1
                i = j
            else:
                i += 1
        out[skey] = sv
    wb.close()
    return out["s1"], out["s2"]


def _merge_values(dst, src):
    """src(values dict)를 dst에 합산 병합 (col→cat→ym)."""
    for col, cats in src.items():
        for cat, mm in cats.items():
            d = dst.setdefault(col, {}).setdefault(cat, {})
            for ym, v in mm.items():
                d[ym] = d.get(ym, 0.0) + v


def _find_2025_report():
    cands = sorted(OUTPUT_DIR.glob("contribution_report_2025-01_2025-12.xlsx"))
    return cands[0] if cands else None


def _find_2026_report():
    # contribution_report 와 동일 back data. 2026-01 시작 리포트 중 **종료월이 가장 늦은** 것 우선,
    #  동일 종료월이면 최근 수정시각. (예: _2026-05 > _2026-04, _수정본 자동 반영)
    import re
    cands = [c for c in OUTPUT_DIR.glob("contribution_report_2026-01_2026-*.xlsx")
             if c.exists() and "교차검증" not in c.name]
    if not cands:
        return None
    def keyf(p):
        m = re.search(r"2026-01_2026-(\d{2})", p.name)
        end = int(m.group(1)) if m else 0
        return (end, p.stat().st_mtime)
    return max(cands, key=keyf)


# ---------------------------------------------------------------------------
# DATA (JSON) 빌드
# ---------------------------------------------------------------------------
def build_data(months, sheet1, sheet2, filtered=None, log=print, report_2025=None, report_2026=None):
    # **리포트와 동일 back data**: 2025·2026 모두 contribution_report 에서 직접 읽음.
    #  (파이프라인 재집계는 리포트와 미세하게 달라질 수 있어 — 예: 거래처 크로스워크 — 리포트를 SOT 로.)
    #  리포트 미존재 시에만 전달받은 sheet1/2(파이프라인)로 폴백.
    s1v, s2v = {}, {}
    report_2026 = report_2026 or _find_2026_report()
    if report_2026 and Path(report_2026).exists():
        try:
            r1, r2 = load_report_year_sheets(report_2026, "2026")
            _merge_values(s1v, r1); _merge_values(s2v, r2)
            log(f"   2026 반영(리포트): {Path(report_2026).name}")
        except Exception as e:
            log(f"   [경고] 2026 리포트 읽기 실패, 파이프라인 시트 사용: {e}")
    if not s1v:  # 폴백
        s1v = {c: {k: dict(m) for k, m in d.items()} for c, d in sheet1["values"].items()}
        s2v = {c: {k: dict(m) for k, m in d.items()} for c, d in sheet2["values"].items()}
    report_2025 = report_2025 or _find_2025_report()
    if report_2025 and Path(report_2025).exists():
        try:
            r1, r2 = load_report_year_sheets(report_2025, "2025")
            _merge_values(s1v, r1)
            _merge_values(s2v, r2)
            log(f"   2025 반영(리포트): {Path(report_2025).name}")
        except Exception as e:
            log(f"   [경고] 2025 리포트 병합 실패: {e}")
    # months = 병합된 전 기간
    allm = set()
    for d in s1v.values():
        for mm in d.values():
            allm.update(mm.keys())
    months = sorted(allm) if allm else months
    JASA = "한국 자사몰"
    cur_m = months[-1]  # 당월 (브랜드 상세 탭 기준)

    # (브랜드, 국가) × 월 × cat  — _build_bc_monthly_from_sheets 와 동일 (한국자사몰 분리)
    bc = collections.defaultdict(lambda: collections.defaultdict(lambda: collections.defaultdict(float)))
    for col, rd in s1v.items():
        if col == "공통" or col.endswith("_공통") or col.startswith("기타_") or col.endswith("__SUM"):
            continue
        parts = col.split("_", 1)
        if len(parts) != 2:
            continue
        brand, country = parts
        if brand in EXCLUDED_BRANDS or brand not in BRANDS_ORDER:  # 6대 브랜드만 (브랜드공통/전사공통/UNKNOWN 등 제외)
            continue
        for cat in CATS:
            for ym, v in rd.get(cat, {}).items():
                bc[(brand, country)][ym][cat] += v
    for col, rd in s2v.items():
        if not col.endswith(f"_{JASA}"):
            continue
        brand = col.split("_", 1)[0]
        if brand in EXCLUDED_BRANDS or brand not in BRANDS_ORDER:  # 6대 브랜드만 (브랜드공통/전사공통/UNKNOWN 등 제외)
            continue
        for cat in CATS:
            for ym, v in rd.get(cat, {}).items():
                bc[(brand, "한국자사몰")][ym][cat] += v
                bc[(brand, "한국")][ym][cat] -= v

    # 브랜드 목록 (누적 매출 내림차순; 정의된 6대 우선)
    brand_rev = collections.defaultdict(float)
    for (b, c), mm in bc.items():
        for ym in months:
            brand_rev[b] += mm.get(ym, {}).get("매출액", 0.0)
    brands = sorted(brand_rev, key=lambda b: (BRANDS_ORDER.index(b) if b in BRANDS_ORDER else 99, -brand_rev[b]))

    def series(brand, country, cat):
        mm = bc[(brand, country)]
        return [round(mm.get(ym, {}).get(cat, 0.0)) for ym in months]

    # bc 직렬화
    bc_out = {}
    for (b, c), mm in bc.items():
        rec = {}
        for cat in CATS:
            rec[cat] = [round(mm.get(ym, {}).get(cat, 0.0)) for ym in months]
        rec["공헌이익"] = [round(_contribution(mm.get(ym, {})) ) for ym in months]
        bc_out[f"{b}|{c}"] = rec

    # 월별 전사 합계
    total_rev = [0.0] * len(months)
    total_ci = [0.0] * len(months)
    for (b, c), mm in bc.items():
        for i, ym in enumerate(months):
            cell = mm.get(ym, {})
            total_rev[i] += cell.get("매출액", 0.0)
            total_ci[i] += _contribution(cell)
    total = {
        "매출": [round(x) for x in total_rev],
        "공헌이익": [round(x) for x in total_ci],
        "공헌이익률": [round(total_ci[i] / total_rev[i], 4) if total_rev[i] else 0.0 for i in range(len(months))],
    }

    # 브랜드별 누적 (매출, 공헌이익, 공헌이익률)
    brand_summary = {}
    for b in brands:
        rev = ci = 0.0
        for c in [k[1] for k in bc if k[0] == b]:
            for ym in months:
                cell = bc[(b, c)].get(ym, {})
                rev += cell.get("매출액", 0.0)
                ci += _contribution(cell)
        brand_summary[b] = {"매출": round(rev), "공헌이익": round(ci),
                            "공헌이익률": round(ci / rev, 4) if rev else 0.0}

    # 지역 비중 (브랜드별 누적 매출)
    region = {}
    for b in brands:
        reg = {"국내": 0.0, "해외": 0.0, "해외B2B": 0.0}
        for c in [k[1] for k in bc if k[0] == b]:
            r = region_of(c)
            for ym in months:
                reg[r] += bc[(b, c)].get(ym, {}).get("매출액", 0.0)
        region[b] = {k: round(v) for k, v in reg.items()}

    # 채널(브랜드×국가×거래처)별 — 브랜드 상세용 (국가 순 정렬 + 전표 상세)
    KNOWN_COUNTRIES = ["한국", "해외B2B", "일본", "싱가포르", "말레이시아", "대만", "필리핀",
                       "베트남", "미국", "홍콩", "인도네시아", "중국", "태국"]

    def split_channel_col(col):
        rest = col[len(col.split("_", 1)[0]) + 1:]
        for cand in KNOWN_COUNTRIES:
            if rest.startswith(cand + "_") or rest == cand:
                return cand, (rest[len(cand) + 1:] if len(rest) > len(cand) else "기타")
        return rest.split("_")[0], (rest.split("_", 1)[1] if "_" in rest else "기타")

    # valid_bcv = 리포트 s2v 의 거래처(채널) 컬럼 (매출>0) — 전표 거래처 크로스워크 기준
    valid_bcv = set()
    valid_bcv_by_bc = collections.defaultdict(list)
    for col in s2v:
        if "_" not in col or col == "공통" or col.endswith("_공통") or col.startswith("기타_") or col.endswith("__SUM"):
            continue
        brand = col.split("_", 1)[0]
        if brand not in BRANDS_ORDER:
            continue
        country, vendor = split_channel_col(col)
        if vendor == "기타":
            continue
        # 당해연도(2026) 매출>0 채널만 — 전년도 전용 거래처(예: 2025 '쿠팡')가 섞여 크로스워크가
        #  복수매칭→None 되는 문제 방지
        yr = months[-1][:4]
        if sum(v for ym, v in s2v[col].get("매출액", {}).items() if ym.startswith(yr)) <= 0:
            continue
        valid_bcv.add((brand, country, vendor))
        valid_bcv_by_bc[(brand, country)].append(vendor)

    # 전표 그룹 — 원장 거래처를 리포트 채널 컬럼으로 크로스워크(쿠팡→쿠팡(주)_쿠팡 로켓배송)해 매핑
    try:
        from calculate_contribution import _xwalk_vendor
    except Exception:
        _xwalk_vendor = lambda *a, **k: None
    gb = collections.defaultdict(list)          # (브랜드,국가,리포트거래처,계정) → 전표
    gb_bcetc = collections.defaultdict(list)    # (브랜드,한국/해외,계정) → 전표 (BC-기타)
    if filtered:
        for r in filtered:
            cat = r.get("계정대분류")
            if cat not in CATS:
                continue
            amt = float(r.get("금액(원)") or 0)
            if amt == 0:
                continue
            b0, c0, v0 = r.get("브랜드"), r.get("국가"), r.get("거래처") or "미지정"
            rec = (amt, r.get("년월"), str(r.get("적요") or "")[:45])
            if r.get("is_etc"):
                continue
            if (b0, c0, v0) in valid_bcv:
                gb[(b0, c0, v0, cat)].append(rec)
            else:
                xv = _xwalk_vendor(b0, c0, v0, valid_bcv_by_bc)
                if xv:
                    gb[(b0, c0, xv, cat)].append(rec)
                elif cat != "매출액":
                    gb_bcetc[(b0, "한국" if c0 == "한국" else "해외", cat)].append(rec)

    def compute_channels(cm):
        """선택월(cm) 기준 채널 목록 + 채널 상세(7항목×6지표 + 현/전/전전월 전표). BC-기타 전표 포함."""
        prev6 = _prev_n(cm, 6)
        p2list = _prev_n(cm, 2)
        p1m = p2list[0] if len(p2list) > 0 else ""   # 전월 (-1M)
        p2m = p2list[1] if len(p2list) > 1 else ""   # 전전월 (-2M)
        months4 = [cm, p1m, p2m]                     # 현월 + 직전 2개월

        def _mv(src, ym):
            """월(ym) 70% 누적 전표 → [[적요, 금액]] (이상치 전표 포맷과 동일)."""
            vs = sorted([x for x in src if x[1] == ym], key=lambda z: -abs(z[0]))
            tot = sum(abs(a) for a, _, _ in vs); thr = tot * 0.70
            cum = 0.0; out = []
            for a, _ym, memo in vs:
                cum += abs(a); out.append([memo, round(a)])
                if cum >= thr or len(out) >= 8:
                    break
            return out

        chan_rows = []
        for col, rd in s2v.items():
            if "_" not in col:
                continue
            brand = col.split("_", 1)[0]
            if brand not in brands:
                continue
            country, vendor = split_channel_col(col)
            rev = rd.get("매출액", {}).get(cm, 0.0)
            if rev <= 0:
                continue
            cost = sum(rd.get(cat, {}).get(cm, 0.0) for cat in COST_CATS)
            chan_rows.append((brand, col, country, vendor, rev, rev - cost))
        chs, cdet = {}, {}
        for b in brands:
            all_b = [x for x in chan_rows if x[0] == b]
            # --- 그래프용: 매출 5천만+ (부족 시 상위8) + 전략채널(자사몰) ---
            passed = [x for x in all_b if x[4] > CHANNEL_MIN_REV]
            rows_b = passed if len(passed) >= 5 else sorted(all_b, key=lambda x: -x[4])[:8]
            have = {x[1] for x in rows_b}
            for x in all_b:
                if x[3] in STRATEGIC_CHANNELS and x[1] not in have:
                    rows_b.append(x); have.add(x[1])
            ctotal = collections.defaultdict(float)
            for (_, _, c, _, rv, _) in rows_b:
                ctotal[c] += rv
            rows_b = sorted(rows_b, key=lambda x: ((0 if x[2] == "한국" else 1), -ctotal[x[2]], _chan_prio(x[3]), -x[4]))
            chs[b] = [{"국가": c, "채널": v, "매출": round(rv), "공헌이익": round(ci),
                       "률": round(ci / rv, 4) if rv else 0.0}
                      for (_, _, c, v, rv, ci) in rows_b]
            # --- 상세/드롭다운용: 매출 1천만+ 또는 자사몰 + 그래프 표시채널(클릭 정합) ---
            graph_cols = {r[1] for r in rows_b}
            detail_rows = [x for x in all_b if x[4] > 10_000_000 or x[3] in STRATEGIC_CHANNELS or x[1] in graph_cols]
            detail_rows = sorted(detail_rows, key=lambda x: ((0 if x[2] == "한국" else 1), -x[4]))
            for (brand, col, country, vendor, rev, ci) in detail_rows:
                rd = s2v[col]
                asales = sum(rd.get("매출액", {}).get(pm, 0.0) for pm in prev6) / 6.0
                cats = []
                for cat in CATS:
                    cur_amt = rd.get(cat, {}).get(cm, 0.0)
                    avg_amt = sum(rd.get(cat, {}).get(pm, 0.0) for pm in prev6) / 6.0
                    src = gb_bcetc.get((brand, country, cat), []) if vendor == "기타" \
                        else gb.get((brand, country, vendor, cat), [])
                    cr = (cur_amt / rev) if abs(rev) > 0.001 else 0.0
                    ar = (avg_amt / asales) if abs(asales) > 0.001 else 0.0
                    amts, rats = [], []
                    for ym in months4:
                        a = rd.get(cat, {}).get(ym, 0.0)
                        rv = rd.get("매출액", {}).get(ym, 0.0)
                        amts.append(round(a))
                        rats.append(round(a / rv, 4) if abs(rv) > 0.001 else 0.0)
                    cats.append({"cat": cat, "현금액": round(cur_amt), "현비중": round(cr, 4),
                                 "M6금액": round(avg_amt), "M6비중": round(ar, 4),
                                 "amts": amts, "rats": rats,
                                 "v_cur": _mv(src, cm), "v_p1": _mv(src, p1m), "v_p2": _mv(src, p2m)})
                cdet[f"{brand}|{country}|{vendor}"] = {
                    "summary": {"매출": round(rev), "공헌이익": round(ci), "률": round(ci / rev, 4) if rev else 0.0},
                    "mo": {"cur": cm, "m1": p1m, "m2": p2m, "p1": p1m, "p2": p2m},
                    "cats": cats}
        return chs, cdet

    # 광고선전비 6세목 (브랜드별 누적)
    ad6 = {}
    catmix = {}
    for b in brands:
        ad = {sub: 0.0 for sub in AD_SUB}
        cm = {cat: 0.0 for cat in COST_CATS}
        for col, rd in s1v.items():
            if not col.startswith(b + "_"):
                continue
            for sub in AD_SUB:
                ad[sub] += sum(rd.get(sub, {}).values())
            for cat in COST_CATS:
                cm[cat] += sum(rd.get(cat, {}).values())
        ad6[b] = {k.replace("광고선전비_", ""): round(v) for k, v in ad.items()}
        catmix[b] = {k: round(v) for k, v in cm.items()}

    # 수익성 히트맵 — 2026 월별만, 국내/해외 두 단락, 당월 매출 순. 색=률·진하기=매출(JS 계산)
    months_2026h = [m for m in months if m.startswith("2026-")]
    cm_h = months_2026h[-1] if months_2026h else cur_m

    def heat_section(keys):
        out = []
        for (b, c) in keys:
            cells = []
            for ym in months_2026h:
                cell = bc[(b, c)].get(ym, {})
                rev = cell.get("매출액", 0.0)
                rate = (_contribution(cell) / rev) if rev else None
                if rate is not None and abs(rate) > 3.0:
                    rate = None  # 극단값 제외
                cells.append({"rate": round(rate, 4) if rate is not None else None, "rev": round(rev)})
            out.append({"label": f"{b}·{c}", "cells": cells})
        return out

    dom = [k for k in bc if k[1] in ("한국", "한국자사몰") and bc[k].get(cm_h, {}).get("매출액", 0.0) > 0]
    osd = [k for k in bc if k[1] not in ("한국", "한국자사몰") and bc[k].get(cm_h, {}).get("매출액", 0.0) > 0]
    dom.sort(key=lambda k: -bc[k].get(cm_h, {}).get("매출액", 0.0))
    osd.sort(key=lambda k: -bc[k].get(cm_h, {}).get("매출액", 0.0))
    heat = {"months": months_2026h, "cur": cm_h, "sections": [
        {"name": "국내 채널", "rows": heat_section(dom)},
        {"name": "해외 채널", "rows": heat_section(osd)},
    ]}

    # 목표 대비 — 목표대비_달성도(당월) 표 + 항목별 최근3개월 (브랜드/지역/국가 계층)
    target_rows = []
    try:
        from target_analysis import parse_plan_targets
        targets = parse_plan_targets(INPUT_DIR / "★26년 손익계획.xlsx")
        months_2026 = [m for m in months if m.startswith("2026-")]
        last3 = months_2026[-3:]

        def entry_countries(brand, level, label):
            allc = [c for (bb, c) in bc if bb == brand]
            if level == "국가":
                return [label]
            if level == "지역":
                if label == "국내":
                    return [c for c in allc if c in ("한국", "한국자사몰")]
                return [c for c in allc if c not in ("한국", "한국자사몰")]
            return allc  # 브랜드

        def actual(brand, countries, ym):
            rev = ci = 0.0
            for c in countries:
                cell = bc.get((brand, c), {}).get(ym, {})
                rev += cell.get("매출액", 0.0)
                ci += _contribution(cell)
            return rev, ci

        def plan_vals(t, m_num):
            p = t["월별"].get(m_num, {})
            prev, pci, prate = p.get("매출_계획"), p.get("공헌이익_계획"), p.get("공헌이익률_계획")
            if prate is None and prev and pci is not None:
                prate = pci / prev
            return (round(prev * 1e6) if prev is not None else None,
                    round(pci * 1e6) if pci is not None else None,
                    round(prate, 4) if prate is not None else None)

        for t in targets:
            lvl, brand, label = t.get("level"), t["브랜드"], t["label"]
            if brand in EXCLUDED_BRANDS or brand not in brands or lvl not in ("브랜드", "지역", "국가"):
                continue
            countries = entry_countries(brand, lvl, label)
            pr, pc, prt = plan_vals(t, int(cur_m.split("-")[1]))
            arev, aci = actual(brand, countries, cur_m)
            cur_obj = {"매출목표": pr, "매출달성": round(arev), "공헌목표": pc, "공헌달성": round(aci),
                       "률목표": prt, "률달성": round(aci / arev, 4) if arev else None}
            m3 = {"months": last3, "매출목표": [], "매출달성": [], "공헌목표": [], "공헌달성": [], "률목표": [], "률달성": []}
            for ym in last3:
                p1, p2, p3 = plan_vals(t, int(ym.split("-")[1]))
                ar, ac = actual(brand, countries, ym)
                m3["매출목표"].append(p1); m3["매출달성"].append(round(ar))
                m3["공헌목표"].append(p2); m3["공헌달성"].append(round(ac))
                m3["률목표"].append(p3); m3["률달성"].append(round(ac / ar, 4) if ar else None)
            target_rows.append({"id": f"{brand}|{lvl}|{label}", "브랜드": brand, "level": lvl,
                                "label": label, "indent": {"브랜드": 0, "지역": 1, "국가": 2}[lvl],
                                "cur": cur_obj, "m3": m3})
    except Exception as e:
        import traceback
        log(f"   [경고] 목표대비 생성 실패: {e}\n{traceback.format_exc()}")

    # ----- 2025 온기 + 2026 월별 추이 -----
    months_2025 = [m for m in months if m.startswith("2025-")]
    months_2026 = [m for m in months if m.startswith("2026-")]

    def sum_over(ym_list):
        r = ci = 0.0
        for (b, c), mm in bc.items():
            for ym in ym_list:
                cell = mm.get(ym, {})
                r += cell.get("매출액", 0.0)
                ci += _contribution(cell)
        return r, ci

    rev25, ci25 = sum_over(months_2025)
    n25 = len(months_2025) or 1
    tx = (["2025 월평균"] if months_2025 else [])
    trev = ([round(rev25 / n25)] if months_2025 else [])  # 연매출 / 12개월
    trate = ([round(ci25 / rev25, 4) if rev25 else 0.0] if months_2025 else [])
    for ym in months_2026:
        r, ci = sum_over([ym])
        tx.append(ym)
        trev.append(round(r))
        trate.append(round(ci / r, 4) if r else 0.0)
    trend2 = {"x": tx, "매출": trev, "공헌이익률": trate}

    # ----- 누적 차트(선택월 누적: 2026 연초~선택월) — 브랜드별 공헌이익 / 국가별 -----
    def cumul_for(cm):
        upto = [m for m in months_2026 if m <= cm]
        bci = {"brands": [], "공헌이익": [], "률": []}
        for b in brands:
            rev = ci = 0.0
            for c in [k[1] for k in bc if k[0] == b]:
                for ym in upto:
                    cell = bc[(b, c)].get(ym, {})
                    rev += cell.get("매출액", 0.0); ci += _contribution(cell)
            bci["brands"].append(b); bci["공헌이익"].append(round(ci))
            bci["률"].append(round(ci / rev, 4) if rev else 0.0)
        ctry = collections.defaultdict(lambda: {"매출": 0.0, "공헌이익": 0.0})
        for (b, c), mm in bc.items():
            cc = "한국" if c in ("한국", "한국자사몰") else c
            for ym in upto:
                cell = mm.get(ym, {})
                ctry[cc]["매출"] += cell.get("매출액", 0.0); ctry[cc]["공헌이익"] += _contribution(cell)
        country = sorted([{"국가": k, "매출": round(v["매출"]), "공헌이익": round(v["공헌이익"]),
                           "률": round(v["공헌이익"] / v["매출"], 4) if v["매출"] else 0.0}
                          for k, v in ctry.items() if abs(v["매출"]) > 0], key=lambda x: -x["매출"])
        return {"brand_ci": bci, "country": country}

    # ----- 비용 구조 탭 데이터 (브랜드 드롭다운: 전사 + 각 브랜드) -----
    BRAND_SETS = {"전사": list(brands)}
    for b in brands:
        BRAND_SETS[b] = [b]

    # 1) 월별 매출·손익: 2025 월평균 + 2026 월별. x당 매출막대 + 비용(6종) 스택막대
    buckets = [("2025 월평균", months_2025, True)] + [(ym, [ym], False) for ym in months_2026]
    monthly_pl = {}
    for bkey, bset in BRAND_SETS.items():
        xlab, rev = [], []
        cats = {cat: [] for cat in COST_CATS}
        for label, mlist, isavg in buckets:
            div = len(mlist) if (isavg and mlist) else 1
            r = 0.0
            cc = {cat: 0.0 for cat in COST_CATS}
            for bb in bset:
                for c in [k[1] for k in bc if k[0] == bb]:
                    for ym in mlist:
                        cell = bc[(bb, c)].get(ym, {})
                        r += cell.get("매출액", 0.0)
                        for cat in COST_CATS:
                            cc[cat] += cell.get(cat, 0.0)
            xlab.append(label)
            rev.append(round(r / div))
            for cat in COST_CATS:
                cats[cat].append(round(cc[cat] / div))
        monthly_pl[bkey] = {"x": xlab, "매출": rev, "cats": cats}

    # 2) 광고선전비 6세목 월별 추이 (브랜드별 + 전사)
    ad_sub_by_brand = {}
    for bkey, bset in BRAND_SETS.items():
        dd = {sub: [0.0] * len(months) for sub in AD_SUB}
        for col, rd in s1v.items():
            if col == "공통" or col.endswith("_공통") or col.startswith("기타_") or col.endswith("__SUM"):
                continue
            brand = col.split("_", 1)[0]
            if brand not in bset:
                continue
            for sub in AD_SUB:
                sd = rd.get(sub, {})
                for i, ym in enumerate(months):
                    dd[sub][i] += sd.get(ym, 0.0)
        ad_sub_by_brand[bkey] = {k.replace("광고선전비_", ""): [round(v) for v in arr] for k, arr in dd.items()}

    # 3) 월별 ROAS = 매출액 / 광고선전비 총액 (전사 + 브랜드별, 드롭다운 대응) + 월별 매출(ROAS 분모, 세목클릭 상세용)
    roas_by_brand = {}
    rev_brand_month = {}
    for bkey, bset in BRAND_SETS.items():
        arr, revarr = [], []
        for ym in months:
            rev = ad = 0.0
            for bb in bset:
                for c in [k[1] for k in bc if k[0] == bb]:
                    cell = bc[(bb, c)].get(ym, {})
                    rev += cell.get("매출액", 0.0)
                    ad += cell.get("광고선전비", 0.0)
            arr.append(round(rev / ad, 2) if ad > 0 else None)
            revarr.append(round(rev))
        roas_by_brand[bkey] = arr
        rev_brand_month[bkey] = revarr

    # 4) 광고선전비 세목별 월별 전표 (세목 추이 클릭 → 해당월 세목 항목 + 주요 전표)
    months_2026c = [m for m in months if m.startswith("2026-")]
    ad_vouchers = {}
    for bkey, bset in BRAND_SETS.items():
        bymo = {}
        for ym in months_2026c:
            bysub = collections.defaultdict(list)
            for r in (filtered or []):
                if r.get("계정대분류") != "광고선전비" or r.get("년월") != ym or r.get("브랜드") not in bset:
                    continue
                amt = float(r.get("금액(원)") or 0)
                if amt == 0:
                    continue
                bysub[r.get("광고세목") or "기타"].append((amt, str(r.get("적요") or "")[:45]))
            out = {}
            for sub, vs in bysub.items():
                vs.sort(key=lambda z: -abs(z[0]))
                tot = sum(abs(a) for a, _ in vs); thr = tot * 0.7; cum = 0.0; picked = []
                for a, memo in vs:
                    cum += abs(a); picked.append([memo, round(a)])
                    if cum >= thr or len(picked) >= 10:
                        break
                out[sub] = {"금액": round(sum(a for a, _ in vs)), "vouchers": picked}
            bymo[ym] = out
        ad_vouchers[bkey] = bymo

    # ----- 브랜드별 워터폴(선택월) + 항목 6지표(선택월 vs 직전6개월) — 함수화(월 드롭다운) -----
    def brand_views_for(cm):
        prev6 = _prev_n(cm, 6)
        wf, items_map = {}, {}
        for b in brands:
            rev = 0.0
            cmix = {cat: 0.0 for cat in COST_CATS}
            bm = collections.defaultdict(lambda: collections.defaultdict(float))
            for (bb, c), mm in bc.items():
                if bb != b:
                    continue
                cell = mm.get(cm, {})
                rev += cell.get("매출액", 0.0)
                for cat in COST_CATS:
                    cmix[cat] += cell.get(cat, 0.0)
                for ym, cl in mm.items():
                    for cat in CATS:
                        bm[cat][ym] += cl.get(cat, 0.0)
            ci = rev - sum(cmix.values())
            wf[b] = {"매출": round(rev), "공헌이익": round(ci), "cats": {k: round(v) for k, v in cmix.items()}}
            cur_sales = bm["매출액"].get(cm, 0.0)
            avg_sales = sum(bm["매출액"].get(pm, 0.0) for pm in prev6) / 6.0
            items = []
            for cat in CATS:
                cur_amt = bm[cat].get(cm, 0.0)
                avg_amt = sum(bm[cat].get(pm, 0.0) for pm in prev6) / 6.0
                cr = (cur_amt / cur_sales) if abs(cur_sales) > 0.001 else 0.0
                ar = (avg_amt / avg_sales) if abs(avg_sales) > 0.001 else 0.0
                items.append({"cat": cat, "현금액": round(cur_amt), "현비중": round(cr, 4),
                              "M6금액": round(avg_amt), "M6비중": round(ar, 4),
                              "절대차이": round(cur_amt - avg_amt), "비중차이": round((cr - ar) * 100, 2)})
            items_map[b] = {"cur": cm, "prev6": prev6, "items": items}
        return wf, items_map

    # ----- 월 드롭다운: 2026 각 월별로 이상치/상세/브랜드/누적 사전계산 (선택월 기준 표시용) -----
    sel_months = [m for m in months if m.startswith("2026-")]
    anom_by_month, bc_detail_by_month, brand_month, cumul_by_month = {}, {}, {}, {}
    for ym in sel_months:
        anoms, detail = build_anomalies(s1v, s2v, filtered, months, cur=ym, log=log)
        anom_by_month[ym] = anoms
        bc_detail_by_month[ym] = detail
        wf, items_map = brand_views_for(ym)
        chs, cdet = compute_channels(ym)
        brand_month[ym] = {"wf": wf, "items": items_map, "channels": chs, "channel_detail": cdet}
        cumul_by_month[ym] = cumul_for(ym)

    # ----- 월간 손익분석 (서술 탭) -----
    analysis = None
    try:
        from month_analysis import compute_month_analysis
        _cur = sel_months[-1] if sel_months else months[-1]
        # 채널(브랜드×국가×거래처) 월별 P&L — 비중변화 귀인용 (BC-기타 포함, 글로벌기타/공통/SUM 제외)
        seg_monthly = {}
        for col, rd in s2v.items():
            if "_" not in col or col == "공통" or col.endswith("_공통") or col.startswith("기타_") or col.endswith("__SUM"):
                continue
            sb = col.split("_", 1)[0]
            if sb not in brands:
                continue
            sc, sv = split_channel_col(col)
            d = seg_monthly.setdefault((sb, sc, sv), {})
            for cat in CATS:
                for ym, v in rd.get(cat, {}).items():
                    dd = d.setdefault(ym, {})
                    dd[cat] = dd.get(cat, 0.0) + v
        analysis = compute_month_analysis(
            bc, brand_month.get(_cur, {}).get("channels", {}),
            anom_by_month.get(_cur, []), target_rows, months, _cur, seg_monthly=seg_monthly)
    except Exception as e:
        import traceback
        log(f"   [경고] 월간 손익분석 생성 실패: {e}\n{traceback.format_exc()}")

    return {
        "months": months,
        "sel_months": sel_months,
        "brands": brands,
        "current_month": sel_months[-1] if sel_months else months[-1],
        "analysis": analysis,
        "bc": bc_out,
        "total": total,
        "trend2": trend2,
        "brand_summary": brand_summary,
        "region": region,
        "ad6": ad6,
        "catmix": catmix,
        "heat": heat,
        "monthly_pl": monthly_pl,
        "ad_sub_by_brand": ad_sub_by_brand,
        "roas_by_brand": roas_by_brand,
        "rev_brand_month": rev_brand_month,
        "ad_vouchers": ad_vouchers,
        "target_rows": target_rows,
        "anom_by_month": anom_by_month,
        "bc_detail_by_month": bc_detail_by_month,
        "brand_month": brand_month,
        "cumul_by_month": cumul_by_month,
    }


def build_anomalies(s1v, s2v, filtered, months, cur=None, log=print):
    """이상치 top10 + (브랜드,국가) 상세 — target_analysis.add_anomaly_sheet 와 동일 산식.
    detail 은 모든 (브랜드,국가) 키에 대해 생성(이상치 클릭 + 목표대비 국가행 공용)."""
    anomalies, detail = [], {}
    try:
        from target_analysis import (parse_plan_targets, _build_bc_monthly_from_sheets,
                                      _prev_months, _compute_contribution_rate, _build_voucher_details)
    except Exception as e:
        log(f"   [경고] 이상치 헬퍼 로드 실패: {e}")
        return anomalies, detail
    try:
        targets = parse_plan_targets(INPUT_DIR / "★26년 손익계획.xlsx")
        bcm = _build_bc_monthly_from_sheets(s1v, s2v)
        cur = cur or months[-1]
        m_num = int(cur.split("-")[1])
        scores = []
        for tgt in targets:
            if tgt.get("level") != "국가":
                continue
            brand, country = tgt["브랜드"], tgt["label"]
            if brand in EXCLUDED_BRANDS:
                continue
            p = tgt["월별"].get(m_num, {})
            if p.get("매출_계획") and p.get("공헌이익_계획"):
                rate_plan = p["공헌이익_계획"] / p["매출_계획"]
            elif p.get("공헌이익률_계획"):
                rate_plan = p["공헌이익률_계획"]
            else:
                continue
            cur_data = bcm.get((brand, country), {}).get(cur, {})
            sales = cur_data.get("매출액", 0) / 1_000_000
            if abs(sales) < 1:
                continue
            rate_a = _compute_contribution_rate(cur_data)
            gap = (rate_a - rate_plan) * 100
            scores.append((brand, country, sales, rate_a, rate_plan, gap, abs(sales) * abs(gap)))
        scores.sort(key=lambda x: -x[6])
        top = scores[:10]
        for rank, (brand, country, sales, ra, rp, gap, score) in enumerate(top, 1):
            anomalies.append({"순위": rank, "브랜드": brand, "국가": country, "매출백만": round(sales, 2),
                              "률": round(ra, 4), "계획률": round(rp, 4), "편차": round(gap, 2), "점수": round(score, 1)})
        # 상세
        prev6 = _prev_months(cur, 6)
        p1 = _prev_months(cur, 1)[0]
        p2 = _prev_months(cur, 2)[1]
        vouchers = _build_voucher_details(filtered, [cur, p1, p2]) if filtered else {}

        def vlist(brand, dcountry, cat, m):
            lbl, amt = vouchers.get((brand, dcountry, cat, m), ("", ""))
            if not lbl:
                return []
            ls, az = lbl.split("\n"), amt.split("\n")
            return [[ls[i], az[i]] for i in range(min(len(ls), len(az)))]

        # 계획률 lookup (국가 레벨)
        plan_rate = {}
        for tgt in targets:
            if tgt.get("level") != "국가" or tgt["브랜드"] in EXCLUDED_BRANDS:
                continue
            p = tgt["월별"].get(m_num, {})
            if p.get("매출_계획") and p.get("공헌이익_계획"):
                plan_rate[(tgt["브랜드"], tgt["label"])] = p["공헌이익_계획"] / p["매출_계획"]
            elif p.get("공헌이익률_계획") is not None:
                plan_rate[(tgt["브랜드"], tgt["label"])] = p["공헌이익률_계획"]
        # 상세: 모든 (브랜드,국가) 키
        for (brand, country) in bcm:
            if brand in EXCLUDED_BRANDS:
                continue
            monthly = bcm.get((brand, country), {})
            cur_sales = monthly.get(cur, {}).get("매출액", 0)
            if abs(cur_sales) < 1:
                continue
            dcountry = "한국" if country == "한국자사몰" else country
            ra = _compute_contribution_rate(monthly.get(cur, {}))
            rp = plan_rate.get((brand, country))
            prev_sales_avg = sum(monthly.get(pm, {}).get("매출액", 0) for pm in prev6) / 6.0
            cats = []
            p1_sales = monthly.get(p1, {}).get("매출액", 0)
            for cat in CATS:
                cur_amt = monthly.get(cur, {}).get(cat, 0)
                avg_amt = sum(monthly.get(pm, {}).get(cat, 0) for pm in prev6) / 6.0
                p1_amt = monthly.get(p1, {}).get(cat, 0)
                cur_ratio = (cur_amt / cur_sales) if abs(cur_sales) > 0.001 else 0
                avg_ratio = (avg_amt / prev_sales_avg) if abs(prev_sales_avg) > 0.001 else 0
                p1_ratio = (p1_amt / p1_sales) if abs(p1_sales) > 0.001 else 0
                cats.append({
                    "cat": cat, "현금액": round(cur_amt), "현비중": round(cur_ratio, 4),
                    "전월금액": round(p1_amt), "전월비중": round(p1_ratio, 4),
                    "M6금액": round(avg_amt), "M6비중": round(avg_ratio, 4),
                    "절대차이": round(cur_amt - avg_amt), "비중차이": round((cur_ratio - avg_ratio) * 100, 2),
                    "v_cur": vlist(brand, dcountry, cat, cur),
                    "v_p1": vlist(brand, dcountry, cat, p1),
                    "v_p2": vlist(brand, dcountry, cat, p2),
                })
            detail[f"{brand}|{country}"] = {
                "summary": {"매출": round(cur_sales), "률": round(ra, 4),
                            "계획률": round(rp, 4) if rp is not None else None,
                            "편차": round((ra - rp) * 100, 2) if rp is not None else None},
                "months": {"cur": cur, "p1": p1, "p2": p2}, "cats": cats}
    except Exception as e:
        import traceback
        log(f"   [경고] 이상치 상세 생성 실패: {e}\n{traceback.format_exc()}")
    return anomalies, detail


def read_anomalies():
    crs = sorted(OUTPUT_DIR.glob("contribution_report_*.xlsx"),
                 key=lambda p: p.stat().st_mtime, reverse=True)
    if not crs:
        return []
    try:
        wb = openpyxl.load_workbook(crs[0], data_only=True)
        if "이상치_탐지" not in wb.sheetnames:
            return []
        ws = wb["이상치_탐지"]
        out = []
        for r in range(5, 15):
            rank = ws.cell(r, 1).value
            if rank is None:
                continue
            out.append({
                "순위": rank, "브랜드": ws.cell(r, 2).value, "국가": ws.cell(r, 3).value,
                "매출백만": ws.cell(r, 4).value, "률": ws.cell(r, 5).value,
                "계획률": ws.cell(r, 6).value, "편차": ws.cell(r, 7).value,
                "점수": ws.cell(r, 8).value,
            })
        return out
    except Exception:
        return []


# ---------------------------------------------------------------------------
# HTML 렌더
# ---------------------------------------------------------------------------
def build_html(data: dict) -> str:
    plotly_js = get_plotlyjs()
    data_json = json.dumps(data, ensure_ascii=False)
    cm = data["current_month"]
    tmpl = _HTML_TEMPLATE
    return (tmpl
            .replace("/*__PLOTLY__*/", plotly_js)
            .replace("/*__DATA__*/", data_json)
            .replace("__CURRENT_MONTH__", cm))


def build_dashboard(log=print) -> Path:
    log("[대시보드] 데이터 재집계...")
    months, s1, s2, filtered = reconstruct_pipeline_data(log=log)
    log(f"   기간: {months[0]} ~ {months[-1]} ({len(months)}개월)")
    data = build_data(months, s1, s2, filtered, log=log)
    html = build_html(data)
    out = OUTPUT_DIR / f"dashboard_{months[-1]}.html"
    out.write_text(html, encoding="utf-8")
    log(f"[대시보드] 생성 완료: {out} ({len(html)//1024:,} KB)")
    return out


def build_dashboard_from_pipeline(months, sheet1, sheet2, filtered=None, log=print) -> Path:
    """main.py 가 이미 집계한 sheet1/sheet2 를 재사용 (재집계 생략)."""
    data = build_data(months, sheet1, sheet2, filtered, log=log)
    html = build_html(data)
    out = OUTPUT_DIR / f"dashboard_{months[-1]}.html"
    out.write_text(html, encoding="utf-8")
    log(f"[대시보드] 생성 완료: {out} ({len(html)//1024:,} KB)")
    return out


_HTML_TEMPLATE = r"""<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="utf-8"/>
<meta name="viewport" content="width=device-width, initial-scale=1"/>
<title>공헌이익 대시보드 · __CURRENT_MONTH__</title>
<script>/*__PLOTLY__*/</script>
<style>
  :root{
    --bg:#0f172a; --panel:#ffffff; --ink:#0f172a; --muted:#64748b; --line:#e2e8f0;
    --accent:#2563eb; --good:#16a34a; --bad:#dc2626; --warn:#d97706;
  }
  *{box-sizing:border-box}
  body{margin:0;font-family:'Malgun Gothic','맑은 고딕',system-ui,sans-serif;background:#f1f5f9;color:var(--ink)}
  header{background:linear-gradient(120deg,#0f172a,#1e3a8a);color:#fff;padding:18px 28px}
  header h1{margin:0;font-size:20px;font-weight:700}
  header .sub{font-size:12px;opacity:.8;margin-top:4px}
  nav{display:flex;gap:4px;background:#0f172a;padding:0 20px;position:sticky;top:0;z-index:10}
  nav button{background:none;border:none;color:#94a3b8;padding:13px 18px;font-size:14px;cursor:pointer;border-bottom:3px solid transparent;font-family:inherit}
  nav button.active{color:#fff;border-bottom-color:#60a5fa;font-weight:600}
  nav button:hover{color:#e2e8f0}
  .wrap{max-width:1280px;margin:0 auto;padding:22px}
  .tab{display:none}.tab.active{display:block}
  .kpis{display:grid;grid-template-columns:repeat(4,1fr);gap:14px;margin-bottom:18px}
  .kpi{background:var(--panel);border:1px solid var(--line);border-radius:12px;padding:16px 18px;box-shadow:0 1px 3px rgba(0,0,0,.04)}
  .kpi .label{font-size:12px;color:var(--muted)}
  .kpi .value{font-size:26px;font-weight:700;margin-top:6px}
  .kpi .delta{font-size:12px;margin-top:4px}
  .up{color:var(--good)}.down{color:var(--bad)}
  .grid2{display:grid;grid-template-columns:1fr 1fr;gap:16px}
  .grid3{display:grid;grid-template-columns:2fr 1fr;gap:16px}
  .card{background:var(--panel);border:1px solid var(--line);border-radius:12px;padding:14px 16px;margin-bottom:16px;box-shadow:0 1px 3px rgba(0,0,0,.04)}
  .card h3{margin:2px 0 10px;font-size:15px;font-weight:700}
  .ctrl{display:flex;align-items:center;gap:10px;margin-bottom:14px}
  .ctrl select{padding:8px 12px;border:1px solid var(--line);border-radius:8px;font-size:14px;font-family:inherit}
  .plot{width:100%;height:340px}
  .plot.tall{height:430px}
  table{width:100%;border-collapse:collapse;font-size:13px}
  th,td{padding:7px 10px;border-bottom:1px solid var(--line);text-align:right}
  th:first-child,td:first-child{text-align:left}
  th{color:var(--muted);font-weight:600;background:#f8fafc}
  .foot{color:var(--muted);font-size:11px;text-align:center;padding:20px}
  .hint{font-size:11px;font-weight:400;color:var(--muted);margin-left:8px}
  /* 이상치 상세 패널 */
  #anomDetail{margin-top:6px}
  .adt-head{display:flex;flex-wrap:wrap;gap:18px;align-items:baseline;background:#f8fafc;border:1px solid var(--line);border-radius:10px;padding:12px 16px;margin-bottom:10px}
  .adt-head .t{font-size:16px;font-weight:700}
  .adt-head .m{font-size:13px;color:var(--muted)}
  .adt-head .m b{color:var(--ink)}
  .adt-table{width:100%;border-collapse:collapse;font-size:13px}
  .adt-table th,.adt-table td{padding:6px 9px;border-bottom:1px solid var(--line);text-align:right}
  .adt-table th:first-child,.adt-table td:first-child{text-align:left}
  .adt-table th{background:#f1f5f9;color:var(--muted);font-weight:600}
  .adt-row{cursor:pointer}
  .adt-row:hover{background:#eff6ff}
  .adt-row.drv{background:#fff7ed}
  /* 목표대비 표: 고정 레이아웃 + 균등 너비로 모든 열 표시 */
  #targetTable table{table-layout:fixed}
  #targetTable th,#targetTable td{padding:5px 4px;font-size:11.5px;word-break:keep-all}
  .adt-row .tog{color:var(--accent);font-size:11px;margin-right:4px}
  .adt-detail td{background:#fbfcfe;padding:0}
  .vbox{display:grid;grid-template-columns:1fr 1fr 1fr;gap:0}
  .vcol{padding:8px 12px;border-right:1px solid var(--line)}
  .vcol:last-child{border-right:none}
  .vcol .vh{font-size:11px;color:var(--muted);font-weight:700;margin-bottom:5px}
  .vrow{display:flex;justify-content:space-between;gap:10px;font-size:12px;padding:2px 0;border-bottom:1px dashed #eef2f7}
  .vrow .vn{color:#334155;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
  .vrow .va{color:#0f172a;font-variant-numeric:tabular-nums;white-space:nowrap}
  .pos{color:var(--bad)}.neg{color:var(--good)}
  .placeholder{color:var(--muted);font-size:13px;padding:14px;text-align:center}
  /* 펼침 시 페이지 전체가 밀리지 않도록 고정 높이 스크롤 박스 */
  .detailbox{max-height:430px;overflow-y:auto;overflow-x:hidden;margin-top:8px;border:1px solid var(--line);border-radius:8px}
  .detailbox .adt-head{margin:0;border-radius:0;position:sticky;top:0;z-index:2}
  .brandItems-tip{font-size:11px;color:var(--muted);padding:6px 10px}
  /* 스크롤 시 표 헤더 고정 (목표대비·항목지표 등) */
  .detailbox thead th{position:sticky;top:0;z-index:3;background:#f1f5f9}
  /* 수익성 히트맵 그리드 — 셀 전체 색상 */
  .heatwrap{font-size:12px}
  .heatsec{font-weight:700;color:#334155;margin:14px 0 5px;font-size:13px}
  .heattbl{border-collapse:collapse;width:100%;table-layout:fixed}
  .heattbl th{font-size:11px;color:var(--muted);font-weight:600;padding:3px 4px;text-align:center}
  .heattbl thead th:first-child{width:180px}
  .heattbl td{padding:0;text-align:center;border:1px solid #ffffff;height:48px;line-height:1.15}
  .heattbl td.rowlab{text-align:left;white-space:nowrap;color:#334155;font-weight:600;padding:0 12px 0 2px;font-size:12px;border:none;width:180px;background:#fff}
  .heattbl td .r{font-weight:700;font-size:13px;display:block}
  .heattbl td .v{font-size:9px;opacity:.85;display:block}
</style>
</head>
<body>
<header>
  <h1>월별 공헌이익 경영 대시보드</h1>
  <div class="sub">기준월 __CURRENT_MONTH__ · 단위 KRW · 공헌이익 = 매출 − 원가 − 판매수수료 − 광고선전비 − 판매촉진비 − 운반비 − 지급임차료</div>
</header>
<nav id="nav"></nav>
<div class="wrap">
  <section id="tab-overview" class="tab active">
    <div class="ctrl"><label>기준월</label><select id="ovMonthSel"></select><span class="hint">KPI·이상치·누적차트는 선택월 기준 (추이는 전체 고정)</span></div>
    <div class="kpis" id="kpis"></div>
    <div class="grid2">
      <div class="card"><h3>매출 · 공헌이익률 추이 <span class="hint">2025 월평균(연매출/12) → 2026 월별 · 전체 고정</span></h3><div id="p_trend" class="plot tall"></div></div>
      <div class="card"><h3>브랜드별 공헌이익 <span class="hint">2026 선택월 누적</span></h3><div id="p_brandci" class="plot tall"></div></div>
    </div>
    <div class="card"><h3>국가별 매출 · 공헌이익 <span class="hint">2026 선택월 누적 · 국내 포함 · 해외B2B 별도</span></h3><div id="p_country" class="plot tall"></div></div>
    <div class="card">
      <h3>이상치 상위 10 <span class="hint">선택월 · 막대 클릭 또는 드롭다운 선택 → 아래 상세</span></h3>
      <div id="p_anom" class="plot tall"></div>
      <div class="ctrl" style="margin-top:6px"><label>상세 (브랜드·국가)</label><select id="anomSel"></select><span class="hint">매출 1천만↑ 국가 + 자사몰 · 항목 클릭 → 표 아래 전표</span></div>
      <div id="anomHead"></div>
      <div id="anomTable" class="detailbox"></div>
      <div id="anomVouch"></div>
    </div>
  </section>

  <section id="tab-brand" class="tab">
    <div class="ctrl"><label>브랜드</label><select id="brandSel"></select>
      <label style="margin-left:12px">기준월</label><select id="brMonthSel"></select></div>
    <div class="grid2">
      <div class="card"><h3>공헌이익 분해 <span class="hint">워터폴(선택월) · 항목 클릭 → 우측 지표</span></h3><div id="p_waterfall" class="plot tall"></div></div>
      <div class="card"><h3>항목별 지표 <span class="hint">현월 vs 6개월 평균</span></h3><div id="brandItems" class="detailbox"></div></div>
    </div>
    <div class="card">
      <h3>채널별 공헌이익 · 공헌이익률 <span class="hint">선택월 · 매출 5천만원 초과 · 국가 순(한국 우선)</span></h3>
      <div id="p_chan" class="plot tall"></div>
      <div class="ctrl" style="margin-top:6px"><label>채널 상세</label><select id="chanSel"></select><span class="hint">매출 1천만↑ 채널 + 자사몰 · 항목 클릭 → 표 아래 전표</span></div>
      <div id="chanHead"></div>
      <div id="chanDetail" class="detailbox"></div>
      <div id="chanVouch"></div>
    </div>
  </section>

  <section id="tab-cost" class="tab">
    <div class="ctrl"><label>브랜드</label><select id="costBrandSel"></select></div>
    <div class="card"><h3>월별 매출 · 손익 <span class="hint">2025 월평균 → 2026 월별 · x당 [매출 막대 | 비용 6종 스택 막대]</span></h3><div id="p_pl" class="plot tall"></div></div>
    <div class="card"><h3>광고선전비 세목별 추이 <span class="hint">월별 · 6세목(PPL/매체/인플루언서/컨텐츠/플랫폼/기타) · 그래프 클릭 → 해당월 구성</span></h3><div id="p_adtrend" class="plot tall"></div></div>
    <div class="card" id="adMonthCard"><h3>광고선전비 구성 · ROAS
        <span class="hint">월 선택(또는 위 그래프 점 클릭) → 해당월 세목별 금액 + 세목 클릭 시 주요 전표</span></h3>
      <div class="ctrl"><label>광고 구성 월</label><select id="adMonthSel"></select><span class="hint" id="adMonthTitle"></span></div>
      <div id="p_adMonth" class="plot"></div>
      <div id="adMonthTable" class="detailbox"></div>
      <div id="adMonthVouch"></div></div>
  </section>

  <section id="tab-target" class="tab">
    <div class="card"><h3>목표 대비 달성 — 당월 __CURRENT_MONTH__ <span class="hint">목표대비_달성도 · 행 클릭 → 최근 3개월 + (국가행) 공헌이익 구성</span></h3><div id="targetTable" class="detailbox" style="max-height:360px"></div></div>
    <div class="card"><h3>최근 3개월 목표 vs 달성 <span class="hint" id="targetDetailTitle"></span></h3><div id="p_targetDetail" class="plot tall"></div></div>
    <div class="card" id="targetBcCard" style="display:none"><h3>공헌이익 구성항목 <span class="hint" id="targetBcTitle"></span></h3><div id="targetBcDetail"></div></div>
  </section>

  <section id="tab-heat" class="tab">
    <div class="card"><h3>수익성 히트맵 — 채널(브랜드·국가) × 2026 월별 <span class="hint">위=국내 / 아래=해외 · 당월 매출 순 · 색=공헌이익률(초록↑·빨강↓), 진하기=매출규모</span></h3>
      <div id="heatGrid" style="overflow-x:auto"></div>
    </div>
  </section>

  <section id="tab-analysis" class="tab">
    <div class="card"><h3>월간 손익분석 — <span id="anMonth"></span> <span class="hint">회사 공식 안분(contribution_report) 기준 · 비중 = 매출 대비 · 자동 생성 요약</span></h3>
      <div id="anKpi"></div>
      <div id="anBody"></div>
      <div id="anNote" style="margin-top:12px;font-size:12px;color:var(--muted)"></div>
    </div>
  </section>
</div>
<div class="foot">자동 생성 · 월별 공헌이익 자동화 에이전트 · plotly.js 인라인 (오프라인)</div>

<script>
const DATA = /*__DATA__*/;
const COLORS = ['#2563eb','#16a34a','#d97706','#dc2626','#7c3aed','#0891b2','#db2777','#65a30d','#ea580c','#0d9488'];

function fmtKRW(v){
  if(v===null||v===undefined) return '–';
  const a=Math.abs(v);
  if(a>=1e8) return (v/1e8).toFixed(1)+'억';
  if(a>=1e6) return (v/1e6).toFixed(0)+'백만';
  if(a>=1e4) return (v/1e4).toFixed(0)+'만';
  return Math.round(v).toLocaleString();
}
function fmtPct(v){ return v===null||v===undefined ? '–' : (v*100).toFixed(1)+'%'; }
const PLT_FONT = {family:"'Malgun Gothic',sans-serif", size:12};
const baseLayout = ()=>({margin:{l:55,r:20,t:10,b:40},font:PLT_FONT,paper_bgcolor:'rgba(0,0,0,0)',plot_bgcolor:'rgba(0,0,0,0)',hoverlabel:{font:PLT_FONT}});
const CFG = {responsive:true,displayModeBar:false};
// 공헌이익률 0% 기준선 (우측 세로축 y2)
const ZEROY2 = {type:'line',xref:'paper',x0:0,x1:1,yref:'y2',y0:0,y1:0,line:{color:'#dc2626',width:1.5,dash:'dot'}};

/* 선택월 상태 (전사요약 OVM · 브랜드상세 BRM) */
let OVM=DATA.current_month, BRM=DATA.current_month;
const MI = m => DATA.months.indexOf(m);

/* 히트맵 2D 색: 색상=공헌이익률(초록↑/빨강↓), 진하기=매출규모(log) */
function heatColor(rate,rev,rmin,rmax){
  if(rate===null||rate===undefined||rev<=0) return '#ffffff';
  const r=Math.max(-0.6,Math.min(0.6,rate))/0.6;
  const lo=Math.log(rmin+1), hi=Math.log(rmax+1);
  let s=(Math.log(rev+1)-lo)/((hi-lo)||1); s=Math.max(0,Math.min(1,s));
  const mix=(a,b,t)=>a.map((v,i)=>Math.round(v+(b[i]-v)*t));
  const c = r>=0 ? mix([255,255,255],[21,128,61], r*(0.30+0.70*s))
                 : mix([255,255,255],[239,68,68], Math.abs(r)*(0.25+0.55*s));
  return `rgb(${c[0]},${c[1]},${c[2]})`;
}

/* 공헌이익 구성항목 상세표 (전사요약 이상치 · 목표대비 국가행 공용) */
function contribRow(cats){
  // 공헌이익 행 = 매출액 − 6대 비용 (현월/6M), 비중 = 공헌이익률
  const get=n=>cats.find(c=>c.cat===n)||{};
  const rev=get('매출액'); const COSTS=['원가','판매수수료','광고선전비','판매촉진비','운반비','지급임차료'];
  let cur=rev['현금액']||0, m6=rev['M6금액']||0;
  COSTS.forEach(n=>{const c=get(n); cur-=(c['현금액']||0); m6-=(c['M6금액']||0);});
  const rc=rev['현금액']?cur/rev['현금액']:0, rm=rev['M6금액']?m6/rev['M6금액']:0;
  return {cur:cur,m6:m6,abs:cur-m6,rc:rc,rm:rm,pp:(rc-rm)*100};
}
function contribRowHTML(cats){
  const ci=contribRow(cats); const c=ci.cur>=0?'up':'down';
  return `<tr style="font-weight:700;border-top:2px solid #94a3b8;background:#eff6ff">
     <td>공헌이익</td>
     <td class="${c}">${fmtKRW(ci.cur)}</td><td class="${c}">${fmtPct(ci.rc)}</td>
     <td>${fmtKRW(ci.m6)}</td><td>${fmtPct(ci.rm)}</td>
     <td>${(ci.abs>=0?'+':'')+fmtKRW(ci.abs)}</td>
     <td class="${ci.pp>=0?'pos':'neg'}">${(ci.pp>=0?'+':'')+ci.pp.toFixed(2)}</td></tr>`;
}
// ===== 공용 상세표: 현월/현월비중/전월/전월비중/직전6M/직전6M비중 + 항목 클릭 → 표 아래 전표(당월·전월·전전월) =====
function contribFromItems(items){
  const get=n=>items.find(it=>it.label===n)||{};
  const COSTS=['원가','판매수수료','광고선전비','판매촉진비','운반비','지급임차료'];
  const rev=get('매출액');
  const f=k=>{ let c=rev[k]||0; COSTS.forEach(n=>{c-=(get(n)[k]||0);}); return c; };
  const cur=f('cur'),prev=f('prev'),m6=f('m6');
  return {cur:cur,curR:rev.cur?cur/rev.cur:0,prev:prev,prevR:rev.prev?prev/rev.prev:0,m6:m6,m6R:rev.m6?m6/rev.m6:0};
}
function renderDetail6(tableBox, vbox, head, items, mo, withContrib){
  let html=`<table class="adt-table"><thead><tr><th>${head}</th>`
    +`<th>현월<br>${mo.cur||''}</th><th>현월 비중</th>`
    +`<th>전월<br>${mo.m1||''}</th><th>전월 비중</th>`
    +`<th>직전6M</th><th>직전6M 비중</th></tr></thead><tbody>`;
  items.forEach((it,i)=>{
    const isRev=it.isRev;
    const hasV=(it.vc&&it.vc.length)||(it.vp1&&it.vp1.length)||(it.vp2&&it.vp2.length);
    const tog=hasV?'<span class="tog">▶</span>':(it.label==='원가'?'<span style="color:#94a3b8;font-size:10px">◦</span> ':'');
    html+=`<tr class="adt-row" data-i="${i}"><td>${tog}${it.label}</td>
       <td>${fmtKRW(it.cur)}</td><td>${isRev?'100%':fmtPct(it.curR)}</td>
       <td>${fmtKRW(it.prev)}</td><td>${isRev?'100%':fmtPct(it.prevR)}</td>
       <td>${fmtKRW(it.m6)}</td><td>${isRev?'100%':fmtPct(it.m6R)}</td></tr>`;
  });
  if(withContrib){
    const z=contribFromItems(items); const cl=z.cur>=0?'up':'down';
    html+=`<tr style="font-weight:700;border-top:2px solid #94a3b8;background:#eff6ff"><td>공헌이익</td>
       <td class="${cl}">${fmtKRW(z.cur)}</td><td class="${cl}">${fmtPct(z.curR)}</td>
       <td>${fmtKRW(z.prev)}</td><td>${fmtPct(z.prevR)}</td>
       <td>${fmtKRW(z.m6)}</td><td>${fmtPct(z.m6R)}</td></tr>`;
  }
  html+='</tbody></table>';
  tableBox.innerHTML=html;
  const rows=tableBox.querySelectorAll('.adt-row');
  function show(it){
    vbox.innerHTML=`<div style="font-weight:600;margin:10px 2px 5px;font-size:12.5px">${it.label} — 주요 전표 (당월·전월·전전월)</div>`
      +voucherHTML({v_cur:it.vc,v_p1:it.vp1,v_p2:it.vp2},{cur:mo.cur,p1:mo.m1,p2:mo.m2});
  }
  rows.forEach(tr=>{ tr.onclick=()=>{ rows.forEach(x=>x.classList.remove('drv')); tr.classList.add('drv'); show(items[+tr.getAttribute('data-i')]); }; });
  let fi=items.findIndex(it=>(it.vc&&it.vc.length)||(it.vp1&&it.vp1.length)||(it.vp2&&it.vp2.length));
  if(fi<0&&items.length) fi=0;
  if(fi>=0&&rows[fi]){ rows[fi].classList.add('drv'); show(items[fi]); } else if(vbox){ vbox.innerHTML=''; }
}
function bcDetailTable(D){
  const s=D.summary, mo=D.months;
  const dev = s['편차']==null?'':`<span class="m">편차 <b class="${s['편차']>=0?'up':'down'}">${s['편차']>=0?'+':''}${s['편차'].toFixed(1)}pp</b></span>`;
  const plan = s['계획률']==null?'':`vs 계획 <b>${fmtPct(s['계획률'])}</b>`;
  let html=`<div class="adt-head"><span class="t">${D.title||''}</span>
     <span class="m">현월(${mo.cur}) 매출 <b>${fmtKRW(s['매출'])}</b></span>
     <span class="m">공헌이익률 <b>${fmtPct(s['률'])}</b> ${plan}</span>${dev}
     <span class="m" style="color:var(--muted)">행 클릭 → 70% 누적 거래처·적요</span></div>`;
  html+=`<table class="adt-table"><thead><tr><th>항목</th><th>현월 ${mo.cur}</th><th>현월 비중</th><th>6M평균</th><th>6M평균 비중</th><th>절대차이</th><th>비중차이(pp)</th></tr></thead><tbody>`;
  D.cats.forEach((c,idx)=>{
    const isRev=c.cat==='매출액'; const drv=Math.abs(c['비중차이'])>=3&&!isRev;
    const ppCls=isRev?'':(c['비중차이']>0?'pos':'neg');
    const hasV=(c.v_cur&&c.v_cur.length)||(c.v_p1&&c.v_p1.length)||(c.v_p2&&c.v_p2.length);
    html+=`<tr class="adt-row ${drv?'drv':''}" data-i="${idx}"><td>${hasV?'<span class="tog">▶</span>':''}${c.cat}</td>
       <td>${fmtKRW(c['현금액'])}</td><td>${isRev?'100%':fmtPct(c['현비중'])}</td>
       <td>${fmtKRW(c['M6금액'])}</td><td>${isRev?'100%':fmtPct(c['M6비중'])}</td>
       <td>${(c['절대차이']>=0?'+':'')+fmtKRW(c['절대차이'])}</td>
       <td class="${ppCls}">${isRev?'–':((c['비중차이']>=0?'+':'')+c['비중차이'].toFixed(2))}</td></tr>`;
    html+=`<tr class="adt-detail" id="DTL-${idx}" style="display:none"><td colspan="7">${voucherHTML(c,mo)}</td></tr>`;
  });
  html+=contribRowHTML(D.cats);
  return html+'</tbody></table>';
}
function wireDetail(box){
  box.querySelectorAll('.adt-row').forEach(tr=>{tr.onclick=()=>{
    const i=tr.getAttribute('data-i'); const dd=box.querySelector('#DTL-'+i); if(!dd)return;
    const open=dd.style.display!=='none'; dd.style.display=open?'none':'';
    const tog=tr.querySelector('.tog'); if(tog) tog.textContent=open?'▶':'▼';
  };});
}

/* ---------- 탭 네비 (히트맵 맨 오른쪽) ---------- */
const TABS=[['overview','전사 요약'],['analysis','월간 손익분석'],['brand','브랜드 월별 상세'],['cost','월별 비용구조'],['target','목표 대비'],['heat','수익성 히트맵']];
const rendered={};
function showTab(id){
  document.querySelectorAll('.tab').forEach(t=>t.classList.remove('active'));
  document.querySelectorAll('#nav button').forEach(b=>b.classList.remove('active'));
  document.getElementById('tab-'+id).classList.add('active');
  document.getElementById('btn-'+id).classList.add('active');
  if(!rendered[id]){ RENDER[id](); rendered[id]=true; }
  // 보일 때 리사이즈
  document.querySelectorAll('#tab-'+id+' .plot, #tab-'+id+' [id^=p_]').forEach(el=>{ if(el._fullLayout) Plotly.Plots.resize(el); });
}
(function(){
  const nav=document.getElementById('nav');
  TABS.forEach(([id,label])=>{
    const b=document.createElement('button'); b.textContent=label; b.id='btn-'+id;
    b.onclick=()=>showTab(id); if(id==='overview') b.classList.add('active'); nav.appendChild(b);
  });
})();

/* ---------- 렌더 함수 ---------- */
const RENDER={};

function anKpiCard(label,val,sub){
  return '<div style="flex:1;min-width:150px;padding:12px 16px;background:#fff;border:1px solid #e5e9f0;border-radius:10px">'
    +'<div style="font-size:12px;color:var(--muted);margin-bottom:2px">'+label+'</div>'
    +'<div style="font-size:22px;font-weight:700;color:#1f3864">'+val+'</div>'+(sub?('<div style="font-size:11px;color:var(--muted);margin-top:2px">'+sub+'</div>'):'')+'</div>';
}
RENDER.analysis=function(){
  const A=DATA.analysis;
  const host=document.getElementById('anBody');
  if(!A){ host.innerHTML='<div class="placeholder">분석 데이터가 없습니다.</div>'; return; }
  const me=document.getElementById('anMonth'); if(me) me.textContent=A.month;
  const k=A.kpi;
  const ppz=(cur,base,lab)=>{ if(base==null||cur==null) return ''; const d=(cur-base)*100; const col=d>=0?'#16a34a':'#dc2626'; return '<span style="color:'+col+'">'+(d>=0?'▲':'▼')+Math.abs(d).toFixed(1)+'pp</span> vs '+lab; };
  document.getElementById('anKpi').innerHTML=
    '<div style="display:flex;gap:14px;flex-wrap:wrap;margin:6px 0 18px">'
    +anKpiCard('당월 매출', fmtKRW(k['매출']))
    +anKpiCard('공헌이익', fmtKRW(k['공헌이익']))
    +anKpiCard('공헌이익률', (k['률']*100).toFixed(1)+'%', ppz(k['률'],k['전월률'],'전월')+(k['직전3M률']!=null?(' · '+ppz(k['률'],k['직전3M률'],'직전3M')):''))
    +'</div>';
  let html='';
  A.sections.forEach((s,i)=>{
    const col=['#2563eb','#dc2626','#7c3aed','#2563eb','#ea580c','#7c3aed'][i%6];
    html+='<div style="margin:12px 0;padding:13px 16px;background:#f8fafc;border-left:4px solid '+col+';border-radius:8px">';
    html+='<div style="font-weight:700;font-size:15px;color:#1f3864;margin-bottom:7px">'+(s.icon?s.icon+' ':'')+s.title+'</div>';
    html+='<ul style="margin:0;padding-left:18px;line-height:1.9;font-size:13.5px">';
    s.bullets.forEach(b=>{ html+='<li style="margin:3px 0">'+b+'</li>'; });
    html+='</ul></div>';
  });
  host.innerHTML=html;
  const nn=document.getElementById('anNote'); if(nn) nn.textContent='※ '+(A.note||'');
};
RENDER.overview=function(){
  const sel=document.getElementById('ovMonthSel');
  DATA.sel_months.forEach(m=>{const o=document.createElement('option');o.value=m;o.textContent=m;if(m===DATA.current_month)o.selected=true;sel.appendChild(o);});
  OVM=DATA.current_month;
  sel.onchange=()=>{OVM=sel.value; drawOverview();};
  drawTrend();      // 전체 고정
  drawOverview();   // 선택월 기준
};
function drawTrend(){
  const TR=DATA.trend2;
  Plotly.newPlot('p_trend',[
    {type:'bar',x:TR.x,y:TR['매출'].map(v=>v/1e8),name:'매출(억)',marker:{color:'#bfdbfe'},
     hovertemplate:'%{x}<br>매출 %{y:.1f}억<extra></extra>'},
    {type:'scatter',mode:'lines+markers',x:TR.x,y:TR['공헌이익률'].map(v=>v*100),name:'공헌이익률(%)',yaxis:'y2',
     line:{color:'#2563eb',width:3},hovertemplate:'%{x}<br>공헌이익률 %{y:.1f}%<extra></extra>'},
  ],Object.assign(baseLayout(),{legend:{orientation:'h',y:1.12},xaxis:{type:'category'},
     yaxis:{title:'매출(억)'},yaxis2:{overlaying:'y',side:'right',title:'공헌이익률(%)',zeroline:false},
     shapes:[ZEROY2]}),CFG);
}
function drawOverview(){
  const T=DATA.total, i=MI(OVM), p=i-1;
  // KPI (선택월 vs 전월)
  const ci=T['공헌이익'][i], dCi=ci-(p>=0?T['공헌이익'][p]:0);
  const dRate=T['공헌이익률'][i]-(p>=0?T['공헌이익률'][p]:0);
  const kpis=[
    [OVM+' 매출', fmtKRW(T['매출'][i]), (T['매출'][i]-(p>=0?T['매출'][p]:0)), true],
    [OVM+' 공헌이익', fmtKRW(ci), dCi, true],
    [OVM+' 공헌이익률', fmtPct(T['공헌이익률'][i]), dRate, false],
    ['전월 대비 공헌이익', (dCi>=0?'+':'')+fmtKRW(dCi), dCi, true],
  ];
  document.getElementById('kpis').innerHTML = kpis.map(([l,v,d,isMoney])=>{
    const cls=d>=0?'up':'down'; const arr=d>=0?'▲':'▼';
    const ds = isMoney? (arr+' '+fmtKRW(Math.abs(d))) : (arr+' '+(Math.abs(d)*100).toFixed(1)+'pp');
    return `<div class="kpi"><div class="label">${l}</div><div class="value">${v}</div><div class="delta ${cls}">${ds} <span style="color:var(--muted)">전월대비</span></div></div>`;
  }).join('');

  // 브랜드별 공헌이익 (선택월 누적)
  const BC=DATA.cumul_by_month[OVM].brand_ci;
  Plotly.newPlot('p_brandci',[
    {type:'bar',name:'공헌이익(억)',x:BC.brands,y:BC['공헌이익'].map(v=>v/1e8),
     marker:{color:BC['공헌이익'].map(v=>v>=0?'#2563eb':'#dc2626')},
     hovertemplate:'%{x}<br>공헌이익 %{y:.1f}억<extra></extra>'},
    {type:'scatter',mode:'lines+markers',name:'공헌이익률(%)',x:BC.brands,y:BC['률'].map(r=>r*100),yaxis:'y2',
     line:{color:'#d97706',width:3},marker:{size:7},hovertemplate:'%{x}<br>공헌이익률 %{y:.1f}%<extra></extra>'},
  ],Object.assign(baseLayout(),{legend:{orientation:'h',y:1.12},yaxis:{title:'공헌이익(억)'},
     yaxis2:{overlaying:'y',side:'right',title:'공헌이익률(%)',zeroline:false},shapes:[ZEROY2]}),CFG);

  // 국가별 매출·공헌이익 (선택월 누적) — 매출 내림차순 정렬(데이터 단계)
  const CN=DATA.cumul_by_month[OVM].country, cx=CN.map(c=>c['국가']);
  // 공헌이익률 우축: 극단 outlier(±100% 초과)는 축 스케일·라인에서 제외해 정상 구간이 평평해지지 않도록 보정
  const ratesPct=CN.map(c=>c['률']*100);
  const valid=ratesPct.filter(v=>Math.abs(v)<=100);
  const lo=valid.length?Math.min.apply(null,valid):-10, hi=valid.length?Math.max.apply(null,valid):40;
  const pad=Math.max(5,(hi-lo)*0.12);
  const y2range=[Math.min(lo-pad,-5), Math.max(hi+pad,5)];
  const lineY=ratesPct.map(v=>Math.abs(v)>120?null:v);  // 극단치 점 제외(라인 끊김)
  Plotly.newPlot('p_country',[
    {type:'bar',name:'매출(억)',x:cx,y:CN.map(c=>c['매출']/1e8),marker:{color:'#93c5fd'},
     hovertemplate:'%{x}<br>매출 %{y:.1f}억<extra></extra>'},
    {type:'bar',name:'공헌이익(억)',x:cx,y:CN.map(c=>c['공헌이익']/1e8),
     marker:{color:CN.map(c=>c['공헌이익']>=0?'#16a34a':'#dc2626')},hovertemplate:'%{x}<br>공헌이익 %{y:.1f}억<extra></extra>'},
    {type:'scatter',mode:'lines+markers',name:'공헌이익률(%)',x:cx,y:lineY,yaxis:'y2',
     line:{color:'#d97706',width:2},marker:{size:6},connectgaps:false,
     hovertemplate:'%{x}<br>공헌이익률 %{y:.1f}%<extra></extra>'},
  ],Object.assign(baseLayout(),{barmode:'group',legend:{orientation:'h',y:1.12},
     yaxis:{title:'억'},yaxis2:{overlaying:'y',side:'right',title:'공헌이익률(%)',zeroline:false,range:y2range},
     xaxis:{type:'category',tickangle:-30},margin:{l:55,r:55,t:10,b:90},shapes:[ZEROY2]}),CFG);

  // 이상치 상위 10 (선택월) + 클릭 상세
  const A=DATA.anom_by_month[OVM]||[];
  if(A.length){
    const lab=A.map(a=>a['브랜드']+'·'+a['국가']);
    const keys=A.map(a=>a['브랜드']+'|'+a['국가']);
    Plotly.newPlot('p_anom',[{type:'bar',x:lab,y:A.map(a=>a['점수']),
       marker:{color:A.map(a=>a['편차']>=0?'#16a34a':'#dc2626')},
       customdata:A.map((a,idx)=>[keys[idx],a['편차'],fmtPct(a['률']),fmtPct(a['계획률'])]),
       hovertemplate:'%{x}<br>점수 %{y:.0f}<br>편차 %{customdata[1]:.1f}pp<br>실적률 %{customdata[2]} / 계획률 %{customdata[3]}<br><b>클릭 → 상세</b><extra></extra>'}],
       Object.assign(baseLayout(),{margin:{l:55,r:20,t:10,b:120},yaxis:{title:'이상치 점수'},xaxis:{tickangle:-35}}),CFG);
    const el=document.getElementById('p_anom');
    el.on('plotly_click',function(d){ const k=d.points[0].customdata[0]; const s=document.getElementById('anomSel'); if(s)s.value=k; renderAnomDetail(k); });
  } else {
    document.getElementById('p_anom').innerHTML='<p class="placeholder">선택월 이상치 데이터 없음</p>';
  }
  // 상세 드롭다운: 매출 1천만↑ (브랜드,국가) + 자사몰 전부
  const det=DATA.bc_detail_by_month[OVM]||{};
  const sel=document.getElementById('anomSel');
  const opts=Object.keys(det).filter(k=>(det[k].summary['매출']||0)>=1e7 || k.includes('자사몰'))
    .sort((a,b)=>{
      const pa=a.split('|'),pb=b.split('|');
      const bi=DATA.brands.indexOf(pa[0]),bj=DATA.brands.indexOf(pb[0]);
      if(bi!==bj) return (bi<0?99:bi)-(bj<0?99:bj);
      const ci=ctryPrio(pa[1]),cj=ctryPrio(pb[1]); if(ci!==cj) return ci-cj;
      return (det[b].summary['매출']||0)-(det[a].summary['매출']||0);
    });
  sel.innerHTML='';
  opts.forEach(k=>{ const o=document.createElement('option'); o.value=k; o.textContent=k.replace('|','·'); sel.appendChild(o); });
  sel.onchange=()=>renderAnomDetail(sel.value);
  if(opts.length){ const first=(A.length?A[0]['브랜드']+'|'+A[0]['국가']:opts[0]); sel.value=opts.includes(first)?first:opts[0]; renderAnomDetail(sel.value); }
  else { document.getElementById('anomHead').innerHTML=''; document.getElementById('anomTable').innerHTML=''; document.getElementById('anomVouch').innerHTML=''; }
}

function renderAnomDetail(key){
  const D=(DATA.bc_detail_by_month[OVM]||{})[key];
  const head=document.getElementById('anomHead');
  if(!D){ head.innerHTML='<div class="placeholder">상세 데이터가 없습니다.</div>'; document.getElementById('anomTable').innerHTML=''; document.getElementById('anomVouch').innerHTML=''; return; }
  const [brand,country]=key.split('|');
  const s=D.summary; const mo={cur:D.months.cur,m1:D.months.p1,m2:D.months.p2};
  const dev=s['편차']==null?'':`<span class="m">편차 <b class="${s['편차']>=0?'up':'down'}">${s['편차']>=0?'+':''}${s['편차'].toFixed(1)}pp</b></span>`;
  const plan=s['계획률']==null?'':`vs 계획 <b>${fmtPct(s['계획률'])}</b>`;
  head.innerHTML=`<div class="adt-head"><span class="t">${brand} · ${country}</span>
     <span class="m">현월(${mo.cur}) 매출 <b>${fmtKRW(s['매출'])}</b></span>
     <span class="m">공헌이익률 <b>${fmtPct(s['률'])}</b> ${plan}</span>${dev}</div>`;
  const items=D.cats.map(c=>({label:c.cat,cur:c['현금액'],curR:c['현비중'],prev:c['전월금액'],prevR:c['전월비중'],
     m6:c['M6금액'],m6R:c['M6비중'],vc:c.v_cur,vp1:c.v_p1,vp2:c.v_p2,isRev:c.cat==='매출액'}));
  renderDetail6(document.getElementById('anomTable'), document.getElementById('anomVouch'), '항목', items, mo, true);
}

function voucherHTML(c,mo){
  mo=mo||{cur:'현월',p1:'전월',p2:'전전월'};
  function col(title,list){
    let s=`<div class="vcol"><div class="vh">${title}</div>`;
    if(!list||!list.length){ s+='<div class="vrow" style="color:#94a3b8">내역 없음</div>'; }
    else list.forEach(([name,amt])=>{
      const av=(typeof amt==='number')?amt.toLocaleString():amt;
      const st=(typeof amt==='number'&&amt<0)?' style="color:#dc2626"':'';
      s+=`<div class="vrow"><span class="vn" title="${name}">${name}</span><span class="va"${st}>${av}</span></div>`;
    });
    return s+'</div>';
  }
  return `<div class="vbox">${col((mo.cur||'')+' (현월)',c.v_cur)}${col((mo.p1||'')+' (전월)',c.v_p1)}${col((mo.p2||'')+' (전전월)',c.v_p2)}</div>`;
}
function _prevYM(ym,n){ let p=ym.split('-').map(Number),y=p[0],m=p[1]-n; while(m<=0){m+=12;y-=1;} return y+'-'+String(m).padStart(2,'0'); }
// 채널 표준 정렬(드롭다운 일치): 한국 먼저 → 채널 canonical → 매출
const CHAN_ORDER={"올리브영":0,"쿠팡":1,"무신사":2,"스마트스토어":3,"카카오 선물하기":4,"한국 자사몰":5,"29CM":6,"에이블리":7,"G마켓":8,"SSG":9,"SSF몰":10,"옥션":11,"십일번가":12,"신세계":13,"호텔신라":14,"세이션글로벌리테일":15,"Shopee_SG":20,"Shopee_PH":21,"Shopee_MY":22,"Shopee_TW":23,"Shopee_VN":24,"Shopee_TH":25,"Qoo10_JP":26,"Amazon_JP":27,"Amazon_US":28,"Rakuten_JP":29,"Lazada_SG":30,"Lazada_MY":31};
function chanPrio(v){ return CHAN_ORDER[v]!==undefined?CHAN_ORDER[v]:99; }
function ctryPrio(c){ return c==='한국'?0:(c==='한국자사몰'?1:2); }

RENDER.brand=function(){
  const sel=document.getElementById('brandSel');
  DATA.brands.forEach(b=>{const o=document.createElement('option');o.value=b;o.textContent=b;sel.appendChild(o);});
  const msel=document.getElementById('brMonthSel');
  DATA.sel_months.forEach(m=>{const o=document.createElement('option');o.value=m;o.textContent=m;if(m===DATA.current_month)o.selected=true;msel.appendChild(o);});
  BRM=DATA.current_month;
  sel.onchange=()=>drawBrand(sel.value);
  msel.onchange=()=>{BRM=msel.value; drawBrand(sel.value);};
  drawBrand(DATA.brands[0]);
};
function drawBrand(b){
  const s=DATA.brand_month[BRM].wf[b]; // 선택월
  const cm=s['cats'];
  // 워터폴: 매출 - 비용들 = 공헌이익 (당월)
  const labels=['매출','원가','판매수수료','광고선전비','판매촉진비','운반비','지급임차료','공헌이익'];
  const meas=['absolute','relative','relative','relative','relative','relative','relative','total'];
  const yv=[s['매출'], -cm['원가'], -cm['판매수수료'], -cm['광고선전비'], -cm['판매촉진비'], -cm['운반비'], -cm['지급임차료'], 0];
  const rev0=s['매출']; const wpct=v=>rev0?Math.round(v/rev0*100):0;  // 매출 대비 %
  Plotly.newPlot('p_waterfall',[{type:'waterfall',measure:meas,x:labels,y:yv,
     text:labels.map((l,i)=>i===0?fmtKRW(s['매출'])
        :(i===7?fmtKRW(s['공헌이익'])+'<br>'+wpct(s['공헌이익'])+'%'
        :fmtKRW(-yv[i])+'<br>'+wpct(-yv[i])+'%')),
     textposition:'outside',connector:{line:{color:'#cbd5e1'}},
     increasing:{marker:{color:'#16a34a'}},decreasing:{marker:{color:'#dc2626'}},totals:{marker:{color:'#2563eb'}},
     hovertemplate:'%{x}<br>%{y:,.0f}원<br><b>클릭 → 우측 지표</b><extra></extra>'}],
     Object.assign(baseLayout(),{margin:{l:55,r:20,t:10,b:60}}),CFG);
  renderBrandItems(b);
  const wf=document.getElementById('p_waterfall');
  wf.on('plotly_click',function(d){ highlightBrandItem(d.points[0].x); });

  // 채널별 공헌이익(좌축 막대) + 공헌이익률(우축 라인) — 국가 순
  const ch=DATA.brand_month[BRM].channels[b]||[];
  if(!ch.length){
    document.getElementById('p_chan').innerHTML='<div class="placeholder" style="padding:48px">선택월 채널 매출 데이터가 없습니다.</div>';
    document.getElementById('chanSel').innerHTML='';
    document.getElementById('chanHead').innerHTML='';
    document.getElementById('chanDetail').innerHTML='';
    document.getElementById('chanVouch').innerHTML='';
    return;
  }
  const names=ch.map(c=>c['국가']+'·'+c['채널']);
  const keys=ch.map(c=>b+'|'+c['국가']+'|'+c['채널']);
  Plotly.newPlot('p_chan',[
    {type:'bar',name:'공헌이익(억)',x:names,y:ch.map(c=>c['공헌이익']/1e8),
     marker:{color:ch.map(c=>c['공헌이익']>=0?'#16a34a':'#dc2626')},
     customdata:ch.map((c,idx)=>[keys[idx],c['매출'],c['률']]),
     hovertemplate:'%{x}<br>공헌이익 %{y:.2f}억<br>매출 %{customdata[1]:,.0f}<br>공헌이익률 %{customdata[2]:.1%}<br><b>클릭 → 상세</b><extra></extra>'},
    {type:'scatter',mode:'lines+markers',name:'공헌이익률(%)',x:names,y:ch.map(c=>c['률']*100),yaxis:'y2',
     line:{color:'#d97706',width:2},marker:{size:6},
     hovertemplate:'%{x}<br>공헌이익률 %{y:.1f}%<extra></extra>'},
  ],Object.assign(baseLayout(),{legend:{orientation:'h',y:1.12},
     yaxis:{title:'공헌이익(억)'},
     yaxis2:{overlaying:'y',side:'right',title:'공헌이익률(%)',zeroline:false,range:[-200,100]},
     xaxis:{tickangle:-40},margin:{l:55,r:55,t:10,b:130},shapes:[ZEROY2]}),CFG);
  // 채널 상세 드롭다운 — 매출 1천만↑ + 자사몰 전부 (브랜드/월 바뀔 때마다 갱신)
  const cd=DATA.brand_month[BRM].channel_detail||{};
  const ckeys=Object.keys(cd).filter(k=>k.split('|')[0]===b);
  const ctot={}; ckeys.forEach(k=>{ const c=k.split('|')[1]; ctot[c]=(ctot[c]||0)+(cd[k].summary['매출']||0); });
  ckeys.sort((a,b2)=>{
    const ca=a.split('|')[1],cb=b2.split('|')[1],va=a.split('|')[2],vb=b2.split('|')[2];
    const pa=ca==='한국'?0:1,pb=cb==='한국'?0:1; if(pa!==pb) return pa-pb;
    if(ca!==cb){ const d=(ctot[cb]||0)-(ctot[ca]||0); if(d) return d; if(ca<cb) return -1; if(ca>cb) return 1; }
    const ha=chanPrio(va),hb=chanPrio(vb); if(ha!==hb) return ha-hb;
    return (cd[b2].summary['매출']||0)-(cd[a].summary['매출']||0);
  });
  const csel=document.getElementById('chanSel');
  csel.innerHTML='';
  ckeys.forEach(k=>{ const p=k.split('|'); const o=document.createElement('option'); o.value=k; o.textContent=p[1]+'·'+p[2]; csel.appendChild(o); });
  csel.onchange=()=>renderChanDetail(csel.value);
  const cel=document.getElementById('p_chan');
  cel.on('plotly_click',function(d){ const x=d.points[0].customdata; if(x&&x[0]&&cd[x[0]]){ csel.value=x[0]; renderChanDetail(x[0]); } });
  if(ckeys.length){ csel.value=(keys.length&&ckeys.includes(keys[0]))?keys[0]:ckeys[0]; renderChanDetail(csel.value); }
  else { document.getElementById('chanHead').innerHTML=''; document.getElementById('chanDetail').innerHTML=''; document.getElementById('chanVouch').innerHTML=''; }
}

function renderChanDetail(key){
  const D=(DATA.brand_month[BRM].channel_detail||{})[key];
  const head=document.getElementById('chanHead');
  if(!D){ head.innerHTML='<div class="placeholder">상세 데이터가 없습니다.</div>'; document.getElementById('chanDetail').innerHTML=''; document.getElementById('chanVouch').innerHTML=''; return; }
  const [brand,country,vendor]=key.split('|');
  const s=D.summary; const ciCls=s['공헌이익']>=0?'up':'down'; const mo=D.mo||{};
  head.innerHTML=`<div class="adt-head"><span class="t">${brand} · ${country} · ${vendor}</span>
     <span class="m">매출 <b>${fmtKRW(s['매출'])}</b></span>
     <span class="m">공헌이익 <b class="${ciCls}">${fmtKRW(s['공헌이익'])}</b></span>
     <span class="m">공헌이익률 <b class="${ciCls}">${fmtPct(s['률'])}</b></span></div>`;
  const items=D.cats.map(c=>{const A=c.amts||[0,0,0],R=c.rats||[0,0,0];
    return {label:c.cat,cur:A[0],curR:R[0],prev:A[1],prevR:R[1],m6:c['M6금액'],m6R:c['M6비중'],
            vc:c.v_cur,vp1:c.v_p1,vp2:c.v_p2,isRev:c.cat==='매출액'};});
  renderDetail6(document.getElementById('chanDetail'), document.getElementById('chanVouch'), '항목', items, mo, true);
}

function chanVoucherHTML(c){
  const vs=c.vouchers||[];
  if(!vs.length) return '<div class="vcol" style="border:none"><div class="vrow" style="color:#94a3b8">표시할 전표가 없습니다.</div></div>';
  let s='<div style="padding:8px 14px">';
  vs.forEach(([ym,memo,amt])=>{
    const aCls=amt<0?'neg':'';
    s+=`<div class="vrow"><span class="vn" title="${memo}"><b style="color:#475569">${ym}</b> &nbsp; ${memo}</span><span class="va ${aCls}">${amt.toLocaleString()}</span></div>`;
  });
  return s+'</div>';
}

// 브랜드 항목별 6지표 (워터폴 항목 클릭 → 우측 표)
function renderBrandItems(b){
  const BI=(DATA.brand_month[BRM].items||{})[b];
  const box=document.getElementById('brandItems');
  if(!BI){ box.innerHTML='<div class="placeholder">데이터 없음</div>'; return; }
  let html=`<div class="brandItems-tip">현월 = ${BI.cur} · 6M평균 = 직전 6개월 · 비중 분모 = 매출액 · 좌측 워터폴 항목을 클릭하면 해당 행이 강조됩니다.</div>`;
  html+=`<table class="adt-table"><thead><tr>
     <th>항목</th><th>현월 ${BI.cur}</th><th>현월 비중</th><th>6M평균</th><th>6M평균 비중</th><th>절대차이</th><th>비중차이(pp)</th></tr></thead><tbody>`;
  BI.items.forEach(c=>{
    const isRev=c.cat==='매출액';
    const ppCls=isRev?'':(c['비중차이']>0?'pos':'neg');
    html+=`<tr class="adt-row" data-cat="${c.cat}">
       <td>${c.cat}</td>
       <td>${fmtKRW(c['현금액'])}</td><td>${isRev?'100%':fmtPct(c['현비중'])}</td>
       <td>${fmtKRW(c['M6금액'])}</td><td>${isRev?'100%':fmtPct(c['M6비중'])}</td>
       <td>${(c['절대차이']>=0?'+':'')+fmtKRW(c['절대차이'])}</td>
       <td class="${ppCls}">${isRev?'–':((c['비중차이']>=0?'+':'')+c['비중차이'].toFixed(2))}</td></tr>`;
  });
  html+='</tbody></table>';
  box.innerHTML=html;
}
function highlightBrandItem(wfLabel){
  const map={'매출':'매출액','공헌이익':null};
  const cat = (wfLabel in map) ? map[wfLabel] : wfLabel;
  const box=document.getElementById('brandItems');
  box.querySelectorAll('.adt-row').forEach(tr=>tr.classList.remove('drv'));
  if(!cat) return;
  const row=box.querySelector(`.adt-row[data-cat="${cat}"]`);
  if(row){ row.classList.add('drv'); row.scrollIntoView({block:'nearest',behavior:'smooth'}); }
}

RENDER.heat=function(){
  const H=DATA.heat, months=H.months;
  let revs=[]; H.sections.forEach(sec=>sec.rows.forEach(r=>r.cells.forEach(c=>{if(c.rev>0)revs.push(c.rev);})));
  const rmin=revs.length?Math.min.apply(null,revs):1, rmax=revs.length?Math.max.apply(null,revs):1;
  let html='<div class="heatwrap">';
  H.sections.forEach(sec=>{
    html+=`<div class="heatsec">${sec.name} <span style="font-weight:400;color:#94a3b8;font-size:11px">(당월 매출 순 · ${sec.rows.length}개)</span></div>`;
    if(!sec.rows.length){ html+='<div class="placeholder" style="text-align:left">해당 채널 없음</div>'; return; }
    html+='<table class="heattbl"><thead><tr><th></th>'+months.map(m=>`<th>${m.slice(5)}월</th>`).join('')+'</tr></thead><tbody>';
    sec.rows.forEach(row=>{
      html+=`<tr><td class="rowlab">${row.label}</td>`;
      row.cells.forEach(c=>{
        const bg=heatColor(c.rate,c.rev,rmin,rmax);
        const rt=(c.rate===null||c.rate===undefined)?'–':(c.rate*100).toFixed(0)+'%';
        const rv=c.rev>0?fmtKRW(c.rev):'';
        const dark=(c.rate!==null&&c.rate>=0.35);  // 진초록 배경엔 흰 글씨
        html+=`<td style="background:${bg}${dark?';color:#fff':''}" title="${row.label} · 공헌이익률 ${rt} · 매출 ${rv}"><span class="r">${rt}</span><span class="v">${rv}</span></td>`;
      });
      html+='</tr>';
    });
    html+='</tbody></table>';
  });
  html+='</div>';
  document.getElementById('heatGrid').innerHTML=html;
};

const COST_CATS_JS=['원가','판매수수료','광고선전비','판매촉진비','운반비','지급임차료'];
RENDER.cost=function(){
  const sel=document.getElementById('costBrandSel');
  ['전사'].concat(DATA.brands).forEach(b=>{const o=document.createElement('option');o.value=b;o.textContent=b;sel.appendChild(o);});
  sel.onchange=()=>drawCost(sel.value);
  const amsel=document.getElementById('adMonthSel');
  DATA.sel_months.forEach(m=>{const o=document.createElement('option');o.value=m;o.textContent=m;if(m===DATA.current_month)o.selected=true;amsel.appendChild(o);});
  amsel.onchange=()=>drawAdMonth(CB, amsel.value);
  drawCost('전사');
};
let CB='전사';
function drawCost(b){
  CB=b;
  // 1) 월별 매출·손익: x당 [매출 막대 | 비용 6종 스택 막대]. 막대 안에 금액·%(매출대비) 표기
  const PL=DATA.monthly_pl[b];
  const rev=PL['매출'];
  const traces=[{type:'bar',name:'매출액',x:PL.x,y:rev.map(v=>v/1e8),offsetgroup:'rev',
     marker:{color:'#1d4ed8'},
     text:rev.map(v=>fmtKRW(v)),textposition:'outside',textfont:{size:11,color:'#1d4ed8'},
     hovertemplate:'%{x}<br>매출 %{y:.2f}억<extra></extra>'}];
  COST_CATS_JS.forEach((cat,idx)=>traces.push({type:'bar',name:cat,x:PL.x,y:PL.cats[cat].map(v=>v/1e8),
     offsetgroup:'cost',marker:{color:COLORS[idx]},
     text:PL.cats[cat].map((v,i)=> v ? (fmtKRW(v)+' '+(rev[i]?Math.round(v/rev[i]*100):0)+'%') : ''),
     textposition:'inside',insidetextanchor:'middle',textfont:{size:10},constraintext:'both',
     hovertemplate:'%{x}<br>'+cat+' %{y:.2f}억 (매출대비 '+'%{customdata}%)<extra></extra>',
     customdata:PL.cats[cat].map((v,i)=> rev[i]?Math.round(v/rev[i]*100):0)}));
  Plotly.newPlot('p_pl',traces,Object.assign(baseLayout(),{barmode:'stack',legend:{orientation:'h',y:1.12},
     yaxis:{title:'억'},xaxis:{type:'category'},margin:{l:55,r:20,t:20,b:50},uniformtext:{mode:'hide',minsize:8}}),CFG);

  // 2) 광고선전비 6세목 월별 추이(좌축 면적) + 브랜드별 ROAS(우축 라인, 매출/광고)
  const AS=DATA.ad_sub_by_brand[b];
  const subs=Object.keys(AS);
  const t1=subs.map((sub,idx)=>({type:'scatter',mode:'lines+markers',stackgroup:'one',name:sub,x:DATA.months,
     y:AS[sub].map(v=>v/1e8),line:{width:0.5},marker:{size:4},
     hovertemplate:'%{x}<br>'+sub+' %{y:.2f}억<extra></extra>'}));
  const roasT=[{type:'scatter',mode:'lines+markers',name:'ROAS ('+b+')',x:DATA.months,
     y:DATA.roas_by_brand[b],yaxis:'y2',line:{width:2.5,dash:'dot',color:'#0f172a'},marker:{size:6},
     hovertemplate:'%{x}<br>ROAS %{y:.2f}<extra></extra>'}];
  Plotly.newPlot('p_adtrend',t1.concat(roasT),Object.assign(baseLayout(),{legend:{orientation:'h',y:1.14},
     yaxis:{title:'광고선전비(억)'},
     yaxis2:{overlaying:'y',side:'right',title:'ROAS (매출/광고)',zeroline:false,rangemode:'tozero'}}),CFG);
  // 점 클릭 시 해당월 세목 상세 (월 드롭다운과 연동)
  document.getElementById('p_adtrend').on('plotly_click',function(d){
    const m=d.points[0].x; if(DATA.sel_months.indexOf(m)>=0) drawAdMonth(b, m);
  });
  // 기본: 선택된 월(드롭다운) 세목 상세 즉시 표시
  const am=document.getElementById('adMonthSel');
  drawAdMonth(b, (am && am.value) || DATA.current_month);
}
function drawAdMonth(b, ym){
  const idx=DATA.months.indexOf(ym); if(idx<0) return;
  const am=document.getElementById('adMonthSel'); if(am && am.value!==ym) am.value=ym;  // 드롭다운 동기화
  const AS=DATA.ad_sub_by_brand[b], subs=Object.keys(AS);
  const pairs=subs.map(s=>[s,AS[s][idx]]).sort((a,c)=>c[1]-a[1]);
  const adTot=pairs.reduce((a,p)=>a+p[1],0);
  const rev=(DATA.rev_brand_month[b]||[])[idx]||0;
  const roas=adTot>0?(rev/adTot):null;
  document.getElementById('adMonthCard').style.display='';
  document.getElementById('adMonthTitle').textContent=`${b} · ${ym} · ROAS ${roas?roas.toFixed(2):'–'} = 매출 ${fmtKRW(rev)} ÷ 광고선전비 ${fmtKRW(adTot)}`;
  // 위→아래: 매출액(기준) → 광고비 전체(별도색) → 세목들(큰 순). 가로축 최대 = 매출액
  const barNames=['매출액','광고비 전체'].concat(pairs.map(p=>p[0]));
  const barVals=[rev,adTot].concat(pairs.map(p=>p[1]));
  const barCols=barNames.map(n=>n==='매출액'?'#1f3864':(n==='광고비 전체'?'#ea580c':'#7c3aed'));
  const barText=barNames.map((n,k)=>n==='매출액'
     ? ('매출액 '+fmtKRW(rev)+' (기준)')
     : (fmtKRW(barVals[k])+' · 매출대비 '+(rev?Math.round(barVals[k]/rev*100):0)+'%'));
  // categoryarray는 아래→위 순. 위=매출액 → 아래로 광고비전체 → 세목 큰 순
  const catOrder=pairs.slice().reverse().map(p=>p[0]).concat(['광고비 전체','매출액']);
  const xax={title:'금액(억) · 가로축 최대 = 매출액', zeroline:true};
  if(rev>0) xax.range=[0, rev/1e8*1.02];
  Plotly.newPlot('p_adMonth',[{type:'bar',orientation:'h',
     x:barVals.map(v=>v/1e8),y:barNames,marker:{color:barCols},
     text:barText,textposition:'auto',textfont:{size:11},cliponaxis:false,
     hovertemplate:'%{y}<br>%{x:.2f}억<extra></extra>'}],
     Object.assign(baseLayout(),{margin:{l:90,r:60,t:10,b:40},xaxis:xax,
        yaxis:{automargin:true,categoryorder:'array',categoryarray:catOrder}}),CFG);
  // 세목별 6지표 표(현월/현월비중/전월/전월비중/직전6M/직전6M비중) + 세목 클릭 → 표 아래 전표
  const p1=_prevYM(ym,1), p2=_prevYM(ym,2);
  const AVc=(DATA.ad_vouchers[b]||{})[ym]||{};
  const AVp1=(DATA.ad_vouchers[b]||{})[p1]||{};
  const AVp2=(DATA.ad_vouchers[b]||{})[p2]||{};
  const RB=DATA.rev_brand_month[b]||[];
  const revCur=RB[idx]||0, revPrev=RB[idx-1]||0;
  const p6=[]; for(let k=1;k<=6;k++){ if(idx-k>=0) p6.push(idx-k); }
  const rev6=p6.length?p6.reduce((a,j)=>a+(RB[j]||0),0)/p6.length:0;
  const items=pairs.map(([sub,amt])=>{
    const key=sub.replace('광고선전비_','');
    const arr=AS[sub]||[];
    const cur=arr[idx]||0, prev=arr[idx-1]||0;
    const m6=p6.length?p6.reduce((a,j)=>a+(arr[j]||0),0)/p6.length:0;
    const gv=o=>((o[key]||o[sub]||{}).vouchers)||[];
    return {label:key, cur:cur, curR:revCur?cur/revCur:0, prev:prev, prevR:revPrev?prev/revPrev:0,
            m6:m6, m6R:rev6?m6/rev6:0, vc:gv(AVc), vp1:gv(AVp1), vp2:gv(AVp2), isRev:false};
  });
  renderDetail6(document.getElementById('adMonthTable'), document.getElementById('adMonthVouch'),
                '광고 세목', items, {cur:ym, m1:p1, m2:p2}, false);
}
function adVoucherHTML(vs){
  if(!vs||!vs.length) return '<div style="padding:8px 14px;color:#94a3b8;font-size:12px">표시할 전표가 없습니다.</div>';
  let s='<div style="padding:8px 14px">';
  vs.forEach(([memo,amt])=>{ s+=`<div class="vrow"><span class="vn" title="${memo}">${memo}</span><span class="va">${amt.toLocaleString()}</span></div>`; });
  return s+'</div>';
}

RENDER.target=function(){
  const rows=DATA.target_rows||[];
  if(!rows.length){ document.getElementById('tab-target').innerHTML='<div class="card"><div class="placeholder">손익계획 데이터가 없어 목표 대비를 표시할 수 없습니다.</div></div>'; return; }
  // 당월 목표대비 표 — 고정 레이아웃 + 균등 너비(모든 열 표시) + 공헌이익률 차이(pp) 열
  let html='<table class="adt-table" style="table-layout:fixed">'
    +'<colgroup><col style="width:16%">'
    +'<col style="width:10.5%"><col style="width:10.5%"><col style="width:9%">'
    +'<col style="width:10.5%"><col style="width:10.5%"><col style="width:11%"><col style="width:11%"><col style="width:11%"></colgroup>'
    +'<thead><tr>'
    +'<th>항목</th><th>매출 목표</th><th>매출 달성</th><th>매출 달성률</th>'
    +'<th>공헌이익 목표</th><th>공헌이익 달성</th><th>공헌이익률 목표</th><th>공헌이익률 달성</th>'
    +'<th>공헌이익률 차이(pp)</th></tr></thead><tbody>';
  rows.forEach((r,idx)=>{
    const c=r.cur;
    const ach=(c['매출목표']&&c['매출목표']>0)?c['매출달성']/c['매출목표']:null;
    const achCls=ach===null?'':(ach>=1?'up':'down');
    const pad=8+r.indent*14;
    const bold=r.level==='브랜드'?'font-weight:700;':(r.level==='지역'?'font-weight:600;color:#334155;':'');
    const ratePP=(c['률달성']!=null&&c['률목표']!=null)?(c['률달성']-c['률목표'])*100:null;
    const ppCls=ratePP==null?'':(ratePP>=0?'up':'down');
    const ppTxt=ratePP==null?'–':((ratePP>=0?'+':'−')+Math.abs(ratePP).toFixed(1)+'pp');
    html+=`<tr class="adt-row" data-id="${r.id}">`
      +`<td style="padding-left:${pad}px;${bold}">${r.label}</td>`
      +`<td>${fmtKRW(c['매출목표'])}</td><td>${fmtKRW(c['매출달성'])}</td>`
      +`<td class="${achCls}">${ach===null?'–':Math.round(ach*100)+'%'}</td>`
      +`<td>${fmtKRW(c['공헌목표'])}</td><td>${fmtKRW(c['공헌달성'])}</td>`
      +`<td>${c['률목표']==null?'–':fmtPct(c['률목표'])}</td>`
      +`<td class="${c['률달성']!=null&&c['률달성']<0?'down':''}">${c['률달성']==null?'–':fmtPct(c['률달성'])}</td>`
      +`<td class="${ppCls}"><b>${ppTxt}</b></td></tr>`;
  });
  html+='</tbody></table>';
  const box=document.getElementById('targetTable');
  box.innerHTML=html;
  box.querySelectorAll('.adt-row').forEach(tr=>{ tr.onclick=()=>{
    box.querySelectorAll('.adt-row').forEach(x=>x.classList.remove('drv'));
    tr.classList.add('drv'); drawTargetDetail(tr.getAttribute('data-id'));
  };});
  drawTargetDetail(rows[0].id);
  box.querySelector('.adt-row').classList.add('drv');
};
function drawTargetDetail(id){
  const r=(DATA.target_rows||[]).find(x=>x.id===id);
  if(!r) return;
  document.getElementById('targetDetailTitle').textContent=(r.level==='브랜드')?r.브랜드:`${r.브랜드} · ${r.label}`;
  const M=r.m3, X=M.months, n=X.length;
  const xb=X.map((_,i)=>i), W=0.2;  // 막대 4개: offset -0.4/-0.2/0/+0.2 → 중심 -0.3/-0.1/+0.1/+0.3
  function bar(name,key,off,color){return {type:'bar',name:name,x:xb,y:M[key].map(v=>v==null?null:v/1e8),
     width:W,offset:off,marker:{color:color},customdata:X,
     hovertemplate:'%{customdata}<br>'+name+' %{y:.2f}억<extra></extra>'};}
  // dot x = 3·4번째 막대 중심 (+0.1 / +0.3)
  function dot(name,key,xoff,color){return {type:'scatter',mode:'markers',name:name,yaxis:'y2',
     x:xb.map(v=>v+xoff),y:M[key].map(v=>v==null?null:v*100),customdata:X,
     marker:{symbol:'diamond',size:14,color:color,line:{width:1.5,color:'#fff'}},
     hovertemplate:'%{customdata}<br>'+name+' %{y:.1f}%<extra></extra>'};}
  const t=[
    bar('매출 목표','매출목표',-0.4,'#bfdbfe'),
    bar('매출 달성','매출달성',-0.2,'#2563eb'),
    bar('공헌이익 목표','공헌목표',0.0,'#bbf7d0'),
    bar('공헌이익 달성','공헌달성',0.2,'#16a34a'),
    dot('공헌이익률 목표','률목표',0.1,'#b45309'),
    dot('공헌이익률 달성','률달성',0.3,'#7c2d12'),
  ];
  Plotly.newPlot('p_targetDetail',t,Object.assign(baseLayout(),{barmode:'overlay',legend:{orientation:'h',y:1.14},
     yaxis:{title:'억'},yaxis2:{overlaying:'y',side:'right',title:'공헌이익률(%)',zeroline:false},
     xaxis:{tickmode:'array',tickvals:xb,ticktext:X,range:[-0.6,n-0.4]},shapes:[ZEROY2]}),CFG);

  // 국가 레벨 행 → 공헌이익 구성항목(전사요약 이상치 상세와 동일, 당월 기준)
  const card=document.getElementById('targetBcCard');
  if(r.level==='국가'){
    const key=`${r.브랜드}|${r.label}`;
    const D=(DATA.bc_detail_by_month[DATA.current_month]||{})[key];
    if(D){
      card.style.display='';
      document.getElementById('targetBcTitle').textContent=`${r.브랜드} · ${r.label} · ${DATA.current_month}`;
      D.title=`${r.브랜드} · ${r.label}`;
      const box=document.getElementById('targetBcDetail');
      box.innerHTML=bcDetailTable(D); wireDetail(box);
    } else { card.style.display='none'; }
  } else { card.style.display='none'; }
}

/* 초기 렌더 */
RENDER.overview(); rendered.overview=true;
</script>
</body>
</html>
"""


if __name__ == "__main__":
    build_dashboard()
