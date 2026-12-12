"""HR 리스크 예측: 기준일 이후 90일 이내 자발적 퇴사 위험을 상/중/하로 분류한다.

사용법:
  python hr_risk.py --input 인사데이터.xlsx --out 결과폴더 [--as-of YYYY-MM-DD] [--config rules.json]
                    [--keymap 비공개_매핑.csv]

종료 코드: 0 정상, 2 입력·유출 점검 실패로 중단, 3 결과물에서 개인 식별 정보 검출(결과 삭제됨)
표준 출력 마지막 줄에 식별 정보가 없는 요약 JSON을 출력한다.
"""
import argparse
import datetime as dt
import hashlib
import json
import math
import os
import random
import re
import statistics as st
import sys
from collections import Counter, defaultdict

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from xlsx_io import all_text, read_workbook, write_workbook  # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))
DEFAULT_CONFIG = os.path.join(HERE, "..", "config", "rules.json")
RATING = {"S": 5, "A": 4, "B": 3, "C": 2, "D": 1}
RATING_INV = {v: k for k, v in RATING.items()}
REQUIRED = {
    "v_employees_current": ["employee_id", "org_unit_name", "employment_status", "hire_date"],
    "v_attendance_monthly": ["employee_id", "pay_month", "overtime_hours"],
    "hr_performance_reviews": ["employee_id", "final_rating", "finalized_at"],
}
# 기준일 필터 대상: (시트, 날짜 컬럼). 날짜 컬럼이 없는 이벤트성 시트는 사용하지 않는다.
DATED = [
    ("v_attendance_monthly", "pay_month"),
    ("hr_performance_reviews", "finalized_at"),
    ("hr_personnel_actions", "effective_date"),
    ("hr_promotion_reviews", "decided_at"),
    ("hr_compensation_history", "effective_from"),
    ("hr_leave_requests", "requested_at"),
    ("hr_training_enrollments", "completed_at"),
    ("hr_oncall_shifts", "week_start"),
]
LABEL_SHEET = "퇴사라벨"
# [데이터 기준] 점수 산정 입력에서 제거하는 민감 속성 컬럼 (공정성 점검은 원본에서 집계로만 수행)
SENSITIVE_COLS = {
    "sex", "gender", "성별", "birth_date", "생년월일", "age", "나이", "marital_status", "혼인여부",
    "residence_district", "거주지", "nationality", "국적", "education", "학력", "religion", "disability",
    "sick_days", "병가", "병가일수",
}
# 점수 입력에서 통째로 제외하는 시트: 인적사항, 설문 응답/미응답 여부, 정답 라벨
SCORING_EXCLUDED_SHEETS = {"hr_employees": "민감 인적사항", "hr_survey_responses": "설문 응답·미응답 여부",
                           LABEL_SHEET: "정답 라벨(미래 정보)"}
# [시점 일관성] 기준일 이후에야 알 수 있는 컬럼: 라벨 외 시트에 있어도 제거
FUTURE_COLS = {
    "left", "left_date", "left_type", "left_any_90d", "left_any_180d", "observed_until", "resign_date",
    "resignation_date", "termination_date", "exit_date", "퇴사일", "퇴사유형", "퇴사사유", "퇴사여부",
}


class Stop(Exception):
    pass


# ---------------------------------------------------------------- 값 변환
def to_num(v):
    if v is None or v == "":
        return None
    try:
        x = float(str(v).replace(",", ""))
        return None if math.isnan(x) else x
    except ValueError:
        return None


def to_date(v):
    if v is None or v == "":
        return None
    s = str(v).strip()
    x = to_num(s)
    if x is not None and 10000 < x < 100000:
        return dt.date(1899, 12, 30) + dt.timedelta(days=int(x))
    m = re.match(r"(\d{4})[-./](\d{1,2})[-./](\d{1,2})", s)
    if m:
        return dt.date(int(m[1]), int(m[2]), int(m[3]))
    m = re.match(r"(\d{4})[-./](\d{1,2})$", s)
    if m:  # 월 값은 그 달의 말일로 본다
        y, mo = int(m[1]), int(m[2])
        nxt = dt.date(y + (mo == 12), mo % 12 + 1, 1)
        return nxt - dt.timedelta(days=1)
    return None


def eid(v):
    s = str(v).strip()
    return s[:-2] if s.endswith(".0") else s


def month_key(d):
    return d.year * 12 + d.month - 1


def mean(xs):
    xs = [x for x in xs if x is not None]
    return sum(xs) / len(xs) if xs else None


# ---------------------------------------------------------------- 1. 질문 정의 / 입력 점검
def resolve_as_of(wb, arg):
    found = {}
    for r in wb.get("개요", []):
        if r.get("항목") == "기준일":
            found["개요.기준일"] = to_date(r.get("내용"))
    asofs = {to_date(r.get("as_of")) for r in wb["v_employees_current"] if r.get("as_of")}
    asofs.discard(None)
    if len(asofs) > 1:
        raise Stop(f"v_employees_current.as_of 값이 여러 개입니다: {sorted(asofs)}")
    if asofs:
        found["v_employees_current.as_of"] = asofs.pop()
    vals = {v for v in found.values() if v}
    if arg:
        t = to_date(arg)
        if vals and vals != {t}:
            raise Stop(f"지정한 기준일 {t}와 파일의 기준일 { {k: str(v) for k, v in found.items()} }이 다릅니다. 파일이 맞는 달 것인지 확인하세요.")
        return t
    if len(vals) > 1:
        raise Stop(f"파일 내 기준일이 서로 다릅니다: {found}")
    if not vals:
        raise Stop("기준일을 찾을 수 없습니다. --as-of YYYY-MM-DD 로 지정하세요.")
    return vals.pop()


def check_schema(wb):
    problems = []
    for sh, cols in REQUIRED.items():
        if sh not in wb:
            problems.append(f"필수 시트 없음: {sh}")
            continue
        have = set(wb[sh][0].keys()) if wb[sh] else set()
        miss = [c for c in cols if c not in have]
        if miss:
            problems.append(f"{sh} 필수 컬럼 없음: {miss}")
    if problems:
        raise Stop("; ".join(problems))


# ---------------------------------------------------------------- 2. 데이터 이해 / 입력 정제
def scoring_view(wb):
    """점수 계산에 쓸 사본을 만든다: 민감 속성·미래 시점 컬럼과 제외 시트, 병가 신청 행을 뺀다."""
    view, log = {}, []
    for sh, rows in wb.items():
        if sh in SCORING_EXCLUDED_SHEETS:
            log.append(("시트 제외", sh, SCORING_EXCLUDED_SHEETS[sh]))
            continue
        cols = set(rows[0].keys()) if rows else set()
        sens = sorted(c for c in cols if c.lower() in SENSITIVE_COLS)
        fut = sorted(c for c in cols if c.lower() in FUTURE_COLS)
        if sens:
            log.append(("민감 컬럼 제거", sh, ", ".join(sens)))
        if fut:
            log.append(("미래 시점 컬럼 제거", sh, ", ".join(fut)))
        drop = set(sens) | set(fut)
        new = [{k: v for k, v in r.items() if k not in drop} for r in rows]
        if sh == "hr_leave_requests" and "leave_type" in cols:
            before = len(new)
            new = [r for r in new if "병가" not in str(r.get("leave_type", ""))]
            if before - len(new):
                log.append(("병가 신청 행 제외", sh, f"{before - len(new)}행"))
        view[sh] = new
    return view, log


def cutoff_filter(wb, T, quality, leak_log):
    """모든 이벤트 시트를 T 이전으로 자른다. 잘라낸 행 수와 최대 사용 날짜를 기록(V1)."""
    clean = {}
    for sh, col in DATED:
        rows = wb.get(sh)
        if rows is None:
            leak_log.append({"시트": sh, "날짜컬럼": col, "전체행": 0, "제외행(기준일 이후)": 0,
                             "날짜없음 제외": 0, "사용 최대날짜": "-", "판정": "시트 없음(지표 미사용)"})
            continue
        if rows and col not in rows[0]:
            leak_log.append({"시트": sh, "날짜컬럼": col, "전체행": len(rows), "제외행(기준일 이후)": 0,
                             "날짜없음 제외": len(rows), "사용 최대날짜": "-", "판정": "날짜 컬럼 없음 → 시트 미사용"})
            clean[sh] = []
            continue
        keep, after, nodate, maxd = [], [], 0, None
        for r in rows:
            d = to_date(r.get(col))
            if d is None:
                nodate += 1
                continue
            if d > T:
                after.append(r)
                continue
            if sh == "hr_personnel_actions" and "퇴사" in str(r.get("action_type", "")):
                continue  # 퇴사 발령은 날짜와 무관하게 항상 제외
            r = dict(r)
            r["_d"] = d
            keep.append(r)
            maxd = d if maxd is None or d > maxd else maxd
        # 보조 날짜(기록일)도 기준일 이후면 제외
        if sh == "hr_compensation_history" and keep and "recorded_at" in keep[0]:
            before = len(keep)
            keep = [r for r in keep if not to_date(r.get("recorded_at")) or to_date(r.get("recorded_at")) <= T]
            if before - len(keep):
                after.extend([None] * (before - len(keep)))
        clean[sh] = keep
        leak_log.append({"시트": sh, "날짜컬럼": col, "전체행": len(rows), "제외행(기준일 이후)": len(after),
                         "날짜없음 제외": nodate, "사용 최대날짜": str(maxd) if maxd else "-",
                         "판정": "통과" if (maxd is None or maxd <= T) else "위반"})
        if nodate:
            quality.append((f"{sh}: 날짜 없는 행", nodate, "기준일 판단 불가 → 제외"))
        clean[f"_after_{sh}"] = [r for r in after if r]
    if any(x["판정"] == "위반" for x in leak_log):
        raise Stop("기준일 이후 데이터가 지표 계산에 남아 있습니다(V1 위반).")
    return clean


def data_quality(wb, clean, emps, T, quality):
    # 키 중복
    ids = [eid(r["employee_id"]) for r in wb["v_employees_current"]]
    dup = len(ids) - len(set(ids))
    quality.append(("v_employees_current 사번 중복", dup, "중복 시 첫 행만 사용" if dup else "이상 없음"))
    names = [r.get("name") for r in wb["v_employees_current"] if r.get("name")]
    if names:
        nd = len(names) - len(set(names))
        quality.append(("동명이인(이름 중복) 건수", nd, "이름은 사용하지 않고 내부 키로만 결합"))
    att_keys = Counter((eid(r["employee_id"]), month_key(r["_d"])) for r in clean.get("v_attendance_monthly", []))
    quality.append(("근태 (사번, 월) 중복", sum(c - 1 for c in att_keys.values() if c > 1), "중복 월은 평균 사용"))
    # 입사 후 근태 결측 월 (최근 6개월)
    tk = month_key(T)
    miss = 0
    have = defaultdict(set)
    for (e, m) in att_keys:
        have[e].add(m)
    for e, r in emps.items():
        hk = month_key(r["hire"]) if r["hire"] else tk
        for m in range(max(hk, tk - 5), tk + 1):
            if m not in have[e]:
                miss += 1
    quality.append(("입사 후 근태 결측 월(최근 6개월)", miss, "0으로 채우지 않고 해당 지표 결측 처리"))
    # 보상 이력 이상
    comp = wb.get("hr_compensation_history", [])
    if comp:
        inv = sum(1 for r in comp if to_date(r.get("effective_to")) and to_date(r.get("effective_from"))
                  and to_date(r["effective_to"]) < to_date(r["effective_from"]))
        quality.append(("보상 이력 effective_to < effective_from", inv, "밴드 위치는 현재 연봉+최신 밴드로 계산"))
        byE = defaultdict(list)
        for r in comp:
            byE[eid(r["employee_id"])].append(r)
        bad = 0
        for rs in byE.values():
            h = [to_date(r["effective_from"]) for r in rs if r.get("change_reason") == "입사"]
            g = [to_date(r["effective_from"]) for r in rs if r.get("change_reason") != "입사"]
            if h and g and min(g) < h[0]:
                bad += 1
        quality.append(("정기인상 시작일이 입사 이력보다 빠름", bad, "데이터 원천 확인 요청"))
    # last_rating 교차검증 (유출 의심)
    latest = {}
    for r in clean.get("hr_performance_reviews", []):
        e = eid(r["employee_id"])
        if e not in latest or r["_d"] > latest[e][0]:
            latest[e] = (r["_d"], r.get("final_rating"))
    mism = sum(1 for e, r in emps.items() if r.get("last_rating") and e in latest and latest[e][1] != r["last_rating"])
    quality.append(("last_rating ≠ 기준일 이전 최신 확정평가", mism,
                    "불일치 시 last_rating은 미래 평가일 수 있음 → 사용 안 함(확정일 기준 평가만 사용)"))


# ---------------------------------------------------------------- 3. 대상자 / 지표
def build_population(wb, T, horizon):
    emps = {}
    for r in wb["v_employees_current"]:
        e = eid(r["employee_id"])
        if e in emps:
            continue
        status = r.get("employment_status", "")
        ced = to_date(r.get("contract_end_date"))
        emps[e] = {
            "division": r.get("division_name") or "-",
            "team": r.get("org_unit_name") or "-",
            "hire": to_date(r.get("hire_date")),
            "tenure": to_num(r.get("tenure_years")),
            "leave_granted": to_num(r.get("annual_leave_granted")),
            "leave_used": to_num(r.get("annual_leave_used")),
            "base": to_num(r.get("base_annual_krw10k")),
            "last_rating": r.get("last_rating"),
            "status": status,
            "on_leave": status == "휴직",
            "contract_end": bool(ced and ced <= T + dt.timedelta(days=horizon)),
            "excluded": status not in ("재직", "휴직"),
        }
        if emps[e]["tenure"] is None and emps[e]["hire"]:
            emps[e]["tenure"] = (T - emps[e]["hire"]).days / 365.25
    return emps


def build_features(clean, emps, T):
    tk = month_key(T)
    rec, prior = set(range(tk - 2, tk + 1)), set(range(tk - 5, tk - 2))
    F = {e: {} for e in emps}
    raw = defaultdict(dict)  # 근거 문장용 부가 정보

    att = defaultdict(lambda: defaultdict(list))
    for r in clean.get("v_attendance_monthly", []):
        e = eid(r["employee_id"])
        if e not in emps:
            continue
        mk = month_key(r["_d"])
        if emps[e]["hire"] and mk < month_key(emps[e]["hire"]):
            continue
        att[e][mk].append(r)
    for e in emps:
        def mon(keys, fn):
            vals = []
            for k in keys:
                rows = att[e].get(k)
                if rows:
                    vals.append(mean([fn(x) for x in rows]))
            return mean(vals) if len(vals) >= 2 else None
        ot = lambda x: to_num(x.get("overtime_hours"))
        la = lambda x: (to_num(x.get("late_count")) or 0) + (to_num(x.get("absent_days")) or 0)
        o_r, o_p = mon(rec, ot), mon(prior, ot)
        F[e]["ot_recent"] = o_r
        F[e]["ot_change"] = o_r - o_p if o_r is not None and o_p is not None else None
        l_r, l_p = mon(rec, la), mon(prior, la)
        F[e]["late_absent_change"] = l_r - l_p if l_r is not None and l_p is not None else None

    if "hr_oncall_shifts" in clean:
        cnt = Counter(eid(r["employee_id"]) for r in clean["hr_oncall_shifts"] if (T - r["_d"]).days < 91)
        for e in emps:
            F[e]["oncall_13w"] = cnt.get(e, 0)

    for e, r in emps.items():
        g, u = r["leave_granted"], r["leave_used"]
        F[e]["leave_use_rate"] = u / g if g and u is not None else None
    if "hr_leave_requests" in clean:
        rej = Counter(eid(r["employee_id"]) for r in clean["hr_leave_requests"]
                      if r.get("status") == "반려" and (T - r["_d"]).days < 183)
        for e in emps:
            F[e]["leave_rejected_6m"] = rej.get(e, 0)

    revs = defaultdict(list)
    for r in clean.get("hr_performance_reviews", []):
        if r.get("status") and r["status"] != "확정":
            continue
        revs[eid(r["employee_id"])].append(r)
    for e in emps:
        rs = sorted(revs.get(e, []), key=lambda x: x["_d"])
        sc = [RATING.get(str(x.get("final_rating")).strip()) for x in rs]
        sc = [s for s in sc if s]
        F[e]["rating_latest"] = sc[-1] if sc else None
        F[e]["rating_change"] = sc[-1] - sc[-2] if len(sc) >= 2 else None
        if len(sc) >= 2:
            raw[e]["rating_change"] = f"{RATING_INV[sc[-2]]}→{RATING_INV[sc[-1]]}"
        if sc:
            raw[e]["rating_latest"] = RATING_INV[sc[-1]]
        ss = to_num(rs[-1].get("self_score")) if rs else None
        F[e]["self_gap"] = ss - sc[-1] if ss is not None and sc else None

    if "hr_promotion_reviews" in clean:
        holds = Counter(eid(r["employee_id"]) for r in clean["hr_promotion_reviews"]
                        if str(r.get("result", "")).strip() not in ("승진", "승인", "통과", "합격"))
        for e in emps:
            F[e]["promo_holds"] = holds.get(e, 0)
    last_promo = {}
    for r in clean.get("hr_personnel_actions", []):
        if "승진" in str(r.get("action_type", "")):
            e = eid(r["employee_id"])
            last_promo[e] = max(last_promo.get(e, r["_d"]), r["_d"])
    for e, r in emps.items():
        base = last_promo.get(e) or r["hire"]
        F[e]["years_since_promo"] = (T - base).days / 365.25 if base else None

    if "hr_training_enrollments" in clean:
        hrs = defaultdict(float)
        for r in clean["hr_training_enrollments"]:
            if (T - r["_d"]).days < 183 and r.get("status", "수료") in ("수료", "완료"):
                hrs[eid(r["employee_id"])] += to_num(r.get("hours")) or 0
        for e in emps:
            F[e]["training_hours_6m"] = hrs.get(e, 0.0)

    comp = defaultdict(list)
    for r in clean.get("hr_compensation_history", []):
        comp[eid(r["employee_id"])].append(r)
    for e, r in emps.items():
        rs = sorted(comp.get(e, []), key=lambda x: x["_d"])
        if rs:
            cur = rs[-1]
            lo, hi = to_num(cur.get("band_min_krw10k")), to_num(cur.get("band_max_krw10k"))
            base = r["base"] or to_num(cur.get("base_annual_krw10k"))
            F[e]["band_position"] = (base - lo) / (hi - lo) if base is not None and lo is not None and hi and hi > lo else None
            raises = [to_num(x.get("change_pct")) for x in rs if x.get("change_reason") != "입사"]
            raises = [x for x in raises if x is not None]
            F[e]["last_raise_pct"] = raises[-1] if raises else None
        else:
            F[e]["band_position"] = None
            F[e]["last_raise_pct"] = None
        F[e]["tenure_years"] = r["tenure"]
    return F, raw


# ---------------------------------------------------------------- 4. 점수 / 등급
def points_matrix(F, cfg, pop):
    P = {e: {} for e in F}
    for ind in cfg["indicators"]:
        i, rule = ind["id"], ind["rule"]
        vals = sorted(F[e].get(i) for e in pop if F[e].get(i) is not None)
        for e in F:
            v = F[e].get(i)
            if v is None:
                P[e][i] = None
                continue
            t = rule["type"]
            if t in ("pct_ge", "pct_le"):
                if not vals:
                    P[e][i] = None
                    continue
                if t == "pct_ge":
                    pr = sum(1 for x in vals if x < v) / len(vals)  # 나보다 낮은 비율
                    p = 2 if pr >= rule["t2"] else 1 if pr >= rule["t1"] else 0
                else:
                    pr = sum(1 for x in vals if x <= v) / len(vals)  # 나 이하 비율
                    p = 2 if pr <= rule["t2"] else 1 if pr <= rule["t1"] else 0
            elif t == "ge":
                p = 2 if v >= rule["t2"] else 1 if v >= rule["t1"] else 0
            elif t == "le":
                p = 2 if v <= rule["t2"] else 1 if v <= rule["t1"] else 0
            elif t == "bands":
                p = next((b[2] for b in rule["bands"] if b[0] <= v < b[1]), 0)
            else:
                raise Stop(f"알 수 없는 규칙 유형: {t}")
            P[e][i] = p
    return P


def score_all(P, cfg, weights=None):
    w = weights or {ind["id"]: ind["weight"] for ind in cfg["indicators"]}
    S, miss = {}, {}
    total_w = sum(w.values())
    for e, row in P.items():
        num = den = 0.0
        for i, p in row.items():
            if p is None:
                continue
            num += w[i] * p
            den += w[i] * 2
        S[e] = round(100 * num / den, 1) if den else None
        miss[e] = 1 - (den / 2) / total_w if total_w else 1
    return S, miss


def assign_grades(S, eligible, cfg):
    g = cfg["grade"]
    sc = sorted((S[e] for e in eligible), reverse=True)
    n = len(sc)
    if not n:
        return {}, (None, None)
    kh = max(1, math.ceil(n * g["high_pct"]))
    km = max(kh, math.ceil(n * (g["high_pct"] + g["mid_pct"])))
    cut_h = max(sc[kh - 1], g["high_min_score"])
    cut_m = max(sc[km - 1], g["mid_min_score"])
    G = {}
    for e in eligible:
        G[e] = "상" if S[e] >= cut_h else "중" if S[e] >= cut_m else "하"
    return G, (cut_h, cut_m)


def reasons_for(e, P, F, raw, cfg, k=3):
    items = []
    for ind in cfg["indicators"]:
        p = P[e].get(ind["id"])
        if p:
            items.append((ind["weight"] * p, ind))
    items.sort(key=lambda x: -x[0])
    out = []
    for _, ind in items[:k]:
        v = F[e].get(ind["id"])
        if ind["id"] == "band_position" and v is not None and v < 0:
            out.append((ind["domain"], "연봉이 밴드 하한보다 낮음"))
            continue
        try:
            txt = ind["reason"].format(v=v, g=raw[e].get(ind["id"], ""))
        except (ValueError, TypeError):
            txt = f"{ind['label']}: {v}"
        out.append((ind["domain"], txt))
    return out


# ---------------------------------------------------------------- 검증 (라벨이 있을 때)
def auc(pos, neg):
    if not pos or not neg:
        return None
    wins = 0.0
    for p in pos:
        for q in neg:
            wins += 1 if p > q else 0.5 if p == q else 0
    return wins / (len(pos) * len(neg))


def validate(wb, T, emps, eligible, S, G, P, F, raw, cfg, clean, keys):
    out = []
    lab = {}
    for r in wb.get(LABEL_SHEET, []):
        v = to_num(r.get("left"))
        if v is not None:
            lab[eid(r["employee_id"])] = int(v)
    if not lab:
        return out, None
    pop = [e for e in eligible if e in lab]
    base = mean([lab[e] for e in pop]) or 0
    hi = [e for e in pop if G[e] == "상"]
    hm = [e for e in pop if G[e] in ("상", "중")]
    pos = [e for e in pop if lab[e] == 1]
    lift = (mean([lab[e] for e in hi]) / base) if hi and base else None
    recall = (sum(lab[e] for e in hm) / len(pos)) if pos else None
    a = auc([S[e] for e in pos], [S[e] for e in pop if lab[e] == 0])
    tg = cfg["targets"]
    out.append(("V3 변별력", "평가 대상 / 실제 퇴사(라벨)", f"{len(pop)}명 / {len(pos)}명 (기준 퇴사율 {base:.1%})", "-"))
    out.append(("V3 변별력", "'상' 그룹 퇴사율 ÷ 전체 퇴사율 (lift)",
                f"{lift:.2f}" if lift is not None else "계산 불가", "통과" if lift and lift >= tg["lift_high"] else "미달"))
    out.append(("V3 변별력", "상+중 그룹의 실제 퇴사자 포착률 (재현율)",
                f"{recall:.0%}" if recall is not None else "계산 불가",
                "통과" if recall is not None and recall >= tg["recall_high_mid"] else "미달"))
    out.append(("V3 변별력", "AUC (0.5=무작위)", f"{a:.3f}" if a is not None else "계산 불가", "참고"))
    # V4 반례
    fp = sorted([e for e in hi if lab[e] == 0], key=lambda e: -S[e])[:5]
    fn = sorted([e for e in pop if G[e] == "하" and lab[e] == 1], key=lambda e: S[e])[:5]
    for tag, grp in (("상인데 잔류", fp), ("하인데 퇴사", fn)):
        for e in grp:
            rs = "; ".join(t for _, t in reasons_for(e, P, F, raw, cfg)) or "가점 지표 없음"
            out.append(("V4 반례", f"{tag} {keys[e]} ({emps[e]['team']})", f"점수 {S[e]}", rs))
    # V5 방향성
    for ind in cfg["indicators"]:
        i = ind["id"]
        lp = mean([P[e][i] for e in pos if P[e][i] is not None])
        sp = mean([P[e][i] for e in pop if lab[e] == 0 and P[e][i] is not None])
        lv = mean([F[e].get(i) for e in pos])
        sv = mean([F[e].get(i) for e in pop if lab[e] == 0])
        if lp is None or sp is None:
            continue
        verdict = "가설 방향 일치" if lp > sp else "반대 방향(반례) → 가중치 재검토 후보" if lp < sp else "차이 없음"
        fmt = lambda x: "-" if x is None else f"{x:.2f}"
        out.append(("V5 방향성", ind["label"], f"평균 가점 퇴사 {lp:.2f} / 잔류 {sp:.2f} (원값 {fmt(lv)} / {fmt(sv)})", verdict))
    # V2 유출 민감도: 기준일 이후 기록 유무가 라벨과 연관되는가
    for sh, _ in DATED:
        after = clean.get(f"_after_{sh}", [])
        if not after:
            continue
        has = {eid(r["employee_id"]) for r in after if r.get("employee_id")}
        a_ = [lab[e] for e in pop if e in has]
        b_ = [lab[e] for e in pop if e not in has]
        msg = (f"기준일 이후 기록 있음 {len(a_)}명 퇴사율 {mean(a_) or 0:.0%} / 없음 {len(b_)}명 퇴사율 {mean(b_) or 0:.0%}")
        risky = b_ and a_ and abs((mean(b_) or 0) - (mean(a_) or 0)) > 0.2
        out.append(("V2 유출 민감도", f"{sh}: 기준일 이후 {len(after)}행", msg,
                    "유출 경로 확인됨 → 차단됨(사용 안 함)" if risky else "차단됨"))
    return out, {"lift": lift, "recall": recall, "auc": a, "base_rate": base, "positives": len(pos)}


def stability(P, cfg, eligible, G):
    s = cfg["stability"]
    rnd = random.Random(s["seed"])
    H = {e for e in eligible if G[e] == "상"}
    if not H:
        return None
    ov = []
    for _ in range(s["trials"]):
        w = {ind["id"]: ind["weight"] * rnd.uniform(1 - s["perturb"], 1 + s["perturb"]) for ind in cfg["indicators"]}
        S2, _ = score_all(P, cfg, w)
        G2, _ = assign_grades(S2, eligible, cfg)
        ov.append(len(H & {e for e in eligible if G2[e] == "상"}) / len(H))
    return sum(ov) / len(ov)


def fairness(wb, T, eligible, G, cfg):
    f = cfg["fairness"]
    info = {eid(r["employee_id"]): r for r in wb.get("hr_employees", [])}
    if not info:
        return [("V7 공정성", "hr_employees 시트 없음", "점검 불가", "-")]
    overall = mean([1 if G[e] == "상" else 0 for e in eligible]) or 0
    rows = []
    groups = defaultdict(lambda: defaultdict(list))
    for e in eligible:
        r = info.get(e, {})
        if r.get("sex"):
            groups["성별"][r["sex"]].append(e)
        b = to_date(r.get("birth_date"))
        if b:
            age = (T - b).days // 365
            lo = age // f["age_band_years"] * f["age_band_years"]
            groups["연령대"][f"{lo}~{lo + f['age_band_years'] - 1}세"].append(e)
    for dim, gs in groups.items():
        for name, es in sorted(gs.items()):
            if len(es) < f["min_group"]:
                rows.append(("V7 공정성", f"{dim}={name}", f"{len(es)}명 (표본 부족, 비율 미표시)", "-"))
                continue
            rate = mean([1 if G[e] == "상" else 0 for e in es])
            ratio = rate / overall if overall else 0
            rows.append(("V7 공정성", f"{dim}={name}", f"{len(es)}명, '상' 비율 {rate:.0%} (전체 대비 {ratio:.2f}배)",
                         "검토 필요" if ratio > f["max_ratio"] else "통과"))
    return rows


# ---------------------------------------------------------------- 조직 / 설문
def survey_by_team(wb, T, emps, cfg):
    sv = [(to_date(r.get("closed_at")), r.get("survey_id")) for r in wb.get("hr_surveys", [])]
    sv = [x for x in sv if x[0] and x[0] <= T]
    if not sv or "hr_survey_answers" not in wb:
        return {}, None
    closed, sid = max(sv)
    qs = {r["question_id"]: r for r in wb.get("hr_survey_questions", []) if r.get("survey_id") == sid}
    vals = defaultdict(lambda: defaultdict(list))
    resp = defaultdict(set)
    allv = defaultdict(list)
    for r in wb["hr_survey_answers"]:
        q = qs.get(r.get("question_id"))
        e = eid(r.get("employee_id", ""))
        v = to_num(r.get("value"))
        if not q or e not in emps or v is None:
            continue
        t = emps[e]["team"]
        vals[t][q["dimension"]].append(v)
        resp[t].add(e)
        allv[q["dimension"]].append(v)
    comp_avg = {d: mean(v) for d, v in allv.items()}
    scale = {q["dimension"]: q.get("scale", "") for q in qs.values()}
    res = {}
    for t, dims in vals.items():
        if len(resp[t]) < cfg["survey_min_respondents"]:
            res[t] = "응답자 5명 미만(미표시)"
            continue
        weak = []
        for d, v in dims.items():
            gap = mean(v) - comp_avg[d]
            thr = -1.0 if "nps" in scale.get(d, "") else -0.3
            if gap <= thr:
                weak.append(f"{d}({gap:+.1f})")
        res[t] = ", ".join(weak) if weak else "전사 평균 수준"
    return res, f"{sid} ({closed})"


def org_table(emps, eligible, S, G, P, F, cfg, survey):
    tcfg = cfg["team"]
    teams = defaultdict(list)
    for e, r in emps.items():
        if not r["excluded"]:
            teams[(r["division"], r["team"])].append(e)
    stats = {}
    for k, es in teams.items():
        el = [e for e in es if e in eligible]
        stats[k] = {
            "n": len(es), "n_el": len(el),
            "cnt": Counter(G.get(e, "") for e in el),
            "ratio": (sum(1 for e in el if G[e] == "상") / len(el)) if el else 0,
            "mean": mean([S[e] for e in el]),
            "el": el,
        }
    big = [k for k, s in stats.items() if s["n_el"] >= tcfg["min_size"]]
    means = sorted((stats[k]["mean"] for k in big), reverse=True)
    cut = means[max(0, math.ceil(len(means) * tcfg["high_mean_top_pct"]) - 1)] if means else None
    rows = []
    for k in sorted(stats, key=lambda k: (-(stats[k]["ratio"]), -(stats[k]["mean"] or 0))):
        s = stats[k]
        if s["n_el"] < tcfg["min_size"]:
            rows.append([k[0], k[1], s["n"], "-", "-", "-", "-", "-", "표본 부족(5명 미만, 본부 합계에 포함)",
                         "-", survey.get(k[1], "-"), "-"])
            continue
        grade = ("상" if s["ratio"] >= tcfg["high_ratio"] or (cut is not None and s["mean"] >= cut)
                 else "중" if s["ratio"] >= tcfg["mid_ratio"] else "하")
        doms = Counter()
        for e in s["el"]:
            if G[e] in ("상", "중"):
                for d, _ in reasons_for(e, P, F, defaultdict(dict), cfg):
                    doms[d] += 1
        top = ", ".join(f"{d}({c})" for d, c in doms.most_common(2)) or "-"
        acts = "; ".join(cfg["actions"][d] for d, _ in doms.most_common(1))
        if grade == "상":
            acts = (acts + "; " if acts else "") + cfg["actions"]["팀"]
        rows.append([k[0], k[1], s["n"], s["cnt"]["상"], s["cnt"]["중"], s["cnt"]["하"],
                     round(s["ratio"], 3), round(s["mean"], 1) if s["mean"] is not None else "-", grade,
                     top, survey.get(k[1], "-"), acts or "-"])
    div = defaultdict(list)
    for k, s in stats.items():
        div[k[0]].extend(s["el"])
    drows = []
    for d, el in sorted(div.items()):
        if not el:
            continue
        c = Counter(G[e] for e in el)
        drows.append([d, "(본부 합계)", len(el), c["상"], c["중"], c["하"],
                      round(c["상"] / len(el), 3), round(mean([S[e] for e in el]), 1), "-", "-", "-", "-"])
    return rows + drows, stats


# ---------------------------------------------------------------- 출력 / PII 점검
def tenure_band(y):
    if y is None:
        return "-"
    for lo, hi, name in ((0, 1, "1년 미만"), (1, 3, "1~3년"), (3, 5, "3~5년"), (5, 8, "5~8년")):
        if lo <= y < hi:
            return name
    return "8년 이상"


def pii_scan(paths, wb):
    ids = {eid(r["employee_id"]) for r in wb["v_employees_current"]}
    names = {r.get("name") for r in wb["v_employees_current"] if r.get("name")}
    names |= {r.get("name") for r in wb.get("hr_employees", []) if r.get("name")}
    hits = []
    for p in paths:
        txt = all_text(p) if p.endswith(".xlsx") else open(p, encoding="utf-8").read()
        for tok in ids:
            if re.search(rf"(?<![0-9A-Za-z]){re.escape(tok)}(?![0-9A-Za-z])", txt):
                hits.append((os.path.basename(p), "사번"))
                break
        for nm in names:
            if nm and len(nm) >= 2 and nm in txt:
                hits.append((os.path.basename(p), "이름"))
                break
    return hits


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--as-of")
    ap.add_argument("--config", default=DEFAULT_CONFIG)
    ap.add_argument("--keymap", help="(선택) 가명키↔사번 매핑을 결과 폴더 밖 비공개 경로에 저장")
    a = ap.parse_args()
    cfg = json.load(open(a.config, encoding="utf-8"))
    os.makedirs(a.out, exist_ok=True)
    quality, leak_log = [], []
    try:
        wb = read_workbook(a.input)          # 원본: 라벨 검증·공정성 집계·식별정보 검사에만 사용
        sv, excl_log = scoring_view(wb)      # 점수 입력: 민감·미래 정보 제거본
        check_schema(sv)
        T = resolve_as_of(sv, a.as_of)
        clean = cutoff_filter(sv, T, quality, leak_log)
    except Stop as ex:
        print(json.dumps({"status": "stopped", "reason": str(ex)}, ensure_ascii=False))
        sys.exit(2)

    emps = build_population(sv, T, cfg["horizon_days"])
    data_quality(sv, clean, emps, T, quality)
    F, raw = build_features(clean, emps, T)
    below = sum(1 for e in F if F[e].get("band_position") is not None and F[e]["band_position"] < 0)
    quality.append(("현재 연봉이 밴드 하한 미만", below, "근거에 '밴드 하한보다 낮음'으로 표시, 보상 담당 확인 권장"))
    scored = [e for e, r in emps.items() if not r["excluded"] and not r["on_leave"]]
    P = points_matrix(F, cfg, scored)
    S, miss = score_all(P, cfg)
    for e, r in emps.items():
        if r["on_leave"] or r["excluded"]:
            S[e] = None
    hold = {e for e in scored if S[e] is None or miss[e] > cfg["missing_hold_ratio"]}
    eligible = [e for e in scored if not emps[e]["contract_end"] and e not in hold]
    G, (cut_h, cut_m) = assign_grades(S, eligible, cfg)

    # 가명키: 점수 내림차순 순번. 사번/이름은 결과에 쓰지 않는다.
    # 동점자는 기준일+사번의 SHA-256 순으로 정렬한다. hash()는 실행마다 값이 바뀌어(PYTHONHASHSEED)
    # 같은 입력에서도 가명키가 달라졌다. 이 방식은 같은 입력이면 항상 같은 키를 주고, 사번 순서는 드러내지 않는다.
    def tie(e):
        return hashlib.sha256(f"{T}|{e}".encode("utf-8")).hexdigest()
    order = sorted([e for e in emps if not emps[e]["excluded"]],
                   key=lambda e: (-(S[e] if S.get(e) is not None else -1), tie(e)))
    keys = {e: f"R-{i+1:03d}" for i, e in enumerate(order)}

    def grade_of(e):
        if emps[e]["on_leave"]:
            return "미산정(휴직)"
        if e in hold:
            return "판단 보류(데이터 부족)"
        if emps[e]["contract_end"]:
            return "별도(90일 내 계약종료 예정)"
        return G[e]

    indiv = []
    for e in order:
        r = emps[e]
        rs = [] if r["on_leave"] else reasons_for(e, P, F, raw, cfg)
        doms = []
        for d, _ in rs:
            if d not in doms:
                doms.append(d)
        flags = [f for f, c in (("휴직(복직 시 면담)", r["on_leave"]), ("계약종료 예정", r["contract_end"]),
                                ("근속 3개월 미만", r["tenure"] is not None and r["tenure"] < 0.25)) if c]
        nmiss = sum(1 for v in P[e].values() if v is None) if e in P else "-"
        indiv.append([keys[e], r["division"], r["team"], tenure_band(r["tenure"]),
                      S.get(e) if not r["on_leave"] else "-", grade_of(e),
                      *(t for _, t in rs), *([""] * (3 - len(rs))),
                      " / ".join(cfg["actions"][d] for d in doms) or "-",
                      ", ".join(flags) or "-", nmiss])

    survey, survey_name = survey_by_team(sv, T, emps, cfg)
    org_rows, tstats = org_table(emps, eligible, S, G, P, F, cfg, survey)
    vrows, metrics = validate(wb, T, emps, eligible, S, G, P, F, raw, cfg, clean, keys)
    stab = stability(P, cfg, eligible, G)
    vrows.append(("V6 안정성", f"가중치 ±{cfg['stability']['perturb']:.0%} 무작위 변경 {cfg['stability']['trials']}회",
                  f"'상' 명단 평균 유지율 {stab:.0%}" if stab is not None else "'상' 없음",
                  "통과" if stab is not None and stab >= cfg["stability"]["min_overlap"] else "검토 필요"))
    vrows += fairness(wb, T, eligible, G, cfg)
    excl_rows = [("V1 시점 일관성" if ("미래" in kind or sh == LABEL_SHEET) else "V0 민감정보 제외",
                  f"{kind}: {sh}", detail, "점수 입력에서 제외됨") for kind, sh, detail in excl_log]
    vrows = sorted(excl_rows, key=lambda r: r[0]) + vrows
    vrows.append(("V8 표본 한계", "평가 대상 / 팀 규모",
                  f"{len(eligible)}명, 팀 {min((s['n_el'] for s in tstats.values()), default=0)}~{max((s['n_el'] for s in tstats.values()), default=0)}명",
                  "표본이 작아 월별 변동이 큼. 순위는 상대적 우선순위로만 해석"))

    # ---------- 3줄 요약 + 요약 보고서
    cnt = Counter(G[e] for e in eligible)
    n = len(eligible)
    hot = [r for r in org_rows if r[8] == "상"][:3]
    dom_cnt = Counter()
    for e in eligible:
        if G[e] in ("상", "중"):
            for d, _ in reasons_for(e, P, F, raw, cfg)[:1]:
                dom_cnt[d] += 1
    top_dom = dom_cnt.most_common(1)[0] if dom_cnt else None
    line1 = (f"기준일 {T} 평가 대상 {n}명 중 퇴직 위험 상 {cnt['상']}명({cnt['상']/n:.0%}), "
             f"중 {cnt['중']}명, 하 {cnt['하']}명입니다." if n else "평가 대상이 없습니다.")
    line2 = ("주의 팀: " + ", ".join(f"{r[0]} {r[1]}(평균 {r[7]}점, 상 {r[3]}·중 {r[4]} / {r[3]+r[4]+r[5]}명)" for r in hot) + "."
             if hot else "팀 등급 '상'에 해당하는 팀은 없습니다.")
    line3 = (f"상·중 그룹의 가장 흔한 위험 근거는 '{top_dom[0]}'({top_dom[1]}명)이며, 권장 조치는 "
             f"{cfg['actions'][top_dom[0]]}입니다." if top_dom else "두드러진 위험 근거 영역이 없습니다.")
    tag = f"{T}기준"
    xlsx_path = os.path.join(a.out, f"HR리스크_{tag}.xlsx")
    md_path = os.path.join(a.out, f"HR리스크_요약_{tag}.md")

    notice = ("본 결과는 직원 지원(케어) 목적 전용입니다. 평가·보상·승진·배치·징계 등 불이익 판단의 근거로 사용하지 않습니다. "
              "개인 식별 정보(이름·사번)는 포함하지 않았습니다.")
    meaning = ("점수(0~100)는 퇴사 확률(%)이 아닙니다. 이번 달 대상자 중 HR이 우선적으로 확인해야 할 순서를 정하기 위한 "
               "상대 점수입니다. 예: 40점은 '퇴사 확률 40%'가 아니라 '먼저 살펴볼 대상'이라는 뜻이며, 다른 달·다른 회사의 점수와 직접 비교하지 않습니다.")
    guide = [
        ["사용 원칙", notice],
        ["점수의 의미", meaning],
        ["시점 기준", f"{T} 이전에 확정·발생한 정보만 사용 (이후 근태·평가·퇴사 기록은 제외)"],
        ["민감 정보", "성별·나이·혼인·거주지·학력·국적, 병가, 설문 응답/미응답 여부는 점수 입력에서 제외"],
        ["예측 질문", f"기준일({T}) 재직자 중 {T + dt.timedelta(days=1)}~{T + dt.timedelta(days=cfg['horizon_days'])} 사이 자발적 퇴사 위험이 상대적으로 높은 직원·팀"],
        ["입력 파일", os.path.basename(a.input)],
        ["규칙 버전", cfg["version"]],
        ["등급 기준", f"상: 상위 {cfg['grade']['high_pct']:.0%} 그리고 {cut_h}점 이상 / 중: 다음 {cfg['grade']['mid_pct']:.0%} 그리고 {cut_m}점 이상 / 하: 나머지"],
        ["가명키", "R-번호는 이번 실행에서만 유효한 순번입니다(점수 내림차순). 달마다 바뀌며 사번과 무관합니다."],
        ["3줄 요약", f"1) {line1}\n2) {line2}\n3) {line3}"],
    ]
    summary = [["구분", "인원"], ["평가 대상(등급 산정)", n], ["상", cnt["상"]], ["중", cnt["중"]], ["하", cnt["하"]],
               ["별도(90일 내 계약종료 예정)", sum(1 for e in scored if emps[e]["contract_end"])],
               ["미산정(휴직)", sum(1 for e in emps.values() if e["on_leave"])],
               ["판단 보류(데이터 부족)", len(hold)]]
    ind_sheet = [[ind["domain"], ind["id"], ind["label"], ind["weight"], json.dumps(ind["rule"], ensure_ascii=False),
                  mean([P[e][ind["id"]] for e in eligible if P[e][ind["id"]] is not None])]
                 for ind in cfg["indicators"]]
    ind_sheet = [r[:5] + [round(r[5], 2) if r[5] is not None else "-"] for r in ind_sheet]
    leak_rows = [[x["시트"], x["날짜컬럼"], x["전체행"], x["제외행(기준일 이후)"], x["날짜없음 제외"], x["사용 최대날짜"], x["판정"]]
                 for x in leak_log]

    write_workbook(xlsx_path, [
        ("안내", ["항목", "내용"], guide),
        ("요약", summary[0], summary[1:]),
        ("개인별_리스크", ["가명키", "본부", "팀", "근속구간", "확인 우선순위 점수(확률 아님)", "등급", "근거1", "근거2", "근거3",
                         "권장 조치", "플래그", "결측 지표 수"], indiv),
        ("조직별_리스크", ["본부", "팀", "인원", "상", "중", "하", "상 비율", "평균 점수", "팀 등급",
                         "주요 근거 영역(인원)", f"설문 약점 차원({survey_name or '설문 없음'})", "권장 조치"], org_rows),
        ("판단근거_지표정의", ["영역", "지표ID", "지표", "가중치", "점수 규칙(0/1/2점)", "평가대상 평균 가점"], ind_sheet),
        ("검증", ["단계", "항목", "결과", "판정/비고"], [list(r) for r in vrows]),
        ("V1_유출차단", ["시트", "날짜컬럼", "전체행", "제외행(기준일 이후)", "날짜없음 제외", "사용 최대날짜", "판정"], leak_rows),
        ("데이터_품질", ["점검 항목", "건수", "처리"], [list(q) for q in quality]),
    ])

    def fmt(x, p=False):
        return "-" if x is None else (f"{x:.0%}" if p else f"{x:.2f}")
    md = [f"# HR 퇴직 위험 요약 ({T} 기준)", "",
          f"> {notice}", "",
          "## 3줄 요약", "", f"1. {line1}", f"2. {line2}", f"3. {line3}", "",
          "## 점수의 의미", "", f"**{meaning}**", "",
          "## 주의가 필요한 팀", "",
          "| 본부 | 팀 | 상 비율 | 평균 점수 | 주요 근거 영역 | 설문 약점 | 권장 조치 |", "|---|---|---:|---:|---|---|---|"]
    for r in [r for r in org_rows if r[8] in ("상", "중")][:5]:
        md.append(f"| {r[0]} | {r[1]} | {r[6]:.0%} | {r[7]} | {r[9]} | {r[10]} | {r[11]} |")
    md += ["", "## 개인 위험 근거 분포 (상·중 그룹, 1순위 근거 기준)", ""]
    for d, c in dom_cnt.most_common():
        md.append(f"- {d}: {c}명 → {cfg['actions'][d]}")
    md += ["", "개인별 명단·근거는 엑셀 `개인별_리스크` 시트(가명키)에서 확인합니다.", "",
           "## 검증 결과", ""]
    if metrics:
        md.append(f"- 변별력(라벨 있음): lift {fmt(metrics['lift'])}, 상+중 재현율 {fmt(metrics['recall'], True)}, "
                  f"AUC {fmt(metrics['auc'])} (기준 퇴사율 {metrics['base_rate']:.1%}, 퇴사 {metrics['positives']}명)")
        tg = cfg["targets"]
        if (metrics["lift"] or 0) < tg["lift_high"] or (metrics["recall"] or 0) < tg["recall_high_mid"]:
            md.append(f"- ⚠️ **변별력 기준 미달** (목표: lift ≥ {tg['lift_high']}, 재현율 ≥ {tg['recall_high_mid']:.0%}). "
                      "이번 등급은 참고용으로만 쓰고, 규칙·가중치 재검토가 필요합니다.")
        rev = [r[1] for r in vrows if r[0] == "V5 방향성" and r[3].startswith("반대")]
        if rev:
            md.append(f"- 가설과 반대로 나온 지표(반례): {', '.join(rev)} → 다음 버전에서 가중치 재검토 후보")
    else:
        md.append("- 라벨(퇴사 결과)이 없어 변별력 검증은 생략했습니다. 90일 후 실제 결과로 사후 검증하세요.")
    md.append(f"- 유출 차단(V1): 기준일 이후 행 {sum(x['제외행(기준일 이후)'] for x in leak_log)}건 제외, 위반 0건")
    md.append(f"- 안정성(V6): 가중치 ±{cfg['stability']['perturb']:.0%} 변경 시 '상' 명단 유지율 {fmt(stab, True)}")
    fw = [r for r in vrows if r[0] == "V7 공정성" and r[3] == "검토 필요"]
    md.append(f"- 공정성(V7): " + ("검토 필요 " + ", ".join(r[1] for r in fw) if fw
                                  else f"전체 대비 {cfg['fairness']['max_ratio']}배 초과 집단 없음"))
    md += ["", "## 한계", "",
           "- 상관관계 기반의 상대 순위이며 퇴사 확률·인과를 뜻하지 않습니다. 퇴사 사유(이직·개인 사정)는 데이터에 없습니다.",
           "- 팀 규모가 작아 월별 변동이 큽니다. 5명 미만 팀은 등급을 매기지 않았습니다.",
           f"- 데이터 품질 이슈 {sum(1 for q in quality if isinstance(q[1], int) and q[1] > 0)}건은 엑셀 `데이터_품질` 시트를 확인하세요.",
           "", f"_규칙 버전 {cfg['version']} · 생성 {dt.date.today()}_", ""]
    with open(md_path, "w", encoding="utf-8") as fh:
        fh.write("\n".join(md))

    hits = pii_scan([xlsx_path, md_path], wb)
    if hits:
        for p in (xlsx_path, md_path):
            os.remove(p)
        print(json.dumps({"status": "pii_detected", "hits": hits}, ensure_ascii=False))
        sys.exit(3)

    if a.keymap:
        kp = os.path.abspath(a.keymap)
        if os.path.commonpath([kp, os.path.abspath(a.out)]) == os.path.abspath(a.out):
            print("경고: --keymap 은 결과 폴더 밖이어야 합니다. 매핑을 저장하지 않았습니다.", file=sys.stderr)
        else:
            with open(kp, "w", encoding="utf-8-sig") as fh:
                fh.write("가명키,employee_id\n" + "".join(f"{keys[e]},{e}\n" for e in order))

    print(json.dumps({
        "status": "ok", "as_of": str(T), "eligible": n, "grades": dict(cnt),
        "contract_end": summary[5][1], "on_leave": summary[6][1], "hold": len(hold),
        "cutoffs": [cut_h, cut_m], "hot_teams": [f"{r[0]} {r[1]}" for r in hot],
        "top_reason_domain": top_dom[0] if top_dom else None, "metrics": metrics, "stability": stab,
        "excluded_after_asof_rows": sum(x["제외행(기준일 이후)"] for x in leak_log),
        "outputs": [xlsx_path, md_path], "three_lines": [line1, line2, line3], "score_meaning": meaning,
        "excluded_inputs": [f"{k}: {s_} ({d})" for k, s_, d in excl_log],
    }, ensure_ascii=False, default=str))


if __name__ == "__main__":
    main()
