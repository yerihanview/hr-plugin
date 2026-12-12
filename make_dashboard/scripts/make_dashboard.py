"""hr-risk 결과 엑셀로 단일 HTML 대시보드 2종을 만든다.

  dashboard.html        HR 전용: 마스킹 이름 목록 + 로컬 메모
  dashboard_share.html  조직장 공유용: 조직 단위 정보만 (개인 데이터는 파일에 없음)

사용법:
  python make_dashboard.py --result 결과.xlsx [--source 원본.xlsx] [--keymap 매핑.csv] [--out 폴더]

종료 코드: 0 정상 · 2 입력/기준일/매핑 불일치로 중단 · 3 개인정보 점검 실패(생성 파일 삭제)
표준 출력 마지막 줄은 개인 식별 정보가 없는 요약 JSON이다.
"""
import argparse
import datetime as dt
import hashlib
import json
import os
import re
import secrets
import sys
from collections import Counter, defaultdict

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, HERE)
from xlsx_io import read_workbook  # noqa: E402
import hr_risk_core as core  # noqa: E402  (hr-risk/scripts/hr_risk.py 사본, 직접 수정하지 말고 원본을 복사)

RESULT_SHEETS = {"안내", "개인별_리스크", "조직별_리스크", "검증"}
SCORE_COL = "확인 우선순위 점수(확률 아님)"
RATING_INV = {5: "S", 4: "A", 3: "B", 2: "C", 1: "D"}


class Stop(Exception):
    pass


def num(v):
    return core.to_num(v)


def r1(x, n=1):
    return None if x is None else round(x, n)


def mean(xs):
    return core.mean(xs)


# ------------------------------------------------------------------ 결과 엑셀
def read_result(path):
    wb = read_workbook(path)
    miss = RESULT_SHEETS - set(wb)
    if miss:
        raise Stop(f"hr-risk 결과 엑셀이 아닙니다(시트 없음: {', '.join(sorted(miss))}).")
    guide = {r.get("항목"): r.get("내용", "") for r in wb["안내"]}
    m = re.search(r"\d{4}-\d{2}-\d{2}", guide.get("시점 기준", "") + " " + guide.get("예측 질문", ""))
    if not m:
        raise Stop("결과 엑셀 '안내' 시트에서 기준일을 찾을 수 없습니다.")
    as_of = core.to_date(m.group())
    summary = {r.get("구분"): int(num(r.get("인원")) or 0) for r in wb.get("요약", [])}
    people = wb["개인별_리스크"]
    orgs = wb["조직별_리스크"]
    return wb, guide, as_of, summary, people, orgs


def name_warning(path):
    b = os.path.basename(path)
    if re.match(r"HR리스크_\d{4}-\d{2}-\d{2}기준\.xlsx$", b) or re.match(r"퇴직위험_결과_\d{6}\.xlsx$", b):
        return None
    return f"파일명 '{b}'이 표준 이름과 달라 시트 구성으로 결과 파일임을 확인했습니다."


# ------------------------------------------------------------------ 원본 재계산 (표시용 실제 지표, 매핑 검증용)
def from_source(path, rules):
    wb = read_workbook(path)
    sv, _ = core.scoring_view(wb)
    try:
        core.check_schema(sv)
        T = core.resolve_as_of(sv, None)
        clean = core.cutoff_filter(sv, T, [], [])
    except core.Stop as ex:
        raise Stop(f"원본 인사데이터 점검 실패: {ex}")
    emps = core.build_population(sv, T, rules["horizon_days"])
    F, raw = core.build_features(clean, emps, T)
    scored = [e for e, r in emps.items() if not r["excluded"] and not r["on_leave"]]
    P = core.points_matrix(F, rules, scored)
    S, miss = core.score_all(P, rules)
    for e, r in emps.items():
        if r["on_leave"] or r["excluded"]:
            S[e] = None
    hold = {e for e in scored if S[e] is None or miss[e] > rules["missing_hold_ratio"]}
    eligible = [e for e in scored if not emps[e]["contract_end"] and e not in hold]
    names = {core.eid(r["employee_id"]): r.get("name") or "" for r in wb["v_employees_current"]}
    all_names = {n for n in names.values() if n} | {r.get("name") for r in wb.get("hr_employees", []) if r.get("name")}
    return {"wb": wb, "sv": sv, "T": T, "clean": clean, "emps": emps, "F": F, "raw": raw, "P": P, "S": S,
            "eligible": eligible, "names": names, "all_names": all_names,
            "all_ids": {core.eid(r["employee_id"]) for r in wb["v_employees_current"]}}


def read_keymap(path):
    km = {}
    with open(path, encoding="utf-8-sig") as fh:
        head = fh.readline().strip().split(",")
        if head[:2] != ["가명키", "employee_id"]:
            raise Stop("매핑 파일 형식이 다릅니다(첫 줄: 가명키,employee_id).")
        for line in fh:
            p = line.strip().split(",")
            if len(p) >= 2 and p[0]:
                km[p[0]] = core.eid(p[1])
    return km


def verify_keymap(km, people, src, rules):
    """매핑이 이 결과 엑셀과 같은 실행에서 나왔는지 확인한다: 팀·점수·근거1이 모두 일치해야 한다.
    (입력 파일이 조금만 달라도 가명키 순번이 바뀌므로, 다른 실행의 매핑은 이름을 엉뚱한 사람에게 붙인다)"""
    bad = 0
    for p in people:
        k = p["가명키"]
        e = km.get(k)
        if not e or e not in src["emps"]:
            bad += 1
            continue
        em = src["emps"][e]
        if em["team"] != p["팀"] or em["division"] != p["본부"]:
            bad += 1
            continue
        sc = num(p.get(SCORE_COL))
        if sc is not None and src["S"].get(e) is not None and abs(sc - src["S"][e]) > 0.05:
            bad += 1
            continue
        if sc is not None and p.get("근거1"):
            rs = core.reasons_for(e, src["P"], src["F"], src["raw"], rules)
            if not rs or rs[0][1] != p["근거1"]:
                bad += 1
    return bad


# ------------------------------------------------------------------ 표시 보조
def mask_name(n):
    n = (n or "").strip()
    if not n:
        return "-"
    if len(n) == 1:
        return "*"
    if len(n) == 2:
        return n[0] + "*"
    return n[0] + "*" * (len(n) - 2) + n[-1]


def mask_id(e):
    return "***" + e[-4:] if len(e) >= 7 else "*" * max(0, len(e) - 2) + e[-2:]


def grade_class(g):
    return g if g in ("상", "중", "하") else "별도"


def memo_salt(cfg_dir):
    p = os.path.join(cfg_dir, "memo_salt.txt")
    try:
        if os.path.exists(p):
            return open(p, encoding="utf-8").read().strip()
        s = secrets.token_hex(16)
        with open(p, "w", encoding="utf-8") as fh:
            fh.write(s)
        return s
    except OSError:
        return "make_dashboard-default-salt"


HEAT_COLS = [
    # id, 그룹, 라벨, 위험 방향(+1 높을수록 위험, -1 낮을수록 위험), 단위
    ("ot_recent", "업무량", "연장근로 월평균", 1, "h"),
    ("leave_use_rate", "업무량", "연차 사용률", -1, "%"),
    ("oncall_13w", "업무량", "13주 온콜", 1, "회"),
    ("rating_latest", "성과·보상", "평가 등급 평균", -1, "rating"),
    ("last_raise_pct", "성과·보상", "정기인상률", -1, "%p"),
    ("band_position", "성과·보상", "밴드 내 위치", -1, "%"),
    ("promo_holds", "성장", "승진 보류", 1, "회"),
    ("training_hours_6m", "성장", "6개월 교육", -1, "h"),
]


def survey_dims(src, rules, groups):
    """기준일 이전 마감된 최근 설문의 차원별 (그룹 평균 - 전사 평균). 응답자 5명 미만 그룹은 None."""
    wb, T, emps = src["sv"], src["T"], src["emps"]
    sv = [(core.to_date(r.get("closed_at")), r.get("survey_id")) for r in wb.get("hr_surveys", [])]
    sv = [x for x in sv if x[0] and x[0] <= T]
    if not sv or "hr_survey_answers" not in wb:
        return None, "기준일 이전에 마감된 설문이 없어 표시할 수 없습니다."
    closed, sid = max(sv)
    qs = {r["question_id"]: r for r in wb.get("hr_survey_questions", []) if r.get("survey_id") == sid}
    per = defaultdict(lambda: defaultdict(list))
    allv = defaultdict(list)
    for r in wb["hr_survey_answers"]:
        q = qs.get(r.get("question_id"))
        e = core.eid(r.get("employee_id", ""))
        v = num(r.get("value"))
        if q and e in emps and v is not None:
            per[e][q["dimension"]].append(v)
            allv[q["dimension"]].append(v)
    dims = sorted(allv)
    comp = {d: mean(allv[d]) for d in dims}
    out = {}
    for g, es in groups.items():
        resp = [e for e in es if e in per]
        if len(resp) < rules["survey_min_respondents"]:
            out[g] = None
            continue
        out[g] = {d: r1(mean([v for e in resp for v in per[e].get(d, [])]) - comp[d], 2)
                  if any(per[e].get(d) for e in resp) else None for d in dims}
    scale = {q["dimension"]: q.get("scale", "") for q in qs.values()}
    return {"name": f"{sid} (마감 {closed})", "dims": dims, "scale": scale, "vals": out}, None


def build_heat(src, rules, cfg):
    emps, F, el = src["emps"], src["F"], src["eligible"]
    min_n = cfg["min_group_size"]
    teams, divs = defaultdict(list), defaultdict(list)
    for e in el:
        teams[(emps[e]["division"], emps[e]["team"])].append(e)
        divs[emps[e]["division"]].append(e)
    groups = {f"T|{d}|{t}": es for (d, t), es in teams.items()}
    groups.update({f"D|{d}": es for d, es in divs.items()})
    survey, survey_reason = survey_dims(src, rules, groups)

    def agg(es):
        return {c[0]: r1(mean([F[e].get(c[0]) for e in es]), 3) for c in HEAT_COLS}
    comp = agg(el)
    rows = []
    for d in sorted(divs):
        for (dd, t), es in sorted(teams.items()):
            if dd != d:
                continue
            small = len(es) < min_n
            rows.append({"div": d, "team": t, "isDiv": False, "n": len(es), "small": small,
                         "vals": None if small else agg(es),
                         "sv": None if small or not survey else survey["vals"].get(f"T|{d}|{t}")})
        rows.append({"div": d, "team": "(본부 합계)", "isDiv": True, "n": len(divs[d]), "small": False,
                     "vals": agg(divs[d]), "sv": survey["vals"].get(f"D|{d}") if survey else None})
    cols = [{"id": c[0], "group": c[1], "label": c[2], "dir": c[3], "unit": c[4]} for c in HEAT_COLS]
    return {"cols": cols, "rows": rows, "avg": comp,
            "survey": {"name": survey["name"], "dims": survey["dims"]} if survey else None,
            "surveyReason": survey_reason}


def build_trend(src, cfg):
    T, emps, el = src["T"], src["emps"], set(src["eligible"])
    months_n = cfg["trend_months"]
    tk = core.month_key(T)
    keys = list(range(tk - months_n + 1, tk + 1))
    per = defaultdict(lambda: defaultdict(list))
    for r in src["clean"].get("v_attendance_monthly", []):
        e = core.eid(r["employee_id"])
        v = num(r.get("overtime_hours"))
        if e in el and v is not None:
            per[core.month_key(r["_d"])][e].append(v)
    have = [k for k in keys if per.get(k)]
    if not have:
        return None, "기준일 이전 근태 기록이 없어 추이를 표시할 수 없습니다."
    keys = [k for k in keys if k >= have[0]]
    labels = [f"{k // 12}-{k % 12 + 1:02d}" for k in keys]
    min_n = cfg["min_group_size"]

    def series(members):
        out = []
        for k in keys:
            vs = [mean(per[k][e]) for e in members if e in per[k]]
            out.append(r1(mean(vs), 2) if len(vs) >= min_n else None)
        return out
    teams, divs = defaultdict(list), defaultdict(list)
    for e in el:
        teams[(emps[e]["division"], emps[e]["team"])].append(e)
        divs[emps[e]["division"]].append(e)
    ser = [{"div": d, "team": None, "vals": series(es)} for d, es in sorted(divs.items())]
    ser += [{"div": d, "team": t, "vals": series(es)} for (d, t), es in sorted(teams.items()) if len(es) >= min_n]
    small = sorted(f"{d} {t}" for (d, t), es in teams.items() if len(es) < min_n)
    return {"months": labels, "company": series(list(el)), "series": ser, "smallTeams": small}, None


# ------------------------------------------------------------------ 검증 / 상세
def parse_validation(wb, targets):
    rows = wb["검증"]
    v3 = [r for r in rows if r.get("단계") == "V3 변별력"]
    lift = next((r.get("결과") for r in v3 if "lift" in r.get("항목", "")), None)
    rec = next((r.get("결과") for r in v3 if "재현율" in r.get("항목", "")), None)
    if not v3:
        banner = {"level": "nolabel", "text": "퇴사 결과(라벨)가 아직 없어 변별력 검증 전입니다. 90일 뒤 실제 결과로 사후 검증이 필요합니다."}
    elif any(r.get("판정/비고") == "미달" for r in v3):
        banner = {"level": "fail", "text": f"변별력 기준 미달 (lift {lift} / 상+중 재현율 {rec}, 목표 lift ≥ {targets['lift_high']} · 재현율 ≥ {targets['recall_high_mid']:.0%}). "
                                          "이번 등급은 참고용으로만 보세요. 상세는 ⑤ 상세 분석 정보를 확인하세요."}
    else:
        banner = {"level": "ok", "text": ""}
    fair = [r.get("항목") for r in rows if r.get("단계") == "V7 공정성" and r.get("판정/비고") == "검토 필요"]
    return banner, fair


def table_of(wb, sheet):
    rows = wb.get(sheet, [])
    if not rows:
        return None
    head = list(rows[0].keys())
    return {"head": head, "rows": [[r.get(h, "") for h in head] for r in rows]}


# ------------------------------------------------------------------ 개인정보 점검
def pii_scan(path, ids, names, share_extra):
    txt = open(path, encoding="utf-8").read()
    hits = []
    for tok in ids:
        if re.search(rf"(?<![0-9A-Za-z]){re.escape(tok)}(?![0-9A-Za-z])", txt):
            hits.append("전체 사번")
            break
    for nm in names:
        if nm and len(nm) >= 2 and nm in txt:
            hits.append("전체 이름")
            break
    if share_extra:
        if re.search(r"R-\d{3}", txt):
            hits.append("가명키")
        for tok in share_extra:
            if tok in txt:
                hits.append("마스킹 이름/사번 일부")
                break
    if re.search(r"https?://|//cdn|<link\b|@import|\bsrc=", txt, re.I):
        hits.append("외부 리소스 참조")
    return hits


# ------------------------------------------------------------------ main
def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--result", required=True, help="hr-risk 결과 엑셀 (필수)")
    ap.add_argument("--source", help="같은 달 원본 인사데이터 엑셀 (선택)")
    ap.add_argument("--keymap", help="hr-risk --keymap 으로 만든 가명키↔사번 CSV (선택, 이름 마스킹 표시에 필요)")
    ap.add_argument("--out", help="출력 폴더 (기본: make_dashboard/output/YYYYMM)")
    ap.add_argument("--config", default=os.path.join(ROOT, "config", "dashboard.json"))
    ap.add_argument("--rules", default=os.path.join(ROOT, "config", "hr_risk_rules.json"),
                    help="결과를 만든 hr-risk의 rules.json (매핑 검증용)")
    a = ap.parse_args()
    cfg = json.load(open(a.config, encoding="utf-8"))
    rules = json.load(open(a.rules, encoding="utf-8"))
    notes = []

    def stop(msg):
        print(json.dumps({"status": "stopped", "reason": msg}, ensure_ascii=False))
        sys.exit(2)

    try:
        wb, guide, T, summary, people, orgs = read_result(a.result)
    except Stop as ex:
        stop(str(ex))
    w = name_warning(a.result)
    if w:
        notes.append(w)

    src = None
    reasons = {}
    if a.source:
        try:
            src = from_source(a.source, rules)
        except Stop as ex:
            stop(str(ex))
        if src["T"] != T:
            stop(f"기준일 불일치: 결과 엑셀 {T}, 원본 인사데이터 {src['T']}. 같은 달 파일인지 확인하세요.")
    else:
        msg = "원본 인사데이터가 제공되지 않아 표시할 수 없습니다."
        reasons.update(metrics=msg + " 등급과 판단 근거 문장만 표시합니다.", heat=msg, trend=msg)

    km, km_ok = None, False
    if a.keymap:
        if not src:
            reasons["names"] = "매핑 파일은 있지만 원본 인사데이터가 없어 이름을 확인할 수 없습니다. 가명키로 표시합니다."
        else:
            try:
                km = read_keymap(a.keymap)
            except (Stop, OSError) as ex:
                stop(f"매핑 파일을 읽을 수 없습니다: {ex}")
            if rules.get("version") != guide.get("규칙 버전"):
                reasons["names"] = (f"결과의 규칙 버전({guide.get('규칙 버전')})과 검증용 규칙({rules.get('version')})이 달라 "
                                    "매핑을 검증할 수 없습니다. 가명키로 표시합니다(--rules 로 맞는 rules.json 지정).")
                km = None
            else:
                bad = verify_keymap(km, people, src, rules)
                if bad:
                    stop(f"매핑 파일이 이 결과 엑셀과 같은 실행에서 만들어지지 않았습니다(불일치 {bad}명). "
                         "hr-risk를 --keymap 과 함께 다시 실행해 결과 엑셀과 매핑을 한 쌍으로 만드세요.")
                km_ok = True
    elif "names" not in reasons:
        reasons["names"] = "가명키 매핑 파일이 없어 이름·사번 대신 이번 실행의 가명키로 표시합니다."
    if src and not km_ok:
        reasons["metrics"] = "가명키 매핑이 없어 개인별 실제 지표를 연결할 수 없습니다. 전사 평균과 조직 지표만 표시합니다."

    banner, fair = parse_validation(wb, rules["targets"])
    salt = memo_salt(os.path.join(ROOT, "config"))

    # ---- 개인 목록 (HR 전용)
    avg = None
    if src:
        F, el = src["F"], src["eligible"]
        avg = {"ot": r1(mean([F[e].get("ot_recent") for e in el]), 1),
               "rating": r1(mean([F[e].get("rating_latest") for e in el]), 2),
               "raise": r1(mean([F[e].get("last_raise_pct") for e in el]), 2)}
    plist, share_tokens = [], set()
    for p in people:
        k = p["가명키"]
        e = km.get(k) if km_ok else None
        row = {"k": k, "div": p["본부"], "team": p["팀"], "tb": p.get("근속구간", "-"),
               "score": num(p.get(SCORE_COL)), "grade": p["등급"], "gc": grade_class(p["등급"]),
               "r": [p.get(c) for c in ("근거1", "근거2", "근거3") if p.get(c)],
               "act": p.get("권장 조치", "-"), "flags": p.get("플래그", "-"),
               "nm": None, "id4": None, "m": None,
               "mk": hashlib.sha256((salt + e).encode()).hexdigest()[:16] if e else f"{k}@{T}"}
        if e:
            row["nm"], row["id4"] = mask_name(src["names"].get(e)), mask_id(e)
            share_tokens |= {row["nm"], row["id4"]}
            f = src["F"].get(e, {})
            rl = f.get("rating_latest")
            row["m"] = {"ot": r1(f.get("ot_recent"), 1), "rating": RATING_INV.get(rl) if rl else None,
                        "ratingN": rl, "raise": r1(f.get("last_raise_pct"), 1)}
        plist.append(row)

    # ---- 조직 표
    survey_col = next((c for c in (orgs[0].keys() if orgs else []) if c.startswith("설문 약점")), None)
    olist = []
    for o in orgs:
        small = str(o.get("팀 등급", "")).startswith("표본") or o.get("상") in ("-", "")
        olist.append({"div": o["본부"], "team": o["팀"], "isDiv": o["팀"] == "(본부 합계)",
                      "n": int(num(o.get("인원")) or 0), "h": int(num(o.get("상")) or 0), "m": int(num(o.get("중")) or 0),
                      "l": int(num(o.get("하")) or 0), "ratio": num(o.get("상 비율")), "mean": num(o.get("평균 점수")),
                      "grade": o.get("팀 등급", "-"), "small": small, "doms": o.get("주요 근거 영역(인원)", "-"),
                      "survey": o.get(survey_col, "-") if survey_col else "-", "act": o.get("권장 조치", "-")})

    heat = trend = None
    if src:
        heat = build_heat(src, rules, cfg)
        trend, tr = build_trend(src, cfg)
        if tr:
            reasons["trend"] = tr
        if heat.get("surveyReason"):
            reasons["survey"] = heat["surveyReason"]

    limits = [
        "점수는 상관관계 기반의 상대 순위이며 퇴사 확률이나 인과를 뜻하지 않습니다.",
        "퇴사 사유(이직·개인 사정 등)는 데이터에 없어 반영되지 않습니다.",
        f"팀 규모가 작아 월별 변동이 큽니다. {cfg['min_group_size']}명 미만 팀·집단은 집계를 표시하지 않습니다.",
        "화면 필터는 보이는 범위만 바꿉니다. 점수·등급·전사 평균은 결과 엑셀 기준 고정값입니다.",
    ]
    if fair:
        limits.append("공정성(V7) 검토 필요 집단: " + ", ".join(fair))
    limits += [v for v in reasons.values()]

    base = {
        "asOf": str(T), "ruleVersion": guide.get("규칙 버전", "-"), "generated": dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
        "resultFile": os.path.basename(a.result), "sourceFile": os.path.basename(a.source) if a.source else None,
        "meaning": guide.get("점수의 의미", ""), "policy": guide.get("사용 원칙", ""),
        "threeLines": [re.sub(r"^\d\)\s*", "", x) for x in guide.get("3줄 요약", "").split("\n") if x.strip()],
        "gradeRule": guide.get("등급 기준", ""),
        "summary": {"eligible": summary.get("평가 대상(등급 산정)", 0), "상": summary.get("상", 0), "중": summary.get("중", 0),
                    "하": summary.get("하", 0), "contract": summary.get("별도(90일 내 계약종료 예정)", 0),
                    "leave": summary.get("미산정(휴직)", 0), "hold": summary.get("판단 보류(데이터 부족)", 0)},
        "banner": banner, "orgs": olist, "heat": heat, "trend": trend, "reasons": reasons, "notes": notes,
        "minN": cfg["min_group_size"], "colors": cfg["colors"], "memoStatuses": cfg["memo_statuses"],
        "details": {"indicators": table_of(wb, "판단근거_지표정의"), "validation": table_of(wb, "검증"),
                    "leak": table_of(wb, "V1_유출차단"), "quality": table_of(wb, "데이터_품질"), "limits": limits},
    }
    hr = dict(base, mode="hr", people=plist, avg=avg, memoByHash=km_ok)
    share = dict(base, mode="share", people=None, avg=avg, memoByHash=False)
    # 공유본: 개인 단위 정보 제거. 검증표의 반례(V4) 행은 가명키·개인 근거를 담고 있어 뺀다.
    sd = dict(base["details"])
    if sd["validation"]:
        sd["validation"] = {"head": sd["validation"]["head"],
                            "rows": [r for r in sd["validation"]["rows"] if not str(r[0]).startswith("V4")]}
    sd["limits"] = [l for l in base["details"]["limits"] if l not in (reasons.get("names"), reasons.get("metrics"))]
    share["details"] = sd
    share["reasons"] = {k: v for k, v in reasons.items() if k not in ("names", "metrics")}
    share["threeLines"] = base["threeLines"]

    out = a.out or os.path.join(ROOT, "output", T.strftime("%Y%m"))
    os.makedirs(out, exist_ok=True)
    tpl = open(os.path.join(ROOT, "templates", "dashboard_template.html"), encoding="utf-8").read()
    paths = []
    for data, fn, title in ((hr, "dashboard.html", "HR 퇴직 위험 대시보드 (HR 전용)"),
                            (share, "dashboard_share.html", "HR 퇴직 위험 대시보드 (조직 공유용)")):
        js = json.dumps(data, ensure_ascii=False, default=str).replace("</", "<\\/").replace("<!--", "<\\!--")
        html = tpl.replace("__TITLE__", title).replace("__DATA_JSON__", js)
        p = os.path.join(out, fn)
        with open(p, "w", encoding="utf-8") as fh:
            fh.write(html)
        paths.append(p)

    ids = src["all_ids"] if src else set()
    names = src["all_names"] if src else set()
    hits = {os.path.basename(paths[0]): pii_scan(paths[0], ids, names, None),
            os.path.basename(paths[1]): pii_scan(paths[1], ids, names, share_tokens or {"__none__"})}
    hits = {k: v for k, v in hits.items() if v}
    if hits:
        for p in paths:
            os.remove(p)
        print(json.dumps({"status": "pii_detected", "hits": hits}, ensure_ascii=False))
        sys.exit(3)

    print(json.dumps({
        "status": "ok", "as_of": str(T), "outputs": paths, "eligible": base["summary"]["eligible"],
        "grades": {g: base["summary"][g] for g in ("상", "중", "하")}, "banner": banner["level"],
        "with_source": bool(src), "names_masked": km_ok, "missing_reasons": reasons, "notes": notes,
        "pii_check": "통과 (전체 이름·사번 0건, 공유본 개인 데이터 0건, 외부 참조 0건)",
    }, ensure_ascii=False))


if __name__ == "__main__":
    main()
