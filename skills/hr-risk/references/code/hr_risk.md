# hr_risk.py 참고 코드

- 복원 위치: `{코드폴더}/scripts/hr_risk.py` (SKILL.md 0단계)
- 줄 수: 303줄. 아래 블록 안의 내용을 한 글자도 바꾸지 않고 그대로 저장한다.

```python
"""HR 퇴직 위험 순위 산출 (hr-risk 스킬).

사용: python hr_risk.py <인사데이터.xlsx> [--out 폴더] [--as-of YYYY-MM-DD]
- 기준일(as_of) 이후 기록은 전부 버린다 (미래 정보 누수 방지).
- 점수는 '먼저 확인할 순서'(0~100 백분위)이지 퇴사 확률이 아니다.
- 이름·사번·성별·나이·병가·설문 응답/미응답은 점수 입력에 쓰지 않는다.
"""
import argparse
import hashlib
import sys
from pathlib import Path

import pandas as pd

RATING = {"S": 5, "A": 4, "B": 3, "C": 2, "D": 1}

# (컬럼, 위험 방향: +1 = 클수록 위험, -1 = 작을수록 위험, 표시명)
# 점수에 쓰는 지표. 2026-04 샘플 가설 검증(AUC 0.55 이상 또는 0.45 이하로 방향 확인)으로 고름.
FEATURES = [
    ("근속연수", +1, "근속연수"),
    ("승진후경과월", +1, "마지막 승진(입사) 후 경과 개월"),
    ("인정근로증감h", -1, "월 인정근로시간 증감(최근3 vs 초기6개월)"),
    ("교육이수h", -1, "기준일까지 교육 이수 시간"),
    ("연차사용률", -1, "연차 사용률"),
    ("12개월_지각횟수", +1, "최근 12개월 지각 합계"),
    ("평가하락", +1, "최근 평가 하락폭"),
    ("인상후경과월", +1, "마지막 인상 후 경과 개월"),
]
# 점수에는 안 쓰지만 HR이 근거로 보는 지표 (가설 검증에서 방향이 약하거나 반대였음)
DISPLAY = [
    ("최근3개월_평균야근h", +1, "최근 3개월 평균 야근"),
    ("야근증가h", +1, "야근 증가폭(직전 3개월 대비)"),
    ("최근평가점수", -1, "최근 평가(S5~D1)"),
    ("최근인상률", -1, "최근 정기 인상률"),
    ("승진보류횟수", +1, "승진 보류 횟수"),
    ("밴드내위치", -1, "급여 밴드 내 위치"),
]
GRADE_CUT = (0.80, 0.50)  # 백분위 상위 20% = 상, 다음 30% = 중, 나머지 = 하


def pseudo_id(emp_id, as_of):
    # shortcut: 사번+기준일 해시라 사번 목록이 있으면 역추적 가능(가명처리, 익명화 아님). 외부 공유 시 개인 행 자체를 빼야 함.
    return "E-" + hashlib.sha256(f"{emp_id}|{as_of:%Y-%m-%d}".encode()).hexdigest()[:6].upper()


def load(path):
    if not Path(path).is_file():
        sys.exit(f"[중단] 입력 파일 없음: {path}. 파일 이름과 위치를 확인해 주세요.")
    x = pd.ExcelFile(path)
    need = ["v_employees_current", "v_attendance_monthly", "hr_performance_reviews",
            "hr_compensation_history", "hr_promotion_reviews"]
    missing = [s for s in need if s not in x.sheet_names]
    if missing:
        sys.exit(f"[중단] 필수 시트 없음: {missing}. 시트 이름을 확인해 주세요.")
    return {s: x.parse(s) for s in x.sheet_names}


def build_features(d, as_of):
    e = d["v_employees_current"].copy()
    asof_month = as_of.strftime("%Y-%m")

    # 근태: 기준월 이하만
    a = d["v_attendance_monthly"]
    a = a[a.pay_month <= asof_month]
    months = sorted(a.pay_month.unique())
    last3, prev3 = months[-3:], months[-6:-3]
    ot = a.pivot_table(index="employee_id", columns="pay_month", values="overtime_hours")
    feat = pd.DataFrame(index=e.employee_id)
    feat["최근3개월_평균야근h"] = ot[last3].mean(axis=1)
    feat["야근증가h"] = feat["최근3개월_평균야근h"] - ot[prev3].mean(axis=1)
    rh = a.pivot_table(index="employee_id", columns="pay_month", values="recognized_hours")
    feat["인정근로증감h"] = rh[last3].mean(axis=1) - rh[months[:6]].mean(axis=1)
    feat["12개월_지각횟수"] = a[a.pay_month.isin(months[-12:])].groupby("employee_id").late_count.sum()
    feat["근속연수"] = e.set_index("employee_id").tenure_years
    feat["연차사용률"] = (e.annual_leave_used / e.annual_leave_granted).round(2).values

    # 교육: 기준일까지 이수한 것만
    t = d.get("hr_training_enrollments")
    if t is not None:
        t = t[t.completed_at <= as_of]
        feat["교육이수h"] = t.groupby("employee_id").hours.sum()
        feat["교육이수h"] = feat["교육이수h"].fillna(0)
    else:
        feat["교육이수h"] = float("nan")  # pd.NA는 astype(float)에서 TypeError

    # 승진: 기준일까지의 인사발령 중 마지막 승진(없으면 입사)
    pa = d.get("hr_personnel_actions")
    if pa is not None:
        pa = pa[(pa.effective_date <= as_of) & pa.action_type.isin(["승진", "입사"])]
        feat["승진후경과월"] = ((as_of - pa.groupby("employee_id").effective_date.max()).dt.days / 30.4).round(1)
    else:
        feat["승진후경과월"] = float("nan")

    # 평가: 기준일까지 확정된 것만
    r = d["hr_performance_reviews"]
    r = r[(r.finalized_at <= as_of) & (r.status == "확정")].sort_values("finalized_at")
    r = r.assign(점수=r.final_rating.map(RATING))
    g = r.groupby("employee_id")["점수"]
    feat["최근평가점수"] = g.last()
    feat["평가하락"] = g.apply(lambda s: s.iloc[-2] - s.iloc[-1] if len(s) > 1 else 0)

    # 보상: 기준일까지 기록된 정기인상
    c = d["hr_compensation_history"]
    c = c[(c.recorded_at <= as_of) & (c.effective_from <= as_of)].sort_values("effective_from")
    raise_ = c[c.change_reason == "정기인상"].groupby("employee_id").last()
    feat["최근인상률"] = raise_.change_pct
    last_change = c.groupby("employee_id").effective_from.max()
    feat["인상후경과월"] = ((as_of - last_change).dt.days / 30.4).round(1)
    cur = c.groupby("employee_id").last()
    feat["밴드내위치"] = ((cur.base_annual_krw10k - cur.band_min_krw10k)
                      / (cur.band_max_krw10k - cur.band_min_krw10k)).clip(0, 1).round(2)

    # 승진: 기준일까지 결정된 보류
    p = d["hr_promotion_reviews"]
    p = p[(p.decided_at <= as_of) & (p.result == "보류")]
    feat["승진보류횟수"] = p.groupby("employee_id").size()
    feat["승진보류횟수"] = feat["승진보류횟수"].fillna(0)
    return e.set_index("employee_id"), feat


def score(feat):
    parts = []
    for col, sign, _ in FEATURES:
        s = feat[col].astype(float)
        if s.notna().sum() == 0:
            continue
        pr = s.rank(pct=True, ascending=(sign > 0))
        parts.append(pr.fillna(0.5))  # 값이 없으면 중립
    sc = pd.concat(parts, axis=1).mean(axis=1)
    pct = sc.rank(pct=True)
    grade = pd.cut(pct, [-1, GRADE_CUT[1], GRADE_CUT[0], 2], labels=["하", "중", "상"]).astype(str)
    return (pct * 100).round(1), grade


def reasons(row, feat_mean, feat_std):
    # 점수 지표 중 평균보다 위험 방향으로 0.8 표준편차 이상 벗어난 것, 큰 순서로 최대 3개
    hits = []
    for col, sign, label in FEATURES:
        v, m, sd = row[col], feat_mean[col], feat_std[col]
        if pd.isna(v) or pd.isna(m) or not sd:
            continue
        z = sign * (float(v) - m) / sd
        if z >= 0.8:
            hits.append((z, f"{label} {float(v):.1f} (평균 {m:.1f})"))
    return "; ".join(t for _, t in sorted(hits, reverse=True)[:3]) or "개별 두드러진 요인 없음 (여러 지표 소폭 누적)"


def auc(y, s):
    pos, neg = s[y == 1], s[y == 0]
    if len(pos) == 0 or len(neg) == 0:
        return float("nan")
    return float(((pos.values[:, None] > neg.values[None, :]).mean()
                  + 0.5 * (pos.values[:, None] == neg.values[None, :]).mean()))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("xlsx")
    ap.add_argument("--out", default=".")
    ap.add_argument("--as-of")
    args = ap.parse_args()
    d = load(args.xlsx)
    e = d["v_employees_current"]
    snaps = sorted(pd.to_datetime(e.as_of).unique())
    as_of = pd.Timestamp(args.as_of) if args.as_of else pd.Timestamp(snaps[-1])
    if args.as_of:
        # 근속·연차·재직상태는 직원 시트 스냅샷 값이라 다른 날짜로 다시 계산할 수 없다 → 그 날짜 스냅샷 행만 쓴다
        if as_of not in snaps:
            sys.exit(f"[중단] --as-of {as_of:%Y-%m-%d} 스냅샷이 직원 시트에 없음(있는 기준일: "
                     f"{', '.join(f'{x:%Y-%m-%d}' for x in map(pd.Timestamp, snaps))}). 그 날짜 기준 원본 파일로 실행한다.")
        d["v_employees_current"] = e = e[pd.to_datetime(e.as_of) == as_of]
    elif len(snaps) > 1:
        sys.exit(f"[중단] 직원 시트에 기준일이 여러 개: {[f'{pd.Timestamp(x):%Y-%m-%d}' for x in snaps]}")

    if e.employee_id.duplicated().any():  # 같은 사람이 두 번 순위에 오르면 등급 비율이 틀어진다
        sys.exit(f"[중단] 직원 시트 중복 사번 {int(e.employee_id.duplicated().sum())}건: 중복 행을 정리한 뒤 실행한다.")
    emp, feat = build_features(d, as_of)
    miss = feat.isna().mean().mul(100).round(1)
    print(f"[점검] 직원 {len(e)}명, 사번 중복 0건, 결측 10% 초과 지표: "
          + (", ".join(f"{k} {v}%" for k, v in miss[miss > 10].items()) or "없음"))
    feat["점수"], feat["위험등급"] = score(feat)
    cols = [c for c, _, _ in FEATURES + DISPLAY]
    mean, std = feat[cols].astype(float).mean(), feat[cols].astype(float).std()

    out = pd.DataFrame({
        "가명ID": [pseudo_id(i, as_of) for i in feat.index],
        "본부": emp.division_name, "팀": emp.org_unit_name, "직군": emp.job_family,
        "직급": emp.grade_title, "고용형태": emp.employment_type, "재직상태": emp.employment_status,
        "근속연수": emp.tenure_years,
        "위험등급": feat["위험등급"], "우선확인점수(순위,확률아님)": feat["점수"],
    })
    for col, _, _ in FEATURES + DISPLAY:
        out[col] = feat[col].astype(float).round(2)
    out["판단근거"] = [reasons(feat.loc[i], mean, std) for i in feat.index]
    end = emp.contract_end_date
    out["비고"] = ["; ".join(filter(None, [
        "계약만료 90일 내(자발적 퇴사와 별개)" if pd.notna(x) and x <= as_of + pd.Timedelta(days=90) else "",
        "휴직 중: 근태 지표가 낮게 잡혀 점수가 왜곡될 수 있음, 등급보다 복직 일정 확인 우선" if st == "휴직" else ""]))
        for x, st in zip(end, emp.employment_status)]
    out = out.sort_values("우선확인점수(순위,확률아님)", ascending=False)
    out.insert(0, "순위", range(1, len(out) + 1))

    org = out.groupby(["본부", "팀"]).agg(
        인원=("가명ID", "size"),
        상=("위험등급", lambda s: (s == "상").sum()), 중=("위험등급", lambda s: (s == "중").sum()),
        하=("위험등급", lambda s: (s == "하").sum()),
        평균점수=("우선확인점수(순위,확률아님)", "mean"),
        평균야근h=("최근3개월_평균야근h", "mean"), 평균인상률=("최근인상률", "mean"),
        평균평가=("최근평가점수", "mean"),
    ).round(2).reset_index()
    org["상비율%"] = (org["상"] / org["인원"] * 100).round(1)
    org["조직등급"] = pd.cut(org["상비율%"], [-1, 15, 30, 101], labels=["하", "중", "상"]).astype(str)
    org = org.sort_values(["상비율%", "평균점수"], ascending=False)

    # 검증: 라벨은 점수 계산에 쓰지 않고 사후 점검에만 사용
    val_rows, hyp_rows = [], []
    lab_sheet = next((s for s in d if "라벨" in s or "label" in s.lower()), None)
    if lab_sheet:
        lab = d[lab_sheet].set_index("employee_id")
        y = lab["left"].reindex(feat.index).fillna(0).astype(int)
        top = feat["위험등급"] == "상"
        val_rows = [
            ("검증 라벨", lab["label_definition"].iloc[0]),
            ("기준일 이후 90일 자발적 퇴사자", int(y.sum())),
            ("전체 퇴사율%", round(y.mean() * 100, 1)),
            ("'상' 등급 퇴사율%", round(y[top].mean() * 100, 1)),
            ("'상' 등급이 잡아낸 퇴사자 비율%", round(y[top].sum() / max(y.sum(), 1) * 100, 1)),
            ("AUC(0.5=무작위)", round(auc(y, feat["점수"]), 3)),
        ]
        used = {c for c, _, _ in FEATURES}
        for col, sign, label in FEATURES + DISPLAY:
            s = feat[col].astype(float).fillna(feat[col].astype(float).median()) * sign
            a_ = auc(y, s)
            hyp_rows.append({"가설": f"{label}: {'높을' if sign > 0 else '낮을'}수록 위험", "점수 사용": "O" if col in used else "X(표시만)",
                             "AUC": round(a_, 3), "판정": "지지" if a_ >= 0.55 else ("약함" if a_ >= 0.5 else "반대/기각")})
    else:
        val_rows = [("검증", "라벨 시트 없음: 사후 검증 생략 (다음 달 실제 퇴사로 확인 필요)")]

    n = len(out)
    cnt = out["위험등급"].value_counts()
    top_org = org.iloc[0]
    summary = [
        f"기준일 {as_of:%Y-%m-%d} 재직 {n}명 중 위험 '상' {cnt.get('상', 0)}명 · '중' {cnt.get('중', 0)}명 · '하' {cnt.get('하', 0)}명.",
        f"'상' 비율이 가장 높은 조직은 {top_org['본부']} {top_org['팀']}({top_org['상비율%']}%), '상' 등급에서 가장 두드러진 근거는 {top_driver(feat)}.",
        "점수는 퇴사 확률이 아니라 HR이 먼저 확인할 순서이며, 유지 우선순위(꼭 붙잡을 사람)는 HR이 별도로 판단한다.",
    ]
    meta = [
        ("기준일", f"{as_of:%Y-%m-%d}"), ("원본파일", Path(args.xlsx).name),
        ("사용 근태 월", f"{months_used(d, as_of)}"),
        ("제외한 미래 정보", "기준일 이후 근태 월, 기준일 이후 확정 평가, 퇴사 이력, 퇴사라벨(점수 계산에서 제외)"),
        ("제외한 민감 정보", "이름, 사번, 성별, 나이/생년월일, 혼인, 거주지, 병가, 설문 응답·미응답"),
        ("등급 기준", "점수 백분위 상위 20% = 상, 다음 30% = 중, 나머지 = 하"),
        ("조직 등급 기준", "팀 내 '상' 비율 30% 초과 = 상, 15% 초과 = 중"),
        ("점수 방식", "지표별 백분위(위험 방향)를 동일 가중 평균. 결측은 중립(0.5)."),
        ("점수 지표", ", ".join(l for _, _, l in FEATURES)),
        ("한계", "지표 선택에 같은 샘플의 퇴사 라벨을 썼으므로 검증 수치는 낙관적. 다음 달 실제 퇴사로 다시 확인할 것. 상관이지 인과 아님."),
    ]

    outdir = Path(args.out)
    outdir.mkdir(parents=True, exist_ok=True)
    fn = outdir / f"퇴직위험_결과_{as_of:%Y%m}.xlsx"
    if {"name", "employee_id", "이름", "사번"} & set(out.columns):  # 저장 전에 멈춰 파일이 남지 않게
        sys.exit("[중단] 식별 컬럼이 결과에 포함됨")
    with pd.ExcelWriter(fn) as w:
        pd.DataFrame({"요약": summary}).to_excel(w, sheet_name="요약", index=False)
        out.to_excel(w, sheet_name="직원별", index=False)
        org.to_excel(w, sheet_name="조직별", index=False)
        pd.DataFrame(val_rows, columns=["항목", "값"]).to_excel(w, sheet_name="검증", index=False)
        if hyp_rows:
            pd.DataFrame(hyp_rows).to_excel(w, sheet_name="가설검증", index=False)
        pd.DataFrame(meta, columns=["항목", "값"]).to_excel(w, sheet_name="메타", index=False)

    # 출력 개인정보 자체 점검
    print(f"[완료] {fn}")
    for s in summary:
        print(" -", s)
    for k, v in val_rows:
        print(f" * {k}: {v}")


def top_driver(feat):
    hi = feat[feat["위험등급"] == "상"]
    gaps = {}
    for col, sign, label in FEATURES:
        s = feat[col].astype(float)
        if s.std() and s.notna().any():
            gaps[label] = sign * (hi[col].astype(float).mean() - s.mean()) / s.std()
    top = sorted(gaps, key=gaps.get, reverse=True)[:2]
    return "·".join(top)


def months_used(d, as_of):
    m = sorted(d["v_attendance_monthly"].pay_month.unique())
    m = [x for x in m if x <= as_of.strftime("%Y-%m")]
    return f"{m[0]} ~ {m[-1]}"


if __name__ == "__main__":
    # 윈도우 cp949 콘솔(python -I 포함)에서 —·≥ 같은 문자 때문에 출력 중 멈추지 않게 한다
    for _s in (sys.stdout, sys.stderr):
        if hasattr(_s, "reconfigure"):
            _s.reconfigure(errors="replace")
    main()
```
