# validate.py 참고 코드

- 복원 위치: `{코드폴더}/scripts/validate.py` (SKILL.md 0단계)
- 줄 수: 133줄. 아래 블록 안의 내용을 한 글자도 바꾸지 않고 그대로 저장한다.

```python
"""hr-risk 검증: T1~T3(모드 C 회귀) + S1~S5(모드 S 구조). 기대값은 references/survival.md 2절·references/examples.md.

사용: python validate.py [--ab-inputs <T1~T3_결과.xlsx가 있는 폴더>] [--out 폴더]
- T1~T3: 입력은 코드 안에서 만든다(t_input). --ab-inputs를 주면 그 폴더의 xlsx를 대신 읽는다.
  날짜 열 없는 입력이 모드 C로 라우팅되는지 + 전체/미분류/고위험 비율이 기준값과 소수 첫째 자리까지 같은지.
- S1만 골든값(83.3%, 66.7%), S2~S5는 구조 검증.
결과는 validation_report.txt 로 저장. 하나라도 FAIL이면 exit 1.
"""
import argparse
import sys
from pathlib import Path

import numpy as np
import pandas as pd

sys.path.insert(0, str(Path(__file__).parent))
import survival as sv  # noqa: E402

T_EXPECT = {"T1": (4, 0, "50.0%"), "T2": (6, 2, "33.3%"), "T3": (3, 3, "0.0%")}
lines, fails = [], 0


def check(name, ok, detail):
    global fails
    fails += not ok
    lines.append(f"{name}: {'PASS' if ok else 'FAIL'} — {detail}")


def t_input(name):
    """교안 9-3 T1~T3 결과 표: T1 상2·중1·하1, T2 = T1 + 빈 등급 2명, T3 빈 등급 3명. 저장소에 xlsx를 두지 않으려고 코드로 만든다."""
    grades = {"T1": ["상", "상", "중", "하"], "T2": ["상", "상", "중", "하", None, None], "T3": [None, None, None]}[name]
    k = name[1]
    emp = pd.DataFrame({"행번호": range(1, len(grades) + 1), "가명ID": [f"E-T{k}{i:02d}" for i in range(1, len(grades) + 1)],
                        "본부": "A본부", "팀": "a팀", "위험등급": grades, "우선확인점수(순위,확률아님)": 50})
    return {"직원별": emp, "메타": pd.DataFrame({"항목": ["기준일"], "값": ["2026-04-30"]})}


def t_cases(folder=None):
    for name, exp in T_EXPECT.items():
        if folder:
            f = Path(folder) / f"{name}_결과.xlsx"
            if not f.exists():
                check(name, False, f"입력 없음: {f}")
                continue
            d = pd.read_excel(f, sheet_name=None)
        else:
            d = t_input(name)
        rep, _ = sv.prepare(d)
        g = d["직원별"]["위험등급"]
        total, unk = len(g), int(g.isna().sum() + (g.astype(str).str.strip() == "").sum())
        high = f"{(g == '상').sum() / total * 100:.1f}%" if total else "정의되지 않음"
        got = (total, unk, high)
        check(name, rep["mode"] == "C" and got == exp, f"모드 {rep['mode']}, 기대 {exp} / 결과 {got}")


def s1():
    # 6명: 3개월 1명, 6개월 1명 퇴직, C는 9개월에 검열, 나머지 3명은 12·12·15개월에 퇴직
    t = np.array([90, 180, 270, 365, 365, 450], float)
    e = np.array([1, 1, 0, 1, 1, 1])
    c = sv.km(t, e)
    s3, s6 = round(sv.surv_at(c, 90) * 100, 1), round(sv.surv_at(c, 180) * 100, 1)
    check("S1 검열·곡선", (s3, s6, int((e == 0).sum())) == (83.3, 66.7, 1), f"3개월 {s3}%, 6개월 {s6}%, 검열 {int((e == 0).sum())}건 (기대 83.3/66.7/1)")


def synth(n, lab_extra=None, left=None):
    as_of = pd.Timestamp("2026-04-30")
    emp = pd.DataFrame({"employee_id": range(n), "as_of": as_of, "hire_date": as_of - pd.Timedelta(days=400), "tenure_years": 1.1})
    lab = pd.DataFrame({"employee_id": range(n), "left_date": left if left is not None else pd.NaT,
                        "left_type": np.where(pd.notna(left), "자발적", None) if left is not None else None,
                        "observed_until": as_of + pd.Timedelta(days=365)})
    for k, v in (lab_extra or {}).items():
        lab[k] = v
    return {"v_employees_current": emp, "퇴사라벨": lab}


def s2():
    rep, _ = sv.prepare(synth(5))
    msg = sv.guard(rep)
    check("S2 전원 재직", rep["mode"] == "S" and rep["events"] == 0 and msg and "곡선 추정 불가" in msg, f"이벤트 {rep['events']}, 메시지: {msg}")


def s3():
    left = pd.Series([pd.Timestamp("2026-06-01"), pd.NaT, pd.NaT])
    rep, _ = sv.prepare(synth(3, {"퇴사사유": ["이직", None, None], "최종평가": ["B", None, None]}, left))
    ex = rep["excluded_cols"]
    check("S3 누출", {"퇴사사유", "최종평가"} <= set(ex), f"제외 목록 {ex}")


def s4():
    rng = np.random.default_rng(0)
    rows = []
    for coh, tenure, sign in (("≤2년", 1.0, +1), ("5~10년", 7.0, -1)):
        for i in range(60):
            h = 60 if i % 2 else 40
            hazard = 0.004 * (2.5 if (h == 60) == (sign > 0) else 1.0)
            tt = rng.exponential(1 / hazard)
            rows.append({"cohort": coh, "tenure_y": tenure, "주당근로h": h, "time": min(tt, 365.0), "event": int(tt <= 365)})
    df = pd.DataFrame(rows)
    df["cohort"] = pd.Categorical(df.cohort, categories=[c[2] for c in sv.COHORTS])
    dg = sv.diagnostic(df, df[["주당근로h"]])
    ch = dg["cohort"].dropna(subset=["HR(1SD)"]).set_index("코호트")["HR(1SD)"]
    flipped = (ch.get("≤2년", 1) - 1) * (ch.get("5~10년", 1) - 1) < 0
    warned = dg["cohort"]["경고"].str.contains("방향 반대").any()
    check("S4 코호트 역전", bool(flipped and warned), f"코호트 HR {ch.to_dict()}, 전체 HR {dg['cox']['HR(1단위)'].iloc[0]}, 경고 {warned}")


def s5():
    ok = sv.time_split("2017-12-31", "2022-01-01", 365)
    bad = sv.time_split("2021-12-31", "2022-01-01", 365)
    check("S5 갭", ok["경고"] == "" and "2018" in ok["갭(미사용)"] and bad["경고"] != "", f"정상 {ok} / 갭없음 경고 '{bad['경고']}'")


if __name__ == "__main__":
    # 윈도우 cp949 콘솔(python -I 포함)에서 —·≥ 같은 문자 때문에 출력 중 멈추지 않게 한다
    for _s in (sys.stdout, sys.stderr):
        if hasattr(_s, "reconfigure"):
            _s.reconfigure(errors="replace")
    ap = argparse.ArgumentParser()
    ap.add_argument("--ab-inputs", help="T1~T3_결과.xlsx 폴더. 없으면 코드 안 입력(t_input)을 쓴다")
    ap.add_argument("--out", default=".")
    a = ap.parse_args()
    t_cases(a.ab_inputs)
    for f in (s1, s2, s3, s4, s5):
        try:
            f()
        except Exception as ex:  # 검증 스크립트 자체 오류도 FAIL로 남긴다
            check(f.__name__.upper(), False, f"{type(ex).__name__}: {ex}")
    out = Path(a.out) / "validation_report.txt"
    out.parent.mkdir(parents=True, exist_ok=True)
    text = "\n".join(lines + [f"합계: {len(lines) - fails}/{len(lines)} PASS"])
    out.write_text(text, encoding="utf-8")
    print(text)
    sys.exit(1 if fails else 0)
```
