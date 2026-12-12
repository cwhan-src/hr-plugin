# selftest.py 참고 코드

- 복원 위치: `{코드폴더}/scripts/selftest.py` (SKILL.md 0단계)
- 줄 수: 96줄. 아래 블록 안의 내용을 한 글자도 바꾸지 않고 그대로 저장한다.

```python
"""make-dashboard 자체 점검: 빈 등급(T1~T3) 집계, 기준일 불일치 중단, 실무 대시보드(M1~M3).

사용: python selftest.py [<원본.xlsx> [<퇴직위험_결과_YYYYMM.xlsx> [<hr-risk 모드 S 출력 폴더>]]]   (통과하면 exit 0)
"""
import os
import re
import subprocess
import sys
import tempfile
from pathlib import Path

import pandas as pd

SCRIPT = Path(__file__).with_name("make_dashboard.py")
CASES = {  # 등급 목록 -> 기대값 (전체, 미분류, 고위험 비율)
    "T1": (["상", "상", "중", "하"], (4, 0, "50.0%")),
    "T2": (["상", "상", "중", "하", None, None], (6, 2, "33.3%")),
    "T3": ([None, None, None], (3, 3, "0.0%")),
}


def make_result(path, grades, as_of="2026-04-30"):
    df = pd.DataFrame({"순위": range(1, len(grades) + 1), "가명ID": [f"E-T{i}" for i in range(len(grades))],
                       "본부": "A", "팀": "a", "위험등급": grades, "우선확인점수(순위,확률아님)": 50})
    with pd.ExcelWriter(path) as w:
        df.to_excel(w, sheet_name="직원별", index=False)
        pd.DataFrame([["기준일", as_of]], columns=["항목", "값"]).to_excel(w, sheet_name="메타", index=False)


def main():
    fails = 0
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        for name, (grades, exp) in CASES.items():
            f = tmp / f"{name}.xlsx"
            make_result(f, grades)
            subprocess.run([sys.executable, str(SCRIPT), str(f), "--out", str(tmp / name)], check=True, capture_output=True)
            h = (tmp / name / "dashboard_share.html").read_text(encoding="utf-8")
            got = (int(re.search(r'전체 인원</div><div class="v">(\d+)명', h)[1]),
                   int(re.search(r'미분류</div><div class="v">(\d+)명', h)[1]),
                   re.search(r'고위험 비율\(상/전체\)</div><div class="v">([^<]+)', h)[1])
            ok = got == exp and ("위험이 없다는 뜻이 아닙니다" in h) == (name == "T3")  # 주의 문구는 전원 미분류일 때만
            fails += not ok
            print(f"{name}: 기대 {exp} / 결과 {got} -> {'PASS' if ok else 'FAIL'}")
        if len(sys.argv) > 1:  # 원본 인사데이터를 주면 기준일 불일치 중단도 점검
            f = tmp / "mismatch.xlsx"
            make_result(f, ["상"], as_of="1999-01-31")
            r = subprocess.run([sys.executable, str(SCRIPT), str(f), "--raw", sys.argv[1], "--out", str(tmp / "mm")],
                               capture_output=True, text=True, encoding="utf-8",
                               env={**os.environ, "PYTHONIOENCODING": "utf-8"})  # 윈도우 cp949 콘솔에서도 stderr를 utf-8로 받기
            ok = r.returncode != 0 and "기준일 불일치" in r.stderr
            fails += not ok
            print(f"기준일 불일치 중단: {'PASS' if ok else 'FAIL'}")
        if len(sys.argv) > 2:  # hr-risk 결과(모드 C)까지 주면 실무 대시보드(hr_metrics.py)도 점검
            fails += check_metrics(tmp, sys.argv[1], sys.argv[2], sys.argv[3] if len(sys.argv) > 3 else None)
    sys.exit(1 if fails else 0)


def check_metrics(tmp, raw, result, surv):
    """M1 모드 S 없음: 시간축 없음 배너·③ 사유 표시. M2 모드 S 있음: ③ 목록 행 수 = 모드 S 직원 수, 검증 라벨 미노출, 배너 없음.
    M3 같은 입력 두 번 실행 시 실행 시각 외 동일."""
    hm = Path(__file__).with_name("hr_metrics.py")
    env = {**os.environ, "PYTHONIOENCODING": "utf-8"}

    def run(out, s=None):
        cmd = [sys.executable, str(hm), "--raw", raw, "--result", result, "--out", str(out)] + (["--survival", s] if s else [])
        subprocess.run(cmd, check=True, capture_output=True, env=env)
        return next(Path(out).glob("dashboard_*.html")).read_text(encoding="utf-8")

    fails = 0
    h = run(tmp / "m1")
    ok = 'id="no-time"' in h and "표시 안 함: hr-risk 모드 S 결과" in h
    fails += not ok
    print(f"M1 모드 S 없음(배너·사유): {'PASS' if ok else 'FAIL'}")
    if surv:
        h = run(tmp / "m2", surv)
        card = next(Path(surv).glob("퇴직위험결과_*.xlsx"))
        n = len(pd.read_excel(card, sheet_name="직원별"))
        st = h[h.find('id="stab"'):]
        rows = len(re.findall(r'<tr data-d=', st[:st.find("</table>")]))
        ok = rows == n and 'id="no-time"' not in h and "실제(검증용)" not in h
        fails += not ok
        print(f"M2 모드 S 목록: 기대 {n}행 / 결과 {rows}행, 배너 없음·검증 라벨 미노출 -> {'PASS' if ok else 'FAIL'}")
    strip = lambda t: re.sub(r"\d{4}-\d\d-\d\d \d\d:\d\d:\d\d", "", t)
    ok = strip(run(tmp / "m3a", surv)) == strip(run(tmp / "m3b", surv))
    fails += not ok
    print(f"M3 재실행 동일: {'PASS' if ok else 'FAIL'}")
    return fails


if __name__ == "__main__":
    # 윈도우 cp949 콘솔(python -I 포함)에서 —·≥ 같은 문자 때문에 출력 중 멈추지 않게 한다
    for _s in (sys.stdout, sys.stderr):
        if hasattr(_s, "reconfigure"):
            _s.reconfigure(errors="replace")
    main()
```
