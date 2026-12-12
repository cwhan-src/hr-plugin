# survival.py 참고 코드

- 복원 위치: `{코드폴더}/scripts/survival.py` (SKILL.md 0단계)
- 줄 수: 473줄. 아래 블록 안의 내용을 한 글자도 바꾸지 않고 그대로 저장한다.

```python
"""hr-risk 모드 S(생존/시간축) 분석. 규칙 R-01~R-20·가드레일 G-01~G-12는 references/survival.md.

사용: python survival.py <인사데이터.xlsx> [--out 폴더] [--seed 42]
- 입력 스키마만 보고 모드를 정한다: 퇴사라벨(left_date, observed_until) + 입사일이 있으면 모드 S, 없으면 모드 C(hr_risk.py).
- 이벤트 = 기준일 이후 자발적 퇴사. 재직은 "아직 이벤트가 없는 상태"이고 관측 종료일에 검열(중도절단)한다.
  계약만료·비자발 퇴사는 그 날짜에 검열한다(경쟁위험은 구현하지 않음, 한계 시트에 기록).
- 확률은 모두 기준일부터의 누적 위험이다. 관측 기간을 넘는 시점(12·24개월)은 계산하지 않는다.
- 외부 생존분석 패키지 없이 numpy로 KM·log-rank·Cox(Breslow)·로지스틱을 구현했다(설치 패키지: pandas, numpy, openpyxl).
단계 함수: prepare → descriptive → diagnostic → predict → evaluate → report.
"""
import argparse
import math
import sys
from pathlib import Path

import numpy as np
import pandas as pd

sys.path.insert(0, str(Path(__file__).parent))
from hr_risk import FEATURES, auc, build_features, load, pseudo_id  # noqa: E402

LEAK_COLS = ["left", "left_any_90d", "left_any_180d", "left_date", "left_type", "퇴사일", "퇴사사유",
             "퇴사 후 평가", "최종면담", "퇴직정산", "최종평가"]
COHORTS = [(-0.01, 2, "≤2년"), (2, 5, "2~5년"), (5, 10, "5~10년"), (10, 99, "10년+")]
HORIZONS = [(3, 90), (6, 180), (12, 365), (24, 730)]  # (개월, 일) — 6개월은 관측 180일에 맞춤
MIN_EVENTS_MODEL, MIN_EVENTS_RSF = 10, 30


# ---------- 통계 기본 함수 ----------
def chi2_sf(x, df):
    """카이제곱 우측 꼬리 확률 (정수 자유도, scipy 없이)."""
    if x <= 0:
        return 1.0
    if df % 2 == 0:
        term, s = 1.0, 1.0
        for i in range(1, df // 2):
            term *= (x / 2) / i
            s += term
        return math.exp(-x / 2) * s
    s = math.erfc(math.sqrt(x / 2))
    term = math.sqrt(2 * x / math.pi) * math.exp(-x / 2)
    for k in range(1, (df - 1) // 2 + 1):
        s += term
        term *= x / (2 * k + 1)
    return min(1.0, s)


def norm_p(z):
    return math.erfc(abs(z) / math.sqrt(2))


def km(time, event):
    """Kaplan–Meier(product-limit). 반환: 이벤트 시각별 생존확률 DataFrame."""
    t, e = np.asarray(time, float), np.asarray(event, int)
    rows, s = [], 1.0
    for u in np.unique(t[e == 1]):
        n_risk, d = (t >= u).sum(), ((t == u) & (e == 1)).sum()
        s *= 1 - d / n_risk
        rows.append((u, n_risk, d, s))
    return pd.DataFrame(rows, columns=["time", "at_risk", "events", "survival"])


def surv_ci(time, event, t):
    """t 시점 KM 생존의 Greenwood 95% CI (lo, hi)."""
    tt, e = np.asarray(time, float), np.asarray(event, int)
    s, v = 1.0, 0.0
    for u in np.unique(tt[(e == 1) & (tt <= t)]):
        n, d = (tt >= u).sum(), ((tt == u) & (e == 1)).sum()
        s *= 1 - d / n
        v += d / (n * (n - d)) if n > d else 0.0
    se = s * np.sqrt(v)
    return max(0.0, s - 1.96 * se), min(1.0, s + 1.96 * se)


def surv_at(curve, t):
    c = curve[curve.time <= t]
    return 1.0 if c.empty else float(c.survival.iloc[-1])


def logrank(time, event, group):
    """k집단 log-rank. 반환 (chi2, df, p)."""
    t, e, g = np.asarray(time, float), np.asarray(event, int), np.asarray(group)
    levels = [x for x in pd.unique(g)]
    k = len(levels)
    if k < 2 or e.sum() == 0:
        return float("nan"), 0, float("nan")
    O_E, V = np.zeros(k), np.zeros((k, k))
    for u in np.unique(t[e == 1]):
        at = t >= u
        n = at.sum()
        d = ((t == u) & (e == 1)).sum()
        nj = np.array([(at & (g == lv)).sum() for lv in levels], float)
        dj = np.array([((t == u) & (e == 1) & (g == lv)).sum() for lv in levels], float)
        O_E += dj - d * nj / n
        if n > 1:
            V += d * (n - d) / (n - 1) * (np.diag(nj / n) - np.outer(nj, nj) / n**2)
    O_E, V = O_E[:-1], V[:-1, :-1]
    chi = float(O_E @ np.linalg.pinv(V) @ O_E)
    return chi, k - 1, chi2_sf(chi, k - 1)


def cox_fit(X, time, event, ridge=1e-4, iters=50):
    """Cox 비례위험 Newton-Raphson(Breslow 동점 처리). X는 표준화된 numpy 배열."""
    n, p = X.shape
    order = np.argsort(-time, kind="stable")
    X, t, e = X[order], time[order], event[order]
    beta = np.zeros(p)
    for _ in range(iters):
        r = np.exp(np.clip(X @ beta, -30, 30))
        S0, S1 = np.cumsum(r), np.cumsum(r[:, None] * X, axis=0)
        S2 = np.cumsum(r[:, None, None] * X[:, :, None] * X[:, None, :], axis=0)
        # 동점 시각은 같은 위험집합(그 시각 이상 전원)을 쓴다
        last = np.array([np.max(np.where(t == ti)[0]) for ti in t])
        S0, S1, S2 = S0[last], S1[last], S2[last]
        ev = e == 1
        grad = (X[ev] - S1[ev] / S0[ev, None]).sum(0) - ridge * beta
        H = -(S2[ev] / S0[ev, None, None] - (S1[ev, :, None] * S1[ev, None, :]) / S0[ev, None, None] ** 2).sum(0)
        H -= ridge * np.eye(p)
        step = np.linalg.solve(H, grad)
        beta -= step
        if np.abs(step).max() < 1e-8:
            break
    else:
        raise RuntimeError("ConvergenceWarning: Newton failed")
    cov = np.linalg.inv(-H)
    return beta, cov


def breslow_cumhaz(X, time, event, beta, t_eval):
    r = np.exp(X @ beta)
    return sum(1 / r[time >= u].sum() for u in time[(event == 1) & (time <= t_eval)])


def logistic_fit(X, y, ridge=1e-2, iters=100):
    Xb = np.c_[np.ones(len(X)), X]
    w = np.zeros(Xb.shape[1])
    for _ in range(iters):
        p = 1 / (1 + np.exp(-Xb @ w))
        g = Xb.T @ (y - p) - ridge * np.r_[0, w[1:]]
        H = -(Xb.T * (p * (1 - p))) @ Xb - ridge * np.diag(np.r_[0, np.ones(len(w) - 1)])
        step = np.linalg.solve(H, g)
        w -= step
        if np.abs(step).max() < 1e-8:
            break
    return w


def c_index(time, event, risk):
    """Harrell C-index: 먼저 퇴사한 사람의 위험이 더 높게 매겨진 쌍의 비율."""
    conc = tot = 0.0
    for i in np.where(event == 1)[0]:
        later = time > time[i]
        tot += later.sum()
        conc += (risk[i] > risk[later]).sum() + 0.5 * (risk[i] == risk[later]).sum()
    return conc / tot if tot else float("nan")


# ---------- 단계 1: prepare ----------
def prepare(d):
    """스키마 판별 → 모드 S/C, 생존 테이블, 데이터 점검. 지어내지 않고 없으면 사유를 남긴다."""
    lab_name = next((s for s in d if "라벨" in s or "label" in s.lower()), None)
    emp = d.get("v_employees_current")
    report = {"sheets": list(d), "label_sheet": lab_name}
    need = {"hire_date", "as_of"}
    if emp is None or not need <= set(emp.columns) or lab_name is None \
            or not {"left_date", "left_type", "observed_until"} <= set(d[lab_name].columns):
        report["mode"] = "C"
        report["why"] = "입사일·기준일·퇴사일·관측종료일 중 없는 열이 있어 시간축 분석 불가 → 모드 C(정적 분류)"
        return report, None
    if pd.to_datetime(emp.as_of).nunique() > 1:
        sys.exit("[중단] 직원 시트에 기준일이 여러 개: 모드 S는 스냅샷 1개만 다룬다. 기준일별로 파일을 나눠 실행한다.")
    lab = d[lab_name].set_index("employee_id")
    e = emp.set_index("employee_id")
    as_of = pd.Timestamp(e.as_of.max())
    issues = []
    if e.index.duplicated().any():  # 같은 사람이 두 번 세어지면 이벤트·검열 수가 틀어진다
        sys.exit(f"[중단] 직원 시트 중복 사번 {int(e.index.duplicated().sum())}건: 재입사·중복 행을 정리한 뒤 실행한다.")
    df = pd.DataFrame(index=e.index)
    df["hire_date"] = pd.to_datetime(e.hire_date)
    df["tenure_y"] = e.tenure_years
    df["left_date"] = pd.to_datetime(lab.left_date.reindex(df.index))
    df["left_type"] = lab.left_type.reindex(df.index)
    df["obs_end"] = pd.to_datetime(lab.observed_until.reindex(df.index))
    bad = df[df.left_date.notna() & (df.left_date < df.hire_date)]
    if len(bad):
        issues.append(f"퇴사일<입사일 {len(bad)}건 격리")
        df = df.drop(bad.index)
    end = df.left_date.fillna(df.obs_end)
    df["time"] = (end - as_of).dt.days.astype(float)
    df["event"] = (df.left_type == "자발적").astype(int)  # 자발적만 이벤트, 나머지 퇴사는 그 날짜에 검열
    df["cohort"] = pd.cut(df.tenure_y, [c[0] for c in COHORTS] + [COHORTS[-1][1]], labels=[c[2] for c in COHORTS])
    report.update(mode="S", as_of=as_of, obs_days=int((df.obs_end.max() - as_of).days), n=len(df),
                  events=int(df.event.sum()), censored=int((df.event == 0).sum()),
                  other_exits=int((df.left_date.notna() & (df.event == 0)).sum()),
                  excluded_cols=[c for c in LEAK_COLS if c in set(lab.columns) | set(e.columns)],
                  issues=issues or ["없음"],
                  why="입사일(hire_date)·기준일(as_of)·퇴사일(left_date)·관측종료일(observed_until) 모두 있음 → 모드 S")
    return report, df


def guard(rep):
    """R-07 이벤트 수 하한. 문제가 있으면 중단 메시지, 없으면 None."""
    if rep["events"] == 0:
        return "[중단] 이벤트 0건(전원 검열): 곡선 추정 불가. 관측 기간을 늘리거나, 등급 열이 있으면 모드 C(hr_risk.py)로 실행."
    if rep["events"] < MIN_EVENTS_MODEL:
        return f"[중단] 이벤트 {rep['events']}건 < {MIN_EVENTS_MODEL}: Cox 학습 금지. 기술통계·log-rank만 가능, 예측 불가."
    return None


def time_split(train_end, eval_start, horizon_days):
    """R-04 학습·갭·평가 3분할 기록. 갭(horizon 길이)이 없으면 시간 누출 경고."""
    train_end, eval_start = pd.Timestamp(train_end), pd.Timestamp(eval_start)
    gap_end = train_end + pd.Timedelta(days=horizon_days)
    ok = eval_start > gap_end
    return {"학습 끝": f"{train_end:%Y-%m-%d}", "갭(미사용)": f"{train_end + pd.Timedelta(days=1):%Y-%m-%d} ~ {gap_end:%Y-%m-%d}",
            "평가 시작": f"{eval_start:%Y-%m-%d}", "경고": "" if ok else "갭 없음: 평가 구간이 예측 윈도우와 겹쳐 시간 누출 위험"}


# ---------- 단계 2: descriptive ----------
def descriptive(df, d, as_of):
    curve = km(df.time, df.event)
    med = curve[curve.survival <= 0.5]
    median = f"{int(med.time.iloc[0])}일" if len(med) else f"관측 {int(df.time.max())}일 안에 50% 미도달(산출 불가)"
    pa = d.get("hr_personnel_actions")
    monthly = pd.DataFrame()
    if pa is not None:
        q = pa[pa.action_type == "퇴사"].copy()
        q["월"] = pd.to_datetime(q.effective_date).dt.strftime("%Y-%m")
        q["유형"] = q.description.str.replace(" 퇴사", "", regex=False)
        monthly = q.pivot_table(index="월", columns="유형", values="action_id", aggfunc="count", fill_value=0)
    return curve, median, monthly


# ---------- 단계 3: diagnostic ----------
def cox_table(Xdf, time, event):
    mu, sd = Xdf.mean(), Xdf.std().replace(0, 1)
    Z = ((Xdf - mu) / sd).to_numpy(float)
    beta, cov = cox_fit(Z, time, event)
    se = np.sqrt(np.diag(cov))
    rows = []
    for j, col in enumerate(Xdf.columns):
        b, s = beta[j] / sd[col], se[j] / sd[col]  # 원래 단위(1단위 증가)로 환산
        lo, hi = math.exp(b - 1.96 * s), math.exp(b + 1.96 * s)
        p = norm_p(beta[j] / se[j])
        crosses = lo <= 1 <= hi
        rows.append({"변수": col, "HR(1단위)": round(math.exp(b), 3), "95%CI_하": round(lo, 3), "95%CI_상": round(hi, 3),
                     "p": round(p, 4), "해석": ("방향은 " + ("위험 증가" if b > 0 else "위험 감소") + "이나 CI가 1을 포함해 유의하지 않음(이 표본에서 구분 불가)")
                     if crosses else ("위험 증가와 연관" if b > 0 else "위험 감소와 연관") + " (p<0.05)"})
    return pd.DataFrame(rows), (beta, mu, sd, Z)


def diagnostic(df, X):
    lr_chi, lr_df, lr_p = logrank(df.time, df.event, df.cohort.astype(str))
    pairs = []
    labs = [c[2] for c in COHORTS]
    for i in range(len(labs)):
        for j in range(i + 1, len(labs)):
            m = df.cohort.astype(str).isin([labs[i], labs[j]])
            c, _, p = logrank(df.time[m], df.event[m], df.cohort.astype(str)[m])
            pairs.append({"비교": f"{labs[i]} vs {labs[j]}", "chi2": round(c, 3), "p(보정 없음)": round(p, 4)})
    cox, fit = cox_table(X, df.time.to_numpy(float), df.event.to_numpy(int))
    # 코호트별 단변량 HR — 전체와 방향이 다르면 경고
    coh_rows = []
    for _, _, lab in COHORTS:
        m = (df.cohort.astype(str) == lab).to_numpy()
        ev = int(df.event[m].sum())
        for col in X.columns:
            base = {"코호트": lab, "n": int(m.sum()), "이벤트": ev, "변수": col}
            if ev < MIN_EVENTS_MODEL:
                coh_rows.append({**base, "HR(1SD)": None, "p": None, "경고": f"이벤트 {ev}건 < {MIN_EVENTS_MODEL} → 추정 안 함"})
                continue
            x = X.loc[m, [col]]
            if x[col].std() == 0:
                coh_rows.append({**base, "HR(1SD)": None, "p": None, "경고": "변수 값이 모두 같음"})
                continue
            t, _ = cox_table(x, df.time[m].to_numpy(float), df.event[m].to_numpy(int))
            sd = x[col].std()
            hr_sd = round(t["HR(1단위)"].iloc[0] ** sd, 3)
            overall = cox.set_index("변수").loc[col, "HR(1단위)"]
            flip = (hr_sd - 1) * (overall - 1) < 0
            # G-02: HR은 95% CI와 함께. 1단위 CI를 1SD로 환산
            coh_rows.append({**base, "HR(1SD)": hr_sd, "95%CI_하": round(t["95%CI_하"].iloc[0] ** sd, 3),
                             "95%CI_상": round(t["95%CI_상"].iloc[0] ** sd, 3), "p": t.p.iloc[0],
                             "경고": "전체 HR과 방향 반대 — 코호트 결과를 본문으로" if flip else ""})
    return {"logrank": (lr_chi, lr_df, lr_p), "pairs": pd.DataFrame(pairs), "cox": cox, "cohort": pd.DataFrame(coh_rows), "fit": fit}


# ---------- 단계 4·5: predict + evaluate ----------
def predict_evaluate(df, X, horizon_days, seed):
    t, e = df.time.to_numpy(float), df.event.to_numpy(int)
    y = ((e == 1) & (t <= horizon_days)).astype(int)  # 로지스틱 베이스라인: horizon 내 자발적 퇴사 이진
    rng = np.random.default_rng(seed)
    folds = rng.permutation(len(df)) % 5
    cox_risk, log_risk = np.zeros(len(df)), np.zeros(len(df))
    for k in range(5):
        tr, te = folds != k, folds == k
        mu, sd = X[tr].mean(), X[tr].std().replace(0, 1)
        Ztr, Zte = ((X[tr] - mu) / sd).to_numpy(float), ((X[te] - mu) / sd).to_numpy(float)
        beta, _ = cox_fit(Ztr, t[tr], e[tr])
        H0 = breslow_cumhaz(Ztr, t[tr], e[tr], beta, horizon_days)
        cox_risk[te] = 1 - np.exp(-H0 * np.exp(Zte @ beta))
        w = logistic_fit(Ztr, y[tr])
        log_risk[te] = 1 / (1 + np.exp(-(np.c_[np.ones(te.sum()), Zte] @ w)))

    def metrics(name, r):
        top = r >= np.quantile(r, 0.8)
        alarm = y[top].mean()
        return {"모델": name, "AUROC(horizon 내 퇴사)": round(auc(pd.Series(y), pd.Series(r)), 3),
                "C-index": round(c_index(t, e, r), 3), "예측확률오차(Brier)": round(float(((r - y) ** 2).mean()), 4),
                "알람 정밀도(상위20% 중 실제 퇴사%)": round(alarm * 100, 1),
                "포착률(실제 퇴사자 중 상위20%)": round(y[top].sum() / max(y.sum(), 1) * 100, 1),
                "50% 기준 정확도%": round(((r >= 0.5) == y).mean() * 100, 1)}
    comp = pd.DataFrame([metrics("로지스틱(베이스라인)", log_risk), metrics("Cox", cox_risk)])
    return comp, y


def individual(df, X, fit, as_of):
    beta, mu, sd, Z = fit
    t, e = df.time.to_numpy(float), df.event.to_numpy(int)
    lin = Z @ beta
    out = pd.DataFrame(index=df.index)
    out["가명ID"] = [pseudo_id(i, as_of) for i in df.index]
    out["근속코호트"] = df.cohort.astype(str)
    obs = int(df.time.max())
    for m, days in HORIZONS:
        col = f"{m}개월 누적위험%"
        if days > obs:
            out[col] = f"관측 {obs}일 초과 — 산출 안 함"
        else:
            out[col] = (100 * (1 - np.exp(-breslow_cumhaz(Z, t, e, beta, days) * np.exp(lin)))).round(1)
    r6 = out["6개월 누적위험%"].astype(float)
    q80, q40 = r6.quantile(0.8), r6.quantile(0.4)
    out["위험밴드"] = np.where(r6 >= q80, "상", np.where(r6 >= q40, "중", "하"))
    contrib = pd.DataFrame(Z * beta, index=df.index, columns=X.columns)
    out["상위요인"] = [", ".join(c for c in row.sort_values(ascending=False).index[:3] if row[c] > 0) or "두드러진 요인 없음"
                    for _, row in contrib.iterrows()]
    # 개인별 실제 퇴사 여부는 결과 파일에 싣지 않는다(공유 시 민감정보). 검증은 밴드별 집계만 모델카드에
    band_rate = pd.Series(e == 1, index=df.index).groupby(out["위험밴드"]).mean().mul(100).round(1)
    return out.sort_values("6개월 누적위험%", ascending=False), (q80, q40), band_rate


# ---------- 단계 6: report ----------
def run(path, outdir, seed=42):
    d = load(path)
    rep, df = prepare(d)
    print(f"[모드 {rep['mode']}] {rep['why']}")
    if rep["mode"] != "S":
        print("모드 C: python hr_risk.py 로 기존 등급 분류를 실행한다.")
        return rep
    as_of = rep["as_of"]
    msg = guard(rep)
    if msg:
        sys.exit(msg)
    if rep["obs_days"] < 180:  # 6개월 위험·밴드·요약이 모두 180일 기준이라 그보다 짧으면 낼 수 없다
        sys.exit(f"[중단] 관측 {rep['obs_days']}일 < 180일: 6개월 누적위험을 낼 수 없음. "
                 "관측 기간이 180일 이상인 파일을 쓰거나 모드 C(hr_risk.py)로 실행한다.")
    print(f"n={rep['n']} events={rep['events']} censored={rep['censored']} excluded={rep['excluded_cols']}")
    _, feat = build_features(d, as_of)
    cols = [c for c, _, _ in FEATURES]
    X = feat.loc[df.index, cols].astype(float)
    na = X.isna().sum()
    X = X.fillna(X.median())
    horizon = min(180, rep["obs_days"])
    curve, median, monthly = descriptive(df, d, as_of)
    dg = diagnostic(df, X)
    comp, _ = predict_evaluate(df, X, horizon, seed)
    emp_out, (q80, q40), band_rate = individual(df, X, dg["fit"], as_of)

    coh = []
    for _, _, lab in COHORTS:
        m = df.cohort.astype(str) == lab
        c = km(df.time[m], df.event[m]) if m.any() else pd.DataFrame(columns=["time", "survival"])
        coh.append({"코호트": lab, "인원": int(m.sum()), "자발적 퇴사 건수": int(df.event[m].sum()),
                    "퇴사 비율%": round(df.event[m].mean() * 100, 1) if m.any() else None,
                    "3개월 생존%": round(surv_at(c, 90) * 100, 1) if m.any() else None,
                    "6개월 생존%": round(surv_at(c, horizon) * 100, 1) if m.any() else None,
                    "6개월 생존 95%CI": "~".join(f"{x * 100:.1f}" for x in surv_ci(df.time[m], df.event[m], horizon)) if m.any() else None})
    coh = pd.DataFrame(coh)
    lr = dg["logrank"]
    s6 = surv_at(curve, horizon)
    # 이벤트 10건 미만 코호트는 CI가 넓어 '가장 낮다'고 순위를 매기지 않는다
    ranked = coh[coh["자발적 퇴사 건수"] >= MIN_EVENTS_MODEL].sort_values("6개월 생존%", kind="stable")
    few = coh[coh["자발적 퇴사 건수"] < MIN_EVENTS_MODEL]["코호트"].tolist()
    few_txt = f"({', '.join(few)}는 이벤트 {MIN_EVENTS_MODEL}건 미만이라 비교에서 뺐다)" if few else ""
    # G-03·G-04: 유의하지 않으면 그렇게 쓰고, 표본 한계를 같은 문장에
    if len(ranked):
        top = ranked.iloc[0]
        lowest = (f"근속 코호트 중 6개월 생존이 가장 낮은 집단은 {top['코호트']}({top['6개월 생존%']}%, 95% CI {top['6개월 생존 95%CI']}%, "
                  f"n={top['인원']}, 이벤트 {top['자발적 퇴사 건수']}건){few_txt}")
    else:
        lowest = f"모든 코호트가 이벤트 {MIN_EVENTS_MODEL}건 미만이라 코호트 순위를 매기지 않았다"
    line2 = (f"{lowest}이며, 코호트 간 차이는 유의하다(log-rank p={lr[2]:.3f})." if lr[2] < 0.05 else
             f"{lowest}이나, 코호트 간 차이는 유의하지 않다(log-rank p={lr[2]:.3f}). 코호트별 표본이 작아 이 표본에서 구분할 수 없다는 뜻이며, 차이가 없다는 뜻은 아니다.")
    # G-06: 코호트별 유의 결과를 본문(요약)에. 전체와 방향이 반대인 결과는 따로 밝힌다
    cd = dg["cohort"]
    sig = cd[cd.p.notna() & (cd.p < 0.05)]
    fac = "; ".join(f"{v} " + ", ".join(f"{r['코호트']} {r['HR(1SD)']}(95% CI {r['95%CI_하']}~{r['95%CI_상']})" for _, r in g.iterrows())
                    for v, g in sig.groupby("변수", sort=False))
    flips = cd[cd["경고"].str.startswith("전체 HR과", na=False)]
    flip_sig = flips[flips.p < 0.05]
    flip_txt = (f"전체와 방향이 반대인 유의 결과는 {', '.join(flip_sig['코호트'] + ' ' + flip_sig['변수'])}이며, 이 경우 전체 평균 대신 코호트 결과로 해석한다."
                if len(flip_sig) else f"전체 HR과 방향이 반대인 {len(flips)}건은 모두 유의하지 않았다.")
    n_tests = int(cd.p.notna().sum())
    skipped = cd[cd["경고"].str.startswith("이벤트", na=False)].drop_duplicates("코호트")
    skip_txt = "".join(f" {r['코호트']}는 이벤트 {r['이벤트']}건이라 HR을 추정하지 않았다." for _, r in skipped.iterrows())
    summary = [
        f"[모드 S] 기준일 {as_of:%Y-%m-%d} 재직 {rep['n']}명, {horizon}일 관측 중 자발적 퇴사 {rep['events']}명(검열 {rep['censored']}명) — 기준일부터 6개월 누적 퇴사 위험 {100 - s6 * 100:.1f}%(12·24개월은 관측 기간을 넘어 산출 안 함).",
        line2,
        (f"코호트별로 퇴사 위험과 유의하게 연관된 요인(HR 1SD, p<0.05, HR>1이면 위험 증가): {fac}." if fac else "코호트별로 유의한 요인은 없었다.")
        + f" 코호트×변수 {n_tests}건을 다중비교 보정 없이 검정해 우연히 약 {n_tests * 0.05:.1f}건이 유의하게 나올 수 있다." + f" {flip_txt}{skip_txt}",
    ]
    card = [("모드", "S (생존/시간축)"), ("판정 근거", rep["why"]), ("기준일(관측 시작)", f"{as_of:%Y-%m-%d}"),
            ("관측 종료일", f"{as_of + pd.Timedelta(days=rep['obs_days']):%Y-%m-%d} ({rep['obs_days']}일)"),
            ("이벤트 정의", "기준일 이후 자발적 퇴사"), ("검열 정의", "관측 종료일까지 재직 / 계약만료·비자발 퇴사는 그 날짜에 검열"),
            ("표본 n", rep["n"]), ("이벤트 수", rep["events"]), ("검열 수", rep["censored"]),
            ("그중 다른 유형 퇴사(검열)", rep["other_exits"]), ("제외 열(누출)", ", ".join(rep["excluded_cols"])),
            ("데이터 점검", "; ".join(rep["issues"])), ("결측 처리", "; ".join(f"{k} {v}건 중앙값" for k, v in na.items() if v) or "결측 없음"),
            ("공변량", ", ".join(cols) + " (기존 hr_risk FEATURES, 기준일까지 정보만)"),
            ("예측 기간(horizon)", f"{horizon}일 누적. 12·24개월은 관측 기간 초과로 미산출"),
            ("시간 분할(학습·갭·평가)", "불가: 기준일 스냅샷 1개뿐. 대신 5-fold 교차검증(시드 고정), 시간 누출 경고 대상"),
            ("모델", "로지스틱(베이스라인)·Cox. RSF: " + (f"이벤트 {rep['events']}건 ≥ {MIN_EVENTS_RSF}이지만 scikit-survival 미설치로 미구현" if rep["events"] >= MIN_EVENTS_RSF else f"이벤트 {rep['events']}건 < {MIN_EVENTS_RSF}로 금지") + ". DeepSurv: 표본 부족으로 금지"),
            ("중앙 생존시간", median), ("log-rank(코호트 4집단)", f"chi2={lr[0]:.2f}, df={lr[1]}, p={lr[2]:.4f}"),
            ("위험밴드 경계", f"6개월 누적위험 상위20% ≥{q80:.1f}% = 상, 상위60% ≥{q40:.1f}% = 중, 나머지 = 하"),
            ("밴드별 실제 자발적 퇴사율%(in-sample: 같은 데이터로 학습·평가, 실제보다 좋게 나옴. 일반화 성능은 교차검증 지표를 본다)", ", ".join(f"{k} {v}" for k, v in band_rate.items())),
            ("예측확률오차 구현", "horizon 시점 단순 Brier((예측-실제)^2 평균). 검열 보정(IPCW) 없음"),
            ("시드", seed), ("패키지", f"numpy {np.__version__}, pandas {pd.__version__} (lifelines·scikit-survival 미사용)"),
            ("주의", "같은 라벨로 고른 FEATURES를 썼으므로 평가 수치는 낙관적. 예시 수치(23.1%, 0.961 등)는 방법 설명용이며 이 데이터에서 재현을 주장하지 않음(G-10)")]
    limits = [("이 결과로 결정할 수 있는 것", "6개월 안 자발적 퇴사 위험이 상대적으로 높은 직원·코호트를 HR이 먼저 확인할 순서"),
              ("결정할 수 없는 것", "개인을 붙잡아야 할지(가치 판단)·퇴사 원인(인과). 12개월 이상 위험"),
              ("다음에 필요한 데이터", "과거 퇴사자 포함 다기간 스냅샷(시간 분할·갭 검증용), 퇴사일 정확도, 조직몰입 설문의 사용 동의"),
              ("답하지 못하는 질문 1", "퇴사 사유별 경쟁위험(자발·계약만료·비자발)을 따로 본 위험"),
              ("답하지 못하는 질문 2", "시간에 따라 변하는 변수(야근·평가 변화)의 시간가변 효과"),
              ("답하지 못하는 질문 3", "핵심인재 이탈과 일반 이탈의 가치 차이(측정 문제)")]

    outdir = Path(outdir)
    outdir.mkdir(parents=True, exist_ok=True)
    fn = outdir / f"퇴직위험결과_{as_of:%Y%m}.xlsx"
    assert not {"name", "employee_id", "이름", "사번"} & set(emp_out.columns), "식별 컬럼이 결과에 포함됨"
    with pd.ExcelWriter(fn) as w:
        emp_out.to_excel(w, sheet_name="직원별", index=False)
        coh.to_excel(w, sheet_name="코호트", index=False)
        dg["cohort"].to_excel(w, sheet_name="코호트", index=False, startrow=len(coh) + 3)
        comp.to_excel(w, sheet_name="모델평가", index=False)
        dg["cox"].to_excel(w, sheet_name="모델평가", index=False, startrow=len(comp) + 3)
        dg["pairs"].to_excel(w, sheet_name="모델평가", index=False, startrow=len(comp) + len(dg["cox"]) + 6)
        pd.DataFrame({"항목": ["요약1", "요약2", "요약3"] + [k for k, _ in card],
                      "값": summary + [str(v) for _, v in card]}).to_excel(w, sheet_name="모델카드", index=False)
        pd.DataFrame(limits, columns=["항목", "내용"]).to_excel(w, sheet_name="한계와_미답질문", index=False)
    curve.to_csv(outdir / "survival.csv", index=False, encoding="utf-8-sig")
    pd.concat([km(df.time[df.cohort.astype(str) == lab], df.event[df.cohort.astype(str) == lab]).assign(cohort=lab)
               for _, _, lab in COHORTS if (df.cohort.astype(str) == lab).any()]).to_csv(
        outdir / "survival_by_cohort.csv", index=False, encoding="utf-8-sig")
    if len(monthly):  # G-12: 1~4건 셀은 개인이 드러날 수 있어 가린다
        monthly = monthly.astype(object).where(~monthly.isin([1, 2, 3, 4]), "<5")
        monthly.to_csv(outdir / "monthly_exits.csv", encoding="utf-8-sig")
    print(f"[완료] {fn}")
    for s in summary:
        print(" -", s)
    print(comp.to_string(index=False))
    return rep


if __name__ == "__main__":
    # 윈도우 cp949 콘솔(python -I 포함)에서 —·≥ 같은 문자 때문에 출력 중 멈추지 않게 한다
    for _s in (sys.stdout, sys.stderr):
        if hasattr(_s, "reconfigure"):
            _s.reconfigure(errors="replace")
    ap = argparse.ArgumentParser()
    ap.add_argument("xlsx")
    ap.add_argument("--out", default=".")
    ap.add_argument("--seed", type=int, default=42)
    a = ap.parse_args()
    run(a.xlsx, a.out, a.seed)
```
