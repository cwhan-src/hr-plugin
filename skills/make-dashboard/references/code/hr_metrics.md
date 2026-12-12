# hr_metrics.py 참고 코드

- 복원 위치: `{코드폴더}/scripts/hr_metrics.py` (SKILL.md 0단계)
- 줄 수: 761줄. 아래 블록 안의 내용을 한 글자도 바꾸지 않고 그대로 저장한다.

```python
"""실무형 HR 대시보드: 지표 20개(+선택 2개) → dashboard_YYYYMM.html, 지표_YYYYMM.xlsx, 월간요약_YYYYMM.md.

사용: python hr_metrics.py --raw <원본 인사데이터.xlsx> --result <hr-risk 결과(모드 C).xlsx> [--survival <hr-risk 모드 S 출력 폴더>] [--out 폴더]
- 열 이름은 ../config/columns.json 만 읽는다. 다른 회사 파일은 그 파일만 고친다.
- 없는 열·시트는 0이나 추정치로 채우지 않고 '데이터 없음(필요한 열: …)'으로 표시하고 누락 로그에 남긴다.
- 위험 점수·등급은 hr-risk 결과를 그대로 쓴다(여기서 다시 계산하지 않음).
- 같은 달 재실행은 덮어쓰고, 다른 달 파일은 건드리지 않는다(파일명에 YYYYMM).
"""
import argparse
import hashlib
import html
import json
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd

VERSION = "hr_metrics 1.0 (2026-12-05)"
HERE = Path(__file__).resolve().parent
CFG = HERE.parent / "config"
BLUE, GRAY, RED, ORANGE, LIGHT = "#0b5cad", "#5a5f66", "#A4161A", "#C25400", "#D9D9D9"
PALETTE = ["#0b5cad", "#C25400", "#2E7D6B", "#7B4FB0", "#8A6D00", "#B03A6F"]
GRADE = {"상": ("높음", RED), "중": ("주의", ORANGE), "하": ("낮음", LIGHT), "미분류": ("미분류", "#8A8A8A")}
TENURE_BANDS = [(-0.01, 1, "1년 미만"), (1, 3, "1~3년"), (3, 5, "3~5년"), (5, 10, "5~10년"), (10, 99, "10년+")]
COHORTS = [(-0.01, 2, "≤2년"), (2, 5, "2~5년"), (5, 10, "5~10년"), (10, 99, "10년+")]


def esc(v):
    return html.escape("" if v is None or (isinstance(v, float) and pd.isna(v)) else str(v))


def stop(msg):
    sys.exit(f"[중단] {msg}")


# ---------- 입력 ----------
class Data:
    """columns.json 매핑으로 표준 열 이름을 실제 열로 바꿔 읽는다. 없는 열은 None."""

    def __init__(self, raw, cfg):
        if not Path(raw).is_file():
            stop(f"원본 파일 없음: {raw}")
        self.x = pd.read_excel(raw, sheet_name=None)
        self.cfg = cfg
        self.missing = []  # (표준 열, 시트, 실제 열)

    def table(self, key, fields):
        c = self.cfg.get(key, {})
        sheet = c.get("sheet")
        df = self.x.get(sheet) if sheet else None
        out = {}
        for f in fields:
            col = c.get(f)
            if df is None or not col or col not in df.columns:
                self.missing.append((f"{key}.{f}", sheet or "-", col or "-"))
                out[f] = None
            else:
                out[f] = df[col]
        return out


def need(*cols):
    return "데이터 없음(필요한 열: " + ", ".join(cols) + ")"


# ---------- SVG 차트 ----------
def frame(w, h, body, label):
    return f'<svg viewBox="0 0 {w} {h}" role="img" aria-label="{esc(label)}">{body}</svg>'


def line_chart(labels, series, unit, label, ref=None, w=640, h=220):
    vals = [v for s in series.values() for v in s if v is not None and not pd.isna(v)]
    if not vals:
        return '<p class="na">데이터 없음</p>'
    vmax = max(vals + ([ref[0]] if ref else [])) * 1.15 or 1
    pl, pr, pt, pb = 40, 120, 12, 26
    X = lambda i: pl + i * (w - pl - pr) / max(len(labels) - 1, 1)
    Y = lambda v: pt + (1 - v / vmax) * (h - pt - pb)
    b = []
    for k in range(5):
        v = vmax * k / 4
        b.append(f'<line x1="{pl}" x2="{w-pr}" y1="{Y(v):.1f}" y2="{Y(v):.1f}" class="grid"/><text x="{pl-6}" y="{Y(v)+4:.1f}" class="ax" text-anchor="end">{v:.0f}</text>')
    for i, m in enumerate(labels):
        if i % 2 == 0 or i == len(labels) - 1:
            b.append(f'<text x="{X(i):.1f}" y="{h-6}" class="ax" text-anchor="middle">{esc(m)}</text>')
    if ref:
        b.append(f'<line x1="{pl}" x2="{w-pr}" y1="{Y(ref[0]):.1f}" y2="{Y(ref[0]):.1f}" stroke="{GRAY}" stroke-dasharray="4 3"/>'
                 f'<text x="{w-pr+4}" y="{Y(ref[0])+4:.1f}" class="ax">{esc(ref[1])}</text>')
    labs = []
    for j, (name, s) in enumerate(series.items()):
        c = PALETTE[j % len(PALETTE)]
        pts = [(X(i), Y(v)) for i, v in enumerate(s) if v is not None and not pd.isna(v)]
        b.append(f'<polyline points="{" ".join(f"{x:.1f},{y:.1f}" for x, y in pts)}" fill="none" stroke="{c}" stroke-width="2"/>')
        if pts:
            last = [v for v in s if v is not None and not pd.isna(v)][-1]
            labs.append([pts[-1][1], f"{name} {last:.1f}{unit}", c])
    labs.sort()
    for i in range(1, len(labs)):
        labs[i][0] = max(labs[i][0], labs[i - 1][0] + 13)
    b += [f'<text x="{w-pr+6}" y="{y+4:.1f}" class="lbl" fill="{c}">{esc(t)}</text>' for y, t, c in labs]
    return frame(w, h, "".join(b), label)


def vbar(labels, values, unit, label, w=640, h=200, fmt="{:.0f}"):
    vals = [v for v in values if v is not None]
    if not vals:
        return '<p class="na">데이터 없음</p>'
    vmax = max(vals) * 1.2 or 1
    pl, pt, pb = 30, 14, 26
    bw = (w - pl - 10) / len(labels)
    b = [f'<line x1="{pl}" x2="{w-10}" y1="{h-pb}" y2="{h-pb}" class="grid"/>']
    for i, (lab, v) in enumerate(zip(labels, values)):
        x = pl + i * bw
        if v is None:
            b.append(f'<text x="{x+bw/2:.1f}" y="{h-pb-4}" class="ax" text-anchor="middle">없음</text>')
        else:
            bh = v / vmax * (h - pt - pb)
            b.append(f'<rect x="{x+bw*.15:.1f}" y="{h-pb-bh:.1f}" width="{bw*.7:.1f}" height="{bh:.1f}" fill="{BLUE}"/>'
                     f'<text x="{x+bw/2:.1f}" y="{h-pb-bh-3:.1f}" class="ax" text-anchor="middle">{fmt.format(v)}{unit}</text>')
        b.append(f'<text x="{x+bw/2:.1f}" y="{h-8}" class="ax" text-anchor="middle">{esc(lab)}</text>')
    return frame(w, h, "".join(b), label)


def hbar(items, unit, fmt="{:.1f}", warn=None, color=BLUE):
    """items: [(라벨, 값)] — HTML 막대(라벨 왼쪽, 값 오른쪽). warn 이상은 ▲ 표시."""
    vals = [v for _, v in items if v is not None and not pd.isna(v)]
    if not vals:
        return '<p class="na">데이터 없음</p>'
    vmax = max(vals) or 1
    rows = []
    for lab, v in items:
        if v is None or pd.isna(v):
            rows.append(f'<div class="hb"><span>{esc(lab)}</span><span class="na">없음</span><span></span></div>')
            continue
        flag = " ▲기준 초과" if warn is not None and v >= warn else ""
        rows.append(f'<div class="hb"><span>{esc(lab)}</span><span class="track"><i style="width:{v / vmax * 100:.1f}%;background:{color}"></i></span>'
                    f'<span class="v">{fmt.format(v)}{unit}{flag}</span></div>')
    return "".join(rows)


def stack100(rows, cats, colors, names=None):
    """rows: [(라벨, {범주: 인원})] — 100% 스택, 라벨·%·인원 병기."""
    names = names or {}
    out = ['<div class="legend">' + "".join(f'<span><i style="background:{colors[c]}"></i>{esc(names.get(c, c))}</span>' for c in cats) + "</div>"]
    for lab, cnt in rows:
        n = sum(cnt.values())
        segs = ""
        for c in cats:
            k = cnt.get(c, 0)
            if not k:
                continue
            p = k / n * 100
            fg = "#181818" if colors[c] in (LIGHT,) else "#fff"
            segs += f'<span style="width:{p:.2f}%;background:{colors[c]};color:{fg}" title="{esc(names.get(c, c))} {k}명 · {p:.1f}%">{f"{p:.0f}%" if p >= 9 else ""}</span>'
        out.append(f'<div class="sb"><span>{esc(lab)}</span><span class="bar">{segs}</span><span class="v">{n}명</span></div>')
    return "".join(out)


def scatter(points, xl, yl, label, w=640, h=260):
    if not points:
        return '<p class="na">데이터 없음</p>'
    xs, ys = [p[1] for p in points], [p[2] for p in points]
    xmin, xmax, ymax = min(xs) * 0.9, max(xs) * 1.1 or 1, max(ys) * 1.2 or 1
    pl, pr, pt, pb = 44, 20, 12, 36
    X = lambda v: pl + (v - xmin) / (xmax - xmin or 1) * (w - pl - pr)
    Y = lambda v: pt + (1 - v / ymax) * (h - pt - pb)
    b = [f'<line x1="{pl}" x2="{w-pr}" y1="{h-pb}" y2="{h-pb}" class="grid"/><line x1="{pl}" x2="{pl}" y1="{pt}" y2="{h-pb}" class="grid"/>',
         f'<text x="{(w)/2}" y="{h-4}" class="ax" text-anchor="middle">{esc(xl)}</text>',
         f'<text x="12" y="{pt+8}" class="ax">{esc(yl)}</text>']
    for k in range(3):
        v = ymax * k / 2
        b.append(f'<text x="{pl-6}" y="{Y(v)+4:.1f}" class="ax" text-anchor="end">{v:.0f}</text>')
    for lab, x, y, n in points:
        b.append(f'<circle cx="{X(x):.1f}" cy="{Y(y):.1f}" r="{4 + n ** .5:.1f}" fill="{BLUE}" fill-opacity=".35" stroke="{BLUE}"/>'
                 f'<text x="{X(x)+7:.1f}" y="{Y(y)-6:.1f}" class="lbl">{esc(lab)}</text>')
    return frame(w, h, "".join(b), label)


def step_curves(curves, label, tmax, w=640, h=220):
    """curves: {이름: DataFrame(time, survival)} — 생존 계단 곡선(0~tmax일)."""
    pl, pr, pt, pb = 40, 110, 12, 26
    X = lambda t: pl + t / tmax * (w - pl - pr)
    ymin = 0.5
    Y = lambda s: pt + (1 - (s - ymin) / (1 - ymin)) * (h - pt - pb)
    b = []
    for k in range(6):
        s = ymin + k * 0.1
        b.append(f'<line x1="{pl}" x2="{w-pr}" y1="{Y(s):.1f}" y2="{Y(s):.1f}" class="grid"/><text x="{pl-6}" y="{Y(s)+4:.1f}" class="ax" text-anchor="end">{s*100:.0f}%</text>')
    for t in range(0, int(tmax) + 1, 30):
        b.append(f'<text x="{X(t):.1f}" y="{h-6}" class="ax" text-anchor="middle">{t}일</text>')
    labs = []
    for j, (name, c) in enumerate(curves.items()):
        col = PALETTE[j % len(PALETTE)]
        pts, s = [f"{X(0):.1f},{Y(1):.1f}"], 1.0
        for t, sv in zip(c.time, c.survival):
            pts += [f"{X(t):.1f},{Y(s):.1f}", f"{X(t):.1f},{Y(sv):.1f}"]
            s = sv
        pts.append(f"{X(tmax):.1f},{Y(s):.1f}")
        b.append(f'<polyline points="{" ".join(pts)}" fill="none" stroke="{col}" stroke-width="2"/>')
        labs.append([Y(s), f"{name} {s*100:.1f}%", col])
    labs.sort()
    for i in range(1, len(labs)):
        labs[i][0] = max(labs[i][0], labs[i - 1][0] + 13)
    b += [f'<text x="{w-pr+6}" y="{y+4:.1f}" class="lbl" fill="{c}">{esc(t)}</text>' for y, t, c in labs]
    return frame(w, h, "".join(b), label)


def heat(rows, cols, cell, min_n):
    """cell(r, c) -> (비율%, n). n<min_n 셀은 '표본 부족'."""
    head = "<tr><th></th>" + "".join(f"<th class=num>{esc(c)}</th>" for c in cols) + "</tr>"
    body = ""
    for r in rows:
        tds = ""
        for c in cols:
            p, n = cell(r, c)
            if n == 0:
                tds += '<td class="num na">–</td>'
            elif n < min_n:
                tds += f'<td class="num na" title="n={n}">표본 부족</td>'
            else:
                a = min(p / 50, 1)
                tds += f'<td class="num" style="background:rgba(164,22,26,{a*.8:.2f});color:{"#fff" if a > .55 else "#181818"}">{p:.0f}% <small>n={n}</small></td>'
        body += f"<tr><th>{esc(r)}</th>{tds}</tr>"
    return f'<table class="heat">{head}{body}</table>'


# ---------- 지표 계산 ----------
def band(series, bands):
    return pd.cut(series, [b[0] for b in bands] + [bands[-1][1]], labels=[b[2] for b in bands]).astype(str)


def build(d, res, surv_dir, thr, bench):
    E = d.table("employees", ["emp_id", "as_of", "division", "team", "hire_date", "tenure_years", "emp_type", "grade_level",
                              "base_salary_10k", "leave_granted", "leave_used"])
    A = d.table("attendance", ["emp_id", "month", "overtime_h", "absent_days", "scheduled_days"])
    X = d.table("exits", ["emp_id", "exit_date", "exit_type", "observed_until"])
    T = d.table("training", ["emp_id", "hours", "completed_at"])
    R = d.table("recruiting", ["posting_date", "headcount_plan"])
    for k in ("emp_id", "as_of", "division", "team"):
        if E[k] is None:
            stop(f"필수 열 없음: employees.{k} (config/columns.json 확인)")
    as_of = pd.Timestamp(E["as_of"].max())
    emp = pd.DataFrame({k: v.values for k, v in E.items() if v is not None})
    emp["dept"] = emp.division.astype(str).str.strip() + " · " + emp.team.astype(str).str.strip()
    n = len(emp)
    vol = d.cfg["exits"].get("voluntary_value", "자발적")
    if X["exit_date"] is not None:
        ex = pd.DataFrame({"emp_id": X["emp_id"].values, "date": pd.to_datetime(X["exit_date"].values),
                           "type": X["exit_type"].values if X["exit_type"] is not None else None})
        ex = ex[ex.date.notna()].merge(emp[[c for c in ("emp_id", "dept", "hire_date", "tenure_years") if c in emp]], on="emp_id", how="left")
        obs_end = pd.Timestamp(pd.to_datetime(X["observed_until"]).max()) if X["observed_until"] is not None else ex.date.max()
    else:
        ex, obs_end = None, None
    att = None
    if A["month"] is not None and A["emp_id"] is not None:
        att = pd.DataFrame({k: v.values for k, v in A.items() if v is not None})
        att = att[att.month <= as_of.strftime("%Y-%m")].merge(emp[["emp_id", "dept", "division", "tenure_years"]], on="emp_id")
        months = sorted(att.month.unique())[-12:]
        att = att[att.month.isin(months)]
    res_emp = res
    M = []

    def add(i, axis, name, definition, value, use, action, chart="", status="계산", pop="", warn=False, cols="", bench_txt=""):
        M.append(dict(id=i, axis=axis, name=name, definition=definition, value=value, use=use, action=action, chart=chart,
                      status=status, pop=pop, warn=warn, cols=cols, bench=bench_txt))

    def bench_line(mid, ours_pop):
        b = [x for x in bench if x["metric_id"] == mid]
        if not b:
            return "기준선 없음"
        x = b[0]
        return (f"참고: {x['name_ko']} {x['value']}{x['unit'] or ''} ({x['source_org']}, {x['base_year']}, {x['population']}). "
                f"우리 모집단({ours_pop})과 달라 직접 비교 불가 — 방향 참고만")

    pop_all = f"{as_of:%Y-%m-%d} 재직 {n}명"
    obs_txt = f"{as_of:%Y-%m-%d}~{obs_end:%Y-%m-%d}" if obs_end is not None else ""
    # ① 인원
    hc_chart, st = "", "계산"
    if att is not None:
        hc = att.groupby("month").emp_id.nunique()
        hc_chart = line_chart([m[2:] for m in hc.index], {"인원": list(hc.values)}, "명", "월별 인원")
        st = "부분"
    add(1, "인원", "총인원·월별 인원 추이", "기준일 재직 인원 / 월별 = 근태 기록이 있는 인원", f"{n}명", "정원·충원 계획과 실제 규모 차이를 본다",
        "정원 대비 부족 부서는 충원 계획에 반영", hc_chart, st, pop_all,
        cols="employees.emp_id, attendance.month — 기준일 이전 퇴사자 기록이 없어 월별 추이는 기준일 재직자 기준(생존자 편향)")
    # ② 부서별 비교 패널
    g = emp.groupby("dept")
    dept = pd.DataFrame({"인원": g.size(), "평균근속": g.tenure_years.mean().round(1) if "tenure_years" in emp else None})
    if ex is not None:
        dept["퇴직률%"] = (ex.groupby("dept").size().reindex(dept.index).fillna(0) / dept["인원"] * 100).round(1)
    if att is not None:
        last3 = sorted(att.month.unique())[-3:]
        a3 = att[att.month.isin(last3)]
        dept["월평균야근h"] = (a3.groupby("dept").overtime_h.sum() / a3.groupby("dept").emp_id.nunique() / len(last3)).round(1)
    dept = dept.sort_values("퇴직률%" if "퇴직률%" in dept else "인원", ascending=False, kind="mergesort")  # 동률은 부서명 순 유지
    panel = '<div class="g4">' + "".join(
        f'<div><h4>{c}</h4>{hbar(list(zip(dept.index, dept[c])), u, "{:.0f}" if c == "인원" else "{:.1f}", warn=w)}</div>'
        for c, u, w in (("인원", "명", None), ("퇴직률%", "%", None), ("평균근속", "년", None),
                        ("월평균야근h", "h", thr["overtime_monthly_h"]["warn"])) if c in dept) + "</div>"
    add(2, "인원", "★ 부서별 지표 비교 패널", "부서 인원 / 관측기간 퇴직자 ÷ 기준일 부서 인원 / Σ근속 ÷ 인원 / 최근 3개월 Σ초과근무 ÷ 인원 ÷ 3",
        f"{len(dept)}개 부서", "어느 부서에 사람을 넣고 어떤 부서장과 먼저 이야기할지 정한다",
        "퇴직률·야근이 함께 높은 부서부터 부서장 면담", panel, "계산", f"{pop_all}, 퇴직은 관측 {obs_txt}")
    # ③ 고용형태
    if "emp_type" in emp:
        ct = emp.groupby(["division", "emp_type"]).size().unstack(fill_value=0)
        cats = list(ct.columns)
        cols_ = {c: PALETTE[i] for i, c in enumerate(cats)}
        rows = [("전체", emp.emp_type.value_counts().to_dict())] + [(dv, r.to_dict()) for dv, r in ct.iterrows()]
        share = emp.emp_type.value_counts(normalize=True).mul(100).round(1)
        add(3, "인원", "고용형태 구성", "고용형태별 인원 ÷ 전체 × 100", " / ".join(f"{k} {v}%" for k, v in share.items()),
            "계약직 비중과 정규 전환 검토 시점을 판단한다", "계약 만료 90일 안 인원은 전환·재계약 여부를 미리 결정", stack100(rows, cats, cols_), "계산", pop_all)
    else:
        add(3, "인원", "고용형태 구성", "고용형태별 인원 ÷ 전체 × 100", need("employees.emp_type"), "계약직 비중 판단", "-", status="데이터 없음")
    # ④ 신규입사
    if "hire_date" not in emp:
        add(4, "채용", "신규입사(월별)", "월별 입사자 수(최근 12개월)", need("employees.hire_date"), "채용 계획 대비 실적 확인", "-", status="데이터 없음")
    else:
        hd = pd.to_datetime(emp.hire_date)
        win = pd.period_range(as_of - pd.DateOffset(months=11), as_of, freq="M")
        hires = hd.dt.to_period("M").value_counts().reindex(win, fill_value=0)
        add(4, "채용", "신규입사(월별)", "월별 입사자 수(최근 12개월)", f"{int(hires.sum())}명/12개월", "채용 계획 대비 실적을 확인한다",
            "계획 대비 부족한 달은 채용 채널·리드타임 점검", vbar([str(p)[2:] for p in hires.index], list(hires.values), "", "월별 입사"),
            "부분", pop_all, cols="기준일 이전에 퇴사한 입사자는 원본에 없어 과소 집계될 수 있음",
            bench_txt=bench_line("new_hires", "단일 회사 정규·계약직"))
    # ⑤ 채용 리드타임·공석
    add(5, "채용", "채용 리드타임·공석", "평균(입사일 − 공고일) 일 / 미충원 ÷ 정원 × 100",
        need("recruiting.posting_date(공고일)", "recruiting.headcount_plan(정원)"), "채용 병목과 인력 공백 리스크를 판단한다",
        "리드타임이 길어진 직무는 채용 채널·보상 조건 재검토", status="데이터 없음", bench_txt=bench_line("hiring_lead_time", "-"))
    # ⑥ 월별 퇴직 건수·퇴직률 / ⑦ 자발·비자발
    if ex is not None:
        exm = ex.assign(m=ex.date.dt.to_period("M"))
        months = pd.period_range(as_of + pd.Timedelta(days=1), obs_end, freq="M")
        cnt = exm.groupby("m").size().reindex(months, fill_value=0)
        alive = n - cnt.cumsum().shift(fill_value=0)
        rate = (cnt / ((alive + alive - cnt) / 2) * 100).round(1)
        b0 = [x for x in bench if x["metric_id"] == "turnover_rate" and x["value"]]
        chart = vbar([str(p)[2:] for p in months], list(cnt.values), "명", "월별 퇴직") + line_chart(
            [str(p)[2:] for p in months], {"월 퇴직률": list(rate.values)}, "%", "월 퇴직률",
            ref=(b0[0]["value"], f"전산업 {b0[0]['value']}%") if b0 else None)
        add(6, "퇴직", "월별 퇴직 건수·퇴직률", "월 퇴직자 ÷ 월 평균 재직 인원 × 100", f"{int(cnt.sum())}명 / 월평균 {rate.mean():.1f}%",
            "연말 집중 등 시기 패턴에 맞춰 인수인계·채용 시점을 잡는다", "퇴직률이 2개월 연속 오르면 퇴직 면담 기록 검토",
            chart, "계산", f"기준일 재직자 {n}명의 관측기간 {obs_txt} 실적", bench_txt=bench_line("turnover_rate", "단일 회사, 관측 코호트"))
        tc = ex.type.value_counts()
        vshare = tc.get(vol, 0) / tc.sum() * 100
        cols_ = {k: PALETTE[i] for i, k in enumerate(tc.index)}
        add(7, "퇴직", "자발·비자발 구분", "자발 퇴직자 ÷ 전체 퇴직자 × 100", f"자발 {vshare:.1f}% ({tc.get(vol, 0)}/{tc.sum()}명)",
            "처우·관리 문제인지 구조 조정인지 갈라 대응한다", thr["voluntary_share_pct"]["action"],
            stack100([("전체 퇴직", tc.to_dict())], list(tc.index), cols_), "계산", f"관측 {obs_txt} 퇴직자",
            warn=vshare >= thr["voluntary_share_pct"]["warn"], bench_txt=bench_line("voluntary_turnover", "단일 회사"))
    else:
        for i, nm in ((6, "월별 퇴직 건수·퇴직률"), (7, "자발·비자발 구분")):
            add(i, "퇴직", nm, "-", need("exits.exit_date", "exits.exit_type"), "-", "-", status="데이터 없음")
    # ⑧ 생존곡선 ⑨ 코호트 잔존 (hr-risk 모드 S 결과를 읽기만 함)
    sp = Path(surv_dir) / "survival.csv" if surv_dir else None
    if sp and sp.exists():
        cv = pd.read_csv(sp)
        tmax = float((obs_end - as_of).days) if obs_end is not None else float(cv.time.max())
        s_end = float(cv.survival.iloc[-1])
        med = "관측 기간 안 50% 미도달(산출 불가)" if s_end > 0.5 else f"{int(cv[cv.survival <= .5].time.iloc[0])}일"
        add(8, "근속", "생존곡선 + 중앙생존시간", "t일 시점 잔존 확률(Kaplan–Meier, 자발적 퇴사 = 이벤트, 재직 = 검열)",
            f"{tmax:.0f}일 잔존 {s_end*100:.1f}% · 누적 퇴사위험 {(1-s_end)*100:.1f}% · 중앙 {med}", "같은 퇴직률이라도 초반형·후반형을 갈라 온보딩·장기 처우를 정한다",
            "중앙생존시간이 짧아지면 입사 6개월 프로그램 점검", step_curves({"전체": cv}, "생존곡선", tmax), "계산", f"{pop_all}, 관측 {obs_txt}")
        cp = Path(surv_dir) / "survival_by_cohort.csv"
        if cp.exists():
            cc = pd.read_csv(cp)
            curves = {k: cc[cc.cohort == k] for k in [c[2] for c in COHORTS] if (cc.cohort == k).any()}
            add(9, "근속", "근속 코호트별 잔존 곡선", "코호트별 t일 잔존 확률", " / ".join(f"{k} {c.survival.iloc[-1]*100:.1f}%" for k, c in curves.items()),
                "어느 근속 구간에서 새는지 본다", "가장 낮은 코호트에 맞춘 리텐션 대책(온보딩·경력 경로·보상)",
                step_curves(curves, "코호트 잔존", tmax), "계산", "기준일 근속 코호트(≤2/2~5/5~10/10+년). 코호트 간 차이 유의성은 모델 요약 카드의 log-rank 참고")
    else:
        add(8, "근속", "생존곡선 + 중앙생존시간", "Kaplan–Meier", need("hr-risk 모드 S 출력(survival.csv)"), "-", "-", status="데이터 없음")
        add(9, "근속", "근속 코호트별 잔존 곡선", "코호트별 KM", need("hr-risk 모드 S 출력(survival_by_cohort.csv)"), "-", "-", status="데이터 없음")
    # ⑩ 연령·세대별 5년 내 이탈률
    add(10, "근속", "연령·세대별 5년 내 이탈률", "입사 후 5년 내 이탈자 ÷ 연령 코호트 입사자 × 100",
        need("과거 5년 이상 입사·퇴사 이력(기준일 이전 퇴사자 포함)"), "\"MZ는 인내심이 없다\" 같은 관념을 데이터로 점검한다",
        "이력 데이터가 쌓이면 연령 집단별 곡선으로 판단(연령은 설명용, 점수에는 쓰지 않음)", status="데이터 없음",
        cols="원본은 기준일 재직자 + 180일 관측뿐이라 5년 이탈을 셀 수 없음")
    # ⑪ 근속 구간 분포
    tb = band(emp.tenure_years, TENURE_BANDS).value_counts().reindex([b[2] for b in TENURE_BANDS], fill_value=0)
    add(11, "근속", "근속 구간 분포", "구간별 인원 ÷ 전체 × 100", f"평균 근속 {emp.tenure_years.mean():.1f}년",
        "숙련 편중·고령화를 보고 승계 계획을 세운다", "10년+ 비중이 높은 부서는 승계 후보 지정",
        stack100([("전체", tb.to_dict())], list(tb.index), {k: PALETTE[i] for i, k in enumerate(tb.index)}), "계산", pop_all,
        bench_txt=bench_line("avg_tenure", "단일 회사 정규·계약직"))
    # ⑫ 1년 미만 이탈률
    if ex is None or "hire_date" not in ex or "tenure_years" not in emp:
        add(12, "근속", "1년 미만 이탈률", "-", need("exits.exit_date", "employees.hire_date", "employees.tenure_years"), "-", "-", status="데이터 없음")
    else:
        new = emp[emp.tenure_years < 1]
        e1 = ex[ex.emp_id.isin(new.emp_id) & ((ex.date - pd.to_datetime(ex.hire_date)).dt.days < 365)]
        r1 = len(e1) / len(new) * 100 if len(new) else None
        bydept = new.groupby("dept").size().to_frame("n").join(e1.groupby("dept").size().rename("e")).fillna(0)
        bydept = bydept[bydept.n >= thr["min_cell_n"]]
        add(12, "근속", "1년 미만 이탈률", "기준일 근속 1년 미만 인원 중 입사 12개월 안에 퇴직한 인원 ÷ 그 인원 × 100",
            f"{r1:.1f}% ({len(e1)}/{len(new)}명)" if r1 is not None else "해당 인원 없음", "채용 품질과 온보딩 문제를 가른다",
            thr["first_year_exit_pct"]["action"],
            hbar(list(zip(bydept.index, (bydept.e / bydept.n * 100).round(1))), "%") if len(bydept) else '<p class="na">부서별은 5명 이상 부서 없음</p>',
            "부분", f"근속 1년 미만 {len(new)}명, 관측 {obs_txt}만 확인", warn=(r1 or 0) >= thr["first_year_exit_pct"]["warn"],
            cols="관측 180일 안의 퇴직만 보이므로 실제보다 낮을 수 있음")
    # ⑬ 월 평균 야근 추이
    if att is not None and "overtime_h" in att:
        mo = att.groupby("month").overtime_h.mean().round(2)
        bydiv = att.groupby(["month", "division"]).overtime_h.mean().unstack()
        diffs = mo.diff().dropna()
        streak = 0
        for v in reversed(list(diffs)):
            if v > 0:
                streak += 1
            else:
                break
        series = {"전사": list(mo.values)} | {dv: list(bydiv[dv].values) for dv in bydiv.columns}
        add(13, "비용·운영", "★ 월 평균 야근(초과근무) 추이", "Σ월 초과근무시간 ÷ 그 달 근태 기록 인원", f"{mo.iloc[-1]:.1f}h ({mo.index[-1]}) · 연속 증가 {streak}개월",
            "과로 부서를 찾아 업무 재분배·충원을 결정한다", thr["overtime_rising_months"]["action"],
            line_chart([m[2:] for m in mo.index], series, "h", "월 평균 야근"), "계산", f"근태 기록 인원, {mo.index[0]}~{mo.index[-1]}",
            warn=streak >= thr["overtime_rising_months"]["warn"], bench_txt="기준선 없음(공식 통계는 초과근로 증감률만 있고 절대값 없음)")
        # ⑭ 근속 구간별 초과근무–퇴직
        if ex is not None:
            # 반올림: 중앙값과 같은 값(동률)이 numpy 버전별 부동소수 오차로 상·하위를 오가지 않게 (PC 두 대 실행 결과 차이로 확인)
            a3 = att[att.month.isin(sorted(att.month.unique())[-3:])].groupby("emp_id").overtime_h.mean().round(2)
            t = emp.set_index("emp_id")[["tenure_years"]].join(a3.rename("ot"))
            t["left"] = t.index.isin(ex[ex.type == vol].emp_id)
            t["coh"] = band(t.tenure_years, COHORTS)
            rows, lab = [], []
            for _, _, c in COHORTS:
                s = t[t.coh == c]
                if len(s) < 2 * thr["min_cell_n"]:
                    rows.append((c, None, None, len(s)))
                    continue
                hi = s.ot >= s.ot.median()
                rows.append((c, s[hi].left.mean() * 100, s[~hi].left.mean() * 100, len(s)))
            tbl = "".join(f"<tr><th>{c}</th><td class=num>{n_}</td>" + (f"<td class=num>{a:.1f}%</td><td class=num>{b:.1f}%</td><td class=num>{(a / b if b else float('nan')):.2f}</td>"
                          if a is not None else "<td colspan=3 class=na>표본 부족</td>") + "</tr>" for c, a, b, n_ in rows)
            add(14, "비용·운영", "근속 구간별 초과근무–퇴직 위험", "코호트 안에서 최근 3개월 야근 중앙값 이상 vs 미만의 자발적 퇴직률과 비(상위 ÷ 하위)",
                "표 참조", "2년 이하 허니문기 케어와 장기 근속자 과로 관리를 가른다",
                "비가 1보다 크게 높은 코호트에 업무량 조정 우선", f"<table><tr><th>코호트</th><th class=num>n</th><th class=num>야근 상위</th><th class=num>야근 하위</th><th class=num>비</th></tr>{tbl}</table>",
                "계산", f"{pop_all}, 관측 {obs_txt}", cols="비율 비교(위험비 아님). 표본이 작아 유의성 검정 없음 — 방향 참고")
            pts = [(dname, r["월평균야근h"], r["퇴직률%"], r["인원"]) for dname, r in dept.iterrows() if pd.notna(r.get("월평균야근h"))]
            add(15, "비용·운영", "부서별 초과근무 vs 퇴직률", "x = 부서 월평균 야근, y = 부서 관측기간 퇴직률, 크기 = 인원", f"{len(pts)}개 부서",
                "과로와 이탈이 겹치는 부서를 한눈에 찾는다", "오른쪽 위 부서는 충원·업무 재분배 우선 검토",
                scatter([(p[0].split(" · ")[1], *p[1:]) for p in pts], "월평균 야근(h)", "퇴직률(%)", "산점도"), "계산", f"{pop_all}")
        else:
            for i, nm in ((14, "근속 구간별 초과근무–퇴직 위험"), (15, "부서별 초과근무 vs 퇴직률")):
                add(i, "비용·운영", nm, "-", need("exits.exit_date", "exits.exit_type"), "-", "-", status="데이터 없음")
    else:
        for i, nm in ((13, "★ 월 평균 야근(초과근무) 추이"), (14, "근속 구간별 초과근무–퇴직 위험"), (15, "부서별 초과근무 vs 퇴직률")):
            add(i, "비용·운영", nm, "-", need("attendance.overtime_h", "attendance.month"), "-", "-", status="데이터 없음")
    # ⑯ 인건비
    if "base_salary_10k" in emp:
        tot = emp.base_salary_10k.sum()
        div = emp.groupby("division").base_salary_10k.mean().round(0)
        add(16, "비용·운영", "인건비 총액·1인당 인건비(기본연봉 기준)", "Σ기본연봉 / Σ기본연봉 ÷ 재직 인원 (수당·상여·퇴직급여 제외)",
            f"총 {tot/10000:,.1f}억원/년 · 1인당 {tot/n:,.0f}만원/년", "인력 계획 예산과 부서별 원가를 판단한다",
            "1인당 인건비가 빠르게 오르는 부서는 직급 구성·보상 정책 점검",
            hbar(list(zip(div.index, div.values)), "만원", "{:,.0f}"), "부분", pop_all,
            cols="수당·상여 열이 없어 기본연봉만 합산", bench_txt=bench_line("labor_cost_per_head", "기본연봉만, 노동비용 항목 정의 다름"))
    else:
        add(16, "비용·운영", "인건비 총액·1인당 인건비(기본연봉 기준)", "-", need("employees.base_salary_10k"), "-", "-", status="데이터 없음")
    # ⑰ 결근·휴가 사용률
    parts, chart17 = [], ""
    if "leave_used" in emp and "leave_granted" in emp:
        lu = emp.leave_used.sum() / emp.leave_granted.sum() * 100
        parts.append(f"연차 사용률 {lu:.1f}%")
        dlu = (emp.groupby("division").leave_used.sum() / emp.groupby("division").leave_granted.sum() * 100).round(1)
        chart17 += "<h4>본부별 연차 사용률</h4>" + hbar(list(zip(dlu.index, dlu.values)), "%")
    if att is not None and "absent_days" in att and "scheduled_days" in att:
        ab = att.absent_days.sum() / att.scheduled_days.sum() * 100
        parts.append(f"결근율 {ab:.2f}%")
        dab = (att.groupby("division").absent_days.sum() / att.groupby("division").scheduled_days.sum() * 100).round(2)
        chart17 += "<h4>본부별 결근율(최근 12개월)</h4>" + hbar(list(zip(dab.index, dab.values)), "%", "{:.2f}", warn=thr["absence_pct"]["warn"])
    add(17, "비용·운영", "결근·휴가 사용률", "사용 연차 ÷ 부여 연차 × 100 / 결근일 ÷ 소정근로일 × 100",
        " · ".join(parts) or need("employees.leave_used", "attendance.absent_days"), "소진·번아웃 신호를 조기에 잡는다",
        thr["leave_usage_pct"]["action"], chart17, "계산" if parts else "데이터 없음", f"{pop_all}, 근태 최근 12개월",
        cols="근로기준법 개정(법률 제21784호, 2027.6.10. 시행): 연차 분할 청구·사용 이유 불리한 처우 금지. 시행 뒤 분할 사용분 집계 기준을 다시 확인",
        bench_txt="기준선 없음(공식 연차 사용률·결근율 통계 없음)")
    # ⑱ 부서별 위험 등급 분포 ⑲ 등급별 요인 ⑳ 부서×근속 히트맵 — hr-risk 결과 그대로
    r = res_emp.copy()
    r["위험등급"] = r["위험등급"].where(r["위험등급"].isin(["상", "중", "하"]), "미분류")
    r["dept"] = r["본부"].astype(str).str.strip() + " · " + r["팀"].astype(str).str.strip()
    gd = r.groupby("dept")["위험등급"].value_counts().unstack(fill_value=0)
    gd["_r"] = gd.get("상", 0) / gd.sum(axis=1)
    gd = gd.sort_values("_r", ascending=False, kind="mergesort").drop(columns="_r")
    hi = (r["위험등급"] == "상").mean() * 100
    warn_depts = [dn for dn, row in gd.iterrows() if row.get("상", 0) / row.sum() * 100 >= thr["high_risk_share_pct"]["warn"] and row.sum() >= thr["min_cell_n"]]
    add(18, "퇴직", "★ 부서별 위험 등급 분포", "부서별 등급 인원 ÷ 부서 인원 × 100 (hr-risk 결과 그대로)",
        f"고위험 {int((r['위험등급'] == '상').sum())}명 · {hi:.1f}% / 기준 초과 부서 {len(warn_depts)}곳",
        "부서장 면담 순서와 개입 강도를 정한다", thr["high_risk_share_pct"]["action"],
        stack100([(dn, row.to_dict()) for dn, row in gd.iterrows()], ["상", "중", "하", "미분류"],
                 {k: v[1] for k, v in GRADE.items()}, {k: f"{k}·{v[0]}" for k, v in GRADE.items()}),
        "계산", f"hr-risk 결과 {len(r)}명", warn=bool(warn_depts), cols="점수는 퇴사 확률이 아니라 먼저 확인할 순서")
    groups = {"근무 조건": ["12개월_지각횟수", "최근3개월_평균야근h"], "근로시간 변화": ["인정근로증감h"],
              "보상": ["인상후경과월", "최근인상률", "밴드내위치"], "평가": ["평가하락", "최근평가점수"],
              "성장·업무 상태": ["승진후경과월", "교육이수h", "연차사용률"]}
    sign = {"최근인상률": -1, "밴드내위치": -1, "최근평가점수": -1, "교육이수h": -1, "연차사용률": -1, "인정근로증감h": -1}
    z = {}
    for gname, cols_ in groups.items():
        cs = [c for c in cols_ if c in r]
        if cs:
            zz = sum(sign.get(c, 1) * (r[c] - r[c].mean()) / (r[c].std() or 1) for c in cs) / len(cs)
            z[gname] = zz.groupby(r["위험등급"]).mean()
    prof = pd.DataFrame(z)
    ptbl = "<table class=heat><tr><th>등급</th>" + "".join(f"<th class=num>{c}</th>" for c in prof.columns) + "<th class=num>설문</th></tr>" + "".join(
        f"<tr><th>{gname}</th>" + "".join(f'<td class=num style="background:rgba(164,22,26,{max(min(v, 1), 0)*.7:.2f})">{v:+.2f}</td>' for v in row) + "<td class='num na'>미사용</td></tr>"
        for gname, row in prof.reindex([g for g in ["상", "중", "하"] if g in prof.index]).iterrows()) + "</table>"
    add(19, "퇴직", "등급별 리스크 요인 프로파일", "등급별 요인 축 평균(지표를 위험 방향으로 맞춘 z점수 평균, +일수록 위험 쪽)", "표 참조",
        "'누구'가 아니라 '무엇'을 손댈지 정한다(처우·업무량·관리자)", "'상' 등급에서 가장 높은 축부터 제도 점검",
        ptbl, "계산", f"hr-risk 결과 {len(r)}명", cols="설문 축은 응답 사용 동의 기준이 없어 쓰지 않음(점수 제외 규칙)")
    r["tb"] = band(r["근속연수"], COHORTS) if "근속연수" in r else "-"
    min_n = thr["min_cell_n"]

    def cell(dn, c):
        s = r[(r.dept == dn) & (r.tb == c)]
        return ((s["위험등급"] == "상").mean() * 100 if len(s) else 0, len(s))
    add(20, "퇴직", "부서 × 근속 구간 위험 히트맵", "셀 '상' 인원 ÷ 셀 인원 × 100 (5명 미만 셀은 표본 부족)", f"{len(gd)}개 부서 × {len(COHORTS)}구간",
        "셀 단위로 타깃 개입(예: 3년차 개발팀)을 정한다", "진한 셀 상위 3곳에 맞춤 면담·업무 조정",
        heat(list(gd.index), [c[2] for c in COHORTS], cell, min_n), "계산", f"hr-risk 결과 {len(r)}명")
    # 선택 21 교육 / 23 모델 요약
    if T["hours"] is not None:
        tr = pd.DataFrame({"emp_id": T["emp_id"].values, "h": T["hours"].values, "at": pd.to_datetime(T["completed_at"].values)})
        tr = tr[(tr["at"] <= as_of) & (tr["at"] > as_of - pd.DateOffset(years=1))].merge(emp[["emp_id", "division"]], on="emp_id")
        per = (tr.groupby("division").h.sum() / emp.groupby("division").size()).round(1)
        add(21, "비용·운영", "1인당 교육시간(선택)", "최근 12개월 이수 교육시간 ÷ 재직 인원", f"{tr.h.sum() / n:.1f}h/인",
            "육성 투자 배분을 판단한다", "교육시간이 낮은 본부는 육성 계획 점검", hbar(list(zip(per.index, per.values)), "h"), "계산", pop_all)
    card = Path(surv_dir) / "퇴직위험결과_{:%Y%m}.xlsx".format(as_of) if surv_dir else None
    if card and card.exists():
        mc = pd.read_excel(card, sheet_name="모델카드").set_index("항목")["값"]
        me = pd.read_excel(card, sheet_name="모델평가", nrows=2)
        cx = pd.read_excel(card, sheet_name="모델평가", skiprows=5, nrows=40)  # Cox 표: '변수' 헤더 행부터
        cx = cx[pd.to_numeric(cx.iloc[:, 4], errors="coerce") < 0.05]
        sig = " · ".join(f"{v} HR {h} (95% CI {lo}–{hi})" for v, h, lo, hi in cx.iloc[:, :4].itertuples(index=False))
        rows = "".join(f"<tr><th>{esc(m)}</th><td class=num>{a}</td><td class=num>{c}</td><td class=num>{b}</td></tr>"
                       for m, a, c, b in zip(me["모델"], me.iloc[:, 1], me["C-index"], me.iloc[:, 3]))
        add(23, "퇴직", "모델 요약 카드(선택)", "AUROC·C-index·예측확률오차(Brier)·중앙생존시간·log-rank",
            f"중앙생존: {mc.get('중앙 생존시간')}", "대시보드 숫자의 해석 한계를 함께 본다", "C-index가 0.6 아래로 떨어지면 지표 재선정 논의",
            f"<table><tr><th>모델(5-fold)</th><th class=num>AUROC</th><th class=num>C-index</th><th class=num>예측확률오차</th></tr>{rows}</table>"
            f"<p><b>위험 증가와 연관된 요인(Cox, p&lt;0.05)</b> {esc(sig or '없음')}</p>"
            f"<p class=na>코호트 log-rank: {esc(mc.get('log-rank(코호트 4집단)'))} · 평가 수치는 같은 라벨로 지표를 골라 낙관적</p>",
            "계산", "hr-risk 모드 S 모델카드")
    return M, dict(as_of=as_of, n=n, dept=dept, gd=gd, r=r, emp=emp, obs=obs_txt, warn_depts=warn_depts)


# ---------- 데이터 품질 ----------
def quality(d, ctx):
    emp, as_of = ctx["emp"], ctx["as_of"]
    rows = []
    for c in ("emp_id", "hire_date", "division", "team"):
        if c in emp:
            rows.append(("필수 열 결측", c, int(emp[c].isna().sum())))
    rows.append(("중복 사번", "emp_id", int(emp.emp_id.duplicated().sum())))
    if "hire_date" in emp:
        rows.append(("미래 입사일(기준일 이후)", "hire_date", int((pd.to_datetime(emp.hire_date) > as_of).sum())))
    if "base_salary_10k" in emp:
        rows.append(("급여 0 이하", "base_salary_10k", int((emp.base_salary_10k <= 0).sum())))
    if "tenure_years" in emp:
        rows.append(("음수 근속", "tenure_years", int((emp.tenure_years < 0).sum())))
    names = pd.concat([emp.division.astype(str), emp.team.astype(str)])
    norm = names.str.replace(r"\s+", "", regex=True).str.lower()
    variants = names.groupby(norm).nunique()
    rows.append(("부서명 표기 불일치(공백·대소문자)", "division/team", int((variants > 1).sum())))
    X = d.cfg["exits"]
    xs = d.x.get(X["sheet"])
    if xs is not None and X.get("exit_date") in xs and "hire_date" in emp:
        m = xs[[X["emp_id"], X["exit_date"]]].merge(emp[["emp_id", "hire_date"]], left_on=X["emp_id"], right_on="emp_id")
        rows.append(("퇴사일 < 입사일", "exit_date", int((pd.to_datetime(m[X["exit_date"]]) < pd.to_datetime(m.hire_date)).sum())))
    return pd.DataFrame(rows, columns=["점검", "열", "건수"])


# ---------- HTML ----------
CSS = """
:root{--bg:#f4f5f7;--s1:#fff;--line:#e3e5e8;--t1:#1b1d21;--t2:#5a5f66;--acc:#0b5cad}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--t1);font:14px/1.55 -apple-system,"Segoe UI",Roboto,"Malgun Gothic",Arial,sans-serif;font-variant-numeric:tabular-nums}
main{max-width:1320px;margin:0 auto;padding:16px 32px 32px}h1{font-size:20px;margin:0}.sub{color:var(--t2);font-size:13px;margin:4px 0 16px}
h2{font-size:18px;margin:24px 0 12px}h3{font-size:16px;margin:0}h4{font-size:13px;color:var(--t2);margin:12px 0 6px}
.tabs{display:flex;gap:8px;margin:0 0 16px}.tabs button{font:inherit;padding:8px 16px;border:1px solid #c4c8cd;background:#fff;border-radius:4px;cursor:pointer}
.tabs button[aria-selected=true]{background:var(--acc);color:#fff;border-color:var(--acc)}
.banner{background:#fff;border-left:4px solid var(--acc);padding:16px;margin:0 0 16px;border-radius:4px}
.exec{display:grid;grid-template-columns:repeat(4,1fr);gap:16px;margin-bottom:16px}.k{background:#fff;border:1px solid var(--line);border-radius:6px;padding:12px 16px}
.k .l{color:var(--t2);font-size:13px}.k .v{font-size:26px;font-weight:700}.k .p{color:var(--t2);font-size:12px}
.grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:16px}
.card{background:#fff;border:1px solid var(--line);border-radius:6px;padding:16px;display:flex;flex-direction:column;gap:8px}
.card.wide{grid-column:1/-1}.card .hd{display:flex;justify-content:space-between;gap:8px;align-items:baseline}
.badge{font-size:12px;padding:1px 8px;border-radius:10px;background:#eef3f9;color:var(--acc);white-space:nowrap}.badge.na{background:#eee;color:#555}.badge.part{background:#fff4e5;color:#8a4b00}
.val{font-size:20px;font-weight:700}.warn{color:#A4161A;font-weight:700}
.meta{font-size:12px;color:var(--t2);border-top:1px solid var(--line);padding-top:8px}.meta b{color:var(--t1)}
.na{color:var(--t2);font-size:13px}
.hb,.sb{display:grid;grid-template-columns:170px 1fr 110px;gap:8px;align-items:center;font-size:12px;margin:3px 0}.hb>span:first-child,.sb>span:first-child{text-align:right}
.track{height:12px;background:#f0f1f3;border-radius:2px}.track i{display:block;height:100%;border-radius:2px}.v{color:var(--t2)}
.bar{display:flex;height:18px;background:#f0f1f3;border-radius:2px;overflow:hidden}.bar span{display:flex;align-items:center;justify-content:center;font-size:11px;font-weight:600;border-right:1px solid #fff}
.g4{display:grid;grid-template-columns:repeat(2,1fr);gap:8px 24px}.g4 .hb{grid-template-columns:150px 1fr 90px}
.legend{display:flex;gap:14px;flex-wrap:wrap;font-size:12px;color:var(--t2)}.legend i{display:inline-block;width:10px;height:10px;margin-right:5px;border:1px solid rgba(0,0,0,.15)}
table{border-collapse:collapse;width:100%;font-size:13px}th,td{padding:6px 8px;border-bottom:1px solid var(--line);text-align:left}th{color:var(--t2);font-weight:600}.num{text-align:right}
.heat td{text-align:center}.heat small{opacity:.8}
svg{width:100%;height:auto}svg .grid{stroke:var(--line)}svg .ax{fill:var(--t2);font-size:11px}svg .lbl{font-size:11px;fill:var(--t1)}
select{font:inherit;padding:6px 8px;border:1px solid #c4c8cd;border-radius:4px}
:focus-visible{outline:3px solid #0b5cad;outline-offset:2px}
.pane[hidden]{display:none}
@media print{.tabs{display:none}.pane[hidden]{display:block}.card{break-inside:avoid}}
@media (max-width:900px){.grid,.exec{grid-template-columns:1fr}}
"""


def card(m):
    badge = {"계산": "", "부분": "part", "데이터 없음": "na"}[m["status"]]
    warn = ' <span class="warn">▲ 기준 초과</span>' if m["warn"] else ""
    return f"""<article class="card{' wide' if m['id'] in (2, 18, 20) else ''}" id="m{m['id']}">
<div class="hd"><h3>{m['id']}. {esc(m['name'])}</h3><span class="badge {badge}">{esc(m['axis'])} · {esc(m['status'])}</span></div>
<div class="val">{esc(m['value'])}{warn}</div>{m['chart']}
<div class="meta"><b>판단 용도</b> {esc(m['use'])}<br><b>그때 할 일</b> {esc(m['action'])}<br><b>정의</b> {esc(m['definition'])}
{f"<br><b>모집단·기간</b> {esc(m['pop'])}" if m['pop'] else ""}{f"<br><b>주의</b> {esc(m['cols'])}" if m['cols'] else ""}{f"<br><b>비교 기준선</b> {esc(m['bench'])}" if m['bench'] else ""}</div></article>"""


def page(M, ctx, q, log, missing):
    as_of, n, r, dept = ctx["as_of"], ctx["n"], ctx["r"], ctx["dept"]
    get = {m["id"]: m for m in M}
    hi = (r["위험등급"] == "상").sum()
    exec_k = [("총인원", f"{n}명", f"{as_of:%Y-%m-%d} 재직"), ("고위험(상)", f"{hi}명 · {hi/n*100:.1f}%", "hr-risk 등급, 확률 아님"),
              ("관측기간 퇴직", get[6]["value"] if 6 in get else "-", ctx["obs"]), ("자발 퇴직 비중", get[7]["value"].replace("자발 ", "") if 7 in get else "-", "관측기간 퇴직자"),
              ("평균 근속", f"{ctx['emp'].tenure_years.mean():.1f}년", "재직자"), ("월 평균 야근", get[13]["value"].split(" ·")[0] if 13 in get else "-", "최근 월, 전사"),
              ("연차 사용률", get[17]["value"].split(" · ")[0].replace("연차 사용률 ", "") if 17 in get else "-", "재직자 합계"), ("6개월 누적 퇴사위험", get[8]["value"].split("누적 퇴사위험 ")[-1].split(" ·")[0] if 8 in get else "-", "180일, Kaplan–Meier(1 − 잔존)")]
    exec_html = "".join(f'<div class="k"><div class="l">{esc(a)}</div><div class="v">{esc(b)}</div><div class="p">{esc(c)}</div></div>' for a, b, c in exec_k)
    wd = ctx["warn_depts"]
    banner = (f"고위험 {hi/n*100:.1f}%. 고위험 비중 기준({ctx["hr_warn"]:.0f}%) 이상 부서 {len(wd)}곳: {', '.join(wd[:4])}. "
              f"전월 비교는 이전 달 결과가 없어 표시하지 않습니다.")
    # D-03: 모드 S 결과 없이 만들면 정적 분류 화면임을 맨 위에 밝힌다
    no_time = ('<p class="banner" id="no-time"><b>시간축 없음(정적 분류)</b><br>hr-risk 모드 S 결과 없이 만든 화면입니다. '
               '위험은 상/중/하 등급(순위)으로만 보이고, 생존곡선·6개월 누적위험은 표시하지 않습니다. --survival 폴더를 주면 표시됩니다.</p>'
               if get.get(8, {}).get("status") == "데이터 없음" else "")
    order = {"인원": 0, "채용": 1, "퇴직": 2, "근속": 3, "비용·운영": 4}
    sections = ""
    for ax in order:
        cs = [m for m in M if m["axis"] == ax]
        sections += f'<h2>{ax}</h2><div class="grid">' + "".join(card(m) for m in sorted(cs, key=lambda m: m["id"])) + "</div>"
    # 부서장 뷰: 부서 하나만 보이는 표(JS는 보기 전환만, 숫자는 위에서 계산된 값)
    dv = dept.join(ctx["gd"], how="left").fillna(0)
    dv_rows = "".join(f'<tr data-d="{esc(i)}" hidden><th>{esc(i)}</th>' + "".join(f"<td class=num>{v:.1f}</td>" if isinstance(v, float) else f"<td class=num>{v}</td>" for v in row.values) + "</tr>"
                      for i, row in dv.iterrows())
    dv_head = "<tr><th>부서</th>" + "".join(f"<th class=num>{esc(c)}</th>" for c in dv.columns) + "</tr>"
    opts = "".join(f"<option>{esc(i)}</option>" for i in dv.index)
    lst = r.sort_values(["우선확인점수(순위,확률아님)", "가명ID"], ascending=[False, True], kind="mergesort")[["가명ID", "dept", "위험등급", "우선확인점수(순위,확률아님)", "판단근거"]]
    lst_rows = "".join(f'<tr data-d="{esc(x.dept)}"><td>{esc(x.가명ID)}</td><td>{esc(x.dept)}</td><td>{esc(x.위험등급)}·{GRADE.get(x.위험등급, ("",))[0]}</td>'
                       f'<td class=num>{x[4]:.1f}</td><td>{esc(x.판단근거)}</td></tr>' for x in lst.itertuples())
    # D-02 ③ 모드 S 6개월 누적위험 목록. 결과 엑셀 값을 그대로 보여 줄 뿐 재계산하지 않음(D-01). 실제(검증용) 열은 싣지 않음
    se = ctx.get("surv_emp")
    if se is not None:
        se = se.merge(r[["가명ID", "dept"]], on="가명ID", how="left").sort_values(["6개월 누적위험%", "가명ID"], ascending=[False, True], kind="mergesort")
        s_rows = "".join(f'<tr data-d="{esc(x.dept)}"><td>{esc(x.가명ID)}</td><td>{esc(x.dept)}</td><td>{esc(x.근속코호트)}</td>'
                         f'<td class=num>{float(x["6개월 누적위험%"]):.1f}%</td>'
                         f'<td{f" style=color:{RED};font-weight:600" if x.위험밴드 == "상" else ""}>{esc(x.위험밴드)}</td><td>{esc(x.상위요인)}</td></tr>'
                         for _, x in se.iterrows())
        s_html = ('<h2>6개월 누적위험 목록 <small class=na>hr-risk 모드 S · 기준일부터 6개월 누적(이번 달 확률 아님) · 밴드 상=상위 20%, 중=다음 40%, 하=나머지</small></h2>'
                  f'<table id="stab"><tr><th>가명ID</th><th>부서</th><th>근속코호트</th><th class=num>6개월 누적위험</th><th>위험밴드</th><th>상위요인</th></tr>{s_rows}</table>')
    else:
        s_html = '<h2>6개월 누적위험 목록</h2><p class="na">표시 안 함: hr-risk 모드 S 결과(퇴직위험결과_YYYYMM.xlsx)가 없습니다. --survival 폴더를 주면 표시됩니다.</p>'
    qhtml = q.to_html(index=False, border=0)
    mhtml = "".join(f"<tr><td>{esc(a)}</td><td>{esc(b)}</td><td>{esc(c)}</td></tr>" for a, b, c in missing) or "<tr><td colspan=3>없음</td></tr>"
    lhtml = "".join(f"<tr><th>{esc(k)}</th><td>{esc(v)}</td></tr>" for k, v in log)
    return f"""<!DOCTYPE html><html lang="ko"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>HR 인력·퇴직 위험 대시보드 {as_of:%Y-%m}</title><style>{CSS}</style></head><body><main>
<h1>HR 인력·퇴직 위험 대시보드 · {as_of:%Y-%m}</h1>
<p class="sub">기준일 {as_of:%Y-%m-%d} · 위험 등급은 퇴사 확률이 아니라 HR이 먼저 확인할 순서 · 내부 HR 전용</p>
<div class="tabs" role="tablist"><button role="tab" aria-selected="true" data-p="exec">① 경영진 요약</button><button role="tab" aria-selected="false" data-p="dept">② 부서장 뷰</button><button role="tab" aria-selected="false" data-p="list">③ 개인 리스트</button><button role="tab" aria-selected="false" data-p="dq">데이터 품질·실행 기록</button></div>
<section class="pane" id="exec"><p class="banner"><b>이번 달 한 줄 결론</b><br>{esc(banner)}</p>{no_time}<div class="exec">{exec_html}</div>{sections}</section>
<section class="pane" id="dept" hidden><p><label>부서 선택 <select id="dsel"><option value="">— 부서를 고르세요 —</option>{opts}</select></label></p>
<p class="na">부서를 고르면 그 부서 행만 보입니다. 보기 전환일 뿐 다른 부서 값과 개인 리스트도 이 파일 안에 있으므로, 부서장에게 파일을 그대로 보내지 않습니다(내부 HR 전용). 숫자는 경영진 요약과 같은 계산값입니다.</p>
<table id="dtab">{dv_head}{dv_rows}</table></section>
<section class="pane" id="list" hidden><p class="na">가명ID만 표시합니다(이름·사번 없음). 부서 선택이 있으면 그 부서만 보입니다.</p>
<h2>우선확인 순위 목록 <small class=na>hr-risk 모드 C · 점수는 순위이며 확률 아님</small></h2>
<table id="ltab"><tr><th>가명ID</th><th>부서</th><th>등급</th><th class=num>우선확인점수(순위)</th><th>판단근거</th></tr>{lst_rows}</table>
{s_html}</section>
<section class="pane" id="dq" hidden><h2>데이터 품질 점검 <small class=na>고치지 않고 목록만 — 판단은 HR</small></h2>{qhtml}
<h2>열이 없어 못 낸 항목</h2><table><tr><th>표준 열</th><th>시트</th><th>설정된 실제 열</th></tr>{mhtml}</table>
<h2>실행 기록(감사)</h2><table>{lhtml}</table></section>
<script>
const tabs=document.querySelectorAll('[role=tab]');tabs.forEach(t=>t.onclick=()=>{{tabs.forEach(x=>x.setAttribute('aria-selected',x===t));document.querySelectorAll('.pane').forEach(p=>p.hidden=p.id!==t.dataset.p)}});
document.getElementById('dsel').onchange=e=>{{const v=e.target.value;document.querySelectorAll('#dtab tr[data-d]').forEach(r=>r.hidden=r.dataset.d!==v);document.querySelectorAll('#ltab tr[data-d],#stab tr[data-d]').forEach(r=>r.hidden=v&&r.dataset.d!==v)}};
</script></main></body></html>"""


def sha(p):
    return hashlib.sha256(Path(p).read_bytes()).hexdigest()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--raw", required=True)
    ap.add_argument("--result", required=True, help="hr-risk 모드 C 결과 퇴직위험_결과_YYYYMM.xlsx")
    ap.add_argument("--survival", help="hr-risk 모드 S 출력 폴더(survival.csv·퇴직위험결과_YYYYMM.xlsx)")
    ap.add_argument("--config", default=str(CFG))
    ap.add_argument("--out", default=".")
    a = ap.parse_args()
    cfgdir = Path(a.config)
    cfg = json.loads((cfgdir / "columns.json").read_text(encoding="utf-8"))
    thr = json.loads((cfgdir / "thresholds.json").read_text(encoding="utf-8"))
    for _k, _v in thr.items():  # "이 값" 같은 자리에 실제 기준 숫자를 넣어 카드·엑셀·요약이 같은 문장을 쓰게 한다
        if isinstance(_v, dict) and "action" in _v:
            _w = f'{_v.get("warn", _v.get("warn_below")):g}'
            _v["action"] = (_v["action"].replace("이 값(%p)", f"{_w}%p").replace("이 개월 수만큼", f"{_w}개월")
                            .replace("이 시간", f"{_w}시간").replace("이 값", f"{_w}%"))
    bench = json.loads((cfgdir / "benchmarks.json").read_text(encoding="utf-8"))["items"] if (cfgdir / "benchmarks.json").exists() else []
    if not Path(a.result).is_file():
        stop(f"결과 파일 없음: {a.result}. hr-risk를 먼저 실행해 주세요.")
    if "모델카드" in pd.ExcelFile(a.result).sheet_names:
        stop("모드 S 결과(퇴직위험결과_YYYYMM.xlsx)를 --result 에 넣었습니다. --result 에는 hr_risk.py가 만든 모드 C 결과(퇴직위험_결과_YYYYMM.xlsx)를, 모드 S 폴더는 --survival 에 넣어 주세요.")
    res = pd.read_excel(a.result, sheet_name="직원별")
    meta = dict(pd.read_excel(a.result, sheet_name="메타").values)
    d = Data(a.raw, cfg)
    M, ctx = build(d, res, a.survival, thr, bench)
    if pd.Timestamp(meta.get("기준일")) != ctx["as_of"].normalize():
        stop(f"기준일 불일치: 결과 {meta.get('기준일')} vs 원본 {ctx['as_of']:%Y-%m-%d}. 같은 달 자료만 넣어 주세요.")
    ctx["hr_warn"] = thr["high_risk_share_pct"]["warn"]
    sp = Path(a.survival) / f"퇴직위험결과_{ctx['as_of']:%Y%m}.xlsx" if a.survival else None
    if sp and (Path(a.survival) / "survival.csv").exists():  # 곡선(csv)과 목록(xlsx)이 다른 달이면 섞이므로 중단
        card = dict(pd.read_excel(sp, sheet_name="모델카드").values) if sp.exists() else {}
        if str(card.get("기준일(관측 시작)")) != f"{ctx['as_of']:%Y-%m-%d}":
            stop(f"모드 S 폴더 기준일 불일치: {a.survival}에 {ctx['as_of']:%Y-%m} 결과(퇴직위험결과_{ctx['as_of']:%Y%m}.xlsx)가 없거나 기준일이 다릅니다. 같은 달 모드 S 폴더를 넣어 주세요.")
    ctx["surv_emp"] = pd.read_excel(sp, sheet_name="직원별") if sp and sp.exists() else None
    q = quality(d, ctx)
    log = [("실행 시각", datetime.now().strftime("%Y-%m-%d %H:%M:%S")), ("스크립트", VERSION),
           ("원본", f"{Path(a.raw).name} sha256={sha(a.raw)[:16]}… 직원 {ctx['n']}행"),
           ("hr-risk 결과", f"{Path(a.result).name} sha256={sha(a.result)[:16]}… {len(res)}행"),
           ("모드 S 출력", a.survival or "없음"), ("열 매핑", f"{cfgdir.name}/columns.json"), ("기준선", f"benchmarks.json {len(bench)}건")]
    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    ym = f"{ctx['as_of']:%Y%m}"
    hp = out / f"dashboard_{ym}.html"
    text = page(M, ctx, q, log, d.missing)
    raw_names = d.x[cfg["employees"]["sheet"]].get("name")
    if raw_names is not None:  # 이름이 화면에 섞이면 저장하지 않는다
        assert not any(str(nm) in text for nm in raw_names.dropna().unique() if len(str(nm)) >= 2), "이름이 대시보드에 포함됨"
    hp.write_text(text, encoding="utf-8")
    tbl = pd.DataFrame([{k: m[k] for k in ("id", "axis", "name", "status", "value", "definition", "pop", "use", "action", "cols", "bench")} for m in M])
    with pd.ExcelWriter(out / f"지표_{ym}.xlsx") as w:
        tbl.to_excel(w, sheet_name="지표", index=False)
        ctx["dept"].reset_index().to_excel(w, sheet_name="부서비교", index=False)
        q.to_excel(w, sheet_name="데이터품질", index=False)
        pd.DataFrame(d.missing, columns=["표준 열", "시트", "설정된 실제 열"]).to_excel(w, sheet_name="누락열", index=False)
        pd.DataFrame(log, columns=["항목", "값"]).to_excel(w, sheet_name="실행기록", index=False)
    get = {m["id"]: m for m in M}
    summ = [f"# 월간 요약 {ctx['as_of']:%Y-%m}", "", "## 핵심 변화 5줄",
            f"1. 재직 {ctx['n']}명, {get[18]['value']}.",
            f"2. 관측기간 퇴직 {get[6]['value']}, {get[7]['value']}." if 6 in get else "2. 퇴직 데이터 없음.",
            f"3. 생존: {get[8]['value']}." if 8 in get else "3. 생존분석 결과 없음.",
            f"4. 월 평균 야근 {get[13]['value']}." if 13 in get else "4. 근태 데이터 없음.",
            f"5. {get[17]['value']} · 1년 미만 이탈 {get[12]['value'] if 12 in get else '없음'}.",
            "", "## 조치 제안(기준을 넘은 항목만, 최대 3개)"]
    # 기준을 넘지 않은 조치는 넣지 않는다: 할 일이 아닌 것을 할 일처럼 보이게 하지 않기 위해
    acts = [f"{m['action']} — 지금 {m['value']}" + (f" · 대상: {', '.join(ctx['warn_depts'][:4])}" if m["id"] == 18 else "")
            for m in sorted(M, key=lambda m: [18, 13, 12, 7].index(m["id"]) if m["id"] in (18, 13, 12, 7) else 99) if m["warn"]][:3]
    summ += [f"{i}. {t}" for i, t in enumerate(acts, 1)] or ["- 이번 달 기준을 넘은 항목 없음."]
    summ += ["","전월 비교는 이전 달 결과가 쌓이면 표시된다. 숫자는 dashboard·지표 엑셀과 같은 계산값이다."]
    (out / f"월간요약_{ym}.md").write_text("\n".join(summ), encoding="utf-8")
    done = sum(m["status"] != "데이터 없음" for m in M if m["id"] <= 20)
    print(f"[완료] {hp}\n[완료] {out / f'지표_{ym}.xlsx'}\n[완료] {out / f'월간요약_{ym}.md'}")
    print(f" 핵심 20개 중 값 있음 {done}개, 데이터 없음 {20 - done}개 · 선택 {sum(m['id'] > 20 for m in M)}개 · 누락 열 {len(d.missing)}건")


if __name__ == "__main__":
    # 윈도우 cp949 콘솔(python -I 포함)에서 —·≥ 같은 문자 때문에 출력 중 멈추지 않게 한다
    for _s in (sys.stdout, sys.stderr):
        if hasattr(_s, "reconfigure"):
            _s.reconfigure(errors="replace")
    main()
```
