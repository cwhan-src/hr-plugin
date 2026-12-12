# make_dashboard.py 참고 코드

- 복원 위치: `{코드폴더}/scripts/make_dashboard.py` (SKILL.md 0단계)
- 줄 수: 430줄. 아래 블록 안의 내용을 한 글자도 바꾸지 않고 그대로 저장한다.

```python
"""퇴직위험 결과 엑셀 -> 단일 HTML 대시보드 2종 (make-dashboard 스킬).

사용: python make_dashboard.py <퇴직위험_결과_YYYYMM.xlsx> [--raw 인사데이터.xlsx] [--out 폴더]
- dashboard.html       : 내부용. 직원별 목록 + 공통 필터 + HR 메모(localStorage, JSON 내보내기/가져오기)
- dashboard_share.html : 공유용. 개인 행 없이 부서별 요약만, 스크립트 없는 정적 HTML
- 점수·등급은 결과 엑셀 값을 그대로 쓴다. 여기서 다시 계산하지 않는다.
"""
import argparse
import hashlib
import html
import json
import sys
from pathlib import Path

import pandas as pd

GRADES = ["상", "중", "하", "미분류"]
DIV_COLORS = ["#0176D3", "#E16032", "#06A59A", "#9050E9", "#B87A00", "#C23A7E", "#2E844A", "#5867E8"]
GRADE_COLORS = {"상": "#BA0517", "중": "#DD7A01", "하": "#0176D3", "미분류": "#706E6B"}
SCORE_COL = "우선확인점수(순위,확률아님)"
METRICS = [  # (컬럼, 표시명, 단위, 위험방향)
    ("최근3개월_평균야근h", "최근3개월 야근", "h", +1),
    ("최근평가점수", "최근 평가(S5~D1)", "", -1),
    ("최근인상률", "최근 인상률", "%", -1),
    ("근속연수", "근속", "년", +1),
    ("승진후경과월", "승진 후 경과", "개월", +1),
]


def pseudo_id(emp_id, as_of):
    # hr-risk/scripts/hr_risk.py 의 pseudo_id 와 같아야 원본 이름을 붙일 수 있다.
    return "E-" + hashlib.sha256(f"{emp_id}|{as_of:%Y-%m-%d}".encode()).hexdigest()[:6].upper()


def stop(msg):
    sys.exit(f"[중단] {msg}")


MODE_S_MSG = ("모드 S 결과(퇴직위험결과_YYYYMM.xlsx)를 결과 자리에 넣었습니다. hr-risk의 hr_risk.py로 모드 C 결과(퇴직위험_결과_YYYYMM.xlsx)를 만들어 넣고, 모드 S 폴더는 hr_metrics.py --survival 로 넘겨 주세요.")


def load_result(path):
    if not Path(path).is_file():
        stop(f"결과 파일 없음: {path}. hr-risk를 먼저 실행해 주세요.")
    x = pd.ExcelFile(path)
    if "직원별" not in x.sheet_names:
        stop(f"'{path}'에 '직원별' 시트가 없습니다. hr-risk 결과 파일인지 확인해 주세요.")
    if "모델카드" in x.sheet_names and "메타" not in x.sheet_names:
        stop(MODE_S_MSG)
    emp = x.parse("직원별")
    meta = dict(x.parse("메타").values) if "메타" in x.sheet_names else {}
    if "기준일" not in meta:
        stop("결과 파일 '메타' 시트에 기준일이 없습니다.")
    # 빈 등급도 전체 인원에 포함하고 미분류로 표시한다.
    emp["위험등급"] = emp["위험등급"].where(emp["위험등급"].isin(["상", "중", "하"]), "미분류")
    extra = {s: x.parse(s) for s in ("요약", "검증", "가설검증") if s in x.sheet_names}
    return emp, meta, extra


def load_raw(path, as_of):
    x = pd.ExcelFile(path)
    e = x.parse("v_employees_current")
    raw_asof = pd.Timestamp(e.as_of.max())
    if raw_asof != as_of:
        stop(f"기준일 불일치: 결과 {as_of:%Y-%m-%d} vs 원본 {raw_asof:%Y-%m-%d}. 같은 달 자료만 넣어 주세요.")
    names = {pseudo_id(r.employee_id, as_of): (r.name, int(r.employee_id)) for r in e.itertuples()}
    trend = None
    if "v_attendance_monthly" in x.sheet_names:
        a = x.parse("v_attendance_monthly")
        a = a[a.pay_month <= as_of.strftime("%Y-%m")].merge(e[["employee_id", "division_name"]], on="employee_id")
        trend = a.groupby(["division_name", "pay_month"]).overtime_hours.mean().round(2).unstack(0)
    return names, trend


def esc(v):
    return html.escape("" if pd.isna(v) else str(v))


# ---------- 공유용 정적 HTML ----------
def svg_trend(trend, w=720, h=240):
    if trend is None or trend.empty:
        return '<p class="na">원본 인사데이터(근태)가 없어 월별 야근 추이를 표시할 수 없습니다.</p>'
    months = list(trend.index)
    vmax = float(trend.max().max()) * 1.15 or 1
    pl, pr, pt, pb = 40, 110, 12, 28
    X = lambda i: pl + i * (w - pl - pr) / max(len(months) - 1, 1)
    Y = lambda v: pt + (1 - v / vmax) * (h - pt - pb)
    out = [f'<svg viewBox="0 0 {w} {h}" role="img" aria-label="본부별 월평균 야근 추이">']
    for k in range(5):
        v = vmax * k / 4
        out.append(f'<line x1="{pl}" x2="{w-pr}" y1="{Y(v):.1f}" y2="{Y(v):.1f}" class="grid"/>'
                   f'<text x="{pl-6}" y="{Y(v)+4:.1f}" class="ax" text-anchor="end">{v:.0f}</text>')
    for i, m in enumerate(months):
        if i % 2 == 0 or i == len(months) - 1:
            out.append(f'<text x="{X(i):.1f}" y="{h-8}" class="ax" text-anchor="middle">{m[2:]}</text>')
    labs = []
    for j, div in enumerate(trend.columns):
        c = DIV_COLORS[j % len(DIV_COLORS)]
        pts = " ".join(f"{X(i):.1f},{Y(v):.1f}" for i, v in enumerate(trend[div]) if pd.notna(v))
        last = trend[div].dropna()
        out.append(f'<polyline points="{pts}" fill="none" stroke="{c}" stroke-width="2"/>')
        if len(last):
            out.append(f'<circle cx="{X(len(months)-1):.1f}" cy="{Y(last.iloc[-1]):.1f}" r="4" fill="{c}" stroke="#fff" stroke-width="2"/>')
            labs.append([Y(last.iloc[-1]), f"{esc(div)} {last.iloc[-1]:.1f}h"])
    labs.sort()
    for i in range(1, len(labs)):  # 라벨 겹침 방지: 최소 13px 간격
        labs[i][0] = max(labs[i][0], labs[i - 1][0] + 13)
    out += [f'<text x="{X(len(months)-1)+8:.1f}" y="{y+4:.1f}" class="lbl">{t}</text>' for y, t in labs]
    legend = "".join(f'<span><i style="background:{DIV_COLORS[j % 8]}"></i>{esc(d)}</span>' for j, d in enumerate(trend.columns))
    out.append("</svg>")
    out.insert(0, f'<div class="legend">{legend}</div>')
    return "".join(out)


def team_table(emp):
    g = emp.groupby(["본부", "팀"])
    t = g.size().rename("인원").to_frame()
    for gr in GRADES:
        t[gr] = g["위험등급"].apply(lambda s, gr=gr: int((s == gr).sum()))
    t["상비율%"] = (t["상"] / t["인원"] * 100).round(1)
    for col, label, _, _ in METRICS:
        if col in emp:
            t[label] = g[col].mean().round(2)
    return t.reset_index().sort_values("상비율%", ascending=False, kind="mergesort")  # 동률은 본부·팀 순 유지


MIN_CELL_N = 5  # config/thresholds.json min_cell_n 과 같은 값: 공유용 팀 표의 최소 인원
SHARE_GRADE = {"상": ("높음", "#A4161A", "#fff"), "중": ("주의", "#C25400", "#fff"),
               "하": ("낮음", "#D9D9D9", "#181818"), "미분류": ("미분류", "#8A8A8A", "#fff")}  # (화면 이름, 배경, 글자)


def share_html(emp, meta, trend, title):
    n = len(emp)
    cnt = emp["위험등급"].value_counts()
    hi = int(cnt.get("상", 0))
    hi_rate = hi / n * 100 if n else 0.0
    es = emp.copy()
    es[["본부", "팀"]] = es[["본부", "팀"]].fillna("미지정")  # 빈 팀도 표·막대 합계에 넣는다
    small = es.groupby(["본부", "팀"])["위험등급"].transform("size") < MIN_CELL_N
    es.loc[small, ["본부", "팀"]] = ["기타", f"{MIN_CELL_N}명 미만 팀 합산"]
    hidden = int(small.sum()) if small.sum() < MIN_CELL_N else 0
    if hidden:  # 합산해도 5명 미만이면 개인값이 드러나므로 표·막대에서 뺀다
        es = es[~small]
    small_note = (f"{MIN_CELL_N}명 미만 팀은 개인값이 드러나지 않도록 합산했습니다"
                  + (f"(합산 {hidden}명도 {MIN_CELL_N}명 미만이라 표·막대에서 제외)." if hidden else ".")) if small.any() else ""
    t = team_table(es)
    t = t.assign(팀명=t["본부"] + " · " + t["팀"])
    big = t[(t["인원"] >= MIN_CELL_N) & (t["상"] > 0) & (t["본부"] != "기타")].head(2)  # 인원 5명 미만 팀은 비율이 흔들려 결론 문장에 쓰지 않는다
    focus = "·".join(f'{r["팀명"]}({r["상비율%"]:.1f}%)' for _, r in big.iterrows())
    banner = (f"고위험(상) {hi_rate:.1f}%" + (f" — {focus} 먼저 확인이 필요합니다." if focus else ".") + " 전월 비교는 이전 달 결과 파일이 없어 표시하지 않습니다."
              if n else "입력 인원이 0명이라 결론을 낼 수 없습니다.")
    if n and cnt.get("미분류", 0) == n:
        banner = f"전체 {n}명의 등급이 모두 비어 있습니다. 고위험 0.0%는 등급이 없는 것이지 위험이 없다는 뜻이 아닙니다."
    # 대표 숫자 2개(크게) + 보조 카드. selftest가 읽는 '전체 인원'·'미분류'·'고위험 비율(상/전체)' 마크업은 유지한다.
    hero = "".join(f'<div class="kpi hero"><div class="k">{k}</div><div class="v">{v}</div><div class="d">{d}</div></div>' for k, v, d in [
        ("고위험 인원", f"{hi}명", "위험등급 '상'"),
        ("고위험 비율(상/전체)", f"{hi_rate:.1f}%" if n else "정의되지 않음(0명)", f"분모 전체 {n}명(미분류 포함)")])
    sub = "".join(f'<div class="kpi"><div class="k">{k}</div><div class="v">{v}</div></div>' for k, v in [
        ("기준일", esc(meta["기준일"])), ("전체 인원", f"{n}명"),
        *[(f"{g}", f"{cnt.get(g, 0)}명") for g in GRADES]])
    legend = "".join(f'<span><i style="background:{SHARE_GRADE[g][1]}"></i>{g} · {SHARE_GRADE[g][0]}</span>' for g in GRADES)
    ticks = "".join(f'<span style="left:{p}%">{p}%</span>' for p in (0, 25, 50, 75, 100))
    bars = []
    for _, r in t.iterrows():
        segs = ""
        for g in GRADES:
            if not r[g]:
                continue
            pct = r[g] / r["인원"] * 100
            name, bg, fg = SHARE_GRADE[g]
            lab = f"{pct:.0f}%" if pct >= 9 else ""  # 좁은 칸은 숫자를 빼고 title·오른쪽 요약으로 보인다
            segs += f'<span style="width:{pct:.2f}%;background:{bg};color:{fg}" title="{g}({name}) {r[g]}명 · {pct:.1f}%">{lab}</span>'
        bars.append(f'<div class="brow"><span class="bl">{esc(r["팀명"])}</span><span class="bar">{segs}</span>'
                    f'<span class="bv">상 {r["상"]}/{r["인원"]}명 · {r["상비율%"]:.1f}%</span></div>')
    cols = ["본부", "팀", "인원", *GRADES, "상비율%"] + [l for c, l, _, _ in METRICS if c in emp]
    numeric = set(cols) - {"본부", "팀"}

    def fmt(c, v):
        if c in ("인원", *GRADES):
            return f"{int(v)}"
        return "–" if pd.isna(v) else f"{float(v):.1f}"

    def rows(df):
        return "".join("<tr>" + "".join(f'<td class="{"num" if c in numeric else ""}">{esc(fmt(c, r[c]) if c in numeric else r[c])}</td>' for c in cols)
                       + "</tr>" for _, r in df.iterrows())
    head = "<thead><tr>" + "".join(f'<th class="{"num" if c in numeric else ""}">{c}</th>' for c in cols) + "</tr></thead>"
    rest = t.iloc[5:]
    more = (f'<details><summary>전체 보기 (나머지 {len(rest)}개 팀)</summary><div class="tw"><table>{head}<tbody>{rows(rest)}</tbody></table></div></details>'
            if len(rest) else "")
    selects = "".join(f'<label>{k}<select disabled aria-label="{k} 필터(다음 단계에서 동작)"><option>{v}</option></select></label>'
                      for k, v in (("기간", f"{esc(meta['기준일'])[:7]}"), ("부서", "전체"), ("고용형태", "전체")))
    return f"""<!DOCTYPE html><html lang="ko"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>{esc(title)} (공유용)</title><style>{SHARE_CSS}</style></head><body><main>
<header><div><h1>{esc(title)}</h1><p class="sub">공유용 · 개인별 정보 없음 · 기준일 {esc(meta["기준일"])}</p></div>
<div class="filters">{selects}<small>필터는 자리만 있습니다(다음 단계에서 동작)</small></div></header>
<p class="banner"><b>이번 달 한 줄 결론</b> {esc(banner)}</p>
<section class="hero-row">{hero}</section>
<section class="kpis">{sub}</section>
<p class="note">점수와 등급은 퇴사 확률이 아니라 HR이 먼저 확인할 순서입니다. 미분류(등급 빈값)도 전체 인원에 포함했습니다.</p>
<section><h2>부서별 위험 등급 분포 <small>팀 인원 대비 %, 고위험 비중 높은 순</small></h2><div class="legend">{legend}</div>
<div class="brow axis"><span></span><span class="ticks">{ticks}</span><span></span></div>{''.join(bars)}{f'<p class="note">{small_note}</p>' if small_note else ''}</section>
<p class="na compact"><b>월별 고위험 비중 추이</b> 기준월이 1개라 아직 그리지 않습니다. 결과가 2개월 이상 쌓이면 이 자리에 추이 차트가 열립니다.</p>
<section><h2>부서별 지표 <small>고위험 비중 상위 5개 팀 · 단위: 인원 명, 비율 %, 인상률 %, 야근 h, 근속 년, 경과 개월</small></h2>
<div class="tw"><table>{head}<tbody>{rows(t.head(5))}</tbody></table></div>{more}</section>
<section><h2>본부별 월평균 야근 추이 <small>단위: 시간(h)</small></h2>{svg_trend(trend)}</section>
</main></body></html>"""


SHARE_CSS = """
:root{color-scheme:light;--bg:#f4f5f7;--s1:#fff;--line:#e3e5e8;--t1:#1b1d21;--t2:#5a5f66;--acc:#0b5cad}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--t1);font:14px/1.55 -apple-system,"Segoe UI",Roboto,"Malgun Gothic",Arial,sans-serif;font-variant-numeric:tabular-nums}
main{max-width:1280px;margin:0 auto;padding:16px 32px 32px}
header{display:flex;justify-content:space-between;align-items:flex-end;gap:16px;flex-wrap:wrap;margin-bottom:16px}
h1{font-size:20px;margin:0}.sub{margin:4px 0 0;color:var(--t2);font-size:13px}
h2{font-size:18px;margin:0 0 16px}h2 small{font-size:13px;color:var(--t2);font-weight:400;margin-left:8px}
.filters{display:flex;gap:16px;align-items:flex-end;flex-wrap:wrap}.filters label{display:flex;flex-direction:column;font-size:12px;color:var(--t2);gap:4px}
.filters select{min-width:120px;padding:6px 8px;border:1px solid #c4c8cd;border-radius:4px;background:#fff;color:var(--t1);font:inherit}
.filters small{color:var(--t2);font-size:12px;flex-basis:100%;text-align:right}
.banner{background:#fff;border-left:4px solid var(--acc);padding:16px;margin:0 0 16px;font-size:15px;border-radius:4px;box-shadow:0 1px 2px rgba(0,0,0,.06)}
.banner b{display:block;font-size:12px;color:var(--acc);margin-bottom:4px}
section{background:var(--s1);border:1px solid var(--line);border-radius:6px;padding:16px;margin:0 0 16px}
.hero-row{display:grid;grid-template-columns:1fr 1fr;gap:16px;background:none;border:0;padding:0}
.kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(120px,1fr));gap:16px;background:none;border:0;padding:0}
.kpi{background:var(--s1);border:1px solid var(--line);border-radius:6px;padding:12px 16px}.kpi .k{color:var(--t2);font-size:13px}.kpi .v{font-size:20px;font-weight:600}
.kpi.hero{padding:16px 24px;border-top:4px solid #A4161A}.kpi.hero .v{font-size:40px;font-weight:700;line-height:1.2}.kpi.hero .d{color:var(--t2);font-size:13px}
.note{color:var(--t2);font-size:13px;margin:0 0 16px}.na{color:var(--t2);font-size:13px;margin:8px 0 0}.compact{background:var(--bg2,#f3f4f6);border-radius:6px;padding:10px 14px;margin:0 0 24px}
.legend{display:flex;gap:16px;flex-wrap:wrap;font-size:13px;color:var(--t2);margin-bottom:8px}.legend i{display:inline-block;width:12px;height:12px;border-radius:2px;margin-right:6px;vertical-align:-2px;border:1px solid rgba(0,0,0,.15)}
.brow{display:grid;grid-template-columns:220px 1fr 170px;align-items:center;gap:16px;margin:6px 0;font-size:13px}
.bl{text-align:right;color:var(--t1)}.bv{color:var(--t2)}
.bar{display:flex;height:22px;background:#f0f1f3;border-radius:3px;overflow:hidden}
.bar span{display:flex;align-items:center;justify-content:center;font-size:12px;font-weight:600;border-right:1px solid #fff}
.axis{margin:0}.ticks{position:relative;height:16px;font-size:11px;color:var(--t2)}.ticks span{position:absolute;transform:translateX(-50%)}
.ticks span:first-child{transform:none}.ticks span:last-child{transform:translateX(-100%)}
table{border-collapse:collapse;width:100%;font-size:14px}th,td{padding:10px 12px;border-bottom:1px solid var(--line);text-align:left;white-space:nowrap}
th{color:var(--t2);font-size:13px;font-weight:600;background:#f7f8fa}.num{text-align:right}
.tw{overflow:auto}details{margin-top:16px}summary{cursor:pointer;color:var(--acc);font-weight:600;padding:8px 0}
svg{width:100%;height:auto}svg .grid{stroke:var(--line)}svg .ax{fill:var(--t2);font-size:11px}svg .lbl{fill:var(--t1);font-size:11px}svg .empty{fill:var(--t2);font-size:16px;font-weight:600}
:focus-visible{outline:3px solid #0b5cad;outline-offset:2px}
@media print{body{background:#fff}section,.kpi,.banner{box-shadow:none;break-inside:avoid}details{display:block}details>*{display:block}.filters{display:none}}
@media (max-width:800px){.brow{grid-template-columns:120px 1fr}.bv{grid-column:2}.hero-row{grid-template-columns:1fr}}
"""


# ---------- 내부용 인터랙티브 HTML ----------
def internal_html(emp, meta, extra, trend, names, title):
    as_of = str(meta["기준일"])
    recs = []
    for r in emp.to_dict("records"):
        nm = names.get(r["가명ID"]) if names else None
        recs.append({
            "id": r["가명ID"], "name": nm[0] if nm else None, "eid": nm[1] if nm else None,
            "div": r.get("본부"), "team": r.get("팀"), "rank": r.get("직급"), "grade": r["위험등급"],
            "score": None if pd.isna(r.get(SCORE_COL)) else r.get(SCORE_COL), "order": r.get("순위"),
            "why": "" if pd.isna(r.get("판단근거")) else r.get("판단근거"),
            "note": "" if pd.isna(r.get("비고")) else r.get("비고"),
            "m": {c: (None if pd.isna(r.get(c)) else round(float(r.get(c)), 2)) for c, *_ in METRICS if c in emp},
        })
    avg = {c: round(float(emp[c].mean()), 2) for c, *_ in METRICS if c in emp}
    tr = None if trend is None else {"months": list(trend.index), "series": {
        d: [None if pd.isna(v) else v for v in trend[d]] for d in trend.columns}}
    detail = []
    for name in ("요약", "검증", "가설검증"):
        if name in extra:
            detail.append(f"<h3>{name}</h3>" + extra[name].to_html(index=False, na_rep="", border=0))
    detail.append("<h3>메타 (분석 기준·한계)</h3><table>" + "".join(
        f"<tr><th>{esc(k)}</th><td>{esc(v)}</td></tr>" for k, v in meta.items()) + "</table>")
    data = json.dumps({"asOf": as_of, "rows": recs, "avg": avg, "trend": tr,
                       "metrics": [[c, l, u, s] for c, l, u, s in METRICS if c in emp],
                       "gradeColors": GRADE_COLORS, "divColors": DIV_COLORS, "hasNames": bool(names)},
                      ensure_ascii=False).replace("</", "<\\/")
    return (INTERNAL_TEMPLATE.replace("__TITLE__", esc(title)).replace("__CSS__", CSS)
            .replace("__DETAIL__", "".join(detail)).replace("__DATA__", data))


CSS = """
:root{color-scheme:light;--bg:#f3f3f3;--s1:#fff;--s2:#fff;--th:#f3f3f3;--line:#e5e5e5;--ctl:#c9c9c9;--t1:#181818;--t2:#5c5c5c;--acc:#0176d3;--acc2:#014486}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--t1);font:13px/1.5 -apple-system,"Segoe UI",Roboto,"Malgun Gothic",Arial,sans-serif}
body::before{content:"";display:block;height:4px;background:var(--acc)}
main{max-width:1280px;margin:0 auto;padding:16px 24px 24px}h1{font-size:20px;font-weight:700;margin:0 0 4px}h1 small{font-size:13px;color:var(--t2);font-weight:400;margin-left:8px}
h2{font-size:16px;font-weight:700;margin:0 0 12px}h3{font-size:12px;margin:16px 0 8px;color:var(--t2);text-transform:uppercase;letter-spacing:.03em}
section{background:var(--s1);border:1px solid var(--line);border-radius:4px;box-shadow:0 2px 2px rgba(0,0,0,.08);padding:16px;margin:12px 0}
.note{color:var(--t2);font-size:13px;margin:4px 0 0}.na{color:var(--t2);font-style:italic}
.kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(130px,1fr));gap:12px;background:none;border:0;box-shadow:none;padding:0}
.kpi{background:var(--s1);border:1px solid var(--line);border-top:3px solid var(--acc);border-radius:4px;box-shadow:0 2px 2px rgba(0,0,0,.08);padding:12px}.kpi .k{color:var(--t2);font-size:12px}.kpi .v{font-size:26px;font-weight:300}
table{border-collapse:collapse;width:100%;font-size:13px}th,td{padding:6px 8px;border-bottom:1px solid var(--line);text-align:left;white-space:nowrap}
tbody tr:hover td{background:#f3f9ff}
th{color:var(--t2);font-size:12px;font-weight:600;text-transform:uppercase;position:sticky;top:0;background:var(--th);border-bottom:1px solid var(--ctl)}td.num{text-align:right;font-variant-numeric:tabular-nums}
.tw{overflow:auto;max-height:520px}
.legend{display:flex;gap:14px;font-size:12px;color:var(--t2);margin-bottom:8px}.legend i{display:inline-block;width:10px;height:10px;border-radius:2px;margin-right:5px;vertical-align:-1px}
.brow{display:grid;grid-template-columns:200px 1fr 110px;align-items:center;gap:8px;margin:5px 0;font-size:12px}
.bar{display:flex;gap:2px;height:14px}.bar span{border-radius:2px;min-width:3px}.bl{color:var(--t1)}.bv{color:var(--t2)}
svg{width:100%;height:auto}svg .grid{stroke:var(--line)}svg .ax{fill:var(--t2);font-size:11px}svg .lbl{fill:var(--t1);font-size:11px}
.pill{display:inline-block;padding:1px 8px;border-radius:12px;font-size:12px;font-weight:600;color:#fff}
.up{color:#a04a00;font-weight:600}.dn{color:var(--acc)}
"""

INTERNAL_TEMPLATE = """<!DOCTYPE html><html lang="ko"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>__TITLE__</title><style>__CSS__
.filters{display:flex;flex-wrap:wrap;gap:10px;align-items:center;position:sticky;top:0;z-index:5;background:var(--bg);padding:10px 0}
select,input,button{background:var(--s2);color:var(--t1);border:1px solid var(--ctl);border-radius:4px;padding:6px 8px;font:inherit}
select:focus,input:focus{outline:0;border-color:var(--acc);box-shadow:0 0 3px var(--acc)}
button{cursor:pointer;color:var(--acc);font-weight:600}button:hover{background:#f3f3f3}
.hm td.c{text-align:center;color:#fff;min-width:80px}.hm td.c.lt{color:var(--t1)}
#tip{position:fixed;pointer-events:none;background:#032d60;color:#fff;padding:6px 10px;border-radius:4px;font-size:12px;display:none;z-index:9;box-shadow:0 2px 4px rgba(0,0,0,.2)}
details summary{cursor:pointer;font-weight:600}td input,td select{padding:2px 4px;font-size:12px}
.why{white-space:normal;min-width:260px;color:var(--t2);font-size:12px}
</style></head><body><main>
<h1>__TITLE__ <small id="sub"></small></h1>
<p class="note">점수는 퇴사 확률이 아니라 HR이 먼저 확인할 순서입니다. 필터는 이미 계산된 결과를 좁혀 볼 뿐이며 점수·등급을 다시 계산하지 않습니다. 유지 우선순위는 HR이 별도로 판단합니다.</p>
<div class="filters">
 <select id="fDiv"><option value="">전체 본부/팀</option></select>
 <input id="fQ" placeholder="검색 (이름·가명ID·팀·근거)" size="26">
 <select id="fGrade"><option value="">전체 등급</option><option>상</option><option>중</option><option>하</option><option>미분류</option></select>
 <select id="fSt"><option value="">전체 확인상태</option><option>미확인</option><option>확인중</option><option>조치완료</option></select>
 <button id="bReset">필터 초기화</button>
 <span style="flex:1"></span>
 <button id="bExp">HR 메모 내보내기(JSON)</button>
 <label><button type="button" onclick="document.getElementById('fImp').click()">가져오기</button><input id="fImp" type="file" accept=".json" hidden></label>
</div>
<section class="kpis" id="kpis"></section>
<section><h2>직원별 현황 <small class="note" id="cnt"></small></h2><div class="tw"><table id="tbl"></table></div></section>
<section><h2>조직 현황: 팀별 지표 히트맵</h2><p class="note">색이 진할수록 위험 방향. 각 열 안에서 상대 비교.</p><div class="tw" id="hm"></div></section>
<section><h2>위험 등급 분포 (팀별)</h2><div class="legend" id="lg"></div><div id="dist"></div></section>
<section><h2>본부별 월평균 야근 추이</h2><div id="trend"></div></section>
<section><details><summary>상세: 가설·검증·한계</summary>__DETAIL__</details></section>
</main><div id="tip"></div>
<script>
const D=__DATA__;const KEY="hr-notes-"+D.asOf;
let notes=JSON.parse(localStorage.getItem(KEY)||"{}");
const $=s=>document.querySelector(s),esc=s=>String(s??"").replace(/[&<>"]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));
const G=["상","중","하","미분류"],tip=$("#tip");
function showTip(e,h){/* h는 HTML: data-t는 esc(esc()) 로 넣어 디코드 후에도 이스케이프가 남는다 */tip.innerHTML=h;tip.style.display="block";tip.style.left=(e.clientX+12)+"px";tip.style.top=(e.clientY+12)+"px"}
function hideTip(){tip.style.display="none"}
$("#sub").textContent="기준일 "+D.asOf+(D.hasNames?" · 내부용(실명 포함, 외부 공유 금지)":" · 원본 미제공: 가명ID로 표시");
const teams=[...new Set(D.rows.map(r=>r.div+" / "+r.team))].sort();
const divs=[...new Set(D.rows.map(r=>r.div))].sort();
$("#fDiv").innerHTML+=divs.map(d=>`<option value="d:${esc(d)}">${esc(d)} (본부)</option>`).join("")+teams.map(t=>`<option value="t:${esc(t)}">${esc(t)}</option>`).join("");
const st=id=>(notes[id]||{}).status||"미확인";
function filtered(){const dv=$("#fDiv").value,q=$("#fQ").value.trim().toLowerCase(),g=$("#fGrade").value,s=$("#fSt").value;
 return D.rows.filter(r=>(!dv||(dv[0]=="d"?r.div==dv.slice(2):(r.div+" / "+r.team)==dv.slice(2)))&&(!g||r.grade==g)&&(!s||st(r.id)==s)
  &&(!q||[r.name,r.id,r.team,r.div,r.why].join(" ").toLowerCase().includes(q)))}
function fmt(v,u){return v==null?"–":(Math.round(v*10)/10)+u}
function render(){const R=filtered(),n=R.length,c=Object.fromEntries(G.map(g=>[g,R.filter(r=>r.grade==g).length]));
 $("#kpis").innerHTML=[["기준일",D.asOf],["표시 인원",n+"명"],...G.map(g=>[g,c[g]+"명"]),["고위험 비율(상/표시인원)",n?(c["상"]/n*100).toFixed(1)+"%"+(c["미분류"]==n?" (전원 미분류, 위험 없음 아님)":""):"정의되지 않음"]]
  .map(([k,v])=>`<div class="kpi"><div class="k">${k}</div><div class="v">${v}</div></div>`).join("");
 $("#cnt").textContent=`${n} / ${D.rows.length}명`;
 const mh=D.metrics.map(([c,l,u])=>`<th>${l}<br><small>전체평균 ${fmt(D.avg[c],u)}</small></th>`).join("");
 $("#tbl").innerHTML=`<thead><tr><th>순위</th>${D.hasNames?"<th>이름</th><th>사번</th>":""}<th>가명ID</th><th>본부/팀</th><th>직급</th><th>등급</th><th>점수(순위)</th>${mh}<th>판단근거</th><th>담당자</th><th>확인상태</th><th>다음 확인일</th></tr></thead><tbody>`+
  R.map(r=>{const nt=notes[r.id]||{};return `<tr><td class="num">${esc(r.order)}</td>${D.hasNames?`<td>${esc(r.name)}</td><td>${esc(r.eid)}</td>`:""}<td>${esc(r.id)}</td><td>${esc(r.div)} / ${esc(r.team)}</td><td>${esc(r.rank)}</td>
  <td><span class="pill" style="background:${D.gradeColors[r.grade]};color:${r.grade=="중"?"#181818":"#fff"}">${esc(r.grade)}</span></td><td class="num">${esc(r.score??"–")}</td>`+
  D.metrics.map(([c,l,u,s])=>{const v=r.m[c],a=D.avg[c];let cls="",ar="";if(v!=null&&a!=null&&Math.abs(v-a)>1e-9){const risk=(v-a)*s>0;cls=risk?"up":"dn";ar=v>a?"▲":"▼"}return `<td class="num ${cls}">${fmt(v,u)} ${ar}</td>`}).join("")+
  `<td class="why">${esc(r.why)}${r.note?"<br>⚠ "+esc(r.note):""}</td>
  <td><input data-id="${esc(r.id)}" data-k="owner" value="${esc(nt.owner||"")}" size="7"></td>
  <td><select data-id="${esc(r.id)}" data-k="status">${["미확인","확인중","조치완료"].map(o=>`<option ${st(r.id)==o?"selected":""}>${o}</option>`).join("")}</select></td>
  <td><input type="date" data-id="${esc(r.id)}" data-k="next" value="${esc(nt.next||"")}"></td></tr>`}).join("")+"</tbody>";
 renderHeat(R);renderDist(R);renderTrend(R)}
function teamAgg(R){const m={};R.forEach(r=>{const k=r.div+" / "+r.team;(m[k]=m[k]||[]).push(r)});return Object.entries(m).map(([k,rs])=>{
 const o={k,n:rs.length,hi:rs.filter(r=>r.grade=="상").length/rs.length*100,score:avgOf(rs.map(r=>r.score))};G.forEach(g=>o[g]=rs.filter(r=>r.grade==g).length);
 D.metrics.forEach(([c])=>o[c]=avgOf(rs.map(r=>r.m[c])));return o}).sort((a,b)=>b.hi-a.hi||b.score-a.score)}
function avgOf(a){a=a.filter(v=>v!=null);return a.length?a.reduce((x,y)=>x+y,0)/a.length:null}
const SEQ=["#032d60","#014486","#0b5cab","#0176d3","#1b96ff","#78b0fd","#d8e6fe"];
function renderHeat(R){const T=teamAgg(R);if(!T.length){$("#hm").innerHTML='<p class="na">표시할 직원이 없습니다.</p>';return}
 const cols=[["hi","상 비율","%",1],["score","평균 점수","",1],...D.metrics.map(([c,l,u,s])=>[c,l,u,s])];
 const rng=cols.map(([c])=>{const v=T.map(t=>t[c]).filter(v=>v!=null);return [Math.min(...v),Math.max(...v)]});
 $("#hm").innerHTML=`<table class="hm"><thead><tr><th>본부 / 팀</th><th>인원</th>${cols.map(c=>`<th>${c[1]}</th>`).join("")}</tr></thead><tbody>`+T.map(t=>`<tr><td>${esc(t.k)}</td><td class="num">${t.n}</td>`+
  cols.map(([c,l,u,s],i)=>{const v=t[c];if(v==null)return `<td class="c">–</td>`;const [lo,hi]=rng[i];let p=hi>lo?(v-lo)/(hi-lo):.5;if(s<0)p=1-p;
   const si=Math.round((1-p)*(SEQ.length-1));return `<td class="c${si>=5?" lt":""}" style="background:${SEQ[si]}" data-t="${esc(esc(t.k))}<br>${esc(l)}: ${fmt(v,u)}">${fmt(v,u)}</td>`}).join("")+"</tr>").join("")+"</tbody></table>";
 $("#hm").querySelectorAll("td[data-t]").forEach(td=>{td.onmousemove=e=>showTip(e,td.dataset.t);td.onmouseleave=hideTip})}
function renderDist(R){$("#lg").innerHTML=G.map(g=>`<span><i style="background:${D.gradeColors[g]}"></i>${g}</span>`).join("");
 const T=teamAgg(R);$("#dist").innerHTML=T.length?T.map(t=>`<div class="brow"><span class="bl">${esc(t.k)}</span><span class="bar">`+G.filter(g=>t[g]).map(g=>`<span style="flex:${t[g]};background:${D.gradeColors[g]}" data-t="${esc(esc(t.k))}<br>${g}: ${t[g]}명"></span>`).join("")+`</span><span class="bv">상 ${t["상"]} / ${t.n}명</span></div>`).join(""):'<p class="na">표시할 직원이 없습니다.</p>';
 $("#dist").querySelectorAll("[data-t]").forEach(s=>{s.onmousemove=e=>showTip(e,s.dataset.t);s.onmouseleave=hideTip})}
function renderTrend(R){const el=$("#trend");if(!D.trend){el.innerHTML='<p class="na">원본 인사데이터(근태)가 없어 월별 야근 추이를 표시할 수 없습니다. --raw 로 같은 달 원본을 넣으면 표시됩니다.</p>';return}
 const show=new Set(R.map(r=>r.div)),allDiv=Object.keys(D.trend.series),M=D.trend.months,w=900,h=260,pl=40,pr=130,pt=12,pb=28;
 const ser=allDiv.filter(d=>show.has(d));if(!ser.length){el.innerHTML='<p class="na">표시할 본부가 없습니다.</p>';return}
 const vmax=Math.max(...ser.flatMap(d=>D.trend.series[d].filter(v=>v!=null)))*1.15||1;
 const X=i=>pl+i*(w-pl-pr)/Math.max(M.length-1,1),Y=v=>pt+(1-v/vmax)*(h-pt-pb);
 let s=`<div class="legend">${ser.map(d=>`<span><i style="background:${D.divColors[allDiv.indexOf(d)%8]}"></i>${esc(d)}</span>`).join("")}</div><svg viewBox="0 0 ${w} ${h}" id="tsvg">`;
 for(let k=0;k<5;k++){const v=vmax*k/4;s+=`<line x1="${pl}" x2="${w-pr}" y1="${Y(v)}" y2="${Y(v)}" class="grid"/><text x="${pl-6}" y="${Y(v)+4}" class="ax" text-anchor="end">${v.toFixed(0)}</text>`}
 M.forEach((m,i)=>{if(i%2==0||i==M.length-1)s+=`<text x="${X(i)}" y="${h-8}" class="ax" text-anchor="middle">${m.slice(2)}</text>`});
 const labs=[];ser.forEach(d=>{const c=D.divColors[allDiv.indexOf(d)%8],v=D.trend.series[d],L=v.length-1;
  s+=`<polyline fill="none" stroke="${c}" stroke-width="2" points="${v.map((y,i)=>y==null?"":X(i)+","+Y(y)).join(" ")}"/>`;
  if(v[L]!=null){s+=`<circle cx="${X(L)}" cy="${Y(v[L])}" r="4" fill="${c}" stroke="#fff" stroke-width="2"/>`;labs.push({y:Y(v[L]),t:`${esc(d)} ${v[L].toFixed(1)}h`})}});
 labs.sort((a,b)=>a.y-b.y).forEach((l,i,a)=>{if(i&&l.y-a[i-1].y<13)l.y=a[i-1].y+13;s+=`<text x="${X(M.length-1)+8}" y="${l.y+4}" class="lbl">${l.t}</text>`});
 s+=`<line id="xh" y1="${pt}" y2="${h-pb}" stroke="#747474" visibility="hidden"/><rect x="${pl}" y="${pt}" width="${w-pl-pr}" height="${h-pt-pb}" fill="transparent" id="hit"/></svg>`;
 el.innerHTML=s;const svg=$("#tsvg"),hit=$("#hit"),xh=$("#xh");
 hit.onmousemove=e=>{const b=svg.getBoundingClientRect(),x=(e.clientX-b.left)*w/b.width,i=Math.max(0,Math.min(M.length-1,Math.round((x-pl)/((w-pl-pr)/Math.max(M.length-1,1)))));
  xh.setAttribute("x1",X(i));xh.setAttribute("x2",X(i));xh.setAttribute("visibility","visible");
  showTip(e,`<b>${M[i]}</b><br>`+ser.map(d=>`${esc(d)}: ${D.trend.series[d][i]==null?"–":D.trend.series[d][i].toFixed(1)+"h"}`).join("<br>"))};
 hit.onmouseleave=()=>{xh.setAttribute("visibility","hidden");hideTip()}}
document.addEventListener("change",e=>{const t=e.target;if(t.dataset.id){(notes[t.dataset.id]=notes[t.dataset.id]||{})[t.dataset.k]=t.value;localStorage.setItem(KEY,JSON.stringify(notes));if(t.dataset.k=="status"&&$("#fSt").value)render()}});
["#fDiv","#fGrade","#fSt"].forEach(s=>$(s).onchange=render);$("#fQ").oninput=render;
$("#bReset").onclick=()=>{["#fDiv","#fQ","#fGrade","#fSt"].forEach(s=>$(s).value="");render()};
$("#bExp").onclick=()=>{const a=document.createElement("a");a.href=URL.createObjectURL(new Blob([JSON.stringify({asOf:D.asOf,notes},null,2)],{type:"application/json"}));a.download=`hr_notes_${D.asOf}.json`;a.click()};
$("#fImp").onchange=async e=>{const f=e.target.files[0];if(!f)return;try{const j=JSON.parse(await f.text());if(j.asOf&&j.asOf!==D.asOf&&!confirm(`기준일이 다릅니다 (${j.asOf}). 그래도 가져올까요?`))return;
 notes=Object.assign(notes,j.notes||j);localStorage.setItem(KEY,JSON.stringify(notes));render()}catch(err){alert("JSON을 읽지 못했습니다: "+err.message)}e.target.value=""};
render();
</script></body></html>"""


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("result")
    ap.add_argument("--raw")
    ap.add_argument("--out")
    args = ap.parse_args()
    emp, meta, extra = load_result(args.result)
    as_of = pd.Timestamp(meta["기준일"])
    names, trend = load_raw(args.raw, as_of) if args.raw else ({}, None)
    out = Path(args.out or Path(args.result).parent)
    out.mkdir(parents=True, exist_ok=True)
    title = f"HR 퇴직 위험 대시보드 · {as_of:%Y-%m}"
    (out / "dashboard.html").write_text(internal_html(emp, meta, extra, trend, names, title), encoding="utf-8")
    share = share_html(emp, meta, trend, title)
    ids = [str(x) for pair in names.values() for x in pair if pd.notna(x) and len(str(x)) >= 2]  # 이름·사번
    leaks = [v for v in ids if v in share] + [str(r) for r in emp["가명ID"].dropna() if str(r) in share]
    if leaks:  # assert는 python -O에서 꺼지므로 stop으로 막는다
        stop(f"공유용 파일에 개인 식별값 포함: {leaks[:3]}. 저장하지 않았습니다.")
    (out / "dashboard_share.html").write_text(share, encoding="utf-8")
    cnt = emp["위험등급"].value_counts()
    print(f"[완료] {out / 'dashboard.html'}\n[완료] {out / 'dashboard_share.html'}")
    print(f" 기준일 {as_of:%Y-%m-%d} · 전체 {len(emp)}명 · " + " · ".join(f"{g} {cnt.get(g, 0)}" for g in GRADES)
          + (" · 원본 연결됨" if names else " · 원본 없음(추이 패널은 사유 표시)"))


if __name__ == "__main__":
    # 윈도우 cp949 콘솔(python -I 포함)에서 —·≥ 같은 문자 때문에 출력 중 멈추지 않게 한다
    for _s in (sys.stdout, sys.stderr):
        if hasattr(_s, "reconfigure"):
            _s.reconfigure(errors="replace")
    main()
```
