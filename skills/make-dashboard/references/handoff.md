# 인수인계 1장 — HR 인력·퇴직 위험 대시보드

## 1. 설치
- Python 3.11 이상, 패키지: `pip install pandas openpyxl numpy`
- 플러그인 폴더(`hr-plugin/`)를 통째로 받는다. Claude Code에서는 `claude --plugin-dir <hr-plugin 경로>`로 불러온다.

## 2. 입력
- 원본 인사데이터 `.xlsx`를 `data/`에 넣는다. 파일명은 자유이고, 기준일은 직원 시트의 `as_of` 열에서 읽는다.
- 우리 회사 열 이름이 다르면 `skills/make-dashboard/config/columns.json`만 고친다(코드는 수정하지 않는다). 없는 열은 `null`로 둔다.
- 경고 기준선은 `config/thresholds.json`에서 바꾼다.

## 3. 실행 (작업 폴더에서 순서대로, 두 스킬의 코드 준비를 마친 뒤)
```bash
python .hr-plugin-code/hr-risk/scripts/hr_risk.py data/{원본}.xlsx --out output            # 위험 등급(모드 C)
python .hr-plugin-code/hr-risk/scripts/survival.py data/{원본}.xlsx --out output/v2        # 생존분석(모드 S, 날짜 열 있을 때)
python .hr-plugin-code/make-dashboard/scripts/hr_metrics.py --raw data/{원본}.xlsx --result output/퇴직위험_결과_YYYYMM.xlsx --survival output/v2 --out output
```
- 출력: `dashboard_YYYYMM.html`(내부 HR용), `지표_YYYYMM.xlsx`, `월간요약_YYYYMM.md`. 같은 달에 다시 돌리면 덮어쓰고, 다른 달 파일은 그대로 남는다. 원본은 수정하지 않는다.

## 4. 결과 읽기
1. **경영진 요약 탭**: 한 줄 결론과 핵심 8개 숫자를 본다. '▲ 기준 초과' 카드부터 확인한다.
2. **카드 하단**: '판단 용도'와 '그때 할 일'이 실행 지침이다. '모집단·기간'과 '비교 기준선'을 함께 읽는다.
3. **부서장 뷰**: 화면에서 부서 하나를 골라 본다. 보기 전환일 뿐 파일에는 전 부서와 개인 리스트가 들어 있으므로, 부서장에게 파일을 보내지 않는다.
4. **개인 리스트**: 가명ID만 보인다. 등급은 퇴사 확률이 아니라 먼저 확인할 순서다.
5. **데이터 품질 탭**: 중복 사번, 퇴사일<입사일 등을 보여 준다. 고치지 않고 목록만 띄우므로, 원본을 고칠지는 HR이 판단한다.

## 5. 자주 나는 오류 3가지
| 메시지 | 원인 | 대응 |
|---|---|---|
| `[중단] 필수 열 없음: employees.team (config/columns.json 확인)` | 열 이름 매핑이 실제 파일과 다르다 | `columns.json`의 해당 값을 실제 열 이름으로 바꾼다 |
| `[중단] 결과 파일 없음: … hr-risk를 먼저 실행해 주세요.` | `--result` 경로가 틀렸거나 hr-risk를 아직 안 돌렸다 | 3절 첫 줄(hr_risk.py)부터 실행한다 |
| `[중단] 기준일 불일치: 결과 … vs 원본 …` | 다른 달 hr-risk 결과를 넣었다 | 같은 원본으로 hr-risk부터 다시 돌린다 |

| `UnicodeDecodeError: 'utf-8' codec can't decode byte 0xc1 …` (selftest) | 윈도우 cp949 콘솔에서 자식 프로세스 출력을 utf-8로 읽음 | selftest는 `PYTHONIOENCODING=utf-8`을 넘기도록 고쳐져 있다. 다시 나면 그 환경변수를 붙여 실행한다 |

참고: 카드에 `데이터 없음(필요한 열: …)`이 뜨는 것은 오류가 아니다. 원본에 그 열이 없다는 뜻이다. 열을 확보하면 `columns.json`에 추가한다. 0으로 채우지 않는다.
