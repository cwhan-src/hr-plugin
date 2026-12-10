# hr-plugin

인사 데이터 엑셀로 퇴직 위험을 분석하고, 그 결과를 HTML 대시보드로 만드는 Claude 플러그인입니다.

## 스킬

| 스킬 | 언제 쓰나 | 결과 |
|---|---|---|
| `/hr-plugin:hr-risk` | 매월 초 인사 데이터 엑셀로 퇴직 위험을 볼 때 | 모드 C: `퇴직위험_결과_YYYYMM.xlsx`(상/중/하 등급) · 모드 S: `퇴직위험결과_YYYYMM.xlsx`(생존분석) |
| `/hr-plugin:make-dashboard` | hr-risk 결과를 화면으로 볼 때 | `dashboard.html`, 공유용 `dashboard_share.html`, 실무용 `dashboard_YYYYMM.html` |

점수는 퇴사 확률이 아니라 HR이 먼저 확인할 순서입니다. 이름·사번은 결과와 공유용 화면에 넣지 않습니다.

## 설치

```
/plugin marketplace add cwhan-src/hr-plugin
/plugin install hr-plugin@hr-team
```

## 요구 사항

Python 3.11 이상, pandas, openpyxl, numpy. 인사 데이터 엑셀(.xlsx)은 저장소에 올리지 않습니다.

## 라이선스

MIT. [LICENSE](LICENSE) 참고.
