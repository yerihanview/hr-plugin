# make_dashboard 변경 이력

## 0.1.1 (2026-12-12)
- hr-risk 스크립트 수정본(가명키 결정론화, 개인정보 오탐 수정)을 사본에 반영.
- 변별력 미달 배너의 목표값(lift·재현율)을 rules.json `targets`에서 읽음.

## 0.1.0 (2026-12-11)
- 최초 구현. DASHBOARD_PLAN.md v0.1 기준.
- 입력: hr-risk 결과 엑셀(필수), 원본 인사데이터·가명키 매핑(선택).
- 출력: dashboard.html(HR 전용, 이름 마스킹), dashboard_share.html(조직 단위만).
- hr-risk 0.1.1의 hr_risk.py / xlsx_io.py / rules.json 사본을 포함(지표 정의 일치, 매핑 검증용).
- 자동 점검: 전체 이름·사번 0건, 공유본 개인 데이터 0건, 외부 리소스 참조 0건. 실패 시 생성 파일 삭제(종료 코드 3).
