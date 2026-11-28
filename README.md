# 동행 투고 허브

『전남광주교육 동행』 창간호 투고 원고의 검토본을 확인하고 수정본을 메일로 보내는 페이지입니다.

- `index.html`: GitHub Pages로 배포되는 화면
- `apps-script/Code.gs`: 관리 시트에 붙어 있는 Apps Script 데이터 창구 (참고용 사본)

원고 목록, 집필자 이름, 검토 의견은 이 저장소에 없고 구글 관리 시트에만 있습니다. 화면은 Apps Script 웹 앱에 이름을 보내 본인 원고만 받아 옵니다.

## 구성과 운영

- 데이터: 구글 시트 '동행 투고 허브 관리 시트' (원고목록 / 검토의견 / 설정 탭). 저장소에는 개인정보를 두지 않습니다.
- `index.html`의 `API_URL` = Apps Script 웹 앱 주소. 시트를 고치면 5분 안에 화면에 반영(바로 반영: Apps Script에서 `clearCache` 실행).
- `apps-script/Code.gs`를 고친 경우: Apps Script 편집기에 붙여 넣고 **배포 관리 → 수정 → 새 버전**으로 배포(URL 유지).
- `tools/analyze_hwpx.py`: 새 HWPX 검토본이 들어오면 메모·빨간 글씨·사진 수를 뽑는 도구.
- `docs/안내문.md`: 지원청용·개별 투고자용 안내문 초안, `docs/배포안내.md`: 배포·운영 절차
