# 단독시험 대시보드 (포트 3003)

개발검증 시험현황(단독시험) 대시보드입니다. R-D-DashBoard 통합 서버에서 분리된 독립 서버입니다.

> **접속 주소:** `http://<서버IP>:3003`
> **메인 허브:** `http://<서버IP>:3001`

## 실행 방법

```powershell
pip install -r requirements.txt
python app.py
```

또는 `서버시작.bat` 실행. 브라우저에서 `http://localhost:3003` 접속.

## 화면

| 주소 | 설명 |
|---|---|
| `/` | `/test-status`로 이동 |
| `/test-status` | 시험 항목, 진행 상태, 통계, 이력 |

## 데이터

- **원본 Excel (운영 데이터):** 저장소 루트의 `26_냉장고검증파트_개발검증.xlsx`
  - Git에는 올라가지 않습니다. 파일이 커서(8.7MB) 사내망에서 GitHub 업로드가 차단되므로 seed도 포함하지 않습니다.
  - **반드시** 기존 통합 서버의 `개발검증 시험현황/26_냉장고검증파트_개발검증.xlsx`를
    이 저장소 루트로 복사한 뒤 서버를 시작하세요. Excel이 없으면 서버는 뜨지만 시험 데이터가 비어 있습니다.
  - 로컬에 `seed_data/26_냉장고검증파트_개발검증.xlsx`가 있으면 첫 실행 시 자동 복사됩니다 (선택 사항).
- SQLite DB: `instance/indiv_test.db` (자동 생성, Git 제외)
- 시간별 자동 백업: `instance/backups/indiv_test_*.db` (최대 30개)

## 자동 작업

- 매일 00:00 — 당일 스냅샷 저장 후 Excel 기준으로 시험 항목 재동기화
- 매시간 — DB 백업

## 기존 통합 DB에서 데이터 이관

기존 `test_status.db`의 `test_item`, `daily_snapshot`, `audit_log` 데이터는
R-D-DashBoard 저장소의 `개발검증 시험현황/tools/migrate_split_db.py`로 이관합니다.

## CORS

메인 허브가 `/api/test-status/stats` 등을 다른 포트에서 호출하므로
모든 응답에 `Access-Control-Allow-Origin: *` 헤더를 추가합니다 (`app.py`).
