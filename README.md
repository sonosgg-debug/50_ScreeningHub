# 📦 50_ScreeningHub — 통합 스크리닝 자동화 허브

오라클 서버(`168.110.38.90`)에서 **평일 애프터마켓 마감 후(`20:05 KST`) 자동 일괄 실행**하여 6개 스크리닝 앱과 `99 InvestingwithAI` 09번 배치(시총상위 500 퀀트 모멘텀, `TOP100`) 결과를 **단일 통합 엑셀 파일(`YYYY-MM-DD_Screening.xlsx`, `Guide` + 7개 시트)**로 저장하고 전용 웹 페이지에서 원클릭 다운로드할 수 있는 앱입니다.

---

## 1. 운영 환경 및 접속 정보

| 항목 | 내용 |
| :--- | :--- |
| **전용 웹 다운로드 URL** | http://168.110.38.90:8550/ |
| **서버 호스트 / 경로** | `ubuntu@168.110.38.90:/home/ubuntu/apps/50_ScreeningHub` |
| **공용 Python 가상환경** | `/home/ubuntu/venv_apps/bin/python3` |
| **서비스 관리** | `/home/ubuntu/apps/manager.py` (포트 `8550`, 방화벽 허용 범위 `8500~8550`) |
| **자동 배치 스케줄 (`cron`)** | `5 20 * * 1-5 /home/ubuntu/venv_apps/bin/python3 /home/ubuntu/apps/50_ScreeningHub/batch_runner.py --cron >> /home/ubuntu/apps/50_ScreeningHub/output/cron_batch.log 2>&1` |
| **결과 저장 위치 (서버)** | `/home/ubuntu/apps/50_ScreeningHub/output/YYYY-MM-DD_Screening.xlsx` 및 `YYYY-MM-DD_status.json` |
| **실전 매매 서버와 분리** | `99 InvestingwithAI`는 별도 서버(`168.110.34.155`)에서 운영되므로, 스크리닝 자동화는 6개 앱이 위치한 `168.110.38.90` 서버에서 독립 운영 |

---

## 2. 통합 대상 6개 스크리닝 앱 및 조건 (`Guide` 시트 기준)

| 시트명 (템플릿 정확 일치) | 서버 앱 폴더 | 시장 / 범위 | 최소 시총 | 비고 |
| :--- | :--- | :--- | :---: | :--- |
| `CupWithHandle` | `21_CupWithHandle2` | KOSPI + KOSDAQ 각각 시총 상위 200 | 5,000억 | 두 시장 결과 합산, RS≥85, Stage 2, 컵 12~35%/핸들≤12% (21컬럼) |
| `MarkMinnervini` | `25_MarkMinerviniMTT2` | KOSPI + KOSDAQ 각각 시총 상위 200 | 5,000억 | 두 시장 결과 합산, RS≥85, VCP 적용 (14컬럼) |
| `JustDrawtheLine` | `22_JustDrawtheLine` | KOSPI + KOSDAQ 각각 시총 상위 200 | 5,000억 | 두 시장 결과 합산, RS≥85, 45일 하향 추세선, 추세 템플릿 (13컬럼) |
| `MajorsNetBuy` | `27_MajorsNetBuy` | 전체 · 코스피 200 / 코스닥 150 | 5,000억 | 외국인 · 5일 누적 · ABIM≥0.5% · Z≥1.5 (14컬럼) |
| `PullBack` | `28_TradingStrategy` | 전체 · 코스피 200 / 코스닥 150 | 5,000억 | Type A 프리셋, 5일 거래대금 30억 이상, 관망/대기 제외 (14컬럼) |
| `MultiIndicatorEnsemble` | `29_MultiIndicatorEnsemble` | 전체 · 코스피 200 / 코스닥 150 | 5,000억 | 종합 점수 45점(BUY) 이상 (13컬럼) |
| `TOP100` | `50_ScreeningHub` 내장 (`top100_screener.py`) | 전체 · KOSPI+KOSDAQ 시총 상위 500 | 시총 500위 | 09번 배치 이식 · KRX 15:30 정규장 보정 · EOD 7대 게이트 · 100점 모멘텀 스코어 (21컬럼) |
| `KOSPI200` / `KOSDAQ150` / `시총상위500` | `50_ScreeningHub` 내장 (`top100_screener.py`) | KOSPI / KOSDAQ / 전체 | 스팩 제외 시총 순위 | 시장 유니버스 3종 동시 갱신 (4컬럼: 종목코드, 종목명, 시장, 시가총액(억원)) |

> **설계 포인트**: 6개 앱은 모두 `screener.py`, `data_loader.py`, `engine.py` 등 동일 이름의 모듈을 가지므로, `worker_adapter.py`를 **앱별 독립 서브프로세스**로 순차 실행해 `sys.modules` 충돌과 메모리 누수를 원천 차단합니다. 1개 앱에서 오류가 나더라도 나머지 5개 시트는 정상 저장됩니다.

---

## 3. 프로젝트 파일 구성

* `app.py` — 전용 웹 다운로드(단일 `YYYY-MM-DD_Screening.xlsx`)·시트 미리보기·일별 보관함·수동 배치 실행 Streamlit 앱
* `batch_runner.py` — 6개 앱 + TOP100 순차 오케스트레이터 (`--cron` 휴장일 자동 스킵, `--only-top100` 빠른 갱신, 중복 실행 락 파일 관리)
* `top100_screener.py` — `99 InvestingwithAI` 09번 배치 이식 모듈 (KRX 시총상위 500 수집, 네이버 일봉 + KRX 15:30 정규장 공식 종가 보정, EOD 7대 게이트, 100점 모멘텀 스코어링)
* `worker_adapter.py` — 6개 개별 앱의 스크리닝 엔진 호출 및 템플릿 컬럼 규격 변환기
* `excel_builder.py` — `templates/YYYY-MM-DD_Screening.xlsx` 서식을 100% 복제해 7개 시트(`CupWithHandle`~`TOP100`)와 `Guide`를 단일 파일로 생성
* `krx_calendar.py` — KST 타임존 및 KRX 공식 휴장일(2025~2027) 기준 최신 마감 거래일 판정
* `templates/YYYY-MM-DD_Screening.xlsx` — 원본 엑셀 서식 템플릿 (`Guide` + 7개 시트 포함)
* `deploy_oracle.py` / `deploy_oracle.bat` — 오라클 서버 패키징·업로드·`manager.py` 등록·`cron` 설정·재기동 원클릭 배포 스크립트
* `run_app.bat` — 로컬 테스트 실행 (`python -m streamlit run app.py --server.headless false %*`)
* `.streamlit/config.toml`, `requirements.txt`, `.gitignore` — 다크 테마 및 배포 설정

---

## 4. 준수된 공통 제작 규칙 (`00 App_AI_Template`)

* **가이드 01 (디자인/레이아웃)**: 다크 테마 단일 모드, 상단 헤더 투명화 및 `padding-top: 2.0rem`, H1 `2.0rem #8AB4F8` 가운데 정렬, Level 2(`1.20rem #8AB4F8`)/Level 3(`1.00rem #E2E8F0`) 섹터 헤더, 사이드바 토글 시인성 CSS, 다운로드 버튼 2열 표준(좌 `📥 CSV 파일 다운로드` / 우 `📥 엑셀 파일 다운로드`), 하단 법적 고지 푸터.
* **가이드 02 (사이드바)**: 단일 `with st.sidebar:` 블록, 표준 헤더 카드 및 `1px #334155` 구분선, Type A 하단 2열 버튼(`🔄 Update` / `🔍 조회`).
* **가이드 04 (타임존/거래일)**: `KST(UTC+9)` 명시, 새벽/장전/주말/KRX 공휴일 직전 실제 거래일 역추적, `@st.cache_data`에 `target_date_key` 및 밑줄 없는 `force_refresh` 인자 적용.
* **가이드 05 (클라우드/소켓/모듈 안전)**: `socket.setdefaulttimeout()` 미사용, `pkg_resources` Mock Shim 최상단 배치, `st.set_page_config` 제1순위 실행, 보조 모듈 `importlib.reload()` 및 예외 시 `st.stop()` 안전 중단, `requirements.txt` 최상단 `setuptools` 명시.

---

## 5. 향후 작업 참고 (인수인계)

* **이전 대화 ID**: `22a17bd1-eada-4d48-a363-72e89ae17187`
* **초기 검증 결과 (`2026-12-14` 기준)**: 6/6 앱 성공, 총 436건(CupWithHandle 1, MarkMinnervini 1, JustDrawtheLine 5, MajorsNetBuy 7, PullBack 73, MultiIndicatorEnsemble 349), 소요 시간 145.6초.
* **향후 확장 아이디어**:
  * `00_Bookmarks` 허브에 `http://168.110.38.90:8550/` 바로가기 추가
  * `YYYY-MM-DD_Screening.xlsx` 6개 시트를 자동 합성·정제해 `watchlist.xlsx`를 생성하는 후처리 기능 추가
  * 20:05 배치 완료 시 텔레그램 알림/파일 전송 연동
