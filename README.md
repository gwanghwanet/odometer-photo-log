# odometer-photo-log

**계기판 사진 기록** (Odometer Photo Log): 차 계기판 사진으로 만드는 주행 기록

차 계기판 사진에서 찍은 날짜와 위치(EXIF)를 읽고, 계기판 숫자(총 주행거리, 구간 거리, 연비, 주행 시간)를 판독해 주행 기록을 정리합니다.
"주행 정보" 화면 사진은 **구간 기록**, "누적 정보" 화면 사진은 **주유 기록**으로 나눕니다.
결과는 CSV나, 차계부 내보내기 파일(예: 마카롱)과 같은 시트 구성의 엑셀로 저장할 수 있습니다.

- 한 PC 안에서만 도는 도구입니다. 로컬 서버는 `127.0.0.1`에서만 열립니다.
- 숫자 자동 판독은 **내 Anthropic API 키**로 Claude API를 부릅니다. 키가 없으면 **수동 입력 모드**로 씁니다.
- 판독 말고는 Python 표준 라이브러리만 씁니다.
- 검증된 범위는 기아·현대 내연기관 차의 한국어 계기판입니다.

## 필요한 것

| 항목 | 필요 여부 |
|---|---|
| Windows 10/11 | `run.bat` 실행과 HEIC 변환에 필요. 다른 OS는 아래 "알려진 한계" 참고 |
| Python 3.10 이상 | 필수 |
| `anthropic` 패키지 | 숫자 자동 판독을 쓸 때만 (`python -m pip install -r requirements.txt`) |
| Anthropic API 키 | 숫자 자동 판독을 쓸 때만. 비용은 키 주인 부담 |

## 설치와 실행

1. 이 저장소를 내려받습니다.
2. (자동 판독을 쓸 때) 패키지를 설치하고 API 키를 넣습니다.
   ```powershell
   python -m pip install -r requirements.txt
   copy .env.example .env
   ```
   `.env`를 열어 `ANTHROPIC_API_KEY=` 뒤에 키를 적습니다. 환경 변수 `ANTHROPIC_API_KEY`를 설정해도 됩니다.
3. `run.bat`을 더블클릭합니다. 브라우저에 앱이 열립니다.

브라우저 창을 닫고 3분이 지나면 로컬 서버도 저절로 끝납니다.

## 숫자 자동 판독 (Claude API)

- **API 키:** [Claude Console](https://console.anthropic.com)에서 만듭니다. 판독 비용은 그 키의 계정에 청구됩니다.
- **키 취급:** 키는 로컬 서버만 읽어 API 클라이언트에 직접 넘깁니다. 키가 없으면 다른 자격 증명(저장된 로그인 등)을 찾지 않고 수동 입력 모드로 엽니다. 키는 브라우저, 기록 파일, 내보낸 엑셀·CSV, 오류 메시지에 들어가지 않습니다. `.env`는 `.gitignore`에 들어 있습니다.
- **보내는 것:** 판독할 때만 사진을 Claude API에 보냅니다. 화면에서 다시 그린 JPEG(긴 변이 1600px보다 크면 1600px로 줄임)라 EXIF(촬영 위치·기기 정보 등)는 빠지고, 파일 이름 대신 순서 번호(Photo 1, 2 …)만 붙입니다. 다만 **사진에 찍힌 내용은 그대로 갑니다.** 계기판 옆 내비게이션 지도·지명, 다른 차 번호판, 사람 얼굴 등이 함께 찍혔다면, 사진 앱이나 Windows 캡처 도구로 계기판 숫자 부분만 잘라 저장한 뒤 그 사진으로 판독하세요. 한 번에 최대 5장씩 묶어 보냅니다.
- **모델:** 화면에서 정확하게(Sonnet) / 빠르게(Haiku) / 가장 꼼꼼하게(Opus) 중 고릅니다. 실제 모델 ID는 [app/server.py](app/server.py)의 `MODEL_IDS` 한 곳에서 정합니다.
- **거절 시 재시도:** Sonnet과 Opus는 API가 요청을 거절하면 다른 모델로 한 번 더 시도합니다(`fallbacks: "default"`). 그 재시도 요청도 과금됩니다.
- **판독 중지:** **판독 중지**를 누르면 이미 보낸 요청도 받는 중에 끊고, 끊은 건수를 알려 줍니다. 끊기 전까지 쓴 만큼은 요금이 들 수 있습니다. 한 요청이 5분 넘게 걸려도 끊고 실패로 표시합니다.
- **키 오류:** API가 키를 받지 않으면 위쪽 표시가 **API 키 확인 필요**로 바뀌고 판독을 멈춥니다. `.env`의 키를 고치면 곧 **API 키 설정됨**으로 돌아오고, 실패한 사진부터 다시 읽습니다. 요청 한도나 일시적인 서버 오류는 키 문제로 보지 않고, 해당 사진에 "잠시 후 다시 읽어 주세요"라고만 표시합니다.
- **잘못 읽은 숫자**는 표에서 눌러 고칩니다.

## 수동 입력 모드

키나 `anthropic` 패키지가 없으면 판독 없이 열립니다. 화면 위쪽에 **수동 입력 모드**라고 표시됩니다.

- 찍은 날짜와 위치는 그대로 읽습니다.
- 종류, 거리, 총 주행거리, 연비, 주행 시간, 주유 속성(금액·단가·장소)은 표에 직접 입력합니다.
- 저장, 같은 값 사진 숨김, 엑셀·CSV 내보내기, 차계부 함께 보기는 판독 없이도 됩니다.
- 실행 중에 `.env`에 키를 적으면 30초 안에 판독이 켜지고, 기다리던 사진부터 이어서 읽습니다.

서버 없이 `odometer-photo-log.html`을 브라우저로 바로 열 수도 있습니다(`python app/build_standalone.py`로 만듦). 이때는 기록이 그 브라우저에만 남고, 판독·HEIC 변환·기록 파일 저장·엑셀 저장·차계부 함께 보기는 쓸 수 없습니다. CSV는 브라우저 내려받기로 저장할 수 있습니다.

## 쓰는 법

1. **폴더째 고르기**로 사진 폴더를 고르거나, 사진·zip을 끌어다 놓습니다.
2. 결과는 `data` 폴더에 자동 저장됩니다. **CSV 저장**을 누르면 같은 폴더에 CSV가 생깁니다.
3. **엑셀 저장**을 누르면 차계부 내보내기 파일과 같은 시트 구성(내차정보·주유(충전)·정비·기타·주행)으로 `data/계기판주행기록_YYYY.MM.DD.xlsx`가 생깁니다.
   - 주유 기록(누적 정보 사진)은 주유(충전) 시트, 구간 기록(주행 정보 사진)은 주행 시트로 갑니다.
   - 내차정보와 글꼴·열 너비는 서식 파일에서 가져옵니다. 서식 파일은 `data/서식/`의 .xlsx, 없으면 `data/차계부/`의 가장 최근 차계부 엑셀을 씁니다.
   - 금액·단가·주유량·장소명은 주유 기록의 **속성**에서 넣습니다. 금액과 단가만 넣으면 주유량이 계산되고, 구간연비는 구간거리 ÷ 주유량으로 채워집니다.
4. **같은 값 사진 숨김:** 같은 화면을 여러 번 찍어 종류·총 주행거리·거리가 모두 같은 사진은 가장 선명한 한 장만 남깁니다. 숨긴 사진은 목록·합계·엑셀·CSV에서 빠지지만 기록에는 남아, 같은 폴더를 다시 골라도 또 들어오지 않습니다.
5. **차계부 함께 보기:** `data/차계부/`에 차계부 내보내기 .xlsx(예: 마카롱)를 넣으면 주유·정비·기타·주행 기록을 사진 기록과 한 표에 날짜순으로 보여 줍니다.
   - 같은 주유(총 주행거리 5 km·2일 이내)와 같은 날 같은 총 주행거리(1 km 이내)의 주행은 한 줄로 합칩니다.
   - 차계부 기록은 읽기만 합니다. 엑셀·CSV 저장과 표 복사에는 사진 기록만 들어갑니다.
   - 읽을 수 있는 시트 이름과 머리글, 가져오기 방식은 [docs/data-format.md](docs/data-format.md)에 있습니다.
6. **차계부에 빠진 기록:** 차계부 파일이 있으면 도구 줄에 **차계부에 빠진 기록 N건** 단추가 생깁니다. 차계부에 그날 같은 종류의 기록이 없는 사진을 차계부 앱에 넣을 값(날짜, 총 주행거리, 메모, 주유는 금액·단가·주유량·장소명)으로 보여 주고, 값마다 복사 단추가 있습니다.
   - 주행은 일·주·월 중 고른 단위로 묶고(주는 월~일, 달이 바뀌면 끊음), 주유는 사진 1장씩입니다.
   - 차계부에 넣은 기록은 **입력함으로 표시**해 둡니다. 표시는 `data/entered.json`에 저장되고, 단위를 바꿔도 같은 사진이면 이어집니다. **입력함 숨기기**로 남은 것만 볼 수 있습니다.
   - 고르는 기준, 메모 계산, 표시 파일 형식은 [docs/data-format.md](docs/data-format.md)에 있습니다.
7. **연도·월·주 묶음:** 표는 연도 → 월 → 주로 묶여 접고 펼칠 수 있습니다. 주는 월요일부터 일요일까지이고, 달이 바뀌면 그 달 안에서 끊습니다(달의 첫 주와 마지막 주는 7일보다 짧을 수 있음). 처음에는 가장 최근 묶음만 펼쳐지고, 접고 펼친 상태는 기록 파일이 아니라 이 브라우저에만 남습니다.
8. **모두 지우기:** 4초 안에 두 번 누르면 화면과 `data/records.json`의 기록을 모두 지웁니다. 지우기 직전의 기록은 `data/백업/`에 사본으로 남고, 알림에 그 파일 이름이 나옵니다. 되살리려면 run.bat 창을 닫고 그 사본을 `records.json`으로 바꿔 넣습니다.
   - 지우는 것은 화면에 보이는 구간·주유 기록입니다. 이 판이 보여 주지 않는 종류의 기록(뒤의 판이 더한 것)은 파일에 그대로 남습니다.

다시 켠 뒤 같은 폴더를 한 번 더 고르면 이미 읽은 사진은 그대로 두고, 읽다 만 사진만 다시 읽습니다.

## data 폴더

```
data/
  records.json        사진 기록 (기록 형식 v3, docs/data-format.md)
  records.prev.json   이번 실행에서 처음 저장하기 직전의 기록
  entered.json        차계부에 빠진 기록 중 "입력함"으로 표시한 것
  백업/               기록이 5건 이상 줄거나 모두 지워지는 저장 직전의 기록 (records_…, 최근 10개)
                      기록 형식이 v3로 바뀌는 첫 저장 직전의 기록 (v2_records_…, 지우지 않음)
  미리보기/           긴 변 1600px 축소 사진 (큰 화면 보기와 판독에 씀)
  차계부/             차계부 내보내기 .xlsx를 넣는 곳 (차계부 함께 보기는 여기만 읽음)
  서식/               (선택) 엑셀 저장에 쓸 서식 .xlsx
  *.csv, *.xlsx       내보낸 파일
```

- 위치를 바꾸려면 환경 변수 `ODOLOG_DATA_DIR`에 폴더를 적습니다.
- 포트는 8560–8589 중 빈 번호를 씁니다. `ODOLOG_PORT`로 정할 수 있습니다.
- `data/`는 저장소에 올라가지 않습니다(`.gitignore`).
- **이전 판을 같은 기록 폴더로 실행하지 마세요.** 이전 판(기록 형식 v2)은 v3 기록의 새 칸을 모릅니다. 이 판은 이전 판 창의 저장을 거절하지만, 이전 판 프로그램 자체를 같은 폴더로 실행하면 막을 수 없습니다. 그랬다면 `records.prev.json`이나 `백업/`의 사본에서 되살릴 수 있습니다.

## 외부로 나가는 것

| 무엇 | 언제 | 보내는 내용 |
|---|---|---|
| Claude API (`api.anthropic.com`) | 숫자를 판독할 때만 | 줄인 사진. EXIF와 파일 이름은 빠지지만 사진에 찍힌 지도·지명·번호판 등은 그대로 감 |
| 카카오맵 | 표의 **위치** 링크를 눌렀을 때만 | 그 사진의 촬영 좌표가 든 주소 |

이 밖의 기록, 사진, 차계부 파일은 PC 밖으로 나가지 않습니다.

## 샘플로 해 보기

[samples/](samples/README.md)에 합성 계기판 이미지 4장(가짜 EXIF), 가짜 차계부 엑셀, 기록 형식 v3 예시 파일이 있습니다.

1. `samples/carlog/sample_carlog.xlsx`를 `data/차계부/`에 복사합니다.
2. `run.bat`으로 열고 `samples/photos/`의 이미지를 끌어다 놓습니다.
3. 키가 없으면 수동 입력 모드로 숫자를 직접 넣어 봅니다.

숫자를 넣지 않고 결과만 보려면 `samples/records.sample.json`을 `data/records.json`으로 복사한 뒤 `run.bat`으로 엽니다.

## 알려진 한계

- **Windows 전용 부분:** `run.bat`과 HEIC 변환(Windows HEIF 코덱). 다른 OS에서는 `python app/server.py`로 실행하고, JPG만 쓸 수 있습니다.
- **HEIC 샘플 없음:** HEIC 변환은 실제 사진으로만 확인했고, 저장소에는 HEIC 샘플이 없습니다.
- **판독 범위:** 기아·현대 내연기관 차의 한국어 계기판에서만 확인했습니다. 다른 차종·언어의 계기판은 판독 결과를 확인하지 않았습니다.
- **전기·수소차:** 기록 형식(v3)에 에너지 종류와 단위(L·kWh·kg) 칸만 있습니다. 판독, 충전 단가 계산, 단위별 화면 표시는 아직 검증하지 않았습니다.
- **차량 한 대 기준:** 기록마다 차량 칸(`vehicle_id`)이 있지만, 직전 대비 거리·구간연비·통계·차계부 합치기는 현재 차량 한 대를 전제로 계산합니다.
- **판독 결과:** 흐리거나 빛이 반사된 사진은 잘못 읽을 수 있습니다. 확신도가 낮은 값은 표에서 확인해 주세요.
- **두 창에서 열 때:** 화면을 두 창에서 열어도 한 창의 저장이 다른 창의 기록을 지우지는 않습니다. 다만 같은 행을 두 창에서 고치면 나중에 저장한 창의 값이 남습니다. `run.bat`을 다시 실행했으면 옛 창은 닫으세요. 옛 창은 저장할 수 없습니다.

## 파일 구성

| 파일 | 하는 일 |
|---|---|
| `run.bat` | 로컬 서버를 켜고 브라우저를 엽니다 |
| `app/odo-log.html` | 화면 (HTML + JavaScript 한 파일, 외부 라이브러리 없음) |
| `app/server.py` | 로컬 서버: 판독, HEIC 변환, 기록 저장, 엑셀·CSV, 차계부 읽기 |
| `app/carlog_import.py` | 차계부 가져오기 방식: 차계부 앱의 내보내기를 알아보고 공통 형태로 바꿉니다(지금은 마카롱) |
| `app/xlsx_read.py` | 엑셀(.xlsx) 읽기 도구 (표준 라이브러리만) |
| `app/build_standalone.py` | 서버 없이 열 `odometer-photo-log.html`을 만듭니다 |
| `app/heic_to_jpg.ps1` | HEIC → JPG 변환 (Windows) |
| `samples/` | 합성 이미지와 가짜 차계부 |
| `docs/` | 데이터 형식 |

## 기여

버그·제안은 Issues로 받습니다. Pull Request는 받지 않습니다.

## 라이선스

[MIT](LICENSE), Copyright (c) 2026 gwanghwanet.
화면의 색과 글꼴 값은 블로그 스킨 [Colophon](https://github.com/gwanghwanet/tistory-skin-colophon)(MIT, Copyright (c) 2026 Gwanghwa.log)에서 가져왔습니다.

---

## English summary

**Odometer Photo Log** is a local, single-PC tool that turns photos of a car's instrument cluster into a driving log. It reads the date and location from each photo's EXIF data and reads the dashboard numbers (odometer, trip distance, fuel economy, drive time) through the Claude API with **your own Anthropic API key**. Without a key it runs in manual-entry mode. Records stay in a local `data/` folder and can be exported to CSV or to an Excel workbook laid out like a car-log app's export (it can also read Macarong exports). With a car-log export it can list the photos that are missing from the car log, ready to copy into the car-log app, and remember which ones you have entered (`data/entered.json`). Tested only with Korean-language clusters of Kia and Hyundai combustion-engine cars. Requires Python 3.10+; `run.bat` and HEIC conversion are Windows-only.

Bug reports and suggestions are welcome as Issues. Pull requests are not accepted. MIT licensed.
