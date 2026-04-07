# 사용법

Shopify 상품 CSV에서 이미지 URL을 모아 내려받고, Gemini로 이미지 속 한국어를 추출·영어 번역한 뒤 엑셀 리포트로 저장하는 스크립트입니다.

## 사전 요건

- Python 3.12 권장 (`.python-version` 참고)
- [Google AI Studio](https://aistudio.google.com/apikey)에서 발급한 API 키

## 1. 가상환경 만들기

프로젝트 루트에서:

```bash
python3 -m venv .venv
```

## 2. 가상환경 활성화

**macOS / Linux**

```bash
source .venv/bin/activate
```

**Windows (cmd)**

```cmd
.venv\Scripts\activate.bat
```

**Windows (PowerShell)**

```powershell
.venv\Scripts\Activate.ps1
```

프롬프트 앞에 `(.venv)` 가 보이면 활성화된 상태입니다.

## 3. 패키지 설치

```bash
pip install --upgrade pip
pip install -r requirements.txt
```

## 4. API 키 설정

`.env.example` 을 복사해 `.env` 를 만든 뒤 키를 넣습니다.

```bash
cp .env.example .env
```

`.env` 파일 예:

```env
GEMINI_API_KEY=여기에_발급받은_키
```

`python-dotenv` 가 설치되어 있으면 `main.py` 실행 시 `.env` 가 자동으로 읽힙니다. 셸에 직접 넣어도 됩니다.

```bash
export GEMINI_API_KEY="여기에_키"
```

## 5. 입력 CSV 준비

기본 파일 이름은 **`products_export.csv`** 입니다 (프로젝트 루트).

- Shopify 관리자에서 내보낸 `products_export.csv` 를 그대로 두거나
- 형식만 맞추려면 예시를 복사합니다.

```bash
cp products_export.csv.example products_export.csv
```

필수 컬럼: `Handle`, `Image Src`, `Body (HTML)`  
(선택) `URL` 이 있으면 본문 HTML 안 **상대 경로** 이미지 URL 보정에 사용됩니다.

## 6. 실행

실행 시 **CSV 기준으로 처리할 이미지 수**를 세고, `count_tokens`로 **대략적인 입력·출력 토큰**을 잡은 뒤(대표 JPEG 기준), **터미널에서 `Y`를 입력해야** 다운로드·분석이 시작됩니다.

```bash
python main.py
```

확인을 건너뛰려면(자동화·파이프 실행):

```bash
python main.py --yes
# 또는 -y
```

다른 경로의 CSV를 쓰려면:

```bash
python main.py --csv /절대/또는/상대/경로/products_export.csv
```

다른 Flash 모델을 쓰려면:

```bash
python main.py --model gemini-2.5-flash
# 또는 .env 에 GEMINI_MODEL=gemini-2.5-flash
```

**참고 비용(USD)** 을 같은 화면에 보이게 하려면 `.env` 등에 100만 토큰당 단가를 넣습니다(실제 과금은 [Google 가격 페이지](https://ai.google.dev/pricing) 기준).

- `GEMINI_PRICE_INPUT_PER_1M_USD`
- `GEMINI_PRICE_OUTPUT_PER_1M_USD`

## 7. 결과물

| 산출물 | 설명 |
|--------|------|
| `downloaded_images/` | `{Handle}_{번호}.jpg`, 본문 이미지는 `{Handle}_body_{번호}.jpg` |
| `translation_report.xlsx` | Handle, 파일명, 원본URL, 원본 텍스트(A), 영어 번역본(B) |
| `translation_run.log` | 실행 로그 (오류·경고 포함) |

## 참고

- **요청 간 인위적 지연**은 기본 **없음**(`REQUEST_SLEEP_SEC` 기본값 `0`). Shopify CDN 차단이 의심되면 `REQUEST_SLEEP_SEC=0.5` 처럼만 설정합니다.
- `products_export.csv` 는 개인 데이터가 들어갈 수 있어 `.gitignore` 에 포함하는 것을 권장합니다 (이 저장소 설정 기준).

## 자주 나는 오류

### `unrecognized arguments: ./파일.csv`

CSV 경로는 **위치 인자가 아니라** `--csv` 로 넘깁니다.

```bash
python main.py --csv ./qurate20260406.csv
```

### `models/gemini-1.5-flash is not found` / HTTP 404 (Gemini)

Google AI에서 **모델 ID가 바뀌거나 단종**되면 해당 이름으로는 호출할 수 없습니다.  
스크립트 기본값은 **`gemini-2.5-flash`** 입니다. 다른 모델은 `--model` 또는 `GEMINI_MODEL` 로 지정하세요.

### 실행 중 `KeyboardInterrupt`

이미지 다운로드나 API 대기 중 **Ctrl+C** 로 중단한 경우이며, 버그가 아닙니다.

### `429 RESOURCE_EXHAUSTED` / `Quota exceeded` (Gemini)

**분·일 요청 한도 또는 RPM/TPM**을 넘겼을 때 납니다(유료 티어에서도 발생할 수 있음). 응답의 “retry in Ns”는 그만큼 쉬었다가 재시도하라는 뜻입니다.

- 스크립트는 **429일 때 자동으로 대기 후 재시도**합니다(기본 최대 9회까지, `GEMINI_429_MAX_RETRIES` 로 조절).
- 할당/청구 이슈는 [요금·한도](https://ai.google.dev/gemini-api/docs/rate-limits), [사용량](https://ai.dev/rate-limit)에서 확인합니다.
- 이미지가 매우 많으면 **실행을 나누거나**, 필요할 때만 **`REQUEST_SLEEP_SEC`** 로 호출 간격을 넓힙니다.
