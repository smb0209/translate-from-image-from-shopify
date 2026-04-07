# translate-from-image-from-shopify

Shopify 상품보내기 CSV에서 이미지 URL을 모아 내려받고, **Google Gemini**로 이미지 속 텍스트를 추출·번역한 뒤 **엑셀 리포트**로 정리하는 Python 스크립트입니다.

*Shopify product export → download images → Gemini vision OCR/translate → `translation_report.xlsx`*

## 하는 일

- `Image Src` 컬럼의 이미지 URL 수집
- `Body (HTML)` 안의 `<img src>` 도 BeautifulSoup으로 추출
- `downloaded_images/` 에 `{Handle}_{n}.jpg`, `{Handle}_body_{n}.jpg` 형식으로 저장 (JPEG 통일)
- Gemini API로 한국어 추출 후 영어 번역(JSON 스키마 고정)
- `translation_report.xlsx`에 Handle, 파일명, 원본 URL, 원문, 번역문 기록
- **상품(CSV 행) 단위**로 리포트를 덮어써서 중간에 멈춰도 진행분 보존
- 실행 전 **예상 토큰·참고 비용** 출력 후 `Y` 입력 시에만 본 처리 시작 (`--yes` 로 생략 가능)

## 빠른 시작

```bash
python3 -m venv .venv
source .venv/bin/activate   # Windows: .venv\Scripts\Activate.ps1
pip install -r requirements.txt

cp .env.example .env
# .env 에 GEMINI_API_KEY 설정

cp products_export.csv.example products_export.csv
# 또는 Shopify에서보낸 products_export.csv 사용

python main.py
```

자세한 단계, 옵션(`--csv`, `--model`, `--yes`), 429·모델·가격 환경변수는 **[USAGE.md](USAGE.md)** 를 참고하세요.

## 요건

- Python 3.12 권장 (`.python-version`)
- [Gemini API 키](https://aistudio.google.com/apikey)
- 기본 모델: `gemini-2.5-flash` (`GEMINI_MODEL` / `--model` 로 변경 가능)

## 산출물

| 경로 | 설명 |
|------|------|
| `downloaded_images/` | 다운로드·변환된 JPEG |
| `translation_report.xlsx` | 번역 결과 표 |
| `translation_run.log` | 실행 로그 |

## 퍼블릭 저장소에 올릴 때

API 키, 실제 CSV, 이미지, 리포트, 로그는 **커밋하지 마세요.** `.gitignore`에 반영되어 있습니다.

## 라이선스

[MIT License](LICENSE) — 자유롭게 사용·수정·배포할 수 있습니다.
