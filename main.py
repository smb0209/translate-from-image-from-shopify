"""
Shopify products_export.csv → 이미지 다운로드 + Gemini OCR/번역 → translation_report.xlsx

환경 변수: GEMINI_API_KEY (또는 GOOGLE_API_KEY). 예시는 `.env.example` 참고.
  cp .env.example .env  후 키 입력 → `python-dotenv` 설치 시 자동 로드.

설치:
  python -m venv .venv && source .venv/bin/activate  # Windows: .venv\\Scripts\\activate
  pip install google-genai pandas requests beautifulsoup4 openpyxl Pillow python-dotenv
  # 또는: pip install -r requirements.txt

실행:
  python main.py          # 예상 토큰·비용 출력 후 Y 입력 시 진행
  python main.py --yes    # 확인 생략
  python main.py --csv ./내파일.csv
  python main.py --model gemini-2.5-flash

입력: 기본 `products_export.csv` — 없으면 `cp products_export.csv.example products_export.csv`

요청 간 인위적 지연: 환경변수 REQUEST_SLEEP_SEC (초, 기본 0). CDN 차단 방지 등으로만 필요 시 0.5~1 등 설정.
"""

from __future__ import annotations

import argparse
import json
import logging
import os
import re
import sys
import time
from io import BytesIO
from pathlib import Path
from urllib.parse import urljoin

import pandas as pd
import requests
from bs4 import BeautifulSoup
from openpyxl.styles import Alignment
from google import genai
from google.genai import types
from google.genai.errors import ClientError
from PIL import Image

# ---------------------------------------------------------------------------
# 설정
# ---------------------------------------------------------------------------
CSV_NAME = "products_export.csv"
OUT_DIR = Path("downloaded_images")
REPORT_NAME = "translation_report.xlsx"
REPORT_COLUMNS = ["Handle", "파일명", "원본URL", "원본 텍스트(A)", "영어 번역본(B)"]
# 신규 API 키는 `gemini-2.0-flash` 사용 불가 안내가 나올 수 있음 → 기본은 2.5 Flash.
DEFAULT_GEMINI_MODEL = "gemini-2.5-flash"
# 429 RESOURCE_EXHAUSTED — 유료 티어도 RPM/TPM 등으로 발생할 수 있음 (GEMINI_429_MAX_RETRIES)
DEFAULT_429_MAX_RETRIES = 8

SYSTEM_INSTRUCTION = (
    '이미지 속 한국어 텍스트를 모두 추출하고 영어로 번역해줘. '
    '결과는 반드시 JSON 형식 {"original": "...", "translated": "..."}으로 반환해. '
    "원본이 영어라면 번역본도 동일하게 유지해. 개행 문자는 \\n으로 표시해."
)

USER_PROMPT_TEXT = "이미지를 분석하고 시스템 지시에 따라 JSON만 출력하세요."

# count_tokens 실패 시 휴리스틱 (대략적인 입력·출력 1회분)
HEURISTIC_INPUT_TOKENS_PER_REQUEST = 3500
HEURISTIC_OUTPUT_TOKENS_PER_REQUEST = 200

# 비용 추정(USD): 환경변수로 100만 토큰당 가격 — 미설정 시 금액은 표시하지 않음
# 예: export GEMINI_PRICE_INPUT_PER_1M_USD=0.1 GEMINI_PRICE_OUTPUT_PER_1M_USD=0.4


def setup_logging() -> None:
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        handlers=[
            logging.StreamHandler(sys.stdout),
            logging.FileHandler("translation_run.log", encoding="utf-8"),
        ],
    )


def get_api_key() -> str:
    key = os.environ.get("GEMINI_API_KEY") or os.environ.get("GOOGLE_API_KEY")
    if not key:
        logging.error("GEMINI_API_KEY 또는 GOOGLE_API_KEY 환경 변수를 설정하세요.")
        sys.exit(1)
    return key


def normalize_img_url(src: str, base_url: str | None) -> str | None:
    s = (src or "").strip()
    if not s:
        return None
    if s.startswith("//"):
        return "https:" + s
    if s.startswith("http://") or s.startswith("https://"):
        return s
    if base_url:
        return urljoin(base_url.rstrip("/") + "/", s.lstrip("/"))
    return None


def parse_main_image_urls(raw: str) -> list[str]:
    if pd.isna(raw) or str(raw).strip() == "":
        return []
    parts = re.split(r",\s*", str(raw).strip())
    return [p.strip() for p in parts if p.strip()]


def parse_body_image_urls(html: str, base_url: str | None) -> list[str]:
    if pd.isna(html) or not str(html).strip():
        return []
    soup = BeautifulSoup(str(html), "html.parser")
    out: list[str] = []
    for img in soup.find_all("img"):
        u = normalize_img_url(img.get("src") or "", base_url)
        if u:
            out.append(u)
    return out


def download_image(url: str, dest: Path, session: requests.Session) -> bool:
    """원본을 받아 RGB JPEG로 저장한다(파일명 규칙과 실제 포맷을 맞춤)."""
    try:
        r = session.get(url, timeout=60)
        r.raise_for_status()
        im = Image.open(BytesIO(r.content)).convert("RGB")
        dest.parent.mkdir(parents=True, exist_ok=True)
        im.save(dest, "JPEG", quality=90)
        return True
    except requests.HTTPError as e:
        if e.response is not None and e.response.status_code == 404:
            logging.warning("404: %s", url)
        else:
            logging.warning("HTTP 오류 (%s): %s", e.response.status_code if e.response else "?", url)
    except requests.RequestException as e:
        logging.warning("다운로드 실패: %s — %s", url, e)
    except (OSError, ValueError) as e:
        logging.warning("이미지 디코드/저장 실패: %s — %s", url, e)
    return False


def parse_request_sleep_sec() -> float:
    """다운로드/Gemini 호출 사이 추가 대기(초). 기본 0 — 유료 티어에서 불필요."""
    try:
        return max(0.0, float(os.environ.get("REQUEST_SLEEP_SEC", "0")))
    except ValueError:
        return 0.0


def parse_retry_delay_seconds(exc: BaseException) -> float:
    """API 오류 본문의 'Please retry in Ns' 또는 기본 대기."""
    text = str(exc)
    m = re.search(r"retry in ([0-9.]+)\s*s", text, re.I)
    if m:
        return min(max(float(m.group(1)), 1.0), 120.0)
    return 30.0


TRANSLATION_RESPONSE_SCHEMA = types.Schema(
    type=types.Type.OBJECT,
    properties={
        "original": types.Schema(type=types.Type.STRING),
        "translated": types.Schema(type=types.Type.STRING),
    },
    required=["original", "translated"],
)


def _merge_translation_object_list(items: list) -> dict | None:
    """모델이 [{original, translated}, ...] 배열로 줄 때 하나의 문자열로 합친다."""
    origs: list[str] = []
    trans: list[str] = []
    for item in items:
        if not isinstance(item, dict):
            continue
        o = str(item.get("original", "") or "")
        t = str(item.get("translated", "") or "")
        if o or t:
            origs.append(o)
            trans.append(t)
    if not origs and not trans:
        return None
    return {"original": "\n".join(origs), "translated": "\n".join(trans)}


def extract_json_from_response(text: str) -> dict | None:
    """마크다운 펜스, 단일 객체, 객체 배열을 처리해 {original, translated} 로 만든다."""
    raw = text.strip()
    raw = re.sub(r"^\s*```(?:json)?\s*", "", raw, flags=re.I | re.M)
    raw = re.sub(r"\s*```\s*$", "", raw)
    raw = raw.strip()

    data: object | None = None
    try:
        data = json.loads(raw)
    except json.JSONDecodeError:
        pass
    if data is None:
        m = re.search(r"\[[\s\S]*\]", raw)
        if m:
            try:
                data = json.loads(m.group())
            except json.JSONDecodeError:
                data = None
    if data is None:
        m = re.search(r"\{[\s\S]*\}", raw)
        if m:
            try:
                data = json.loads(m.group())
            except json.JSONDecodeError:
                return None
        else:
            return None

    if isinstance(data, list):
        return _merge_translation_object_list(data)
    if isinstance(data, dict):
        if "original" in data or "translated" in data:
            return {
                "original": str(data.get("original", "") or ""),
                "translated": str(data.get("translated", "") or ""),
            }
    return None


def analyze_image_gemini(
    image_path: Path,
    client: genai.Client,
    model_id: str,
) -> tuple[str, str]:
    try:
        raw = image_path.read_bytes()
    except OSError as e:
        logging.warning("이미지 읽기 실패: %s — %s", image_path, e)
        return "", ""

    max_429 = int(os.environ.get("GEMINI_429_MAX_RETRIES", str(DEFAULT_429_MAX_RETRIES)))
    resp = None
    for attempt in range(max_429 + 1):
        try:
            resp = client.models.generate_content(
                model=model_id,
                contents=[
                    types.Part.from_bytes(data=raw, mime_type="image/jpeg"),
                    types.Part.from_text(text=USER_PROMPT_TEXT),
                ],
                config=types.GenerateContentConfig(
                    system_instruction=SYSTEM_INSTRUCTION,
                    temperature=0.2,
                    response_mime_type="application/json",
                    response_schema=TRANSLATION_RESPONSE_SCHEMA,
                ),
            )
            break
        except ClientError as e:
            code = getattr(e, "code", None)
            if code == 429 and attempt < max_429:
                delay = parse_retry_delay_seconds(e)
                logging.warning(
                    "Gemini 429(할당량/속도 제한), %.0f초 대기 후 재시도 (%d/%d): %s",
                    delay,
                    attempt + 1,
                    max_429 + 1,
                    image_path.name,
                )
                time.sleep(delay)
                continue
            logging.warning("Gemini API 오류 (%s): %s", image_path, e)
            return "", ""
        except Exception as e:
            logging.warning("Gemini API 오류 (%s): %s", image_path, e)
            return "", ""

    if resp is None:
        return "", ""

    try:
        if not getattr(resp, "candidates", None):
            logging.warning("Gemini 응답 없음(차단/오류 가능): %s", image_path)
            return "", ""
        text = (getattr(resp, "text", None) or "").strip()
        data = extract_json_from_response(text)
        if data:
            orig = str(data.get("original", "") or "")
            trans = str(data.get("translated", "") or "")
            return orig, trans
        logging.warning("JSON 파싱 실패: %s — 응답 앞 200자: %s", image_path, text[:200])
    except Exception as e:
        logging.warning("Gemini 응답 처리 오류 (%s): %s", image_path, e)
    return "", ""


def apply_excel_wrap(path: Path) -> None:
    """셀 개행이 보이도록 텍스트 열에 자동 줄바꿈 적용."""
    from openpyxl import load_workbook

    wb = load_workbook(path)
    ws = wb.active
    if ws is None:
        wb.close()
        return
    wrap = Alignment(wrap_text=True, vertical="top")
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=5):
        for cell in row:
            cell.alignment = wrap
    wb.save(path)
    wb.close()


def save_translation_report(rows_out: list[dict[str, str]]) -> None:
    """누적 행 전체를 엑셀에 덮어쓴다(상품 행 1개 끝날 때마다 호출 → 중단돼도 지금까지 보존)."""
    out_xlsx = Path(REPORT_NAME)
    report_df = pd.DataFrame(rows_out)
    for c in REPORT_COLUMNS:
        if c not in report_df.columns:
            report_df[c] = ""
    report_df = report_df[REPORT_COLUMNS]
    report_df.to_excel(out_xlsx, index=False, engine="openpyxl")
    apply_excel_wrap(out_xlsx)
    logging.info(
        "리포트 저장: %s (누적 %d행)",
        out_xlsx.resolve(),
        len(report_df),
    )


def count_planned_image_requests(df: pd.DataFrame, url_col: str | None) -> int:
    """CSV에 등장하는 Image Src + Body img 의 총 개수(예정 API 호출 수)."""
    total = 0
    for _idx, row in df.iterrows():
        base_url = None
        if url_col and pd.notna(row.get(url_col)):
            base_url = str(row[url_col]).strip() or None
        total += len(parse_main_image_urls(row["Image Src"]))
        total += len(parse_body_image_urls(row["Body (HTML)"], base_url))
    return total


def placeholder_jpeg_bytes() -> bytes:
    """토큰 추정용 대표 JPEG(실제 상품 컷과 해상도·디테일이 다르면 토큰도 달라짐)."""
    buf = BytesIO()
    Image.new("RGB", (1280, 960), color=(255, 255, 255)).save(buf, "JPEG", quality=85)
    return buf.getvalue()


def estimate_token_budget(
    client: genai.Client,
    model_id: str,
) -> tuple[int, int]:
    """(요청 1회당 입력 토큰 추정, 요청 1회당 출력 토큰 추정)."""
    in_per = HEURISTIC_INPUT_TOKENS_PER_REQUEST
    out_per = HEURISTIC_OUTPUT_TOKENS_PER_REQUEST
    try:
        sys_tok = client.models.count_tokens(
            model=model_id,
            contents=SYSTEM_INSTRUCTION,
        ).total_tokens
        raw = placeholder_jpeg_bytes()
        req_tok = client.models.count_tokens(
            model=model_id,
            contents=[
                types.Part.from_bytes(data=raw, mime_type="image/jpeg"),
                types.Part.from_text(text=USER_PROMPT_TEXT),
            ],
        ).total_tokens
        in_per = max(1, (sys_tok or 0) + (req_tok or 0))
    except Exception as e:
        logging.warning("count_tokens(입력) 실패, 휴리스틱 사용: %s", e)

    try:
        sample_out = (
            '{"original": "한글 예시\\n두 줄", '
            '"translated": "English\\nlines"}'
        )
        o = client.models.count_tokens(model=model_id, contents=sample_out).total_tokens
        out_per = max(1, o or HEURISTIC_OUTPUT_TOKENS_PER_REQUEST)
    except Exception as e:
        logging.warning("count_tokens(출력 샘플) 실패, 휴리스틱 사용: %s", e)

    return in_per, out_per


def estimated_cost_usd(input_tokens: int, output_tokens: int) -> float | None:
    pin = os.environ.get("GEMINI_PRICE_INPUT_PER_1M_USD")
    pout = os.environ.get("GEMINI_PRICE_OUTPUT_PER_1M_USD")
    if not pin or not pout:
        return None
    try:
        return (input_tokens * float(pin) + output_tokens * float(pout)) / 1_000_000.0
    except ValueError:
        return None


def print_estimate_and_confirm(
    n_requests: int,
    in_per: int,
    out_per: int,
    skip_confirm: bool,
) -> bool:
    """True 이면 본 처리 진행. False 이면 종료(취소)."""
    in_total = n_requests * in_per
    out_total = n_requests * out_per
    cost = estimated_cost_usd(in_total, out_total)

    lines = [
        "",
        "---------- 예상 (참고용) ----------",
        f"  처리할 이미지 수( Gemini 요청 횟수 ): {n_requests:,}",
        f"  요청 1회당 입력 토큰(대표 이미지 기준): 약 {in_per:,}",
        f"  입력 토큰 합계(추정): 약 {in_total:,}",
        f"  출력 토큰 합계(추정): 약 {out_total:,}",
    ]
    if cost is not None:
        lines.append(f"  참고 비용(USD, 환경변수 단가 기준): 약 ${cost:.4f}")
    else:
        lines.append(
            "  참고 비용: GEMINI_PRICE_INPUT_PER_1M_USD / GEMINI_PRICE_OUTPUT_PER_1M_USD"
            " 를 설정하면 USD로 표시됩니다."
        )
    lines.append("  ※ 실제 이미지 해상도·내용에 따라 토큰은 달라질 수 있습니다.")
    lines.append("--------------------------------")
    print("\n".join(lines), flush=True)

    if n_requests == 0:
        print("이미지가 없습니다. 빈 리포트만 생성합니다.", flush=True)
        return True

    if skip_confirm:
        logging.info("--yes 로 확인 단계를 건너뜁니다.")
        return True

    if not sys.stdin.isatty():
        logging.error(
            "표준 입력이 터미널이 아닙니다. 진행하려면 --yes 를 사용하세요."
        )
        return False

    try:
        ans = input("계속하려면 Y 를 입력하세요 (그 외는 취소): ").strip().lower()
    except EOFError:
        return False
    if ans in ("y", "yes"):
        return True
    print("취소되었습니다.", flush=True)
    return False


def parse_args() -> argparse.Namespace:
    p = argparse.ArgumentParser(description="Shopify CSV 이미지 OCR·번역")
    p.add_argument(
        "--csv",
        type=Path,
        default=Path(CSV_NAME),
        help=f"입력 CSV 경로 (기본: {CSV_NAME})",
    )
    p.add_argument(
        "--model",
        type=str,
        default=None,
        help="Gemini 모델 ID (기본: 환경변수 GEMINI_MODEL 또는 gemini-2.5-flash)",
    )
    p.add_argument(
        "--yes",
        "-y",
        action="store_true",
        help="토큰·비용 예상 후 확인 질문을 건너뜀 (비대화형 실행 시 필요)",
    )
    return p.parse_args()


def main() -> None:
    try:
        from dotenv import load_dotenv

        load_dotenv()
    except ImportError:
        pass
    setup_logging()
    args = parse_args()
    csv_path = args.csv
    if not csv_path.is_file():
        logging.error(
            "CSV가 없습니다: %s\n"
            "  Shopify에서 내보낸 파일을 두거나 예시를 복사하세요:\n"
            "  cp products_export.csv.example products_export.csv",
            csv_path.resolve(),
        )
        sys.exit(1)

    model_id = args.model or os.environ.get("GEMINI_MODEL") or DEFAULT_GEMINI_MODEL
    logging.info("Gemini 모델: %s", model_id)

    request_sleep_sec = parse_request_sleep_sec()
    if request_sleep_sec > 0:
        logging.info("요청 간 추가 대기: %.2f초 (REQUEST_SLEEP_SEC)", request_sleep_sec)

    def pause_between_requests() -> None:
        if request_sleep_sec > 0:
            time.sleep(request_sleep_sec)

    df = pd.read_csv(csv_path, encoding="utf-8-sig", dtype=str)
    required = {"Handle", "Image Src", "Body (HTML)"}
    missing = required - set(df.columns)
    if missing:
        logging.error("CSV에 필요한 컬럼이 없습니다: %s", missing)
        sys.exit(1)

    url_col = "URL" if "URL" in df.columns else None

    client = genai.Client(api_key=get_api_key())
    n_planned = count_planned_image_requests(df, url_col)
    in_tok_per, out_tok_per = estimate_token_budget(client, model_id)
    if not print_estimate_and_confirm(n_planned, in_tok_per, out_tok_per, args.yes):
        sys.exit(1)

    OUT_DIR.mkdir(parents=True, exist_ok=True)

    rows_out: list[dict[str, str]] = []
    session = requests.Session()
    session.headers.update(
        {
            "User-Agent": "Mozilla/5.0 (compatible; ShopifyImageTranslate/1.0)",
        }
    )

    for idx, row in df.iterrows():
        handle = str(row["Handle"]).strip() if pd.notna(row["Handle"]) else f"row_{idx}"
        base_url = None
        if url_col and pd.notna(row.get(url_col)):
            base_url = str(row[url_col]).strip() or None

        main_urls = parse_main_image_urls(row["Image Src"])
        body_urls = parse_body_image_urls(row["Body (HTML)"], base_url)

        main_idx = 0
        for url in main_urls:
            main_idx += 1
            fname = f"{handle}_{main_idx}.jpg"
            dest = OUT_DIR / fname
            pause_between_requests()
            if not download_image(url, dest, session):
                rows_out.append(
                    {
                        "Handle": handle,
                        "파일명": fname,
                        "원본URL": url,
                        "원본 텍스트(A)": "",
                        "영어 번역본(B)": "(다운로드 실패)",
                    }
                )
                continue

            pause_between_requests()
            orig, trans = analyze_image_gemini(dest, client, model_id)
            rows_out.append(
                {
                    "Handle": handle,
                    "파일명": fname,
                    "원본URL": url,
                    "원본 텍스트(A)": orig.replace("\r\n", "\n").replace("\r", "\n"),
                    "영어 번역본(B)": trans.replace("\r\n", "\n").replace("\r", "\n"),
                }
            )

        body_idx = 0
        for url in body_urls:
            body_idx += 1
            fname = f"{handle}_body_{body_idx}.jpg"
            dest = OUT_DIR / fname
            pause_between_requests()
            if not download_image(url, dest, session):
                rows_out.append(
                    {
                        "Handle": handle,
                        "파일명": fname,
                        "원본URL": url,
                        "원본 텍스트(A)": "",
                        "영어 번역본(B)": "(다운로드 실패)",
                    }
                )
                continue

            pause_between_requests()
            orig, trans = analyze_image_gemini(dest, client, model_id)
            rows_out.append(
                {
                    "Handle": handle,
                    "파일명": fname,
                    "원본URL": url,
                    "원본 텍스트(A)": orig.replace("\r\n", "\n").replace("\r", "\n"),
                    "영어 번역본(B)": trans.replace("\r\n", "\n").replace("\r", "\n"),
                }
            )

        save_translation_report(rows_out)

    logging.info(
        "전체 완료: %s (총 %d행)",
        Path(REPORT_NAME).resolve(),
        len(rows_out),
    )


if __name__ == "__main__":
    main()
