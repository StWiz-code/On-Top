# =============================================================================
# [1] 맥락과 목표 (Context & Goal)
# 고용센터 상담사가 한 화면에서 채용 트렌드(워드클라우드·연도별 막대)를 보고,
# 다른 탭에서 공고 PDF/URL/텍스트 입력 뼈대를 이어갈 수 있도록 Streamlit UI를 구성한다.
# =============================================================================
# [2] 기술 스택 및 제약 (Tech Stack & Constraints)
# Streamlit, Pandas, Matplotlib, Plotly(go.Bar), WordCloud, kiwipiepy(Kiwi).
# 데이터 입력 탭: pdfplumber(PDF), pandas(Excel), requests+BeautifulSoup(URL), OpenAI(JSON 파싱).
# =============================================================================
#
# ----- API 키 설정 가이드 (보안 · 절대 코드에 키를 넣지 마세요) -----
# [로컬] app.py와 같은 폴더에 `.env` 파일을 두고 한 줄 추가 (변수 이름 정확히 일치):
#   OPENAI_API_KEY=sk-...your-key...
# 따옴표 없이 쓰는 것을 권장합니다. Streamlit은 실행 위치와 무관하게 app.py 옆 .env를 읽습니다.
# `python-dotenv` + os.getenv("OPENAI_API_KEY")만 사용합니다.
# [선택] 모델 변경: .env 에 OPENAI_MODEL=gpt-4o 또는 gpt-4o-mini (기본: gpt-4o-mini)
#
# ----- Google Sheets (gspread) -----
# 서비스 계정 키는 app.py와 같은 폴더의 secrets.json 에 두며,
# 반드시 .gitignore 에 secrets.json 을 등록해 원격 저장소에 올리지 마세요.
# 스프레드시트 "JD_Data_Warehouse" 는 해당 서비스 계정 이메일에 편집 권한으로 공유해야 합니다.
# =============================================================================

from __future__ import annotations

import io
import json
import os
import re
from datetime import datetime
from collections import Counter
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

from dotenv import load_dotenv

import pdfplumber
import requests
from bs4 import BeautifulSoup

import matplotlib.pyplot as plt
import pandas as pd
import plotly.graph_objects as go
import streamlit as st
from wordcloud import WordCloud

try:
    from openai import OpenAI
except ImportError:
    OpenAI = None  # type: ignore[misc, assignment]

try:
    from kiwipiepy import Kiwi
except ImportError:
    Kiwi = None  # type: ignore[misc, assignment]

try:
    import gspread
    from oauth2client.service_account import ServiceAccountCredentials
except ImportError:
    gspread = None  # type: ignore[misc, assignment]
    ServiceAccountCredentials = None  # type: ignore[misc, assignment]

# -----------------------------------------------------------------------------
# Kiwi 명사 태그: 일반명사(NNG), 고유명사(NNP) — 채용 키워드에 흔한 명사군
# -----------------------------------------------------------------------------
KIWI_NOUN_TAGS: frozenset[str] = frozenset({"NNG", "NNP"})

# -----------------------------------------------------------------------------
# 불용어·폰트 후보 (Edge: 한글 폰트 미설치 시 순차 시도 후 기본 폰트)
# -----------------------------------------------------------------------------
DEFAULT_STOPWORDS: frozenset[str] = frozenset(
    {
        "것",
        "수",
        "등",
        "및",
        "더",
        "또",
        "위",
        "때",
        "년",
        "월",
        "일",
        "명",
        "원",
        "이",
        "그",
        "저",
        "를",
        "을",
        "은",
        "는",
        "에",
        "의",
        "가",
        "도",
        "로",
        "으로",
        "에서",
        "부터",
        "까지",
        "회사",
        "업체",
        "채용",
        "공고",
        "모집",
        "경력",
        "신입",
        "우대",
        "자격",
    }
)

FONT_CANDIDATES: List[str] = [
    os.path.join(os.environ.get("WINDIR", "C:\\Windows"), "Fonts", "malgun.ttf"),
    os.path.join(os.environ.get("WINDIR", "C:\\Windows"), "Fonts", "malgunbd.ttf"),
    "/usr/share/fonts/truetype/nanum/NanumGothic.ttf",
    "/System/Library/Fonts/AppleGothic.ttf",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
]

TREND_COLOR_CYCLE: List[str] = [
    "#E8622A",
    "#C0392B",
    "#C2185B",
    "#7B1FA2",
    "#4A148C",
]

# --- 스마트 데이터 추출 (탭 2) 메시지 / 상수 ---
URL_CRAWL_BLOCKED_MSG = (
    "보안으로 인해 크롤링이 차단되었습니다. 텍스트를 직접 복사해서 [직접 입력]에 넣어주세요."
)
PDF_SCAN_WARNING_MSG = (
    "텍스트를 읽을 수 없는 PDF(스캔본)입니다. 내용을 복사해 직접 입력해 주세요."
)
MIN_PDF_TEXT_CHARS = 50

# OpenAI JD 파싱: 긴 공채 문서 비용·지연·타임아웃 완화를 위해 본문 상한
OPENAI_JD_INPUT_CHAR_LIMIT = 10_000
OPENAI_JD_MAX_COMPLETION_TOKENS = 2000

DEFAULT_OPENAI_JD_MODEL = "gpt-4o-mini"
JD_INDUSTRY_OPTIONS: Tuple[str, ...] = ("IT", "제조", "금융", "공공", "기타")

GSHEET_TITLE = "JD_Data_Warehouse"
GSHEET_SECRETS_FILENAME = "secrets.json"
GSHEET_SCOPES: Tuple[str, ...] = (
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
)

DEFAULT_REQUEST_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "ko-KR,ko;q=0.9,en-US;q=0.8,en;q=0.7",
}

# app.py가 있는 폴더 = 프로젝트 루트 (streamlit 실행 cwd와 무관하게 .env 탐색)
_APP_ROOT = Path(__file__).resolve().parent


def _get_openai_api_key() -> Optional[str]:
    """
    OpenAI API 키를 유연하게 로드한다.
    - 배포(Streamlit Cloud): st.secrets["OPENAI_API_KEY"] 우선
    - 로컬: app.py 옆 `.env` 및 현재 작업 폴더 `.env`를 load_dotenv()로 로드 후 os.getenv
    """
    try:
        sec = st.secrets
        v = sec.get("OPENAI_API_KEY")  # type: ignore[call-arg]
        if v and str(v).strip():
            return str(v).strip().strip('"').strip("'")
    except Exception:
        pass

    load_dotenv(_APP_ROOT / ".env")
    load_dotenv()
    val = os.getenv("OPENAI_API_KEY")
    if not val:
        return None
    val = str(val).strip().strip('"').strip("'")
    return val or None


def connect_to_gsheet() -> Any:
    """
    secrets.json(서비스 계정)으로 인증 후 스프레드시트 JD_Data_Warehouse 의
    첫 번째 워크시트를 반환한다.

    보안: secrets.json 은 .gitignore 에 등록해 버전 관리에 포함하지 말 것.
    스프레드시트는 서비스 계정 client_email 에 편집 권한으로 공유되어 있어야 한다.
    """
    if gspread is None or ServiceAccountCredentials is None:
        raise ImportError("gspread 또는 oauth2client 패키지가 설치되어 있지 않습니다.")
    cred_path = _APP_ROOT / GSHEET_SECRETS_FILENAME
    try:
        # [로컬] secrets.json 파일이 있으면 파일 기반 인증
        if cred_path.is_file():
            creds = ServiceAccountCredentials.from_json_keyfile_name(
                str(cred_path),
                list(GSHEET_SCOPES),
            )
            client = gspread.authorize(creds)
            spreadsheet = client.open(GSHEET_TITLE)
            return spreadsheet.sheet1

        # [배포(Streamlit Cloud)] secrets.json이 없으면 st.secrets의 딕셔너리 기반 인증
        # secrets.toml 예시:
        # [gcp_service_account]
        # type = "service_account"
        # project_id = "..."
        # private_key_id = "..."
        # private_key = "-----BEGIN PRIVATE KEY-----\n...\n-----END PRIVATE KEY-----\n"
        # client_email = "..."
        # ...
        sa_info = None
        try:
            sa_info = st.secrets["gcp_service_account"]
        except Exception:
            sa_info = None
        if not isinstance(sa_info, dict) or not sa_info:
            raise FileNotFoundError(
                f"{GSHEET_SECRETS_FILENAME} 파일이 없고, st.secrets['gcp_service_account']도 설정되지 않았습니다."
            )

        client = gspread.service_account_from_dict(sa_info)
        spreadsheet = client.open(GSHEET_TITLE)
        return spreadsheet.sheet1
    except Exception as e:
        raise RuntimeError(f"구글 시트 인증 실패: {e!s}") from e


def fetch_data_from_gsheet() -> Tuple[pd.DataFrame, Optional[str]]:
    """
    JD_Data_Warehouse 첫 워크시트 전체를 get_all_records()로 읽어 DataFrame으로 반환.
    반환: (df, None) 성공 / (빈 DataFrame, 오류 메시지) 실패
    """
    try:
        sheet = connect_to_gsheet()
        records = sheet.get_all_records()
        df = pd.DataFrame(records)
        if not df.empty:
            df.columns = [str(c).strip() for c in df.columns]
        return df, None
    except Exception as e:
        return pd.DataFrame(), str(e)


def _dashboard_wordcloud_corpus(df: pd.DataFrame) -> str:
    """시트의 주요역량·우대사항 열 텍스트를 워드클라우드용으로 합친다."""
    parts: List[str] = []
    for col in ("주요역량", "우대사항"):
        if col not in df.columns:
            continue
        for raw in df[col].astype(str):
            s = raw.strip()
            if s and s.lower() != "nan":
                parts.append(s)
    return "\n".join(parts)


def _build_year_job_trend_df(df: pd.DataFrame) -> Optional[pd.DataFrame]:
    """
    연도 × 직무(쉼표 분해) 건수를 피벗한 wide DataFrame.
    generate_trend_chart(x_col='연도', y_cols=직무명들)에 넣을 수 있는 형태.
    """
    if df.empty or "연도" not in df.columns or "직무" not in df.columns:
        return None
    rows: List[Dict[str, Any]] = []
    for _, r in df.iterrows():
        y_raw = r.get("연도")
        if pd.isna(y_raw) or str(y_raw).strip() == "":
            continue
        try:
            y_int = int(float(str(y_raw).strip()))
        except (ValueError, TypeError):
            continue
        for job in _parse_jobs_textarea(str(r.get("직무", ""))):
            rows.append({"연도": y_int, "_job": job})
    if not rows:
        return None
    long_df = pd.DataFrame(rows)
    agg = long_df.value_counts(["연도", "_job"], sort=False).reset_index(name="_n")
    wide = agg.pivot(index="연도", columns="_job", values="_n").fillna(0)
    wide = wide.reset_index()
    wide.columns.name = None
    job_cols = [c for c in wide.columns if c != "연도"]
    if not job_cols:
        return None
    if len(job_cols) > 12:
        totals = wide[job_cols].sum().sort_values(ascending=False)
        top = list(totals.head(12).index)
        wide = wide[["연도"] + top]
    return wide


def _empty_jd_draft() -> Dict[str, Any]:
    return {
        "year": 2026,
        "company": "",
        "industry": "기타",
        "jobs": [],
        "core_skills": [],
        "preferred_skills": [],
    }


def _skills_to_display(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, list):
        return ", ".join(str(x).strip() for x in val if str(x).strip())
    return str(val).strip()


def _strip_json_fences(raw: str) -> str:
    s = raw.strip()
    if s.startswith("```"):
        s = re.sub(r"^```(?:json)?\s*", "", s, flags=re.IGNORECASE | re.MULTILINE)
        s = re.sub(r"\s*```\s*$", "", s, flags=re.MULTILINE)
    return s.strip()


def _coerce_industry(val: Any) -> str:
    s = str(val or "").strip()
    if s in JD_INDUSTRY_OPTIONS:
        return s
    for opt in JD_INDUSTRY_OPTIONS:
        if opt.lower() == s.lower():
            return opt
    return "기타"


def _coerce_str_list(val: Any) -> List[str]:
    if val is None:
        return []
    if isinstance(val, list):
        return [str(x).strip() for x in val if str(x).strip()]
    s = str(val).strip()
    if not s:
        return []
    return [x.strip() for x in re.split(r"[,，;\n]", s) if x.strip()]


def _normalize_jobs_from_ai(data: Dict[str, Any]) -> List[str]:
    """공채 등 복수 직무: `jobs` 배열 우선, 구형 단일 `job`은 한 요소로 승격."""
    raw_jobs = data.get("jobs")
    if raw_jobs is not None:
        out = _coerce_str_list(raw_jobs)
        if out:
            return out
    legacy = data.get("job")
    if legacy is None:
        return []
    if isinstance(legacy, list):
        return _coerce_str_list(legacy)
    return _coerce_str_list(legacy)


def _jobs_to_comma_display(draft: Dict[str, Any]) -> str:
    """검증 폼 텍스트영역 기본값: AI jobs 리스트를 ', '로 한눈에 표시."""
    jobs = draft.get("jobs")
    if isinstance(jobs, list) and jobs:
        return ", ".join(str(x).strip() for x in jobs if str(x).strip())
    legacy = draft.get("job")
    if legacy and str(legacy).strip():
        return str(legacy).strip()
    return ""


def _parse_jobs_textarea(text: str) -> List[str]:
    """줄 단위·쉼표 구분 모두 허용, 빈 줄 제거, 순서 유지."""
    seen: set[str] = set()
    ordered: List[str] = []
    for part in re.split(r"[\n,，;]", text or ""):
        s = part.strip()
        if not s or s in seen:
            continue
        seen.add(s)
        ordered.append(s)
    return ordered


def _normalize_parsed_jd(data: Dict[str, Any]) -> Dict[str, Any]:
    y = data.get("year", 2026)
    try:
        year_int = int(y)
    except (TypeError, ValueError):
        year_int = 2026
    core = _coerce_str_list(data.get("core_skills"))
    return {
        "year": year_int,
        "company": str(data.get("company") or "").strip(),
        "industry": _coerce_industry(data.get("industry")),
        "jobs": _normalize_jobs_from_ai(data),
        "core_skills": core[:5],
        "preferred_skills": _coerce_str_list(data.get("preferred_skills")),
    }


def _openai_jd_messages(system_prompt: str, user_blob: str) -> List[Dict[str, str]]:
    return [
        {"role": "system", "content": system_prompt},
        {
            "role": "user",
            "content": (
                "아래 채용 공고 텍스트를 분석하여, 시스템에서 요구한 키만 담은 JSON 객체를 출력해.\n\n"
                f"{user_blob}"
            ),
        },
    ]


def parse_jd_with_openai(text: str) -> Tuple[Optional[Dict[str, Any]], Optional[str], Optional[str]]:
    """
    OpenAI Chat Completions(gpt-4o / gpt-4o-mini)로 JD 텍스트를 JSON 스키마로 변환한다.
    API 키: load_dotenv() 후 os.getenv("OPENAI_API_KEY")만 사용.
    반환: (dict, None, None) 성공 / (None, 오류코드, 사용자용_상세문구)
    """
    if not (text or "").strip():
        return None, "empty_text", None

    api_key = _get_openai_api_key()
    if not api_key:
        return None, "no_api_key", None

    if OpenAI is None:
        return None, "missing_openai_package", None

    system_prompt = (
        "너는 최고의 채용공고 분석가야. 주어진 텍스트에서 다음 항목을 추출해서 순수 JSON으로만 반환해. "
        "필수 키: year(연도, 없으면 2026), company(기업명), industry(산업군), "
        "jobs(직무명들을 배열(List)로 묶어서 반환, 예: [\"영업\", \"기획\", \"개발\"]), "
        "core_skills(모든 직무를 통틀어 가장 많이 언급된 필수 핵심 역량 5개만 추출한 리스트), "
        "preferred_skills(우대사항 리스트). "
        "마크다운(```json) 없이 순수 JSON 객체 하나만 출력해."
    )

    user_blob = (text or "").strip()
    if len(user_blob) > OPENAI_JD_INPUT_CHAR_LIMIT:
        user_blob = user_blob[:OPENAI_JD_INPUT_CHAR_LIMIT] + "\n\n[…이하 생략…]"

    model_name = (os.getenv("OPENAI_MODEL") or DEFAULT_OPENAI_JD_MODEL).strip()
    messages = _openai_jd_messages(system_prompt, user_blob)

    def _parse_response_content(raw_out: str) -> Optional[Dict[str, Any]]:
        raw_out = (raw_out or "").strip()
        if not raw_out:
            return None
        cleaned = _strip_json_fences(raw_out)
        parsed = json.loads(cleaned)
        if not isinstance(parsed, dict):
            return None
        return _normalize_parsed_jd(parsed)

    last_err: Optional[str] = None
    try:
        client = OpenAI(api_key=str(api_key).strip())
        completion = None
        try:
            completion = client.chat.completions.create(
                model=model_name,
                messages=messages,
                response_format={"type": "json_object"},
                temperature=0.2,
                max_tokens=OPENAI_JD_MAX_COMPLETION_TOKENS,
            )
        except Exception as e1:
            last_err = str(e1)
            es = last_err.lower()
            # 일부 모델/엔드포인트는 json_object 미지원 → 동일 프롬프트로 재시도
            if any(
                x in es
                for x in (
                    "response_format",
                    "json_object",
                    "invalid_request_error",
                    "unsupported",
                )
            ):
                try:
                    completion = client.chat.completions.create(
                        model=model_name,
                        messages=messages,
                        temperature=0.2,
                        max_tokens=OPENAI_JD_MAX_COMPLETION_TOKENS,
                    )
                except Exception as e2:
                    return None, "api_error", str(e2)
            else:
                return None, "api_error", last_err

        if completion is None:
            return None, "api_error", last_err or "응답 없음"

        raw_out = (completion.choices[0].message.content or "").strip()
        try:
            data = _parse_response_content(raw_out)
        except json.JSONDecodeError:
            try:
                print(
                    "[On-Top] JSON 파싱 실패 — OpenAI message.content 원문:\n",
                    completion.choices[0].message.content,
                    flush=True,
                )
            except Exception:
                print("[On-Top] JSON 파싱 실패 (content 출력 불가)", flush=True)
            return None, "json_error", "JSON 파싱 실패 (모델 출력 형식)"
        if data is None:
            print(
                "[On-Top] JSON 구조 오류 또는 빈 응답 — message.content:\n",
                completion.choices[0].message.content,
                flush=True,
            )
            return None, "json_error", "빈 응답이거나 JSON이 아닙니다."
        return data, None, None
    except Exception as e:
        return None, "api_error", str(e)


def extract_text_from_pdf(uploaded_file: Optional[object]) -> Tuple[str, Optional[str]]:
    """
    [탭2·1단계] pdfplumber로 업로드 PDF에서 텍스트를 추출한다.
    반환: (본문 텍스트, 오류 시 사용자/개발용 메시지 — 성공 시 None)
    """
    if uploaded_file is None:
        return "", "파일이 선택되지 않았습니다."
    try:
        raw = uploaded_file.getvalue()  # Streamlit UploadedFile
    except Exception as e:
        return "", f"파일을 읽는 중 오류가 발생했습니다: {e!s}"

    try:
        parts: List[str] = []
        with pdfplumber.open(io.BytesIO(raw)) as pdf:
            for page in pdf.pages:
                chunk = page.extract_text()
                if chunk:
                    parts.append(chunk)
        text = "\n".join(parts).strip()
        return text, None
    except Exception as e:
        return "", f"PDF를 처리하는 중 오류가 발생했습니다: {e!s}"


def _format_excel_dataframe(sheet_name: str, df: pd.DataFrame) -> str:
    """시트 단위로 행마다 '컬럼명: 값' 형태의 읽기 쉬운 텍스트 블록을 만든다."""
    if df.empty:
        return f"[시트: {sheet_name}]\n(데이터가 없습니다.)"
    lines: List[str] = [f"[시트: {sheet_name}]"]
    df = df.fillna("")
    for row_num, (_, row) in enumerate(df.iterrows(), start=1):
        pairs: List[str] = []
        for col in df.columns:
            val = row[col]
            if val is None or (isinstance(val, float) and pd.isna(val)):
                continue
            s = str(val).strip()
            if not s:
                continue
            pairs.append(f"{col}: {s}")
        body = "\n".join(pairs) if pairs else "(빈 행)"
        lines.append(f"--- 행 {row_num} ---\n{body}")
    return "\n".join(lines)


def extract_text_from_excel(uploaded_file: Optional[object]) -> Tuple[str, Optional[str]]:
    """
    [탭2·1단계] pandas로 xlsx/xls를 읽고, 행 단위 '컬럼명: 값' 텍스트로 직렬화한다.
    반환: (본문 텍스트, 오류 시 'excel_read_error' 등 — 성공 시 None)
    """
    if uploaded_file is None:
        return "", "파일이 선택되지 않았습니다."
    try:
        raw = uploaded_file.getvalue()
    except Exception as e:
        return "", f"파일을 읽는 중 오류가 발생했습니다: {e!s}"

    try:
        sheets = pd.read_excel(io.BytesIO(raw), sheet_name=None)
    except Exception:
        return "", "excel_read_error"

    blocks: List[str] = []
    if isinstance(sheets, dict):
        for name, df in sheets.items():
            blocks.append(_format_excel_dataframe(str(name), df))
    else:
        blocks.append(_format_excel_dataframe("Sheet1", sheets))

    text = "\n\n".join(blocks).strip()
    return text, None


def extract_text_from_url(url: str) -> Tuple[str, Optional[str]]:
    """
    [탭2·1단계] requests로 HTML을 받고 BeautifulSoup으로 본문 텍스트만 정리한다.
    반환: (본문 텍스트, 오류 코드 또는 메시지 — 성공 시 None)
    오류 코드 'crawl_blocked': 403·연결 실패 등 → 동일한 사용자 안내(st.error)에 사용.
    """
    cleaned = (url or "").strip()
    if not cleaned:
        return "", "empty_url"

    try:
        resp = requests.get(
            cleaned,
            timeout=20,
            headers=DEFAULT_REQUEST_HEADERS,
            allow_redirects=True,
        )
    except requests.RequestException:
        return "", "crawl_blocked"

    if resp.status_code == 403:
        return "", "crawl_blocked"

    if resp.status_code >= 400:
        return "", f"http_error_{resp.status_code}"

    try:
        soup = BeautifulSoup(resp.content, "html.parser")
        for tag in soup(["script", "style", "noscript", "template"]):
            tag.decompose()
        raw_text = soup.get_text(separator="\n", strip=True)
        lines = [ln.strip() for ln in raw_text.splitlines() if ln.strip()]
        text = "\n".join(lines)
        text = re.sub(r"\n{3,}", "\n\n", text).strip()
        return text, None
    except Exception as e:
        return "", f"html_parse_error:{e!s}"


@st.cache_resource
def _get_kiwi() -> "Kiwi":
    """Streamlit 재실행 시 모델 로드를 반복하지 않도록 Kiwi 인스턴스를 캐시한다."""
    return Kiwi()


def _resolve_korean_font_path() -> Optional[str]:
    for path in FONT_CANDIDATES:
        if path and os.path.isfile(path):
            return path
    return None


def _build_rank_map(freq: Dict[str, int]) -> Dict[str, int]:
    """빈도 내림차순·동률 시 단어 사전순으로 순위(1부터)를 부여한다."""
    sorted_items = sorted(freq.items(), key=lambda x: (-x[1], x[0]))
    return {word: idx + 1 for idx, (word, _) in enumerate(sorted_items)}


def _make_wordcloud_color_func(rank_map: Dict[str, int]) -> Callable[..., str]:
    """
    순위별 색상: 1~2위 주황, 3~10위 검정, 그 외 회색 계열.
    WordCloud color_func 시그니처에 맞춘다.
    """

    def color_func(
        word: str,
        font_size: int,
        position: Tuple[float, float],
        orientation: float,
        random_state=None,
        **kwargs,
    ) -> str:
        rank = rank_map.get(word, 999)
        if rank <= 2:
            return "#E8622A"
        if rank <= 10:
            return "#1A1A1A"
        # 나머지: 순위가 낮을수록 진한 회색에 가깝게
        step = min(rank - 10, 40)
        g = max(120, 210 - step * 2)
        return f"rgb({g},{g},{g})"

    return color_func


def extract_noun_frequencies(text: str, stopwords: Optional[set[str]] = None) -> Dict[str, int]:
    """
    [3단계 로직 1] Kiwi로 NNG·NNP 명사만 추출 후 불용어 제거·빈도 집계.
    kiwipiepy 미설치·토큰화 실패 시 빈 dict 반환 (호출부에서 경고 처리).
    """
    sw = DEFAULT_STOPWORDS | (stopwords or set())
    if not text or not str(text).strip():
        return {}
    if Kiwi is None:
        return {}
    try:
        kiwi = _get_kiwi()
        tokens = kiwi.tokenize(str(text))
        nouns = [
            t.form
            for t in tokens
            if t.tag in KIWI_NOUN_TAGS and len(t.form) >= 2 and t.form not in sw
        ]
    except Exception:
        return {}

    if not nouns:
        return {}
    return dict(Counter(nouns))


def generate_wordcloud(
    text: str,
    stopwords: Optional[set[str]] = None,
) -> Tuple[Optional[plt.Figure], Optional[str]]:
    """
    [2단계] 커스텀 워드클라우드: 1600x900, 흰 배경, 폰트 크기·가로비율·순위별 색상.
    명사는 kiwipiepy(Kiwi)의 NNG·NNP만 사용한다.
    반환: (matplotlib Figure 또는 None, 에러/안내 메시지 또는 None)
    """
    if Kiwi is None:
        return (
            None,
            "kiwipiepy(Kiwi)를 불러올 수 없습니다. `pip install kiwipiepy` 설치를 확인해 주세요.",
        )
    freq = extract_noun_frequencies(text, stopwords)
    if not freq:
        return None, "short"  # 호출부에서 '분석할 데이터가 부족합니다' 경고

    rank_map = _build_rank_map(freq)
    color_func = _make_wordcloud_color_func(rank_map)
    font_path = _resolve_korean_font_path()

    try:
        wc_kwargs = dict(
            width=1600,
            height=900,
            background_color="white",
            max_font_size=300,
            min_font_size=10,
            prefer_horizontal=0.7,
            color_func=color_func,
        )
        if font_path:
            wc_kwargs["font_path"] = font_path
        wc = WordCloud(**wc_kwargs).generate_from_frequencies(freq)
    except Exception:
        try:
            wc = WordCloud(
                width=1600,
                height=900,
                background_color="white",
                max_font_size=300,
                min_font_size=10,
                prefer_horizontal=0.7,
                color_func=color_func,
            ).generate_from_frequencies(freq)
        except Exception as e2:
            return None, f"워드클라우드 생성 중 오류: {e2!s}"

    fig, ax = plt.subplots(figsize=(16, 9), dpi=100)
    ax.imshow(wc, interpolation="bilinear")
    ax.axis("off")
    plt.tight_layout(pad=0)
    return fig, None


def generate_trend_chart(
    df: pd.DataFrame,
    x_col: str = "연도",
    y_cols: Optional[List[str]] = None,
) -> go.Figure:
    """
    [3단계] Plotly go.Bar: 연도별 직무/역량 등 시리즈별 막대, 색상 5색 순환,
    배경 #F0F2F5, hover 상세 표시.
    df: 연도 열 + 값 열들(직무 수요, 역량 키워드 등).
    """
    if y_cols is None:
        y_cols = [c for c in df.columns if c != x_col]

    fig = go.Figure()
    for i, col in enumerate(y_cols):
        color = TREND_COLOR_CYCLE[i % len(TREND_COLOR_CYCLE)]
        fig.add_trace(
            go.Bar(
                name=col,
                x=df[x_col].astype(str),
                y=df[col],
                marker_color=color,
                marker_line=dict(width=1, color="rgba(0,0,0,0.15)"),
                hovertemplate=(
                    "<b>%{fullData.name}</b><br>"
                    + "연도: %{x}<br>"
                    + "건수: %{y:,}<extra></extra>"
                ),
            )
        )

    fig.update_layout(
        title=dict(text="연도별 직무 등록 빈도 (JD_Data_Warehouse)", x=0.02, xanchor="left"),
        barmode="group",
        paper_bgcolor="#F0F2F5",
        plot_bgcolor="#F0F2F5",
        font=dict(color="#1A1A1A", size=13),
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        margin=dict(l=48, r=24, t=72, b=48),
        xaxis=dict(title="연도", gridcolor="rgba(0,0,0,0.06)"),
        yaxis=dict(title="건수", gridcolor="rgba(0,0,0,0.06)"),
        hovermode="x unified",
    )
    return fig


def main() -> None:
    # [1단계] UI 레이아웃
    st.set_page_config(
        page_title="On-Top",
        layout="wide",
        initial_sidebar_state="expanded",
    )
    st.title("On-Top: 채용 트렌드 분석 솔루션")
    st.caption(
        "고용센터 상담사를 위한 채용 공고 기반 트렌드·역량 인사이트 "
        "(구글 시트 JD_Data_Warehouse 연동)"
    )

    tab_dash, tab_input = st.tabs(["트렌드 대시보드", "데이터 입력(PDF/URL)"])

    with tab_dash:
        gs_df, gs_err = fetch_data_from_gsheet()

        if gs_err:
            st.warning(f"구글 시트 데이터를 불러오지 못했습니다: {gs_err}")
        elif gs_df.empty:
            st.info(
                "아직 수집된 채용공고 데이터가 없습니다. 2번 탭에서 데이터를 먼저 추가해 주세요."
            )
        else:
            st.subheader("키워드 분포 (워드클라우드)")
            st.markdown(
                "**JD_Data_Warehouse**의 **주요역량**·**우대사항** 텍스트를 합쳐 키워드 분포를 보여 줍니다."
            )
            wc_corpus = _dashboard_wordcloud_corpus(gs_df)
            fig_wc, wc_err = generate_wordcloud(wc_corpus)
            if wc_err == "short" or fig_wc is None:
                if wc_err and wc_err != "short":
                    st.warning(wc_err)
                else:
                    st.warning("분석할 역량·우대 텍스트가 부족합니다.")
            else:
                st.pyplot(fig_wc, use_container_width=True)
                plt.close(fig_wc)

            st.divider()
            st.subheader("연도별 트렌드")
            trend_df = _build_year_job_trend_df(gs_df)
            job_cols = (
                [c for c in trend_df.columns if c != "연도"]
                if trend_df is not None
                else []
            )
            if trend_df is None or not job_cols:
                st.caption("연도·직무 열로 집계할 데이터가 부족합니다. 시트에 행을 더 쌓으면 그래프가 나타납니다.")
            else:
                fig_bar = generate_trend_chart(
                    trend_df,
                    x_col="연도",
                    y_cols=job_cols,
                )
                st.plotly_chart(fig_bar, use_container_width=True)

    with tab_input:
        st.subheader("채용 공고 입력")
        st.markdown(
            "PDF·Excel(복수 가능), URL, 또는 **직접 입력**으로 공고 본문을 가져옵니다. "
            "추출된 **원본 텍스트**를 확인한 뒤 다음 단계에서 AI 역량 분석을 연결합니다."
        )

        if "on_top_extracted_text" not in st.session_state:
            st.session_state.on_top_extracted_text = None
        if "on_top_extract_meta" not in st.session_state:
            st.session_state.on_top_extract_meta = None
        if "on_top_jd_draft" not in st.session_state:
            st.session_state.on_top_jd_draft = None
        if "on_top_trigger_ai" not in st.session_state:
            st.session_state.on_top_trigger_ai = False
        if "on_top_ai_parse_failed" not in st.session_state:
            st.session_state.on_top_ai_parse_failed = False
        if "on_top_last_ai_detail" not in st.session_state:
            st.session_state.on_top_last_ai_detail = None
        if "on_top_counselor_id" not in st.session_state:
            st.session_state.on_top_counselor_id = ""

        input_mode = st.radio(
            "입력 방식 선택",
            options=["PDF", "URL", "직접 입력"],
            horizontal=True,
            key="on_top_input_mode",
        )

        uploaded: Optional[List[object]] = None
        url_val = ""
        pasted = ""

        if input_mode == "PDF":
            uploaded = st.file_uploader(
                "PDF / Excel 파일 업로드 (여러 개 선택 가능)",
                type=["pdf", "xlsx", "xls"],
                accept_multiple_files=True,
                key="on_top_pdf_uploader",
            )
            if uploaded:
                names = ", ".join(f"`{f.name}`" for f in uploaded)
                st.caption(f"선택된 파일 ({len(uploaded)}개): {names}")
        elif input_mode == "URL":
            url_val = st.text_input(
                "채용 공고 URL",
                placeholder="https://example.com/jobs/...",
                key="on_top_url_input",
            )
        else:
            pasted = st.text_area(
                "본문 직접 입력",
                height=220,
                placeholder="공고 전문을 여기에 붙여넣으세요.",
                key="on_top_paste_area",
            )

        if st.button("데이터 추출 및 분석 시작", type="primary", key="on_top_run_extract"):
            st.session_state.on_top_extracted_text = None
            st.session_state.on_top_extract_meta = None
            st.session_state.on_top_jd_draft = None
            st.session_state.on_top_trigger_ai = False
            st.session_state.on_top_ai_parse_failed = False
            st.session_state.on_top_last_ai_detail = None

            if input_mode == "PDF":
                if not uploaded:
                    st.warning("PDF 또는 Excel 파일을 하나 이상 선택해 주세요.")
                else:
                    aggregated_chunks: List[str] = []
                    any_ok = False
                    pdf_scan_suspected = False

                    for f in uploaded:
                        fname = getattr(f, "name", "알 수 없는 파일")
                        ext = os.path.splitext(fname.lower())[1]

                        if ext == ".pdf":
                            text, err = extract_text_from_pdf(f)
                            if err:
                                st.error(f"[{fname}] {err}")
                                continue
                            if len(text) < MIN_PDF_TEXT_CHARS:
                                pdf_scan_suspected = True
                            aggregated_chunks.append(
                                f"--- [{fname}] 추출 내용 ---\n\n{text}"
                            )
                            any_ok = True

                        elif ext in (".xlsx", ".xls"):
                            text, err = extract_text_from_excel(f)
                            if err == "excel_read_error":
                                st.error(
                                    f"[{fname}]을 읽는 중 오류가 발생했습니다. 양식을 확인해 주세요."
                                )
                                continue
                            if err:
                                st.error(f"[{fname}] {err}")
                                continue
                            aggregated_chunks.append(
                                f"--- [{fname}] 추출 내용 ---\n\n{text}"
                            )
                            any_ok = True

                        else:
                            st.warning(
                                f"[{fname}] 지원하지 않는 형식입니다. PDF 또는 Excel만 업로드해 주세요."
                            )
                            continue

                    if any_ok:
                        aggregated_text = "\n\n".join(aggregated_chunks)
                        if aggregated_text.strip():
                            st.session_state.on_top_extracted_text = aggregated_text
                            st.session_state.on_top_extract_meta = {
                                "mode": "PDF/Excel",
                                "pdf_scan_suspected": pdf_scan_suspected,
                            }
                            st.session_state.on_top_trigger_ai = True
                            st.success(
                                "선택한 파일에서 텍스트를 추출했습니다. 아래에서 원문을 확인해 주세요."
                            )
                        else:
                            st.warning("추출된 텍스트가 비어 있어 AI 분석을 건너뜁니다.")
                    else:
                        st.warning(
                            "추출에 성공한 파일이 없습니다. 오류 메시지를 확인하거나 파일을 다시 선택해 주세요."
                        )

            elif input_mode == "URL":
                if not url_val.strip():
                    st.warning("URL을 입력해 주세요.")
                else:
                    text, err = extract_text_from_url(url_val)
                    if err == "crawl_blocked":
                        st.error(URL_CRAWL_BLOCKED_MSG)
                    elif err == "empty_url":
                        st.warning("URL을 입력해 주세요.")
                    elif err and err.startswith("http_error_"):
                        st.error("페이지를 불러올 수 없습니다. URL을 확인하거나 직접 입력을 이용해 주세요.")
                    elif err:
                        st.error(f"본문을 추출하지 못했습니다: {err}")
                    else:
                        if text.strip():
                            st.session_state.on_top_extracted_text = text
                            st.session_state.on_top_extract_meta = {"mode": "URL"}
                            st.session_state.on_top_trigger_ai = True
                            st.success(
                                "URL에서 본문 텍스트를 가져왔습니다. 아래에서 원문을 확인해 주세요."
                            )
                        else:
                            st.warning("추출된 텍스트가 비어 있어 AI 분석을 건너뜁니다.")

            else:
                direct = (pasted or "").strip()
                if not direct:
                    st.warning("본문을 입력해 주세요.")
                else:
                    st.session_state.on_top_extracted_text = direct
                    st.session_state.on_top_extract_meta = {"mode": "직접 입력"}
                    st.session_state.on_top_trigger_ai = True
                    st.success("입력하신 본문을 반영했습니다. 아래에서 내용을 확인해 주세요.")

        raw = st.session_state.on_top_extracted_text
        meta = st.session_state.on_top_extract_meta
        if raw is not None and meta is not None:
            if meta.get("pdf_scan_suspected"):
                st.warning(PDF_SCAN_WARNING_MSG)
            with st.expander("추출된 원본 텍스트 확인", expanded=True):
                st.text(raw if raw else "(내용 없음)")

            if st.session_state.get("on_top_trigger_ai"):
                st.session_state.on_top_trigger_ai = False
                blob = (st.session_state.on_top_extracted_text or "").strip()
                if not blob:
                    st.session_state.on_top_jd_draft = None
                else:
                    api_key = _get_openai_api_key()
                    if not api_key:
                        st.error("API 키가 설정되지 않았습니다. .env 파일을 확인해 주세요.")
                        st.session_state.on_top_jd_draft = _empty_jd_draft()
                        st.session_state.on_top_ai_parse_failed = True
                    elif OpenAI is None:
                        st.error(
                            "`openai` 패키지가 필요합니다. `pip install openai` 후 다시 시도해 주세요."
                        )
                        st.session_state.on_top_jd_draft = _empty_jd_draft()
                        st.session_state.on_top_ai_parse_failed = True
                    else:
                        parsed, ai_err, ai_detail = parse_jd_with_openai(blob)
                        st.session_state.on_top_last_ai_detail = ai_detail
                        if ai_err is None and parsed is not None:
                            st.session_state.on_top_jd_draft = parsed
                            st.session_state.on_top_ai_parse_failed = False
                            st.session_state.on_top_last_ai_detail = None
                        elif ai_err in ("json_error", "api_error"):
                            st.warning(
                                "AI 응답 파싱에 실패했습니다. 수동으로 입력해 주세요."
                            )
                            if ai_detail:
                                with st.expander("오류 상세 (원인 확인용)", expanded=True):
                                    st.code(ai_detail, language="text")
                            st.session_state.on_top_jd_draft = _empty_jd_draft()
                            st.session_state.on_top_ai_parse_failed = True
                        else:
                            if ai_err and ai_err != "empty_text":
                                st.warning("AI 분석에 실패했습니다. 수동으로 입력해 주세요.")
                            if ai_detail:
                                with st.expander("오류 상세 (원인 확인용)", expanded=False):
                                    st.code(ai_detail, language="text")
                            st.session_state.on_top_jd_draft = _empty_jd_draft()
                            st.session_state.on_top_ai_parse_failed = True

            draft = st.session_state.on_top_jd_draft
            if draft is not None:
                st.divider()
                st.subheader("AI 데이터 파싱 · 상담사 검증")
                st.markdown(
                    "OpenAI(GPT)가 추출한 값입니다. **수정 후** 최종 승인 시 "
                    "**JD_Data_Warehouse** 구글 시트에 한 행으로 저장됩니다."
                )
                if st.session_state.get("on_top_ai_parse_failed"):
                    st.caption(
                        "자동 채우기에 실패한 상태입니다. (1) 위쪽 경고·**오류 상세** 펼침 "
                        "(2) `.env`의 `OPENAI_API_KEY`, `OPENAI_MODEL`(예: gpt-4o-mini) "
                        "(3) 필요 시 아래 필드 수동 입력"
                    )

                _preview_jobs = _parse_jobs_textarea(_jobs_to_comma_display(draft))
                if _preview_jobs:
                    st.caption(
                        f"직무 초안 **{len(_preview_jobs)}**건입니다. 공채·다직렬은 빠짐없이 들어왔는지 "
                        "아래 목록을 검토해 주세요."
                    )

                with st.form("validation_form"):
                    r1c1, r1c2 = st.columns(2)
                    with r1c1:
                        year_in = st.text_input(
                            "연도 (year)",
                            value=str(draft.get("year", 2026)),
                        )
                    with r1c2:
                        company_in = st.text_input(
                            "기업명 (company)",
                            value=str(draft.get("company", "")),
                        )
                    r2c1, r2c2 = st.columns(2)
                    with r2c1:
                        ind = str(draft.get("industry", "기타"))
                        ind_idx = (
                            list(JD_INDUSTRY_OPTIONS).index(ind)
                            if ind in JD_INDUSTRY_OPTIONS
                            else JD_INDUSTRY_OPTIONS.index("기타")
                        )
                        industry_in = st.selectbox(
                            "산업군 (industry)",
                            options=list(JD_INDUSTRY_OPTIONS),
                            index=ind_idx,
                        )
                    with r2c2:
                        st.caption(
                            "직무는 **쉼표로 구분**해 한눈에 검토·수정할 수 있습니다."
                        )
                    jobs_in = st.text_area(
                        "직무 (jobs)",
                        value=_jobs_to_comma_display(draft),
                        height=180,
                        help="쉼표(,)로 구분. 줄바꿈으로 나눠 적어도 됩니다.",
                        placeholder="예: 영업, 기획, 백엔드 개발, 데이터 분석",
                    )
                    core_in = st.text_area(
                        "필수 역량 (core_skills) — AI는 통합 상위 5개만 제안",
                        value=_skills_to_display(draft.get("core_skills")),
                        height=110,
                    )
                    pref_in = st.text_area(
                        "우대 사항 (preferred_skills)",
                        value=_skills_to_display(draft.get("preferred_skills")),
                        height=110,
                    )
                    counselor_in = st.text_input(
                        "상담사 ID",
                        value=st.session_state.on_top_counselor_id,
                        placeholder="예: 김상담 / EMP-1024",
                    )
                    submitted = st.form_submit_button("데이터 최종 승인 및 저장")
                    if submitted:
                        jobs_final = _parse_jobs_textarea(jobs_in)
                        if not jobs_final:
                            st.warning(
                                "직무(jobs)가 비어 있습니다. 공채·다직렬은 **모든 직무**를 "
                                "쉼표로 구분해 입력했는지 확인해 주세요."
                            )
                        else:
                            approved: Dict[str, Any] = {
                                "year": year_in.strip(),
                                "company": company_in.strip(),
                                "industry": industry_in,
                                "jobs": jobs_final,
                                "core_skills": core_in.strip(),
                                "preferred_skills": pref_in.strip(),
                                "counselor_id": counselor_in.strip(),
                            }
                            st.session_state.on_top_counselor_id = counselor_in.strip()
                            # 시트 헤더 순서: Timestamp, 연도, 기업명, 산업군, 직무, 주요역량, 우대사항, 상담사ID
                            row_values: List[Any] = [
                                datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                approved["year"],
                                approved["company"],
                                approved["industry"],
                                ", ".join(approved["jobs"]),
                                approved["core_skills"],
                                approved["preferred_skills"],
                                approved["counselor_id"],
                            ]
                            try:
                                sheet = connect_to_gsheet()
                                sheet.append_row(
                                    row_values,
                                    value_input_option="USER_ENTERED",
                                )
                                st.success("구글 시트에 성공적으로 저장되었습니다!")
                                st.balloons()
                                st.write("**승인·저장된 데이터 (미리보기):**")
                                st.write(approved)
                            except Exception:
                                st.error(
                                    "구글 시트 연동에 실패했습니다. 서비스 계정 설정 및 공유 권한을 확인해주세요."
                                )


if __name__ == "__main__":
    main()
