from __future__ import annotations

import hashlib
import io
import os
import random
import tempfile
import threading
import time
import zipfile
from datetime import datetime, timezone
from email.utils import parsedate_to_datetime
from pathlib import Path
from typing import Any

import pandas as pd
import requests
import streamlit as st
from streamlit_gsheets import GSheetsConnection

import bulk_register
import hardware_prices


# ---------------------------------------------------------
# 0. Streamlit 기본 설정
# ---------------------------------------------------------
st.set_page_config(
    page_title="신앤파트너스 단가 & 수량 관리",
    page_icon="📦",
    layout="wide",
)

st.title("📦 수입상 vs 합판상 단가 & 원드라이브 수량 통합 시스템")


# ---------------------------------------------------------
# 1. Google Sheets 연결 및 단가 데이터 관리
# ---------------------------------------------------------
@st.cache_resource
def get_gs_connection() -> GSheetsConnection:
    """Google Sheets 연결 객체를 재사용한다."""
    return st.connection("gsheets", type=GSheetsConnection)


@st.cache_data(ttl=300, show_spinner=False)
def get_gs_data() -> pd.DataFrame:
    """Google Sheet를 읽고 화면 표시용 보조 컬럼을 만든다."""
    conn = get_gs_connection()
    df = conn.read(ttl=0)

    if df is None:
        df = pd.DataFrame()
    df = df.copy().fillna("")

    # 과거 한글 헤더 형식으로 저장된 데이터도 내부 표준 컬럼명으로 통일한다.
    rename_map = {
        "구분": "category",
        "품목군": "item_type",
        "규격/자재명": "name",
        "규격": "name",
        "단가": "price",
        "비고": "remark",
    }
    df = df.rename(columns={k: v for k, v in rename_map.items() if k in df.columns})

    for col in ["category", "item_type", "name", "price", "remark"]:
        if col not in df.columns:
            df[col] = ""

    df["price_num"] = pd.to_numeric(
        df["price"].astype(str)
        .str.replace("원", "", regex=False)
        .str.replace(",", "", regex=False)
        .str.strip(),
        errors="coerce",
    ).fillna(0).astype(int)

    return df


@st.cache_data(ttl=300, show_spinner=False)
def get_hw_search_data() -> tuple[pd.DataFrame, str]:
    """철물·소모품 판매가(매입가 × 배율)를 단가표와 같은 형식으로 만든다."""
    return hardware_prices.search_rows(get_gs_connection())


def save_gs_data(df: pd.DataFrame) -> None:
    """보조 계산 컬럼을 제외하고 Google Sheet에 저장한다."""
    if df is None or df.empty:
        raise ValueError("저장할 데이터가 없습니다. 전체 행 삭제는 별도 확인이 필요합니다.")

    save_df = df.copy()
    save_df = save_df.drop(columns=["price_num"], errors="ignore")

    # 화면에서 사용하던 한글 헤더가 섞여 들어오는 경우 표준화한다.
    rename_map = {
        "구분": "category",
        "품목군": "item_type",
        "규격/자재명": "name",
        "규격": "name",
        "단가": "price",
        "비고": "remark",
    }
    save_df = save_df.rename(columns={k: v for k, v in rename_map.items() if k in save_df.columns})

    sort_cols = [c for c in ["category", "item_type", "name"] if c in save_df.columns]
    if sort_cols:
        save_df = save_df.sort_values(by=sort_cols, kind="stable").reset_index(drop=True)

    conn = get_gs_connection()
    conn.update(data=save_df)
    get_gs_data.clear()


def parse_price(value: Any) -> int | None:
    """가격 문자열에서 숫자를 추출한다. 별도문의 등은 None을 반환한다."""
    if value is None:
        return None
    text = str(value).strip().replace(",", "").replace("원", "")
    if not text:
        return None
    try:
        return int(float(text))
    except (TypeError, ValueError, OverflowError):
        return None


def format_price(value: Any) -> str:
    """숫자 가격은 천 단위 구분을 붙이고, 문자 가격은 원문을 유지한다."""
    if value is None or str(value).strip() == "":
        return ""
    number = parse_price(value)
    if number is not None:
        return f"{number:,}원"
    return str(value).strip()


# ---------------------------------------------------------
# 2. OneDrive 엑셀 다운로드 및 복구
# ---------------------------------------------------------
URL_PANEL = (
    "https://1drv.ms/x/c/e159fcf2d96e4b60/"
    "IQD9uLWkE5c7QYgaIwIL_YOgAfq_SOnucQ6LYqj58PDDqPg?e=HP4KZH"
)
URL_BUILDING = (
    "https://1drv.ms/x/c/e159fcf2d96e4b60/"
    "IQBMeXt0XDmHT4f-A042xKnQAVl576fJOGz2wN8KgN3hd5Q?e=6X3Y1o"
)
TARGET_SHEET = "2026.12"

# 한 프로세스에서 OneDrive 다운로드를 직렬화해 요청이 한꺼번에 몰리는 것을 줄인다.
ONEDRIVE_LOCK = threading.Lock()
ONEDRIVE_CACHE_DIR = Path(tempfile.gettempdir()) / "shin_partners_onedrive_cache"
ONEDRIVE_CACHE_DIR.mkdir(parents=True, exist_ok=True)
RETRYABLE_STATUS_CODES = {408, 429, 500, 502, 503, 504}


def _make_download_url(url: str) -> str:
    """기존 공유 링크의 쿼리 파라미터를 유지하면서 download=1을 추가한다."""
    separator = "&" if "?" in url else "?"
    return f"{url}{separator}download=1"


def _disk_cache_path(url: str, sheet_name: str) -> Path:
    cache_key = hashlib.sha256(f"{url}|{sheet_name}".encode("utf-8")).hexdigest()
    return ONEDRIVE_CACHE_DIR / f"{cache_key}.xlsx"


def _retry_after_seconds(response: requests.Response, attempt: int) -> float:
    """Retry-After 헤더를 우선 적용하고, 없으면 지수형 백오프를 사용한다."""
    retry_after = response.headers.get("Retry-After")
    if retry_after:
        try:
            return max(0.0, float(retry_after))
        except ValueError:
            try:
                retry_date = parsedate_to_datetime(retry_after)
                if retry_date.tzinfo is None:
                    retry_date = retry_date.replace(tzinfo=timezone.utc)
                return max(
                    0.0,
                    (retry_date - datetime.now(timezone.utc)).total_seconds(),
                )
            except (TypeError, ValueError, OverflowError):
                pass

    base_delay = min(60.0, 5.0 * (2 ** attempt))
    return base_delay + random.uniform(0.0, 2.0)


def _download_excel_bytes(url: str, max_attempts: int = 6) -> bytes:
    """OneDrive에서 파일을 다운로드한다. 일시 오류만 재시도한다."""
    download_url = _make_download_url(url)
    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120 Safari/537.36"
        ),
        "Accept": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,*/*",
    }

    last_error: Exception | None = None

    # 앱 내 여러 세션이 동시에 실행되더라도 다운로드 요청을 순서대로 보낸다.
    with ONEDRIVE_LOCK:
        with requests.Session() as session:
            for attempt in range(max_attempts):
                response: requests.Response | None = None
                try:
                    response = session.get(
                        download_url,
                        headers=headers,
                        allow_redirects=True,
                        stream=True,
                        timeout=(15, 120),  # 연결 15초, 읽기 120초
                    )

                    if response.status_code in RETRYABLE_STATUS_CODES:
                        delay = _retry_after_seconds(response, attempt)
                        status = response.status_code
                        body_hint = response.text[:300] if status == 503 else ""
                        response.close()
                        response = None

                        if attempt == max_attempts - 1:
                            raise RuntimeError(
                                f"OneDrive HTTP {status}: 재시도 {max_attempts}회 후에도 실패했습니다. "
                                f"{body_hint}"
                            )

                        print(
                            f"[OneDrive] HTTP {status}; "
                            f"{delay:.1f}초 대기 후 재시도 ({attempt + 1}/{max_attempts})"
                        )
                        time.sleep(delay)
                        continue

                    if response.status_code >= 400:
                        status = response.status_code
                        detail = response.text[:300]
                        raise RuntimeError(
                            f"OneDrive HTTP {status}: 링크 권한, 만료 또는 파일 경로를 확인하세요. {detail}"
                        )

                    content_buffer = io.BytesIO()
                    for chunk in response.iter_content(chunk_size=1024 * 1024):
                        if chunk:
                            content_buffer.write(chunk)
                    content = content_buffer.getvalue()

                    if not content:
                        raise ValueError("다운로드된 파일 내용이 비어 있습니다.")

                    if not zipfile.is_zipfile(io.BytesIO(content)):
                        content_type = response.headers.get("Content-Type", "알 수 없음")
                        raise ValueError(
                            "다운로드 결과가 정상 XLSX 파일이 아닙니다. "
                            f"로그인/공유 안내 HTML이 반환되었을 수 있습니다. Content-Type={content_type}"
                        )

                    with zipfile.ZipFile(io.BytesIO(content)) as workbook_zip:
                        bad_member = workbook_zip.testzip()
                        if bad_member is not None:
                            raise ValueError(f"엑셀 파일 내부 손상 확인: {bad_member}")

                    return content

                except (
                    requests.exceptions.Timeout,
                    requests.exceptions.ConnectionError,
                    requests.exceptions.ChunkedEncodingError,
                ) as exc:
                    last_error = exc
                    if attempt == max_attempts - 1:
                        break
                    delay = min(60.0, 5.0 * (2 ** attempt)) + random.uniform(0.0, 2.0)
                    print(
                        f"[OneDrive] 통신 오류: {exc}; "
                        f"{delay:.1f}초 대기 후 재시도 ({attempt + 1}/{max_attempts})"
                    )
                    time.sleep(delay)

                finally:
                    if response is not None:
                        response.close()

    raise RuntimeError(
        f"OneDrive 연결이 반복해서 실패했습니다: {last_error or '알 수 없는 통신 오류'}"
    )


def _prepare_onedrive_dataframe(
    excel_bytes: bytes,
    category_name: str,
    target_sheet: str,
) -> pd.DataFrame:
    """엑셀 시트를 읽어 기존 화면 형식으로 정리한다."""
    excel_file = pd.ExcelFile(io.BytesIO(excel_bytes), engine="openpyxl")
    if target_sheet not in excel_file.sheet_names:
        raise ValueError(
            f"'{target_sheet}' 시트를 찾을 수 없습니다. "
            f"실제 시트: {', '.join(excel_file.sheet_names)}"
        )

    raw_df = pd.read_excel(
        io.BytesIO(excel_bytes),
        engine="openpyxl",
        sheet_name=target_sheet,
        header=None,
    )
    if raw_df.empty:
        raise ValueError(f"'{target_sheet}' 시트에 데이터가 없습니다.")

    # 단어 하나만 등장한 데이터 행을 헤더로 오인하지 않도록 헤더 후보 점수를 계산한다.
    header_keywords = ["제품", "품명", "규격", "밴들", "낱매", "현재고", "단가"]
    header_idx: int | None = None
    best_score = 0
    for idx, row in raw_df.iterrows():
        values = [str(value).replace(" ", "") for value in row.tolist() if pd.notna(value)]
        score = sum(
            1
            for keyword in header_keywords
            if any(keyword in value for value in values)
        )
        if score > best_score:
            best_score = score
            header_idx = int(idx)

    if header_idx is not None and best_score >= 2:
        df = raw_df.iloc[header_idx + 1 :].copy()
        df.columns = raw_df.iloc[header_idx].values
    else:
        df = raw_df.copy()

    df = df.dropna(how="all")
    if df.empty:
        raise ValueError(f"'{target_sheet}' 시트에서 품목 데이터를 찾지 못했습니다.")

    # 빈 헤더 및 중복 헤더명을 안전하게 정리한다.
    cleaned_columns: list[str] = []
    seen: dict[str, int] = {}
    for col in df.columns:
        name = str(col).strip() if pd.notna(col) else "이름없음"
        if not name or name.lower() == "nan":
            name = "이름없음"
        seen[name] = seen.get(name, 0) + 1
        if seen[name] > 1:
            name = f"{name}_{seen[name]}"
        cleaned_columns.append(name)
    df.columns = cleaned_columns

    rename_dict: dict[str, str] = {}
    for col in df.columns:
        cleaned_col = col.replace(" ", "")
        if "밴들당" in cleaned_col or "밴들수량" in cleaned_col:
            rename_dict[col] = "밴들당 수량"
        elif cleaned_col == "밴들":
            rename_dict[col] = "밴들수"
        elif cleaned_col == "입고날짜":
            rename_dict[col] = "입고 날짜"
    df = df.rename(columns=rename_dict)

    # 기존 분류 열이 있으면 교체 후 첫 번째 열에 분류를 넣는다.
    df = df.drop(columns=["분류"], errors="ignore")
    df.insert(0, "분류", category_name)

    if "제품" in df.columns:
        df["제품"] = df["제품"].ffill()
    if "입고 날짜" in df.columns:
        df["입고 날짜"] = df["입고 날짜"].ffill()

    num_cols = [
        "밴들당 수량", "밴들수", "낱매", "현재고", "이월재고",
        "수입입고", "매입입고", "수정/불량", "단가",
    ]
    for col in num_cols:
        if col in df.columns:
            numeric_text = (
                df[col].astype(str)
                .str.replace(",", "", regex=False)
                .str.replace("원", "", regex=False)
                .str.strip()
            )
            df[col] = pd.to_numeric(numeric_text, errors="coerce").fillna(0).astype(int)

    if all(col in df.columns for col in ["밴들당 수량", "밴들수", "낱매"]):
        df["현재고"] = (df["밴들당 수량"] * df["밴들수"]) + df["낱매"]

    df = df.loc[:, [not str(col).startswith("Unnamed") and col != "이름없음" for col in df.columns]]
    df = df.fillna("")

    for col in df.columns:
        if pd.api.types.is_datetime64_any_dtype(df[col]):
            df[col] = df[col].dt.strftime("%Y-%m-%d").fillna("")

    return df.reset_index(drop=True)


@st.cache_data(ttl=1800, show_spinner=False)
def load_onedrive_excel_cached(
    url: str,
    category_name: str,
    target_sheet: str = TARGET_SHEET,
) -> tuple[pd.DataFrame, str]:
    """성공한 다운로드 결과만 Streamlit 캐시에 저장한다."""
    content = _download_excel_bytes(url)

    # 시트 파싱까지 성공한 뒤에만 마지막 정상 파일을 갱신한다.
    parsed_df = _prepare_onedrive_dataframe(content, category_name, target_sheet)
    cache_path = _disk_cache_path(url, target_sheet)
    cache_path.parent.mkdir(parents=True, exist_ok=True)

    fd, temp_name = tempfile.mkstemp(
        prefix="onedrive_",
        suffix=".tmp",
        dir=str(cache_path.parent),
    )
    try:
        with os.fdopen(fd, "wb") as temp_file:
            temp_file.write(content)
            temp_file.flush()
            os.fsync(temp_file.fileno())
        os.replace(temp_name, cache_path)
    finally:
        if os.path.exists(temp_name):
            os.remove(temp_name)

    downloaded_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    return parsed_df, downloaded_at


def load_onedrive_excel(
    url: str,
    category_name: str,
    target_sheet: str = TARGET_SHEET,
) -> tuple[pd.DataFrame, str, bool]:
    """최신 다운로드 실패 시 마지막으로 검증된 파일을 대신 보여준다."""
    try:
        df, downloaded_at = load_onedrive_excel_cached(url, category_name, target_sheet)
        return df, f"정상 데이터 사용 (마지막 다운로드: {downloaded_at})", True
    except Exception as exc:
        cache_path = _disk_cache_path(url, target_sheet)
        if cache_path.exists():
            try:
                cached_bytes = cache_path.read_bytes()
                cached_df = _prepare_onedrive_dataframe(
                    cached_bytes, category_name, target_sheet
                )
                cached_time = datetime.fromtimestamp(cache_path.stat().st_mtime).strftime(
                    "%Y-%m-%d %H:%M:%S"
                )
                return (
                    cached_df,
                    f"최신 업데이트 실패 — 마지막 정상 파일 표시 ({cached_time}). 원인: {exc}",
                    False,
                )
            except Exception as cache_exc:
                return (
                    pd.DataFrame(),
                    f"다운로드 및 저장된 파일 읽기 모두 실패: {exc} / {cache_exc}",
                    False,
                )

        return (
            pd.DataFrame(),
            f"원드라이브 읽기 실패: {exc}. 아직 저장된 정상 파일이 없습니다.",
            False,
        )


# ---------------------------------------------------------
# 3. 표 스타일
# ---------------------------------------------------------
def apply_excel_style(styler: pd.io.formats.style.Styler) -> pd.io.formats.style.Styler:
    num_cols = [
        "밴들당 수량", "밴들수", "낱매", "현재고", "이월재고",
        "수입입고", "매입입고", "수정/불량", "단가",
    ]
    valid_num_cols = [col for col in num_cols if col in styler.data.columns]
    if valid_num_cols:
        styler = styler.format("{:,.0f}", subset=valid_num_cols)

    styles = {
        "밴들수": "color: #000000; font-weight: bold;",
        "낱매": "color: #1e7e34;",
        "현재고": "color: #007bff;",
        "이월재고": "color: #e83e8c; font-weight: bold; font-style: italic;",
    }
    for col, css in styles.items():
        if col in styler.data.columns:
            styler = styler.map(lambda _value, style=css: style, subset=[col])
    return styler


# ---------------------------------------------------------
# 4. 화면 구성: 선택한 부가 기능 제거 후 핵심 메뉴만 유지
# ---------------------------------------------------------
tab_onedrive, tab_search, tab_manual, tab_edit, tab_bulk, tab_hw = st.tabs(
    [
        "🌐 원드라이브 실시간 수량",
        "🔎 단가 검색",
        "✏️ 개별 수동 등록",
        "🛠️ 데이터 직접 수정/삭제",
        "📝 AI 품목 일괄등록",
        "🔩 철물 단가 관리",
    ]
)


# --- 탭 1: OneDrive 실시간 수량 ---
with tab_onedrive:
    col_title, col_button = st.columns([4, 1])
    with col_title:
        st.subheader("🌐 원드라이브(OneDrive) 수량 현황")
    with col_button:
        if st.button("🔄 원드라이브 데이터 최신화", type="primary"):
            # Google Sheets 캐시는 보존하고 OneDrive 캐시만 비운다.
            load_onedrive_excel_cached.clear()
            st.rerun()

    with st.spinner("원드라이브 데이터를 확인하고 있습니다..."):
        df_panel, panel_status, panel_fresh = load_onedrive_excel(
            URL_PANEL, "판재류", target_sheet=TARGET_SHEET
        )
        df_building, building_status, building_fresh = load_onedrive_excel(
            URL_BUILDING, "건축자재", target_sheet=TARGET_SHEET
        )

    if panel_fresh:
        st.success(f"판재류: {panel_status}")
    elif not df_panel.empty:
        st.warning(f"판재류: {panel_status}")
    else:
        st.error(f"판재류: {panel_status}")

    if building_fresh:
        st.success(f"건축자재: {building_status}")
    elif not df_building.empty:
        st.warning(f"건축자재: {building_status}")
    else:
        st.error(f"건축자재: {building_status}")

    df_onedrive_all = pd.concat(
        [df for df in [df_panel, df_building] if not df.empty],
        ignore_index=True,
    ) if (not df_panel.empty or not df_building.empty) else pd.DataFrame()

    sub_tab_all, sub_tab_panel, sub_tab_building = st.tabs(
        ["전체 보기", "🪵 판재류", "🏗️ 건축자재"]
    )

    with sub_tab_all:
        search_od = st.text_input("원드라이브 자재 검색", key="search_od")
        if not df_onedrive_all.empty:
            df_display = df_onedrive_all.copy()
            if search_od:
                mask = df_display.astype(str).apply(
                    lambda row: row.str.contains(search_od, case=False, regex=False, na=False).any(),
                    axis=1,
                )
                df_display = df_display[mask]
            st.dataframe(
                df_display.style.pipe(apply_excel_style),
                use_container_width=True,
                hide_index=True,
            )
        else:
            st.info("표시할 원드라이브 데이터가 없습니다. 링크와 시트 권한을 확인해 주세요.")

    with sub_tab_panel:
        if not df_panel.empty:
            st.dataframe(
                df_panel.style.pipe(apply_excel_style),
                use_container_width=True,
                hide_index=True,
            )
        else:
            st.info("판재류 데이터를 표시할 수 없습니다.")

    with sub_tab_building:
        if not df_building.empty:
            st.dataframe(
                df_building.style.pipe(apply_excel_style),
                use_container_width=True,
                hide_index=True,
            )
        else:
            st.info("건축자재 데이터를 표시할 수 없습니다.")


# --- 탭 2: 단가 검색 ---
with tab_search:
    col_heading, col_refresh = st.columns([3, 1])
    with col_heading:
        st.subheader("🔎 수입상 / 합판상 자재 단가 조회")
    with col_refresh:
        if st.button("🔄 단가표 즉시 새로고침", use_container_width=True):
            get_gs_data.clear()
            get_hw_search_data.clear()
            st.rerun()

    try:
        df_gs = get_gs_data()
    except Exception as exc:
        df_gs = pd.DataFrame()
        st.error(f"Google Sheets 단가표를 읽지 못했습니다: {exc}")

    # 철물·소모품 판매가를 단가표에 합친다 (원본 시트는 건드리지 않음)
    try:
        df_hw, hw_src = get_hw_search_data()
    except Exception as exc:
        df_hw, hw_src = pd.DataFrame(), ""
        st.warning(f"철물 단가를 읽지 못했습니다: {exc}")

    kind_filter = st.radio(
        "자재 종류",
        ["전체", "판재·건축자재", "철물·소모품"],
        horizontal=True,
        key="tab_search_kind",
    )
    parts = []
    if kind_filter in ("전체", "판재·건축자재") and not df_gs.empty:
        parts.append(df_gs[["category", "item_type", "name", "price", "remark"]])
    if kind_filter in ("전체", "철물·소모품") and not df_hw.empty:
        parts.append(df_hw)
    df_gs = pd.concat(parts, ignore_index=True) if parts else pd.DataFrame()
    if not df_hw.empty and kind_filter != "판재·건축자재":
        st.caption(f"철물·소모품 {len(df_hw) // 2:,}개 품목 포함 · 판매가 = 매입가 × 1.133(수입상) / 1.177(합판상) · 출처: {hw_src}")

    if not df_gs.empty:
        col_filter, col_search = st.columns([1, 2])
        with col_filter:
            category_filter = st.selectbox(
                "조회할 단가표 선택",
                ["전체 (비교해서 보기)", "수입상 단가만", "합판상 단가만"],
                key="tab_search_category",
            )
        with col_search:
            search_kw = st.text_input(
                "자재명 / 규격 검색",
                placeholder="예: 멀바우, MDF, OSB, 실리콘, 타카핀...",
                key="tab_search_keyword",
            )

        df_filtered = df_gs.copy()
        if category_filter == "수입상 단가만":
            df_filtered = df_filtered[df_filtered["category"].astype(str) == "수입상"]
        elif category_filter == "합판상 단가만":
            df_filtered = df_filtered[df_filtered["category"].astype(str) == "합판상"]

        if search_kw.strip():
            keyword = search_kw.strip()
            mask = (
                df_filtered["name"].astype(str).str.contains(keyword, case=False, regex=False, na=False)
                | df_filtered["item_type"].astype(str).str.contains(keyword, case=False, regex=False, na=False)
                | df_filtered["remark"].astype(str).str.contains(keyword, case=False, regex=False, na=False)
            )
            df_filtered = df_filtered[mask]

        if not df_filtered.empty:
            df_show = df_filtered.copy()
            df_show["단가"] = df_show["price"].apply(format_price)
            df_show = df_show.rename(
                columns={
                    "category": "구분",
                    "item_type": "품목군",
                    "name": "규격/자재명",
                    "remark": "비고",
                }
            )
            display_cols = [
                col for col in ["구분", "품목군", "규격/자재명", "단가", "비고"]
                if col in df_show.columns
            ]
            st.caption(f"검색 결과: {len(df_show):,}개 품목")
            st.dataframe(
                df_show[display_cols],
                use_container_width=True,
                hide_index=True,
            )
        else:
            st.info("검색된 데이터가 없습니다.")
    else:
        st.info("Google Sheets에 등록된 단가 데이터가 없습니다.")


# --- 탭 3: 개별 수동 등록 ---
with tab_manual:
    st.subheader("✏️ 자재 하나씩 직접 등록")
    with st.form("manual_form"):
        form_col1, form_col2 = st.columns(2)
        with form_col1:
            f_cat = st.selectbox("단가 구분", ["수입상", "합판상"])
            f_type = st.text_input("품목군 (예: 멀바우 집성목, OSB, MDF)")
            f_name = st.text_input("규격 / 자재명 (예: 12x910x2400)")
        with form_col2:
            f_price = st.number_input("단가 (원)", min_value=0, step=500)
            f_remark = st.text_input("비고 (예: ANAIKA, 3*8제품 등)")
        submitted = st.form_submit_button("저장하기", type="primary")

    if submitted:
        if not f_type.strip() or not f_name.strip():
            st.error("품목군과 규격/자재명을 입력해 주세요.")
        elif f_price <= 0:
            st.error("단가를 1원 이상 입력해 주세요.")
        else:
            try:
                df_current = get_gs_data().drop(columns=["price_num"], errors="ignore")
                new_data = pd.DataFrame(
                    [{
                        "category": f_cat,
                        "item_type": f_type.strip(),
                        "name": f_name.strip(),
                        "price": int(f_price),
                        "remark": f_remark.strip(),
                    }]
                )
                df_updated = pd.concat([df_current, new_data], ignore_index=True)
                save_gs_data(df_updated)
                st.success(f"[{f_cat}] '{f_type} / {f_name}' 품목이 Google Sheets에 저장되었습니다.")
                st.rerun()
            except Exception as exc:
                st.error(f"품목 저장에 실패했습니다: {exc}")


# --- 탭 4: 데이터 직접 수정 / 삭제 ---
with tab_edit:
    st.subheader("🛠️ Google Sheets 데이터 직접 수정 / 삭제")

    try:
        df_edit_source = get_gs_data()
    except Exception as exc:
        df_edit_source = pd.DataFrame()
        st.error(f"Google Sheets 데이터를 읽지 못했습니다: {exc}")

    if not df_edit_source.empty:
        df_edit = df_edit_source.drop(columns=["price_num"], errors="ignore").copy()
        # 숫자 단가와 '별도문의' 같은 문자 단가를 함께 편집할 수 있도록 문자열로 통일한다.
        for text_col in ["category", "item_type", "name", "price", "remark"]:
            if text_col in df_edit.columns:
                df_edit[text_col] = df_edit[text_col].fillna("").astype(str)
        edit_cat = st.selectbox(
            "수정 / 관리할 단가표 선택",
            ["전체 데이터", "수입상", "합판상"],
            key="edit_cat_select",
        )

        if edit_cat == "수입상":
            df_edit_filtered = df_edit[df_edit["category"].astype(str) == "수입상"].copy().reset_index(drop=True)
        elif edit_cat == "합판상":
            df_edit_filtered = df_edit[df_edit["category"].astype(str) == "합판상"].copy().reset_index(drop=True)
        else:
            df_edit_filtered = df_edit.copy().reset_index(drop=True)

        edited_df = st.data_editor(
            df_edit_filtered,
            num_rows="dynamic",
            use_container_width=True,
            column_config={
                "category": st.column_config.SelectboxColumn(
                    "구분", options=["수입상", "합판상"], required=True
                ),
                "item_type": st.column_config.TextColumn("품목군", required=True),
                "name": st.column_config.TextColumn("규격/자재명", required=True),
                # '별도문의'처럼 숫자가 아닌 단가도 보존할 수 있도록 텍스트 입력 사용
                "price": st.column_config.TextColumn("단가 (원 또는 별도문의)"),
                "remark": st.column_config.TextColumn("비고"),
            },
            hide_index=True,
            key=f"gs_editor_{edit_cat}",
        )

        if st.button("💾 Google Sheets에 수정사항 반영하기", type="primary"):
            try:
                if edit_cat == "전체 데이터":
                    final_df = edited_df.copy()
                else:
                    other_df = df_edit[df_edit["category"].astype(str) != edit_cat]
                    final_df = pd.concat([other_df, edited_df], ignore_index=True)

                # 필수 컬럼과 품목명을 확인하고 저장한다.
                required_columns = ["category", "item_type", "name", "price", "remark"]
                for col in required_columns:
                    if col not in final_df.columns:
                        final_df[col] = ""
                if final_df["name"].astype(str).str.strip().eq("").any():
                    raise ValueError("규격/자재명이 비어 있는 행이 있습니다. 삭제하거나 입력해 주세요.")

                save_gs_data(final_df)
                st.success("✅ Google Sheets에 수정사항을 반영했습니다.")
                st.rerun()
            except Exception as exc:
                st.error(f"수정사항 저장에 실패했습니다: {exc}")
    else:
        st.info("수정할 단가 데이터가 없거나 Google Sheets를 읽지 못했습니다.")


# --- 탭 5: AI 품목 일괄등록 ---
with tab_bulk:
    try:
        _df_bulk = get_gs_data()
    except Exception as exc:
        _df_bulk = pd.DataFrame()
        st.warning(f"단가표를 읽지 못했습니다(단가는 빈칸으로 출력됩니다): {exc}")
    bulk_register.render_bulk_tab(_df_bulk, get_gs_connection())

# --- 탭 6: 철물 단가 관리 ---
with tab_hw:
    hardware_prices.render_hardware_tab(get_gs_connection())
