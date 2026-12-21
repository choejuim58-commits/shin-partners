"""hardware_prices.py — 철물(소모품) 단가 관리

설계
- 저장하는 것은 '매입가'뿐이다. 수입상/합판상 판매가는 저장하지 않고 항상 계산한다.
  (판매가 = 매입가 × 배율, 10원 단위 반올림 — 엑셀 ROUND(x,-1)과 동일)
- 단가가 바뀌면 ①화면에서 직접 수정 ②월 단가표 엑셀을 올려 변경분 비교 후 적용
  두 방법 모두 변경 이력(hardware_log 탭)에 남는다.
- 철물 품목명은 품목코드 파일의 이름과 달라서, 품목별로 품목코드를 한 번 매핑해 저장한다.

Google Sheet에 'hardware', 'hardware_log' 두 탭을 미리 만들어 두어야 한다.
"""
from __future__ import annotations

import difflib
import math
import re
from datetime import datetime

import pandas as pd

RATES = {"수입상": 1.133, "합판상": 1.177}  # 1.1×1.03 / 1.1×1.07 — 고정 배율
HW_COLS = ["분류", "품목", "매입가", "비고", "품목코드"]
HW_SHEET = "hardware"
LOG_SHEET = "hardware_log"
LOG_COLS = ["일시", "변경", "분류", "품목", "이전 매입가", "새 매입가"]


def round10(x: float) -> int:
    """엑셀 ROUND(x,-1): 5에서 올림(파이썬 round의 짝수 반올림 방지)."""
    return int(math.floor(x / 10 + 0.5)) * 10


def sell_price(cost, division: str) -> int:
    return round10(float(cost) * RATES[division])


def norm(s) -> str:
    s = re.sub(r"(\d)\s*티", r"\1t", str(s))      # 50티 = 50T
    return re.sub(r"[\s()/*,.\-·]", "", s).lower()


def _clean_name(v) -> str:
    s = str(v).strip()
    return re.sub(r"\.0$", "", s) if re.fullmatch(r"\d+\.0", s) else s


# ---------------------------------------------------------
# 1. 읽기 / 쓰기
# ---------------------------------------------------------
def parse_hardware_xlsx(file) -> tuple[pd.DataFrame, pd.DataFrame]:
    """월 단가표 엑셀('구분/품목/매입가/수입상 판매가/합판상 판매가/비고') → (정상 행, 매입가가 숫자가 아닌 행)."""
    raw = pd.read_excel(file, header=None, dtype=object)
    hdr = next((i for i, v in raw[0].items() if str(v).strip() == "구분"), None)
    if hdr is None:
        raise ValueError("'구분 / 품목 / 매입가' 머리글 행을 찾지 못했습니다.")
    df = raw.iloc[hdr + 1:, :6].copy()
    df.columns = ["분류", "품목", "매입가", "수입상", "합판상", "비고"]
    df = df.dropna(subset=["품목"])
    df["품목"] = df["품목"].map(_clean_name)
    df["분류"] = df["분류"].fillna("").astype(str).str.strip()
    df["비고"] = df["비고"].fillna("").astype(str).str.strip()
    df["매입가"] = pd.to_numeric(df["매입가"], errors="coerce")
    bad = df[df["매입가"].isna()]
    df = df.dropna(subset=["매입가"]).copy()
    df["매입가"] = df["매입가"].astype(int)
    df["품목코드"] = ""
    return df[HW_COLS].reset_index(drop=True), bad[HW_COLS[:2] + ["비고"]]


def _encode(df: pd.DataFrame) -> pd.DataFrame:
    """품목코드 앞자리 0이 시트에서 사라지지 않도록 'C:' 접두어를 붙여 저장한다."""
    out = df[HW_COLS].copy()
    out["품목코드"] = out["품목코드"].map(lambda c: f"C:{c}" if str(c).strip() else "")
    return out


def _decode(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy().fillna("")
    for c in HW_COLS:
        if c not in out.columns:
            out[c] = ""
    out["품목"] = out["품목"].map(_clean_name)
    out["품목코드"] = out["품목코드"].astype(str).str.replace(r"^C:", "", regex=True).str.strip()
    out["매입가"] = pd.to_numeric(out["매입가"], errors="coerce").fillna(0).astype(int)
    out = out[out["품목"] != ""]
    return out[HW_COLS].reset_index(drop=True)


def load_hardware(conn) -> pd.DataFrame:
    try:
        return _decode(conn.read(worksheet=HW_SHEET, ttl=0))
    except Exception:
        return pd.DataFrame(columns=HW_COLS)


_HERE = __import__("os").path.dirname(__import__("os").path.abspath(__file__))
SEED_FILE = __import__("os").path.join(_HERE, "hardware_seed.csv")   # 기본 철물 단가표 (시트 'hardware' 탭이 비어 있을 때)
MAP_FILE = __import__("os").path.join(_HERE, "hw_code_map.csv")      # 철물 품목 ↔ 품목코드 연결표


def load_seed(path: str = SEED_FILE) -> pd.DataFrame:
    try:
        return _decode(pd.read_csv(path, dtype=str))
    except Exception:
        return pd.DataFrame(columns=HW_COLS)


def load_code_map(path: str = MAP_FILE) -> dict:
    try:
        d = pd.read_csv(path, dtype=str).fillna("")
        return {str(a).strip(): str(b).strip() for a, b in zip(d["품목"], d["품목코드"]) if str(b).strip()}
    except Exception:
        return {}


def load_candidates(path: str = MAP_FILE) -> dict:
    """코드가 연결되지 않은 철물의 참고 후보 코드 (연결표의 '후보코드' 열, '|'로 구분)."""
    try:
        d = pd.read_csv(path, dtype=str).fillna("")
        if "후보코드" not in d.columns:
            return {}
        return {str(a).strip(): [c for c in str(b).split("|") if c.strip()]
                for a, b in zip(d["품목"], d["후보코드"]) if str(b).strip()}
    except Exception:
        return {}


def save_mapping(conn, item: str, code: str) -> str:
    """일괄등록 화면에서 고른 철물 품목코드를 시트 'hardware' 탭에 저장한다(다음부터 자동 연결)."""
    if conn is None:
        return "시트 연결이 없어 이번 주문에만 적용했습니다."
    hw_all, _ = load_hardware_any(conn)
    if hw_all.empty or item not in set(hw_all["품목"]):
        return "철물 단가표에서 품목을 찾지 못해 저장하지 않았습니다."
    other = hw_all[(hw_all["품목코드"] == code) & (hw_all["품목"] != item)]
    if not other.empty:
        return f"이 코드는 이미 '{other.iloc[0]['품목']}'에 연결되어 있어 저장하지 않았습니다(이번 주문에는 적용)."
    hw_all = hw_all.copy()
    hw_all.loc[hw_all["품목"] == item, "품목코드"] = code
    try:
        save_hardware(conn, hw_all)
    except Exception as exc:
        return f"시트 저장 실패(이번 주문에는 적용): {exc}"
    return "철물 품목코드 연결을 저장했습니다. 다음부터 자동으로 연결됩니다."


def load_hardware_any(conn) -> tuple[pd.DataFrame, str]:
    """시트 → (비어 있으면) 기본 파일 순서로 읽고, 비어 있는 품목코드는 연결표로 채운다."""
    hw = load_hardware(conn) if conn is not None else pd.DataFrame(columns=HW_COLS)
    src = "Google Sheet 'hardware' 탭"
    if hw.empty:
        hw = load_seed()
        src = "기본 철물 단가표(hardware_seed.csv)"
    if hw.empty:
        return hw, "없음"
    m = load_code_map()
    if m:
        hw = hw.copy()
        empty = hw["품목코드"].astype(str).str.strip() == ""
        hw.loc[empty, "품목코드"] = hw.loc[empty, "품목"].map(lambda x: m.get(str(x).strip(), ""))
    return hw.reset_index(drop=True), src


def search_rows(conn) -> tuple[pd.DataFrame, str]:
    """단가 검색 탭용: 철물 매입가로 수입상·합판상 판매가를 계산해 단가표와 같은 열로 돌려준다."""
    hw, src = load_hardware_any(conn)
    rows = []
    for _, r in hw.iterrows():
        for d in RATES:
            rows.append({
                "category": d,
                "item_type": f"철물·소모품 / {r['분류']}".rstrip(" /"),
                "name": r["품목"],
                "price": sell_price(r["매입가"], d),
                "remark": r["비고"],
            })
    return pd.DataFrame(rows, columns=["category", "item_type", "name", "price", "remark"]), src


def save_hardware(conn, df: pd.DataFrame, changes: pd.DataFrame | None = None) -> None:
    if df.empty:
        raise ValueError("빈 단가표는 저장하지 않습니다.")
    if df["품목"].duplicated().any():
        raise ValueError("품목명이 중복되었습니다: " + ", ".join(df.loc[df["품목"].duplicated(), "품목"]))
    conn.update(worksheet=HW_SHEET, data=_encode(df))
    if changes is not None and not changes.empty:
        log = changes.copy()
        log.insert(0, "일시", datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
        try:
            old = conn.read(worksheet=LOG_SHEET, ttl=0).fillna("")
            old = old[[c for c in LOG_COLS if c in old.columns]]
        except Exception:
            old = pd.DataFrame(columns=LOG_COLS)
        conn.update(worksheet=LOG_SHEET, data=pd.concat([old, log[LOG_COLS]], ignore_index=True))


# ---------------------------------------------------------
# 2. 변경분 비교
# ---------------------------------------------------------
def diff_hardware(old: pd.DataFrame, new: pd.DataFrame) -> pd.DataFrame:
    """품목명 기준 비교 → 변경 / 신규 / 삭제 목록."""
    o = old.set_index("품목")
    n = new.set_index("품목")
    rows = []
    for name in n.index:
        if name not in o.index:
            rows.append(["신규", n.loc[name, "분류"], name, None, int(n.loc[name, "매입가"])])
        elif int(n.loc[name, "매입가"]) != int(o.loc[name, "매입가"]):
            rows.append(["변경", n.loc[name, "분류"], name, int(o.loc[name, "매입가"]), int(n.loc[name, "매입가"])])
    for name in o.index:
        if name not in n.index:
            rows.append(["삭제", o.loc[name, "분류"], name, int(o.loc[name, "매입가"]), None])
    return pd.DataFrame(rows, columns=LOG_COLS[1:])


def apply_changes(old: pd.DataFrame, upload: pd.DataFrame, delete_missing: bool) -> pd.DataFrame:
    """업로드 단가표를 현재 단가표에 반영한다. 기존 품목의 품목코드는 유지."""
    cur = old.set_index("품목")
    up = upload.set_index("품목")
    for name in up.index:
        if name in cur.index:
            cur.loc[name, "매입가"] = int(up.loc[name, "매입가"])
        else:
            cur.loc[name, HW_COLS[0]] = up.loc[name, "분류"]
            cur.loc[name, "매입가"] = int(up.loc[name, "매입가"])
            cur.loc[name, "비고"] = up.loc[name, "비고"]
            cur.loc[name, "품목코드"] = ""
    if delete_missing:
        cur = cur[cur.index.isin(up.index)]
    return cur.reset_index()[HW_COLS].fillna("")


# ---------------------------------------------------------
# 3. 일괄등록 연동
# ---------------------------------------------------------
def hw_lookup(left: str, hw: pd.DataFrame) -> tuple[list[int], list[int]]:
    """입력 문구와 철물 품목명 비교 → (정확 일치 행들, 포함 일치 행들)."""
    nl = norm(left)
    if len(nl) < 2 or hw is None or hw.empty:
        return [], []
    names = hw["품목"].map(norm)
    exact = list(hw.index[names == nl])
    # 'ST38'이 'JST38'에 잡히지 않도록 영문·숫자로 시작하는 입력은 앞 글자가 영문이 아닐 때만 포함 일치
    pat = ("(?<![a-z])" if re.match(r"[a-z0-9]", nl) else "") + re.escape(nl) + ("(?![0-9])" if re.search(r"[0-9]$", nl) else "")
    part = list(hw.index[names.str.contains(pat, regex=True)])
    return exact, part


_PACK = re.compile(r"(박스|묶음|단)\s*[/(]?\s*(\d+)\s*(개|갑|롤|봉|장|EA|ea)")


def pack_info(remark: str):
    """비고의 '박스/25개', '박스/10갑', '단/5장' 등 → (묶음 단위, 입수, 낱개 단위). 없으면 None."""
    m = _PACK.search(str(remark))
    return (m.group(1), int(m.group(2)), m.group(3)) if m else None


def as_lookup_frames(hw: pd.DataFrame, code_df: pd.DataFrame | None):
    """철물 → (품목코드 행, 단가 행). 품목코드 파일의 이름도 함께 붙여 두 가지 이름 모두로 찾게 한다."""
    names = dict(zip(code_df["품목코드"], code_df["_text"])) if code_df is not None else {}
    crow, prow = [], []
    for _, r in hw.iterrows():
        code = str(r["품목코드"]).strip()
        text = r["품목"] + (f" | {names[code]}" if code in names else "")
        for d in RATES:
            prow.append({"구분": d, "_text": text, "_price": sell_price(r["매입가"], d), "_type": "", "_code": code})
        if code:
            crow.append({"품목코드": code, "구분": "*", "_text": text})
    return (pd.DataFrame(crow, columns=["품목코드", "구분", "_text"]),
            pd.DataFrame(prow, columns=["구분", "_text", "_price", "_type", "_code"]))


def suggest_codes(item: str, code_df: pd.DataFrame, n: int = 8):
    ni = norm(item)
    sc = [(difflib.SequenceMatcher(None, ni, norm(t)).ratio(), c, t)
          for c, t in zip(code_df["품목코드"], code_df["_text"])]
    return sorted(sc, reverse=True)[:n]


# ---------------------------------------------------------
# 4. Streamlit 탭
# ---------------------------------------------------------
def render_hardware_tab(conn) -> None:
    import streamlit as st

    st.subheader("🔩 철물 단가 관리 (매입가 입력 → 판매가 자동 계산)")
    st.caption(
        f"판매가 = 매입가 × 배율 (수입상 {RATES['수입상']} / 합판상 {RATES['합판상']}), 10원 단위 반올림. "
        "판매가는 저장하지 않고 항상 계산하므로 매입가만 고치면 됩니다."
    )

    if "hw_df" not in st.session_state:
        st.session_state["hw_df"], st.session_state["hw_src"] = load_hardware_any(conn)
    if st.button("🔄 시트에서 다시 불러오기"):
        st.session_state["hw_df"], st.session_state["hw_src"] = load_hardware_any(conn)
        st.rerun()
    st.caption(f"현재 사용 중: {st.session_state.get('hw_src', '')} · 품목코드 연결 "
               f"{(st.session_state['hw_df']['품목코드'].astype(str).str.strip() != '').sum()}건 / "
               f"{len(st.session_state['hw_df'])}건")
    hw = st.session_state["hw_df"]
    if hw.empty:
        st.info("등록된 철물 단가가 없습니다. ‘② 월 단가표 업로드’에서 엑셀을 올려 처음 등록하세요. "
                f"(Google Sheet에 '{HW_SHEET}', '{LOG_SHEET}' 탭이 먼저 있어야 합니다.)")

    t1, t2, t3, t4 = st.tabs(["① 단가 수정", "② 월 단가표 업로드", "③ 품목코드 매핑", "④ 변경 이력"])

    # ① 직접 수정
    with t1:
        edited = st.data_editor(
            hw, num_rows="dynamic", use_container_width=True, hide_index=True, height=480, key="hw_editor",
            column_config={
                "매입가": st.column_config.NumberColumn("매입가", min_value=0, step=10, format="%d"),
                "품목코드": st.column_config.TextColumn("품목코드 (③에서 매핑)", disabled=True),
            },
        )
        edited = edited.fillna("")
        valid = edited[edited["품목"].astype(str).str.strip() != ""].copy()
        valid["품목"] = valid["품목"].map(_clean_name)
        valid["매입가"] = pd.to_numeric(valid["매입가"], errors="coerce").fillna(0).astype(int)
        ch = diff_hardware(hw, valid) if not hw.empty else pd.DataFrame(columns=LOG_COLS[1:])
        if ch.empty:
            st.caption("변경 사항 없음")
        else:
            prev = ch.copy()
            prev["새 수입상 판매가"] = prev["새 매입가"].map(lambda v: sell_price(v, "수입상") if pd.notna(v) else None)
            prev["새 합판상 판매가"] = prev["새 매입가"].map(lambda v: sell_price(v, "합판상") if pd.notna(v) else None)
            st.write("변경 미리보기")
            st.dataframe(prev, hide_index=True, use_container_width=True)
            if (valid["매입가"] <= 0).any():
                st.error("매입가가 0 이하인 품목이 있습니다.")
            elif st.button("💾 변경 사항 저장", type="primary", key="hw_save_edit"):
                try:
                    save_hardware(conn, valid, ch)
                    st.session_state["hw_df"] = valid.reset_index(drop=True)
                    st.success("저장했습니다.")
                    st.rerun()
                except Exception as exc:
                    st.error(f"저장 실패: {exc}")

    # ② 월 단가표 업로드
    with t2:
        up_file = st.file_uploader("새 철물 단가표 엑셀 (구분/품목/매입가 형식)", type=["xlsx"], key="hw_upload")
        if up_file:
            try:
                up, bad = parse_hardware_xlsx(up_file)
            except Exception as exc:
                st.error(f"파일을 읽지 못했습니다: {exc}")
                up = None
            if up is not None:
                if not bad.empty:
                    st.warning(f"매입가가 숫자가 아닌 {len(bad)}행은 제외했습니다.")
                    st.dataframe(bad, hide_index=True)
                if up["품목"].duplicated().any():
                    st.error("업로드 파일에 중복 품목명이 있습니다: " + ", ".join(up.loc[up["품목"].duplicated(), "품목"]))
                else:
                    ch = diff_hardware(hw, up) if not hw.empty else diff_hardware(pd.DataFrame(columns=HW_COLS), up)
                    st.write(f"변경 {int(ch['변경'].eq('변경').sum())}건 · "
                            f"신규 {int(ch['변경'].eq('신규').sum())}건 · 삭제 후보 {int(ch['변경'].eq('삭제').sum())}건")
                    st.dataframe(ch, hide_index=True, use_container_width=True)
                    delete_missing = st.checkbox("새 단가표에 없는 품목도 삭제", value=False,
                                                 help="기본은 삭제하지 않습니다. 사진/엑셀 누락 때문에 품목이 지워지는 것을 막기 위해서입니다.")
                    if st.button("✅ 이 단가표로 반영", type="primary", key="hw_apply") and not ch.empty:
                        try:
                            base = hw if not hw.empty else pd.DataFrame(columns=HW_COLS)
                            new_df = apply_changes(base, up, delete_missing)
                            log = ch if delete_missing else ch[ch["변경"] != "삭제"]
                            save_hardware(conn, new_df, log)
                            st.session_state["hw_df"] = new_df
                            st.success("반영했습니다.")
                            st.rerun()
                        except Exception as exc:
                            st.error(f"저장 실패: {exc}")

    # ③ 품목코드 매핑
    with t3:
        unmapped = hw[hw["품목코드"].astype(str).str.strip() == ""] if not hw.empty else hw
        st.write(f"품목코드 미매핑 {len(unmapped)}건 / 전체 {len(hw)}건 (미매핑 품목은 일괄등록에서 ‘확인 필요’로 남습니다)")
        import bulk_register
        code_file = st.session_state.get("bulk_code") or bulk_register.default_code_file()
        if unmapped.empty:
            st.success("모든 철물 품목이 매핑되었습니다.") if not hw.empty else None
        elif code_file is None:
            st.info("‘AI 품목 일괄등록’ 탭에서 품목코드 엑셀을 먼저 업로드해 주세요.")
        else:
            import bulk_register
            if hasattr(code_file, "seek"):
                code_file.seek(0)
            cdf = bulk_register.load_code_db(code_file)
            item = st.selectbox("매핑할 철물 품목", unmapped["품목"].tolist(), key="hw_map_item")
            kw = st.text_input("품목코드 파일에서 검색 (비우면 비슷한 이름 순)", key="hw_map_kw")
            if kw.strip():
                pool = cdf[cdf["_text"].str.contains(kw.strip(), case=False, regex=False)].head(30)
                opts = [(c, t) for c, t in zip(pool["품목코드"], pool["_text"])]
            else:
                opts = [(c, t) for _, c, t in suggest_codes(item, cdf)]
            labels = [f"{c} · {t}" for c, t in opts]
            pick = st.selectbox("연결할 품목코드", labels, index=None, key="hw_map_pick") if labels else None
            if pick and st.button("🔗 매핑 저장", type="primary", key="hw_map_save"):
                code = opts[labels.index(pick)][0]
                dup = hw[hw["품목코드"] == code]["품목"].tolist()
                if dup:
                    st.error(f"이 코드는 이미 '{dup[0]}'에 연결되어 있습니다.")
                else:
                    new_df = hw.copy()
                    new_df.loc[new_df["품목"] == item, "품목코드"] = code
                    try:
                        save_hardware(conn, new_df)
                        st.session_state["hw_df"] = new_df
                        st.rerun()
                    except Exception as exc:
                        st.error(f"저장 실패: {exc}")

    # ④ 변경 이력
    with t4:
        try:
            log = conn.read(worksheet=LOG_SHEET, ttl=0).fillna("")
            st.dataframe(log.iloc[::-1], hide_index=True, use_container_width=True)
        except Exception:
            st.info("변경 이력이 아직 없거나 hardware_log 탭을 읽지 못했습니다.")
