"""bulk_register.py — 품목거래일괄등록 자동 작성

원칙
- 입력 문장에서 '무엇을(이름/규격/수량)'만 뽑는다. (정규식, 필요하면 Claude로 확장 가능)
- 규격 확정은 AI 추측이 아니라 [사용자 입력 > 승인된 프로필 > 품목코드 DB 유일 규격] 순서로만 한다.
- 선택한 구분(합판상/수입상) 밖의 데이터는 절대 자동 매칭하지 않는다.
- 불확실하면 '확인 필요'로 남기고 엑셀 출력에서 제외한다.
"""
from __future__ import annotations

import difflib
import io
import os
import re
from dataclasses import dataclass, field

import pandas as pd

_HERE = os.path.dirname(os.path.abspath(__file__))
VERSION = "2026-12-28 14:10"
SHOW_ADMIN = False   # True로 바꾸면 품목코드 목록·규격 프로필·변환 규칙·메모 규칙이 다시 보임   # 화면 맨 위에 표시: GitHub에 최신 파일이 올라갔는지 확인용

NUM = r"\d+(?:\.\d+)?"
UNIT = r"(개|장|단|본|매|롤|박스|세트|조|봉|갑|통|팩|묶음|EA|ea|pcs|PCS)"
DIVISIONS = ["합판상", "수입상"]
LOCATION = "본사"  # 입출고장소 고정

TEMPLATE_COLS = [
    "입출고장소", "품목코드", "바코드", "품목명/규격",
    "상세규격", "단위", "수량", "중량", "길이", "단가", "공급가액", "부가세", "비고",
]

# §6 규격 프로필 DB (관리자 승인된 값만 사용). 운영 시 Google Sheets 'spec_profiles' 탭에서 관리.
PROFILE_COLS = [
    "품목종류", "키워드", "적용구분", "기본두께", "기본폭", "기본길이",
    "규격단위", "변경가능항목", "허용두께", "기본수량단위", "자동보완허용", "승인여부", "제외키워드",
]
SEED_PROFILES = pd.DataFrame(
    [
        ["계단재", "계단재;계단판재", "*", None, 300, 3600, "mm", "두께;길이", "30;38", "개", "Y", "Y", "부속;대봉;소봉;반봉;홈;핸드레일"],
        ["다루끼", "다루끼", "*", 30, 30, 3600, "mm", "두께;폭;길이", "", "단", "Y", "Y", "반다루끼;폼다루끼;투바이"],
        ["투바이", "투바이", "*", 30, 69, 3600, "mm", "두께;폭;길이", "", "단", "Y", "Y", ""],
        ["석고보드", "석고", "*", 9.5, 900, 1800, "mm", "두께", "", "장", "Y", "Y", "방수;방화;방균;차음"],
        ["합판류(4x8)", "합판;오꾸메;MDF;집성목;집성판재;MLH;콤비;알비자;낙엽송;태고;오징어;코아;자작;OSB", "*", None, 1220, 2440, "mm", "두께", "", "장", "Y", "Y", ""],
    ],
    columns=PROFILE_COLS,
)

# §7-2 승인된 규격 변환 규칙 (승인여부=Y 인 것만 적용)
RULE_COLS = ["키워드", "두께입력", "두께변환", "제외토큰", "별칭입력", "별칭변환", "승인여부", "설명"]
SEED_RULES = pd.DataFrame(
    [
        ["오꾸메", 17.5, 18, "", "", "", "Y", "입력 17.5T → 품목코드 DB의 18T"],
        ["MDF", None, None, "고밀도", "", "", "Y", "표시 없으면 일반 MDF (고밀도는 '고밀도'라고 적었을 때만)"],
        ["MDF", None, None, "!(국산)", "", "", "Y", "고밀도(국산)은 사용 안 함"],
        ["MDF", None, None, "LPM;오버레이", "", "", "Y", "일반 MDF가 기본 (LPM 코팅·오버레이는 적었을 때만)"],
        ["멀바우", None, None, "", "계단재", "계단판재", "Y", "멀바우는 DB에 '계단판재'로 등록됨"],
        ["", None, None, "", "계단재", "계단판재", "Y", "계단재 ↔ 계단판재 (전체 적용)"],
        ["", None, None, "", "집성목", "집성판재", "Y", "집성목 ↔ 집성판재 (전체 적용)"],
        ["석고", None, None, "!석고본드;크라우프;KCC;방수석고;방화석고;방균석고;차음석고", "", "", "Y",
         "그냥 '석고'는 석고보드(자이). 크라우프 등은 (크라우프)처럼 적었을 때만"],
        ["코아", None, None, "파인", "", "", "Y", "코아(라왕)=코아합판(라왕), 파인/라왕은 적었을 때만"],
        ["", None, None, "스텐타카;타카총;피스톤", "", "", "Y", "타카핀: 스텐·타카총·피스톤은 적었을 때만"],
        ["우레탄폼", None, None, "일회용;월드", "", "", "Y", "건용폼 기본은 오공 파란(0005550188), 일회용·월드는 적었을 때만"],
        ["실리콘", None, None, "반투명;바이오;우레탄;마스터씰", "", "", "Y", "실리콘: 반투명·바이오·우레탄은 적었을 때만"],
        ["투바이", None, None, "(A급);LVL", "S급", "A급", "Y", "소송투바이 기본은 일반, (S급)은 코드의 (A급), LVL은 적었을 때만"],
        ["이보드", None, None, "도장용", "", "", "Y", "이보드는 단 포장이 기본, 도장용은 적었을 때만"],
        ["글라스울", None, None, "", "글라스울", "그라스울", "Y", "글라스울=그라스울"],
        ["고무나무", None, None, "!(사이드);중국산", "집성목", "(탑)", "Y", "고무나무는 항상 (탑), 중국산은 적었을 때만 그 단가. 코드에는 '집성목' 대신 '고무나무(탑)'으로 저장"],
        ["각재", None, None, "!솔리드", "", "", "Y", "라왕 각재는 항상 집성"],
        ["방부목", None, None, "크로바", "", "", "Y", "방부목은 일반 (크로바는 적었을 때만)"],
        ["방부데크", None, None, "!무방부", "", "", "Y", "방부데크는 무방부 데크재가 아님"],
        ["다루끼", None, None, "!(B급);(A급);LVL;(2.0)", "S급", "A급", "Y",
         "소송다루끼: B급 사용 안 함, (S급)=코드의 (A급), LVL·2.0은 적었을 때만"],
        ["자작합판", None, None, "러시아", "", "", "Y", "자작합판은 러시아라고 적었을 때만 러시아"],
        ["히노끼", None, None, "단판무절;마사;유절", "", "", "Y", "히노끼: 유절·단판무절·마사는 적었을 때만 (집성목 기본은 무절·혼합)"],
        ["라왕합판", None, None, "", "라왕합판", "일반합판(라왕)", "Y", "라왕합판은 코드에 '일반합판(라왕)'으로 저장됨"],
        ["콤비", None, None, "", "MLH", "일반합판", "Y", "MLH 콤비 합판 = 일반합판(콤비)"],
        ["핸드레일", None, None, "", "홈52", "52", "Y", "홈52 → 코드의 (52)"],
        ["핸드레일", None, None, "", "홈42", "42", "Y", "홈42 → 코드의 (42)"],
    ],
    columns=RULE_COLS,
)


# ---------------------------------------------------------
# 1. 입력 문장 파싱 (수량 / 규격 조각 추출)
# ---------------------------------------------------------
@dataclass
class Parsed:
    raw: str
    name: str = ""
    t: float | None = None
    w: float | None = None
    l: float | None = None
    amb: list[float] = field(default_factory=list)  # 두께인지 길이인지 불명확한 숫자
    qty: float | None = None
    unit: str = ""
    left: str = ""  # 수량을 뺀 입력 문구
    note: str = ""  # 번들 환산 등 알려줄 내용


def extract_spec(text: str):
    """텍스트에서 (품목명, 두께, 폭, 길이, 불명확 숫자들)을 뽑는다."""
    s = text
    t = w = l = None
    amb: list[float] = []

    # 두께와 합판 크기 약칭을 함께 적은 경우: 18*4*8, 4.6*3*6
    m = re.search(rf"(?<![\d.])({NUM})\s*[Tt티]?\s*[*xX×]\s*([34])\s*[*xX×]\s*([68])(?![\d.])", s)
    if m and (m.group(2), m.group(3)) in (("3", "6"), ("4", "8")):
        t = float(m.group(1))
        w, l = (910.0, 1820.0) if m.group(2) == "3" else (1220.0, 2440.0)
        s = s[: m.start()] + " " + s[m.end():]
    # 합판 크기 약칭: 3*6(910×1820), 4*8(1220×2440)
    m = re.search(r"(?<![\d.*xX×])([34])\s*[*xX×]\s*([68])(?![\d.*xX×])", s)
    if w is not None:
        m = None
    elif m and (m.group(1), m.group(2)) in (("3", "6"), ("4", "8")):
        w, l = (910.0, 1820.0) if m.group(1) == "3" else (1220.0, 2440.0)
        s = s[: m.start()] + " " + s[m.end():]
        m = None
    else:
        m = re.search(rf"({NUM})\s*[xX×*]\s*({NUM})(?:\s*[xX×*]\s*({NUM}))?", s)
    if m and w is None:
        if m.group(3):
            t, w, l = float(m.group(1)), float(m.group(2)), float(m.group(3))
        elif float(m.group(1)) < 500 and float(m.group(2)) < 500:
            t, w = float(m.group(1)), float(m.group(2))     # 30*30, 38*90: 단면 규격, 길이는 생략
        else:
            w, l = float(m.group(1)), float(m.group(2))
        s = s[: m.start()] + " " + s[m.end():]

    m = re.search(rf"(?<![\d.])({NUM})\s*[Tt티](?![A-Za-z가-힣])", s)
    if m:
        t = float(m.group(1))
        s = s[: m.start()] + " " + s[m.end():]

    s = re.sub(r"(?i)(\d)\s*mm", r"\1 ", s)
    # 8-19 같은 모델 번호는 품명의 일부로 남긴다
    keep = {}
    def _protect(mm):
        key = f"§{len(keep)}§"
        keep[key] = mm.group(0)
        return key
    s = re.sub(r"(?<![\d.])\d+-\d+(?![\d.])", _protect, s)
    for m in list(re.finditer(rf"(?<![\w.§])({NUM})(?![\w.§])", s)):
        v = float(m.group(1))
        if v >= 100 and l is None:
            l = v
        else:
            amb.append(v)
    s = re.sub(rf"(?<![\w.§])({NUM})(?![\w.§])", " ", s)
    for k, v in keep.items():
        s = s.replace(k, v)

    name = re.sub(r"[=＝\s]+", " ", s).strip()
    if not re.search(r"[가-힣A-Za-z]", name) and t is None and w is None and len(amb) + (l is not None) == 1:
        name = fmt(l if l is not None else amb[0])      # '630 - 1갑'처럼 모델 번호만 적은 경우
        l, amb = None, []
    return name, t, w, l, amb


# ---------------------------------------------------------
# 입력 전처리: 괄호 메모 제거, 머리글(오크) + 숫자줄(18= 8) 합치기
# ---------------------------------------------------------
IGNORE_NOTES_DEFAULT = "한국목재,은딱지"
BRANDS = [("LUVIA|루비아", "LUVIA"), ("ANAIKA|아나이카", "ANAIKA")]
HEADER_WOODS = ("오크", "애쉬", "멀바우", "라왕", "미송", "히노끼", "아카시아", "고무나무", "삼나무")


NAME_SYNONYMS = {
    "방수보드": "방수석고", "방화보드": "방화석고", "방균보드": "방균석고", "차음보드": "차음석고",
    "건타입": "건용", "글라스울": "그라스울", "건용폼": "우레탄폼(건용)",
    "일반석고": "석고보드", "일반 석고": "석고보드",
}


def clean_notes(line: str, ignore_words: list[str]) -> str:
    """거래처·별칭·수량 보조 설명 같은 괄호 메모를 지운다. (무절)·(S급)·(크라우프)처럼 품목을 가르는 괄호는 남긴다."""
    def repl(m):
        c = m.group(1).strip()
        if any(w and w in c for w in ignore_words):
            return " "
        if re.fullmatch(rf"\d+\s*(단|자|척|개|장|롤|박스|묶음)", c) or c.endswith("제품"):
            return " "
        return m.group(0)
    # 구조재 제품(브랜드)은 단가가 달라 남겨 둔다: (LUVIA)·루비아 → LUVIA, (ANAIKA)·아나이카 → ANAIKA
    for pat, b in BRANDS:
        line = re.sub(rf"\(\s*(?:{pat})\s*\)|(?:{pat})", f" {b} ", line, flags=re.I)
    line = re.sub(r"\s+", " ", line).strip()
    # 수량 뒤에 붙은 괄호는 사람·현장 메모: '= 4개(서준)'
    line = re.sub(rf"({NUM}\s*{UNIT}?)\s*\([^)]*\)\s*$", r"\1", line) if re.search(r"[=＝\-]", line) else line
    out = re.sub(r"\s+", " ", re.sub(r"\(([^)]*)\)", repl, line)).strip()
    for a, b in NAME_SYNONYMS.items():
        out = out.replace(a, b)
    # 길이 '자' 단위: 1자 = 300mm (8자 → 2400, 9자 → 2700). '2자몰딩'처럼 품명에 붙은 경우는 그대로
    out = re.sub(r"(?<![\d.A-Za-z가-힣])(\d{1,2})\s*자(?![가-힣A-Za-z])", lambda mm: str(int(mm.group(1)) * 300), out)
    out = re.sub(r"아이소(?!핑크)", "아이소핑크", out)                 # '아이소 50티' → 아이소핑크 50티
    out = re.sub(r"(?<=[가-힣\s])집성(?=\s|\d|$)", "집성목", out)     # '삼나무 집성 12' → 삼나무 집성목 12
    # 합성데크 색: '다크'만 적으면 다크브라운, '그레이'는 다크그레이
    out = re.sub(r"다크(?!\s*(?:브라운|그레이))", "다크브라운", out)
    out = re.sub(r"(?<!히노끼)(?<!히노끼\s)(?<!히노끼\()평몰딩", "합성몰딩", out) if "히노끼" not in out else out
    out = re.sub(r"(?<!다크)(?<!다크\s)그레이", "다크그레이", out)
    return out


def preprocess_lines(text: str, ignore_notes: str = IGNORE_NOTES_DEFAULT) -> list[str]:
    """붙여 넣은 글을 한 줄에 하나의 품목 문장으로 바꾼다.
    - '오크' 처럼 숫자 없는 줄은 머리글: 뒤따르는 '18= 8' 줄은 '오크 집성목 18T = 8'이 된다 (빈 줄에서 머리글 끝).
    """
    words = [w.strip() for w in re.split(r"[,;]", ignore_notes) if w.strip()]
    out: list[str] = []
    header = None
    for raw in text.splitlines():
        line = clean_notes(raw.strip(), words)
        if not line:
            header = None
            continue
        m = re.fullmatch(rf"({NUM})\s*[Tt티]?\s*[=＝:\-]\s*({NUM})\s*{UNIT}?", line)
        if m and header:
            base = f"{header} 집성목" if header in HEADER_WOODS else header
            out.append(f"{base} {m.group(1)}T = {m.group(2)}{m.group(3) or ''}")
        elif header and re.match(r"\d", line):
            # 머리글 아래 규격만 적은 줄: '마감재' + '19*90 = 20개' → '마감재 19*90 = 20개'
            out.append(f"{header} {line}")
        elif not re.search(r"\d", line):
            header = line
        else:
            out.append(line)
    return out


def _dash_qty(s: str):
    """'규격-수량': 12*1220*2440-4, 4티-5장, 루바-3단. 8-19처럼 숫자끼리 붙은 품명은 수량으로 보지 않는다."""
    m = re.search(rf"\s*-\s*({NUM})\s*{UNIT}?\s*$", s)
    if not m:
        return None
    before = s[: m.start()].rstrip()
    if not before:
        return None
    if re.search(rf"\d\s*[*xX×]\s*{NUM}$", before) or re.search(r"[Tt티가-힣A-Za-z)\]]$", before):
        return m
    return None


def _bare_qty(s: str):
    """단위 없이 띄어쓰기 뒤에 적은 수량: '방부목 38*90 2', 'MDF 9티 30'.
    앞에 다른 숫자(규격)가 있고 1000 미만일 때만 수량으로 본다 ('구조재 3600' 같은 길이는 수량 아님)."""
    m = re.search(rf"\s({NUM})\s*$", s)
    if not m or float(m.group(1)) >= 1000 or "." in m.group(1):
        return None
    before = s[: m.start()]
    if not re.search(r"\d", before):
        # 숫자가 하나뿐이면: 합판·집성목류는 두께로('MDF 9'), 그 밖의 품목은 수량으로('석고 50') 본다
        if any(w.lower() in before.lower() for w in THICK_ITEMS):
            return None
    return m


THICK_ITEMS = ("합판", "오꾸메", "MDF", "집성", "계단재", "계단판재", "OSB", "자작", "알비자", "솔리드", "코아",
               "이보드", "아이소핑크") + HEADER_WOODS


BUNDLE = r"(?:번들|밴들|번둘|밴드|bundle)"


def _bundle_qty(s: str):
    """번들 수량: '= 1번들(82매)' (번들 수 + 번들당 매수) 또는 '- 220*1밴들' (번들당 매수 × 번들 수)."""
    m = re.search(rf"[=＝\-]?\s*({NUM})\s*{BUNDLE}\s*\(\s*({NUM})\s*(?:매|장)?\s*\)\s*$", s)
    if m:
        return m, float(m.group(1)), float(m.group(2))
    m = re.search(rf"[=＝\-]?\s*({NUM})\s*(?:매|장)?\s*[*xX×]\s*({NUM})\s*{BUNDLE}\s*$", s)
    if m:
        return m, float(m.group(2)), float(m.group(1))
    return None


def parse_line(raw: str) -> Parsed:
    s = raw.strip()
    p = Parsed(raw=raw)
    b = _bundle_qty(s)
    if b:
        m, bundles, per = b
        p.qty, p.unit = bundles * per, "장"
        p.note = f"{fmt(bundles)}번들 × {fmt(per)}매 = {fmt(p.qty)}매"
        left = s[: m.start()].rstrip(" =＝-")
        p.left = left
        p.name, p.t, p.w, p.l, p.amb = extract_spec(left)
        if p.name.strip() in HEADER_WOODS and (p.t is not None or p.amb):
            p.name = f"{p.name.strip()} 집성목"
        return p
    m = (re.search(rf"[=＝]\s*({NUM})\s*{UNIT}?\s*$", s)
         or re.search(rf"(?:\s|(?<=[가-힣A-Za-z)\]]))({NUM})\s*{UNIT}\s*$", s)
         or _dash_qty(s) or _bare_qty(s))
    left = s
    if m:
        p.qty = float(m.group(1))
        p.unit = (m.group(2) if m.re.groups >= 2 else "") or ""
        left = s[: m.start()]
    left = left.rstrip(" =＝-")
    p.left = left.strip(" =＝-")
    p.name, p.t, p.w, p.l, p.amb = extract_spec(left)
    if p.name.strip() in HEADER_WOODS and (p.t is not None or p.amb):
        p.name = f"{p.name.strip()} 집성목"
    return p


# ---------------------------------------------------------
# 2. 프로필 / 후보 검색
# ---------------------------------------------------------
def _num(x):
    return None if x is None or (isinstance(x, float) and pd.isna(x)) or str(x).strip() == "" else float(x)


def _kw(r) -> str:
    v = str(r["키워드"]).strip().lower()
    return "" if v in ("nan", "none") else v


def match_profiles(name: str, division: str, profiles: pd.DataFrame) -> list[pd.Series]:
    hits = []
    for _, r in profiles.iterrows():
        if str(r["승인여부"]).strip().upper() != "Y":
            continue
        if str(r["적용구분"]).strip() not in ("*", "", division):
            continue
        kws = [k.strip().lower() for k in str(r["키워드"]).split(";") if k.strip()]
        ex = [k.strip().lower() for k in str(r.get("제외키워드", "")).split(";") if k.strip() and k.strip() != "nan"]
        if any(k in name.lower() for k in kws) and not any(k in name.lower() for k in ex):
            hits.append(r)
    return hits


def _tol(v: float) -> float:
    """근사 허용 폭: 두께·폭류(500 미만)는 1mm(14.5↔15, 89↔90), 크기류(500 이상)는 20mm(900↔910, 1800↔1820)."""
    return 1.0 if v < 500 else 20.0


def _near(nums: list[float], v: float, approx: bool):
    if v in nums:
        return 0.0
    if not approx:
        return None
    best = min((abs(n - v) for n in nums), default=None)
    return best if best is not None and best <= _tol(v) else None


def _seq_dist(text: str, seq: list[float], approx: bool):
    """입력한 숫자들(예: 38*90, 20*2400)이 후보의 규격 숫자열 안에 순서대로 들어 있으면 거리를 돌려준다.
    (길이·폭처럼 생략한 값은 후보에서 가져온다)"""
    best = None
    for m in re.finditer(rf"{NUM}(?:\s*[*xX×]\s*{NUM}){{1,2}}", text):
        nums = [float(x) for x in re.findall(NUM, m.group(0))]
        pos, total, ok = 0, 0.0, True
        for v in seq:
            found = None
            for k in range(pos, len(nums)):
                d = abs(nums[k] - v)
                if d == 0 or (approx and d <= _tol(v)):
                    found, pos, total = k, k + 1, total + d
                    break
            if found is None:
                ok = False
                break
        if ok:
            best = total if best is None else min(best, total)
    return best


def find_candidates(df: pd.DataFrame, tokens: list, hard: list[float], soft: list[float],
                    seq: list[float] | None = None, approx: bool = False) -> list[int]:
    """df['_text']에서 이름 토큰이 모두 있고, 수치 조건을 만족하는 행 인덱스.
    hard : 후보 이름에 반드시 있어야 하는 수(사용자 입력 규격)
    soft : 후보가 치수(100 이상 숫자)를 표기한 경우에만 일치해야 하는 수(프로필 보완값)
    seq  : 입력한 t*w*l 순서가 그대로 있어야 하는 값
    approx=True : 근사 허용. 가장 가까운 후보만 돌려준다.
    """
    out: list[tuple[float, int]] = []
    for idx, text in df["_text"].items():
        norm = re.sub(r"[\[\]]", "", re.sub(r"[\s()]+", "", str(text))).lower()
        def _has(a):
            a = re.sub(r"[\[\]]", "", re.sub(r"[\s()]+", "", a)).lower()
            if re.fullmatch(r"[a-z]+-?\d+[a-z]*", a):
                # 모델 번호(ST38, F30, T57): 앞에 영문이 붙은 다른 모델(JST38)이나 뒤에 숫자가 이어지는 경우는 제외
                return re.search(rf"(?<![a-z]){re.escape(a)}(?![0-9])", norm) is not None
            if a in norm:
                return True
            if not re.search(r"[가-힣]", a):
                return False
            parts = re.findall(r"\d+(?:\.\d+)?|[^\d]+", a)      # 205본드 → 205 + 본드
            return len(parts) > 1 and all(x in norm for x in parts)
        if not all(any(_has(a) for a in ([tk] if isinstance(tk, str) else tk)) for tk in tokens):
            continue
        nums = [float(x) for x in re.findall(NUM, str(text))]
        has_dims = any(n >= 100 for n in nums)
        dist, ok = 0.0, True
        for h in hard:
            d = _near(nums, h, approx)
            if d is None:
                ok = False
                break
            dist += d
        if ok and has_dims:
            for sv in soft:
                d = _near(nums, sv, approx)
                if d is None:
                    ok = False
                    break
                dist += d
        if ok and seq and has_dims:
            d = _seq_dist(str(text), seq, approx)
            if d is None:
                ok = False
            else:
                dist = max(dist, d)
        if ok:
            out.append((dist, idx))
    if approx and out:
        m = min(d for d, _ in out)
        return [i for d, i in out if d <= m + 1e-9]
    return [i for _, i in out]


def norm_type(x: str) -> str:
    """품목군 이름 비교용: 괄호 설명 제거, 공백·대소문자 무시."""
    return re.sub(r"\s+", "", re.sub(r"\(.*?\)", "", str(x))).lower()


def fmt(v) -> str:
    if v is None:
        return ""
    return f"{v:g}"


def price_rows(pp, tokens, tokens_alt, t_input, ft, fw, fl, excl, typed_all: bool = False) -> list[int]:
    """단가표(해당 구분)에서 입력과 맞는 행. 정확히 일치하는 행을 먼저, 없으면 근사 규격까지 허용."""
    for approx in (False, True):
        pc = _price_rows(pp, tokens, tokens_alt, t_input, ft, fw, fl, excl, typed_all, approx)
        if pc:
            return pc
    return []


def _price_rows(pp, tokens, tokens_alt, t_input, ft, fw, fl, excl, typed_all, approx) -> list[int]:
    wl = [x for x in (fw, fl) if x is not None]
    want = norm_type(" ".join(tokens))
    tts = list(dict.fromkeys(x for x in (t_input, ft) if x is not None)) or [None]
    for toks in (tokens, tokens_alt):
        for tt in tts:
            sq = [tt, fw, fl] if (tt is not None and fw is not None and fl is not None) else None
            pc = find_candidates(pp, toks, [tt] if tt is not None else [], wl, sq, approx)
            pc = [i for i in pc if not any(x in str(pp.loc[i, "_text"]) for x in excl)]
            if len(pc) > 1:  # 품목군 이름이 정확히 같은 행을 우선
                same = [i for i in pc if norm_type(pp.loc[i, "_type"]) == want]
                pc = same or pc
            if pc:
                return pc
    return []


def _plain(x: str) -> str:
    return re.sub(r"[\s()\[\]]+", "", str(x)).lower()


def hw_candidates(code_df: pd.DataFrame, item: str) -> list[tuple[str, str]]:
    """코드가 연결되지 않은 철물: 연결표의 참고 후보를 먼저, 그다음 이름이 비슷한 코드를 보여준다."""
    import hardware_prices as hp

    txt = dict(zip(code_df["품목코드"].astype(str), code_df["_text"].astype(str)))
    out = [(c, txt[c]) for c in hp.load_candidates().get(str(item).strip(), []) if c in txt]
    for c, t in suggest_similar(code_df, item, 10):
        if c not in {x for x, _ in out}:
            out.append((c, t))
    return out[:12]


def suggest_similar(pool: pd.DataFrame, name: str, n: int = 8) -> list[tuple[str, str]]:
    """이름이 비슷한 코드 후보(숫자 제외). 자동 확정에는 쓰지 않고 사용자가 고를 때만 쓴다."""
    key = _plain(re.sub(NUM, "", name))
    if not key:
        return []
    sc = []
    for i, t in pool["_text"].items():
        tt = _plain(re.sub(NUM, "", str(t)))
        r = difflib.SequenceMatcher(None, key, tt).ratio() + (0.2 if key[:2] in tt else 0)
        sc.append((r, i))
    sc.sort(reverse=True)
    return [(str(pool.loc[i, "품목코드"]), str(pool.loc[i, "_text"])) for r, i in sc[:n] if r >= 0.35]


def search_codes(code_df: pd.DataFrame, kw: str, division: str, limit: int = 30) -> list[tuple[str, str]]:
    toks = [_plain(x) for x in kw.split() if x.strip()]
    pool = code_df[code_df["구분"].isin([division, "*"])]
    out = []
    for c, t in zip(pool["품목코드"], pool["_text"]):
        pt = _plain(t)
        if toks and all(tk in pt for tk in toks):
            out.append((str(c), str(t)))
        if len(out) >= limit:
            break
    return out


def spec_str(t, w, l) -> str:
    parts = [fmt(x) for x in (t, w, l)]
    return "×".join(p for p in parts if p)


# ---------------------------------------------------------
# 3. 한 줄 분석
# ---------------------------------------------------------
def _analyze_core(raw: str, division: str, profiles: pd.DataFrame,
                 code_df: pd.DataFrame, price_df: pd.DataFrame | None,
                 rules: pd.DataFrame | None = None, hw: pd.DataFrame | None = None,
                 force_code: str = "") -> dict:
    rules = SEED_RULES.iloc[0:0] if rules is None else rules
    code_df = code_df.reset_index(drop=True)
    price_df = None if price_df is None else price_df.reset_index(drop=True)
    p = parse_line(raw)

    # 철물: 철물 단가표의 품목명과 정확히(또는 유일하게 포함) 일치하면 그 품목으로 확정
    hw_part: list[int] = []
    if hw is not None and not hw.empty:
        import hardware_prices as hp

        exact, hw_part = hp.hw_lookup(p.left, hw)
        pick = exact[0] if len(exact) == 1 else (hw_part[0] if not exact and len(hw_part) == 1 else None)
        mapped = str(hw.loc[pick, "품목코드"]).strip() if pick is not None else ""
        if pick is not None and (not force_code or not mapped or force_code == mapped):
            r = hw.loc[pick]
            issues, code = [], (force_code or mapped)
            if not code:
                issues.append("철물 단가는 찾았지만 품목코드가 연결되지 않음 — ‘후보 보기’에서 코드를 고르세요")
            if p.qty is None:
                issues.append("수량을 찾지 못함")
            price = hp.sell_price(r["매입가"], division)
            return {
                "원본 입력": raw.strip(), "선택된 구분": division, "AI 분석 품목": r["품목"],
                "입력된 규격": "", "자동 보완된 규격": "", "내부 최종 규격": "",
                "수량": p.qty, "수량 단위": p.unit,
                "규격 결정 근거": "철물 단가표 품목명 일치" if not issues else "사용자 확인 필요",
                "매칭 상태": "확정" if not issues else "확인 필요",
                "품목코드": code, "단가": price, "메모": "; ".join(issues),
                "코드 품목명": r["품목"],
                "후보": [(code, r["품목"])] if code else hw_candidates(code_df, r["품목"]),
                "_hw_item": r["품목"],
            }
        if len(exact) > 1 and not force_code:
            names = " / ".join(hw.loc[i, "품목"] for i in exact[:4])
            return {
                "원본 입력": raw.strip(), "선택된 구분": division, "AI 분석 품목": p.left,
                "입력된 규격": "", "자동 보완된 규격": "", "내부 최종 규격": "",
                "수량": p.qty, "수량 단위": p.unit, "규격 결정 근거": "사용자 확인 필요",
                "매칭 상태": "확인 필요", "품목코드": "", "단가": None,
                "메모": f"같은 이름의 철물 품목이 여러 건: {names}",
                "코드 품목명": "",
                "후보": [(str(hw.loc[i, "품목코드"]), hw.loc[i, "품목"]) for i in exact if str(hw.loc[i, "품목코드"]).strip()],
            }
    issues: list[str] = []
    notes: list[str] = []      # 확인 필요는 아니지만 알려줄 내용
    basis: dict[str, str] = {}
    entered = spec_str(p.t, p.w, p.l) or (fmt(p.l) and f"길이 {fmt(p.l)}") or ""

    t, w, l = p.t, p.w, p.l
    # MDF 3T·4.5T는 원래 고밀도 제품(코드에는 그냥 MDF로 등록): '고밀도'를 적어도 같은 코드·단가로 처리
    mdf_t = t if t is not None else (p.amb[0] if len(p.amb) == 1 else None)
    if re.search(r"(?i)MDF", p.name) and mdf_t in (3.0, 4.5) and "고밀도" in p.name:
        p.name = re.sub(r"\s+", " ", p.name.replace("고밀도", " ")).strip()
        notes.append("MDF 3T·4.5T는 기본이 고밀도 — 일반 MDF 코드로 처리")
    for k, v in (("두께", t), ("폭", w), ("길이", l)):
        if v is not None:
            basis[k] = "사용자 직접 입력"

    # 프로필
    prof = None
    hits = match_profiles(p.name, division, profiles)
    if len(hits) > 1:
        issues.append("여러 규격 프로필이 동시에 해당됨: " + ", ".join(h["품목종류"] for h in hits))
    elif len(hits) == 1:
        prof = hits[0]

    changeable = str(prof["변경가능항목"]).split(";") if prof is not None else []
    allowed_t = [float(x) for x in str(prof["허용두께"]).split(";") if x.strip()] if prof is not None else []

    # 두께인지 불명확한 숫자 (예: 오꾸메 17.5)
    amb_hard: list[float] = []
    if p.amb:
        if prof is not None and "두께" in changeable and t is None and len(p.amb) == 1:
            t = p.amb[0]
            basis["두께"] = "사용자 직접 입력"
            entered = (entered + " " if entered else "") + f"{fmt(t)}(두께로 해석)"
        elif prof is not None:
            issues.append(f"숫자 {', '.join(fmt(a) for a in p.amb)}이(가) 두께/길이 중 무엇인지 불명확")
        else:
            amb_hard = list(p.amb)     # 아연피스 38MM, 윙피스 45 → 품목 이름에 그 숫자가 있어야 함

    # 승인된 규격 변환 규칙
    t_input = t  # 변환 전 두께: 단가표는 판매 기준 규격(예: 17.5T)으로 되어 있을 수 있다
    excl: list[str] = []
    excl_always: list[str] = []
    alias: dict[str, str] = {}
    for _, r in rules.iterrows():
        if (str(r["승인여부"]).strip().upper() == "Y" and _kw(r) in p.name.lower()
                and str(r["별칭입력"]).strip() not in ("", "nan")):
            alias[str(r["별칭입력"]).strip()] = str(r["별칭변환"]).strip()
    eff_name = re.sub(r"\s+", "", p.name + " " + " ".join(v for k, v in alias.items() if k in p.name))
    for _, r in rules.iterrows():
        if str(r["승인여부"]).strip().upper() != "Y" or _kw(r) not in p.name.lower():
            continue
        for tok in str(r["제외토큰"]).split(";"):
            tok = tok.strip()
            if not tok or tok == "nan":
                continue
            always = tok.startswith("!")
            tok = tok.lstrip("!")
            core = re.sub(r"\s+", "", tok.strip("()[]/ "))
            if always or core not in eff_name:
                excl.append(tok)
                if always:
                    excl_always.append(tok)
        ti, to = _num(r["두께입력"]), _num(r["두께변환"])
        if ti is not None and to is not None and t == ti:
            t = to
            basis["두께"] = "승인된 규격 변환 규칙"

    user_dims = {"두께": t, "폭": w, "길이": l}
    typed_all = all(v is not None for v in (t, w, l))
    seq_in = ([t, w, l] if typed_all
              else [w, l] if (t is None and w is not None and l is not None)
              else [t, w] if (t is not None and w is not None and l is None) else None)
    auto_filled: dict[str, float] = {}

    # 프로필 기본값 보완 (승인 + 자동보완 허용인 경우만)
    if prof is not None and str(prof["자동보완허용"]).upper() == "Y":
        for key, col in (("두께", "기본두께"), ("폭", "기본폭"), ("길이", "기본길이")):
            dv = _num(prof[col])
            if user_dims[key] is None and dv is not None:
                auto_filled[key] = dv
                basis[key] = "승인된 기본 규격 프로필"
    if prof is not None and "두께" in changeable and t is None and "두께" not in auto_filled:
        if len(allowed_t) > 1:
            issues.append(f"두께 누락 (가능: {', '.join(fmt(a) for a in allowed_t)}T) — 임의 선택 안 함")
    if t is not None and allowed_t and t not in allowed_t:
        issues.append(f"{fmt(t)}T는 프로필 허용 두께({', '.join(fmt(a) for a in allowed_t)}T)에 없음")

    fw = w if w is not None else auto_filled.get("폭")
    fl = l if l is not None else auto_filled.get("길이")
    ft = t if t is not None else auto_filled.get("두께")
    if prof is not None and auto_filled and all(v is not None for v in (ft, fw, fl)):
        seq_in = [ft, fw, fl]     # 프로필 기본 규격까지 채워지면 그 규격 순서 그대로 찾는다 (다루끼 30*30*3600)

    # 품목코드 후보 (선택한 구분 안에서만)
    code, code_name = "", ""
    status = "확인 필요"
    tokens = re.findall(r"\([^)]*\)|[^\s()]+", p.name)
    tokens_alt = [[tk, a] if (a := alias.get(tk) or alias.get(tk.strip("()[]"))) else tk for tk in tokens]
    pool = code_df if force_code else code_df[code_df["구분"].isin([division, "*"])]
    hard = [x for x in (t, w, l) if x is not None] + amb_hard
    soft = [x for x in (auto_filled.get("두께"), auto_filled.get("폭"), auto_filled.get("길이")) if x is not None]
    # ① 단가표↔품목코드 대조표(기준)에서 먼저 찾는다
    via_map = False
    cands: list[int] = []
    if tokens and price_df is not None and "_code" in price_df.columns:
        pp0 = price_df[price_df["구분"] == division]
        pp0 = pp0.assign(_type=pp0["_type"].fillna("") if "_type" in pp0 else "", _code=pp0["_code"].fillna(""))
        mp = price_rows(
            pp0, tokens, tokens_alt, t_input,
            t if t is not None else auto_filled.get("두께"),
            w if w is not None else auto_filled.get("폭"),
            l if l is not None else auto_filled.get("길이"), excl, typed_all)
        codes = set()
        for i in mp:
            cs = set(str(pp0.loc[i, "_code"]).split("|")) - {""}
            codes = codes | cs if cs else codes | {"?"}   # 코드가 없는 행이 섞이면 확정하지 않는다
        if "?" not in codes and len(codes) > 1:
            # 한 단가 행에 코드가 여러 개(예: 풀MLH와 라왕합판이 같은 가격)면 입력한 이름과 맞는 코드만 남긴다
            def _name_ok(c):
                sub = pool[pool["품목코드"].astype(str) == c]
                return bool(find_candidates(sub, tokens_alt, [], [])) if not sub.empty else False
            codes = {c for c in codes if _name_ok(c)} or codes
        if len(codes) == 1 and "?" not in codes:
            hit = [i for i in pool.index if str(pool.loc[i, "품목코드"]) == next(iter(codes))]
            if len(hit) == 1:
                cands, via_map = hit, True
                issues[:] = [x for x in issues if not x.startswith("숫자")]
    # ② 대조표에 없으면 코드 파일의 이름으로 찾는다
    cond_hidden: list[int] = []
    approx_used = False
    is_pin = bool(re.fullmatch(r"(?i)\s*[A-Z]{0,3}-?\d{2,4}[A-Z]?\s*", p.name)) or "타카" in p.name
    if not via_map:
        approx_used = False
        for approx in (False, True):
            pre = find_candidates(pool, tokens_alt, hard, soft, seq_in, approx) if tokens else []
            pre = [i for i in pre if not any(x in str(pool.loc[i, "_text"]) for x in excl_always)]
            cands = [i for i in pre if not any(x in str(pool.loc[i, "_text"]) for x in excl)]
            cond_hidden = pre if (pre and not cands) else []
            if is_pin and len(cands) > 1 and not re.search(r"(?i)제일|jitool", p.name):
                # 타카핀은 브랜드를 안 적으면 갑을이 기본 (갑을 제품이 없으면 그대로)
                gab = [i for i in cands if "갑을" in str(pool.loc[i, "_text"])]
                cands = gab or cands
            if cands or cond_hidden:
                approx_used = approx
                break

    cand_list: list[tuple[str, str]] = []
    forced = False
    if force_code:     # 사용자가 후보에서 직접 고른 품목
        hit = [i for i in pool.index if str(pool.loc[i, "품목코드"]) == force_code]
        if hit:
            cands, cond_hidden, via_map, approx_used, forced = hit[:1], [], False, False, True
            issues[:] = []

    if not tokens and not forced:
        issues.append("품목명을 찾지 못함")
    elif not cands and cond_hidden:
        cand_list = [(str(pool.loc[i, "품목코드"]), str(pool.loc[i, "_text"])) for i in cond_hidden[:30]]
        shown = " / ".join(f"{pool.loc[i, '품목코드']}({pool.loc[i, '_text']})" for i in cond_hidden[:4])
        issues.append(f"기본 품목이 없고 변형 품목만 있음 — 직접 선택 필요: {shown}")
    elif not cands:
        status = "미등록"
        cand_list = suggest_similar(pool, p.name)
        # 기본 규격(예: 합판 4×8)으로 채운 폭·길이 때문에 못 찾은 경우: 같은 두께의 다른 규격 코드를 먼저 보여 준다
        same_t = []
        if soft and (w is None or l is None):
            same_t = [i for i in find_candidates(pool, tokens_alt, hard, [], None, False)
                      if not any(x in str(pool.loc[i, "_text"]) for x in excl_always + list(excl))]
        if same_t:
            st_list = [(str(pool.loc[i, "품목코드"]), str(pool.loc[i, "_text"])) for i in same_t[:10]]
            cand_list = st_list + [c for c in cand_list if c not in st_list]
            shown = " / ".join(f"{c}({n})" for c, n in st_list[:4])
            issues.append(f"기본 규격({fmt(fw)}×{fmt(fl)}) 코드 없음 — 같은 두께 다른 규격만 있음, 선택 필요: {shown}")
        else:
            other = code_df[~code_df["구분"].isin([division, "*"])]
            oc = find_candidates(other, tokens_alt, hard, soft)
            hint = f" (참고: 다른 구분에 유사 품목 {len(oc)}건 — 자동 매칭 안 함)" if oc else ""
            issues.append(f"'{division}' 품목코드에 없음{hint}")
    elif len(cands) > 1:
        cand_list = [(str(pool.loc[i, "품목코드"]), str(pool.loc[i, "_text"])) for i in cands[:30]]
        shown = " / ".join(f"{pool.loc[i, '품목코드']}({pool.loc[i, '_text']})" for i in cands[:4])
        issues.append(f"후보 {len(cands)}건 — 직접 선택 필요: {shown}")
    else:
        row = pool.loc[cands[0]]
        code, code_name = str(row["품목코드"]), str(row["_text"])
        cand_list = [(code, code_name)]
        # 미송 반봉 등 ERP 코드에는 특수문자(U+F8F7)가 실제로 들어 있으므로 그대로 사용 (ERP 내보내기 파일로 확인)
        _, ct, cw, cl, _ = extract_spec(code_name)
        if not re.search(r"\d\s*[*xX×]\s*\d", code_name.split("|")[-1]):
            ct = cw = cl = None        # 규격 표기가 없는 품목(본드 205 등)은 숫자를 규격으로 보지 않는다
        typed_vals = [v for v in (ft, fw, fl) if v is not None]   # 사용자가 적었거나 프로필로 정해진 값
        # 프로필/입력으로 못 채운 규격은 DB의 유일 규격으로 보완 (우선순위 4)
        for key, cur, cv in (("두께", ft, ct), ("폭", fw, cw), ("길이", fl, cl)):
            if cur is None and cv is not None:
                if key == "두께":
                    ft = cv
                elif key == "폭":
                    fw = cv
                else:
                    fl = cv
                basis[key] = "내부 DB의 유일한 규격"
        new_spec = ((ct if ct is not None else ft), (cw if cw is not None else fw), (cl if cl is not None else fl))
        if any(v not in (ct, cw, cl) for v in typed_vals):
            # 입력한 규격과 정확히 같은 품목이 없어 가장 가까운 코드 규격을 사용 (예: 14.5 → 15, 3*6 → 910×1820)
            for key, old, cv in (("두께", ft, ct), ("폭", fw, cw), ("길이", fl, cl)):
                if cv is not None and old is not None and old != cv:
                    basis[key] = "근사 규격(가장 가까운 코드)"
            if new_spec != (ft, fw, fl):
                notes.append(f"입력 {'×'.join(fmt(v) for v in typed_vals)} → 코드 규격 {spec_str(*new_spec)}로 근사 적용")
        ft, fw, fl = new_spec      # 최종 규격은 항상 코드(승인된 DB) 규격
        status = "매칭"

    if p.qty is None:
        issues.append("수량을 찾지 못함")
    if hw_part and len(hw_part) > 1 and status != "매칭":
        issues.append("철물 후보: " + " / ".join(hw.loc[i, "품목"] for i in hw_part[:5]))

    # 단가 (구분별 단가표: 철물도 같은 시트에 구분과 함께 올리면 동일 로직으로 조회)
    price, price_note = None, ""
    if status == "매칭" and not issues:
        if price_df is None or price_df.empty:
            price_note = "단가표 없음"
        else:
            pp = price_df[price_df["구분"] == division]
            if "_type" not in pp.columns:
                pp = pp.assign(_type="")
            pp = pp.assign(_type=pp["_type"].fillna(""))
            pc = price_rows(pp, tokens, tokens_alt, t_input, ft, fw, fl, excl, typed_all)
            if "_code" in pp.columns and code:
                # 품목코드가 정해졌으면 같은 코드의 단가 행으로 좁히거나(여러 건), 찾는다(없을 때)
                # 철물 단가 행은 _pcode가 비어 있으므로(_code만 있음) 둘 다 본다
                def has(i):
                    cs = set()
                    for c in ("_pcode", "_code"):
                        if c in pp.columns and not pd.isna(pp.loc[i, c]):
                            cs |= set(str(pp.loc[i, c]).split("|"))
                    return code in cs
                by_code = [i for i in pp.index if has(i)]
                if by_code:
                    # 대조표에 이 코드로 연결된 단가 행이 있으면 그 행을 우선 (이름이 비슷한 다른 행보다)
                    pc = [i for i in pc if has(i)] or by_code
            vals = {(None if pd.isna(pp.loc[i, "_price"]) else int(pp.loc[i, "_price"])) for i in pc}
            if len(vals) == 1 and None not in vals:
                price = vals.pop()
            elif not pc:
                price_note = "단가표에 단가 없음 — 단가는 빈칸으로 출력"
            elif None in vals:
                price_note = "단가표에 숫자 단가 없음(별도문의·0원) — 단가는 빈칸으로 출력"
            else:
                price_note = "단가 후보가 여러 건이라 단가는 빈칸으로 출력"

    if issues:
        basis_txt = "사용자 확인 필요"
        final_status = status if status == "미등록" else "확인 필요"
    else:
        basis_txt = " · ".join(f"{k}: {v}" for k, v in basis.items()) or "사용자 직접 입력"
        if via_map:
            basis_txt += " · 품목코드: 단가표 대조표"
        if forced:
            basis_txt += " · 품목: 사용자 선택"
        final_status = "확정" if price is not None else "단가 확인 필요"
        if price_note:
            issues.append(price_note)

    return {
        "원본 입력": raw.strip(),
        "선택된 구분": division,
        "AI 분석 품목": p.name,
        "입력된 규격": entered,
        "자동 보완된 규격": spec_str(auto_filled.get("두께"), auto_filled.get("폭"), auto_filled.get("길이"))
        if auto_filled else "",
        "내부 최종 규격": spec_str(ft, fw, fl) if not issues or status == "매칭" else "",
        "수량": p.qty,
        "수량 단위": p.unit or (str(prof["기본수량단위"]) if prof is not None else ""),
        "규격 결정 근거": basis_txt,
        "매칭 상태": final_status,
        "품목코드": code,
        "단가": price,
        "메모": "; ".join(issues + notes),
        "코드 품목명": code_name,
        "후보": cand_list,
    }


def _apply_container_conversion(res: dict, hw: pd.DataFrame | None) -> dict:
    """철물 단가는 낱개(철물표의 기본 단위, 개/갑/롤 등) 기준이다.
    박스·묶음·단으로 입력하면 비고의 입수(예: 박스/25개)로 낱개 수량으로 환산한다."""
    unit = str(res.get("수량 단위") or "")
    if unit not in ("박스", "묶음", "단") or hw is None or hw.empty:
        return res
    code = str(res.get("품목코드") or "")
    rows = hw[hw["품목코드"] == code] if code else hw.iloc[0:0]
    if rows.empty:
        rows = hw[hw["품목"] == res.get("AI 분석 품목")]
    if rows.empty:
        return res  # 철물이 아님 (예: 루바 3단)
    import hardware_prices as hp

    pack = hp.pack_info(rows.iloc[0]["비고"])
    memo = [res["메모"]] if res.get("메모") else []
    if pack and pack[0] == unit and res.get("수량") is not None:
        qty = res["수량"] * pack[1]
        memo.append(f"{fmt(res['수량'])}{unit} → {fmt(qty)}{pack[2]} 환산 (단가는 {pack[2]}당)")
        res.update({"수량": qty, "수량 단위": pack[2]})
    else:
        memo.append(f"'{unit}' 입수를 철물표 비고에서 찾지 못함 — 낱개 수량으로 직접 입력 필요")
        res["매칭 상태"] = "확인 필요"
        res["규격 결정 근거"] = "사용자 확인 필요"
    res["메모"] = "; ".join(memo)
    return res


def analyze_line(raw: str, division: str, profiles: pd.DataFrame, code_df: pd.DataFrame,
                 price_df: pd.DataFrame | None, rules: pd.DataFrame | None = None,
                 hw: pd.DataFrame | None = None, force_code: str = "") -> dict:
    brand = None
    for _, b in BRANDS:
        if re.search(rf"(?<![A-Za-z]){b}(?![A-Za-z])", raw):
            brand = b
            raw = re.sub(rf"\s*(?<![A-Za-z]){b}(?![A-Za-z])", "", raw).strip()
    pdf = price_df
    others = [b for _, b in BRANDS if b != brand]
    if pdf is not None and not pdf.empty:
        if brand:
            # 적은 제품의 단가 행만 남긴다 (다른 제품명이 적힌 행은 뺌)
            pdf = pdf[~pdf["_text"].str.contains("|".join(others), case=False, na=False)]
    res = _apply_container_conversion(
        _analyze_core(raw, division, profiles, code_df, pdf, rules, hw, force_code), hw)
    if brand:
        res["원본 입력"] = f"{res['원본 입력']} ({brand})"
        if res.get("단가") is not None:
            res["메모"] = "; ".join(x for x in (f"{brand} 단가 적용", res.get("메모", "")) if x)
    elif res.get("단가") is None and res.get("품목코드") and pdf is not None and not pdf.empty:
        pp = pdf[(pdf["구분"] == division)]
        hit = pp[pp["_text"].str.contains("LUVIA|ANAIKA", case=False, na=False)]
        if "_code" in pp.columns:
            hit = hit[[res["품목코드"] in str(c).split("|") for c in hit.get("_pcode", hit["_code"]).fillna("")]] \
                if len(hit) and hit.get("_pcode", hit["_code"]).fillna("").str.contains(res["품목코드"], regex=False).any() else hit.iloc[0:0]
        if len(hit) > 1:
            res["메모"] = "LUVIA·ANAIKA 단가가 달라 빈칸 — 단가를 직접 넣거나 제품명(루비아/아나이카)을 적어 주세요"
    res.setdefault("코드 품목명", "")
    res.setdefault("후보", [])
    note = parse_line(raw).note
    if note:
        res["메모"] = "; ".join(x for x in (note, res.get("메모", "")) if x)
    return res


# ---------------------------------------------------------
# 4. 품목코드 / 단가표 로더
# ---------------------------------------------------------
def load_code_db(file) -> pd.DataFrame:
    """품목코드 엑셀 → [품목코드, 구분, _text].
    구분은 시트명 또는 '구분'(분류) 열에서 읽고, 둘 다 없으면 공용('*')으로 취급한다."""
    xl = pd.ExcelFile(file)
    frames = []
    for sh in xl.sheet_names:
        df = xl.parse(sh, dtype=str).fillna("")
        code_col = next((c for c in df.columns if "코드" in str(c)), None)
        name_cols = [c for c in df.columns if any(k in str(c) for k in ("품목명", "품명", "규격"))]
        if code_col is None or not name_cols:
            continue
        div_col = next((c for c in df.columns if str(c).strip() in ("구분", "분류")), None)
        sheet_div = next((d for d in DIVISIONS if d in sh), None)
        out = pd.DataFrame({
            "품목코드": df[code_col].str.strip(),  # ERP 코드에 특수문자(U+F8F7)가 실제로 들어 있음 → 그대로 둔다 ('00000\uf8f70323')
            "_text": df[name_cols].agg(" ".join, axis=1).str.strip(),
        })
        if sheet_div:
            out["구분"] = sheet_div
        elif div_col:
            out["구분"] = df[div_col].str.strip()
        else:
            out["구분"] = "*"  # 구분 정보가 없는 파일 = 구분 공용 코드 (구분은 단가 조회에만 사용)
        frames.append(out[(out["품목코드"] != "") & (out["_text"] != "")])
    if not frames:
        raise ValueError("품목코드 파일에서 [품목코드 열 + 품목명 열]을 찾지 못했습니다.")
    return pd.concat(frames, ignore_index=True)


CODE_FILE = os.path.join(_HERE, "item_codes.xlsx")   # 저장된 품목코드 목록 (순번/품목명/품목코드)


def default_code_file():
    return CODE_FILE if os.path.exists(CODE_FILE) else None


def load_code_map(path: str = os.path.join(_HERE, "price_code_map.csv")) -> pd.DataFrame | None:
    """단가표 행 ↔ 품목코드 대조표 (item_type, name, remark, 품목코드). 없으면 None."""
    try:
        return pd.read_csv(path, dtype=str).fillna("")
    except Exception:
        return None


def load_extra_codes(path: str = os.path.join(_HERE, "extra_codes.csv")) -> pd.DataFrame | None:
    """코드 파일에 없는 품목을 직접 추가하는 목록. 열: 품목코드, 품목명, 구분(비우면 공용)."""
    try:
        d = pd.read_csv(path, dtype=str).fillna("")
    except Exception:
        return None
    d = d[(d["품목코드"].str.strip() != "") & (d["품목명"].str.strip() != "")]
    if d.empty:
        return None
    d = d.assign(_text=d["품목명"].str.strip(), 품목코드=d["품목코드"].str.strip(),
                 구분=d["구분"].replace("", "*") if "구분" in d.columns else "*")
    return d[["품목코드", "구분", "_text"]]


def prepare_price_df(df_gs: pd.DataFrame, code_map: pd.DataFrame | None = None) -> pd.DataFrame:
    """앱의 get_gs_data() 결과 → 구분/_text/_price/_type(/_code)."""
    d = df_gs.copy()
    d["구분"] = d["category"].astype(str).str.strip()
    # 비고(일반/방수/방화, 탑집성, 중국산 등)도 품목을 가르는 정보라 검색 문구에 포함한다
    # 단가표 규격의 소수점을 쉼표로 잘못 적은 경우(4,8x1220x2440) 바로잡아서 비교
    _nm = d["name"].astype(str).str.replace(r"(\d),(\d)(?=\s*[xX×*])", r"\1.\2", regex=True)
    d["_text"] = (d["item_type"].astype(str) + " " + _nm + " "
                  + d["remark"].astype(str)).str.replace(r"\s+", " ", regex=True).str.strip()

    def to_price(v):
        s = str(v).replace(",", "").replace("원", "").strip()
        try:
            v = int(float(s))
            return v if v > 0 else None      # 0원 = 단가 미정 → 빈칸
        except ValueError:
            return None

    d["_price"] = pd.Series([to_price(v) for v in d["price"]], index=d.index, dtype=object)
    d["_type"] = d["item_type"].astype(str).str.strip()
    cols = ["구분", "_text", "_price", "_type"]
    if code_map is not None and not code_map.empty:
        # 시트 글자가 조금 달라도(띄어쓰기·4,8/4.8·x/X/×·비고 수정) 같은 행으로 찾도록 정규화해서 대조
        def nk(v):
            v = str(v).strip().lower()
            v = re.sub(r"(\d),(\d)", r"\1.\2", v)
            v = re.sub(r"[×*]", "x", v)
            return re.sub(r"\s+", "", v)
        lut: dict = {}
        plut: dict = {}       # 단가만 빌려 쓰는 코드 (검색어 칸에 '#단가만')
        hint: dict = {}
        lut2: dict = {}       # 비고가 달라졌을 때 쓰는 (품목, 규격) 대조
        plut2: dict = {}
        for _, r in code_map.iterrows():
            k = (nk(r["item_type"]), nk(r["name"]), nk(r["remark"]))
            k2 = k[:2]
            if "검색어" in code_map.columns and str(r["검색어"]).strip() == "#단가만":
                plut.setdefault(k, []).append(r["품목코드"])
                plut2.setdefault(k2, set()).add(r["품목코드"])
                continue
            lut.setdefault(k, []).append(r["품목코드"])
            lut2.setdefault(k2, set()).add(r["품목코드"])
            if "검색어" in code_map.columns and r["검색어"]:
                hint[k] = r["검색어"]
        keys = [(nk(a), nk(b), nk(c)) for a, b, c in zip(d["item_type"], d["name"], d["remark"])]

        def get(tab, tab2, k):
            if k in tab:
                return tab[k]
            alt = tab2.get(k[:2], set())
            return sorted(alt) if len(alt) == 1 else []
        d["_code"] = ["|".join(dict.fromkeys(get(lut, lut2, k))) for k in keys]
        d["_pcode"] = ["|".join(dict.fromkeys(get(lut, lut2, k) + get(plut, plut2, k))) for k in keys]
        d["_text"] = [(t + " " + hint[k]).strip() if k in hint else t for t, k in zip(d["_text"], keys)]
        cols += ["_code", "_pcode"]
    return d[cols]


# ---------------------------------------------------------
# 5. 대량등록양식 출력
# ---------------------------------------------------------
def to_template_bytes(rows: pd.DataFrame) -> tuple[bytes, str]:
    """rows: 품목코드, 수량, 단가 → 대량등록양식(.xls). xlwt 없으면 .xlsx."""
    data = [
        [LOCATION, r["품목코드"], "", "", "", "", r["수량"], "", "",
         "" if (pd.isna(r["단가"]) or float(r["단가"]) <= 0) else int(r["단가"]), "", "", ""]
        for _, r in rows.iterrows()
    ]
    try:
        import xlwt

        wb = xlwt.Workbook(encoding="utf-8")
        ws = wb.add_sheet("대량등록양식")
        for c, h in enumerate(TEMPLATE_COLS):
            ws.write(0, c, h)
        for r_i, row in enumerate(data, start=1):
            for c, v in enumerate(row):
                if v != "":
                    ws.write(r_i, c, v)
        buf = io.BytesIO()
        wb.save(buf)
        return buf.getvalue(), "xls"
    except ImportError:
        buf = io.BytesIO()
        pd.DataFrame(data, columns=TEMPLATE_COLS).to_excel(buf, index=False, sheet_name="대량등록양식")
        return buf.getvalue(), "xlsx"


# ---------------------------------------------------------
# 6. Streamlit 탭
# ---------------------------------------------------------
def render_bulk_tab(df_gs: pd.DataFrame, conn=None) -> None:
    import streamlit as st

    st.subheader("📝 AI 품목 일괄등록 (품목거래일괄등록 양식 자동 작성)")
    st.caption(f"버전 {VERSION}")

    division = st.radio("① 구분 선택 (필수)", DIVISIONS, index=None, horizontal=True, key="bulk_div")
    code_file = default_code_file()
    # 관리용 설정(품목코드 목록·규격 프로필·변환 규칙·메모 규칙)은 화면에 숨김. 다시 보이려면 SHOW_ADMIN = True
    if SHOW_ADMIN or not code_file:
      with st.expander("품목코드 목록 " + ("(저장된 파일 사용 중)" if code_file else "— 저장된 파일 없음, 업로드 필요"),
                       expanded=not code_file):
        st.caption("저장된 목록: GitHub의 item_codes.xlsx. 품목이 바뀌면 새 엑셀을 같은 이름(item_codes.xlsx)으로 "
                   "GitHub에 올리면 계속 반영됩니다. 아래 업로드는 이번 작업에만 적용됩니다.")
        up = st.file_uploader("다른 품목코드 엑셀로 바꾸기 (이번 작업만)", type=["xls", "xlsx"], key="bulk_code")
        if up is not None:
            code_file = up
    text = st.text_area(
        "② 품목 입력 (한 줄에 하나)", height=160, key="bulk_text",
        placeholder="멀바우 계단재 30T 5개\n오꾸메 17.5 = 3장\n히노끼 루바(유절) 2400 = 3단",
    )

    # 규격 프로필 (Google Sheets 'spec_profiles' 탭이 있으면 사용, 없으면 기본 시드)
    if "bulk_profiles" not in st.session_state:
        prof = SEED_PROFILES.copy()
        if conn is not None:
            try:
                loaded = conn.read(worksheet="spec_profiles", ttl=0)
                if loaded is not None and not loaded.empty and set(PROFILE_COLS) <= set(loaded.columns):
                    prof = loaded[PROFILE_COLS].copy()
            except Exception:
                pass
        st.session_state["bulk_profiles"] = prof
    if SHOW_ADMIN:
      with st.expander("⚙️ 규격 프로필 DB (관리자 승인 규격)"):
        edited = st.data_editor(st.session_state["bulk_profiles"], num_rows="dynamic",
                                use_container_width=True, key="bulk_prof_editor")
        st.session_state["bulk_profiles"] = edited
        if conn is not None and st.button("프로필을 Google Sheets 'spec_profiles' 탭에 저장"):
            try:
                conn.update(worksheet="spec_profiles", data=edited)
                st.success("저장했습니다.")
            except Exception as exc:
                st.error(f"저장 실패 (시트에 spec_profiles 탭을 먼저 만들어 주세요): {exc}")

    if "bulk_rules" not in st.session_state:
        st.session_state["bulk_rules"] = SEED_RULES.copy()
    if SHOW_ADMIN:
      with st.expander("🔁 승인된 규격 변환 규칙 (승인여부=Y 만 적용)"):
        st.session_state["bulk_rules"] = st.data_editor(
            st.session_state["bulk_rules"], num_rows="dynamic",
            use_container_width=True, key="bulk_rules_editor")

    if SHOW_ADMIN:
      with st.expander("📝 입력 메모 규칙"):
        st.text_input("무시할 괄호 메모 (쉼표로 구분)", value=IGNORE_NOTES_DEFAULT, key="bulk_ignore",
                      help="예: (한국목재), (은딱지 제품)처럼 품목이 아닌 설명. (10단), (8자)처럼 숫자+단위 메모는 자동으로 무시합니다.")
        st.caption("‘오크’처럼 숫자 없는 줄 아래의 ‘18= 8’은 ‘오크 집성목 18T = 8’로 읽습니다. 빈 줄에서 끝납니다.")

    ready = bool(division and code_file and text.strip())
    if st.button("🔍 AI 품목 분석", type="primary", disabled=not ready):
        try:
            if hasattr(code_file, "seek"):
                code_file.seek(0)
            code_df = load_code_db(code_file)
        except Exception as exc:
            st.error(f"품목코드 파일을 읽지 못했습니다: {exc}")
            return
        if len(code_df) < 50:
            st.error(
                f"품목코드 파일에서 품목이 {len(code_df)}건만 읽혔습니다. 품목코드 목록 파일이 아닌 것 같습니다 "
                "(품목거래일괄등록 양식이 아니라 ‘품목_및_품목코드_정리.xlsx’ 같은 품목명·품목코드 목록을 올려 주세요)."
            )
            return
        st.caption(f"품목코드 {len(code_df):,}건을 읽었습니다.")
        extra = load_extra_codes()
        if extra is not None:
            code_df = pd.concat([code_df[~code_df["품목코드"].isin(extra["품목코드"])], extra], ignore_index=True)
        price_df = (prepare_price_df(df_gs, load_code_map())
                    if df_gs is not None and not df_gs.empty else None)
        import hardware_prices as hp

        hw, hw_src = hp.load_hardware_any(conn)
        if hw.empty:
            hw = None
            st.caption("철물 단가: 불러오지 못함 (hardware_seed.csv 또는 시트 'hardware' 탭 확인)")
        else:
            st.caption(f"철물 단가: {hw_src} {len(hw)}건 (품목코드 연결 "
                       f"{(hw['품목코드'].astype(str).str.strip() != '').sum()}건)")
            c_rows, p_rows = hp.as_lookup_frames(hw, code_df)
            code_df = pd.concat([code_df[~code_df["품목코드"].isin(c_rows["품목코드"])], c_rows],
                                ignore_index=True)
            price_df = p_rows if price_df is None else pd.concat([price_df, p_rows], ignore_index=True)
        lines = preprocess_lines(text, st.session_state.get("bulk_ignore", IGNORE_NOTES_DEFAULT))
        profs, rules_ = st.session_state["bulk_profiles"], st.session_state["bulk_rules"]
        st.session_state["bulk_ctx"] = dict(division=division, code_df=code_df, price_df=price_df, hw=hw,
                                            profiles=profs, rules=rules_, conn=conn)
        st.session_state["bulk_rows"] = [analyze_line(x, division, profs, code_df, price_df, rules_, hw)
                                         for x in lines]
        st.session_state["bulk_ver"] = st.session_state.get("bulk_ver", 0) + 1

    if st.session_state.get("bulk_rows"):
        _render_bulk_result(st, st.session_state["bulk_rows"])


# ---------------------------------------------------------
# 7. 결과 표 (간단 보기 + 후보 선택)
# ---------------------------------------------------------
def _price_of(r: dict):
    v = r.get("단가")
    return None if v is None or pd.isna(v) or float(v) <= 0 else int(v)


def status_label(r: dict) -> str:
    if r.get("매칭 상태") in ("확정", "단가 확인 필요") and r.get("품목코드") and r.get("수량") is not None \
            and not pd.isna(r.get("수량")):
        return "🟢 확정" if _price_of(r) is not None else "🟢 확정 (단가 없음)"
    return "🔴 미등록" if r.get("매칭 상태") == "미등록" else "🔴 확인 필요"


def expected_item(r: dict) -> str:
    if status_label(r).startswith("🟢"):
        return f"{r['품목코드']} · {r.get('코드 품목명') or r.get('AI 분석 품목')}"
    c = r.get("후보") or []
    if not c:
        return "후보 없음 — 검색해서 선택"
    return f"▶ {c[0][0]} · {c[0][1]}" + (f"  외 {len(c) - 1}건" if len(c) > 1 else "")


def build_view(rows: list[dict]) -> pd.DataFrame:
    recs = []
    for r in rows:
        green = status_label(r).startswith("🟢")
        p = _price_of(r)
        recs.append({
            "선택된 구분": r["선택된 구분"],
            "물품": r["AI 분석 품목"],
            "확정된 규격": r["내부 최종 규격"] if green else "",
            "수량": r["수량"],
            "매칭상태": status_label(r),
            "단가": float(p) if p is not None else None,
            "예상 품목": expected_item(r),
            "후보 보기": False,
        })
    df = pd.DataFrame(recs)
    df["단가"] = df["단가"].astype(float)
    df["수량"] = pd.to_numeric(df["수량"], errors="coerce")
    return df


def _render_bulk_result(st, rows: list[dict]) -> None:
    ctx = st.session_state["bulk_ctx"]
    ver = st.session_state.get("bulk_ver", 0)
    st.caption("🟢 확정(단가 없음 포함)은 출력되고, 🔴는 출력되지 않습니다. 🔴 줄은 맨 오른쪽 ‘후보 보기’를 체크하면 "
               "아래에 후보가 나오고, 고르면 바로 반영됩니다. 단가는 직접 고칠 수 있고 비워 두면 빈칸으로 출력됩니다.")
    if st.session_state.get("bulk_msg"):
        st.info(st.session_state.pop("bulk_msg"))
    view = build_view(rows)
    edited = st.data_editor(
        view, hide_index=True, use_container_width=True, key=f"bulk_editor_{ver}",
        disabled=[c for c in view.columns if c not in ("단가", "후보 보기")],
        column_config={
            "수량": st.column_config.NumberColumn("수량", format="%g"),
            "단가": st.column_config.NumberColumn("단가 (수정 가능)", min_value=0, step=10, format="%d"),
            "후보 보기": st.column_config.CheckboxColumn("후보 보기", help="체크하면 아래에 후보 품목이 나옵니다"),
        },
    )

    # 단가 수정 반영
    changed = False
    for i, r in enumerate(rows):
        v = edited["단가"].iloc[i]
        v = None if pd.isna(v) or float(v) <= 0 else int(v)
        if v != _price_of(r):
            r["단가"] = v
            changed = True
    if changed:
        st.rerun()

    # 후보 선택
    picked = [i for i, v in enumerate(edited["후보 보기"]) if v]
    if picked:
        i = picked[0]
        r = rows[i]
        st.markdown(f"##### 🔎 후보 품목 — {r['원본 입력']}")
        if r.get("메모"):
            st.caption(r["메모"])
        cands = list(r.get("후보") or [])
        kw = st.text_input("목록에 없으면 품목코드 목록에서 검색", key=f"bulk_kw_{ver}_{i}", placeholder="예: 방부목 38*90")
        if kw.strip():
            cands = search_codes(ctx["code_df"], kw, ctx["division"])
        if not cands:
            st.info("보여줄 후보가 없습니다. 위 검색칸에 품목명을 입력해 보세요.")
        else:
            labels = [f"{c} · {n}" for c, n in cands]
            pick = st.radio("품목 선택", labels, index=None, key=f"bulk_pick_{ver}_{i}")
            if pick and st.button("✅ 이 품목으로 확정", type="primary", key=f"bulk_ok_{ver}_{i}"):
                code = pick.split(" · ", 1)[0]
                new = analyze_line(r["원본 입력"], ctx["division"], ctx["profiles"], ctx["code_df"],
                                   ctx["price_df"], ctx["rules"], ctx["hw"], force_code=code)
                if _price_of(new) is None and _price_of(r) is not None:
                    new["단가"] = r["단가"]          # 직접 입력한 단가는 유지
                rows[i] = new
                if r.get("_hw_item") and ctx.get("hw") is not None:
                    import hardware_prices as hp
                    hw = ctx["hw"]
                    if not (hw["품목코드"] == code).any():
                        hw.loc[hw["품목"] == r["_hw_item"], "품목코드"] = code
                        st.session_state["bulk_msg"] = hp.save_mapping(ctx.get("conn"), r["_hw_item"], code)
                st.session_state["bulk_ver"] = ver + 1
                st.rerun()
        if len(picked) > 1:
            st.caption("여러 줄을 체크하면 첫 번째 줄만 표시됩니다.")

    # 출력
    df = pd.DataFrame(rows)
    ok_idx = [i for i, r in enumerate(rows) if status_label(r).startswith("🟢")]
    ok = df.iloc[ok_idx]
    st.write(f"출력 가능 {len(ok)}건 / 제외 {len(df) - len(ok)}건")
    if not ok.empty:
        data, ext = to_template_bytes(ok)
        fname = st.text_input("저장할 파일 이름", value="품목거래일괄등록", key="bulk_fname",
                              help="확장자(.xls)는 자동으로 붙습니다. 예: 12월18일 서준 발주")
        fname = re.sub(r"[\\/:*?\"<>|]+", " ", fname).strip()
        fname = re.sub(rf"\.{ext}$", "", fname, flags=re.I).strip() or "품목거래일괄등록"
        st.download_button(f"📥 {fname}.{ext} 다운로드", data, file_name=f"{fname}.{ext}", type="primary")
    with st.expander("상세 보기 (근거·메모·품목코드)"):
        st.dataframe(df.drop(columns=["후보"], errors="ignore"), hide_index=True, use_container_width=True)
