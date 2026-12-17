"""
SUBMITTED 원가(costing) 엑셀 파일을 읽어서 SUMMARY 차트에 필요한 정보를 추출하는 모듈.

추출 대상 (사용자 지침 기준):
  2. SUBMITTED로 끝나는 파일에서 정보 추출
  3. 파일명 시작 부분: 시즌(S27/F27/S28...) + 7자리 스타일넘버 + 영문 DESCRIPTION
  4. 제출일자/가격은 각 시트의 "CBS + 날짜 + 가격"에서, CM은 좌/우 2개 중 좌측 값 사용
  5. 시트가 2개 초과면 날짜별 비교(표+그래프)
  6. 우측 REMARK(노란 셀) 내용을 요약의 REMARK 란에 반영 + 단계/날짜별 차이점도 함께 기재
"""
import re
import io
import zipfile
import datetime as dt
from dataclasses import dataclass, field
from typing import Optional

import openpyxl

YELLOW_FILLS = {"FFFFFF00", "00FFFF00", "FFFFFF99"}  # 실 사용 노란색 계열

_DRAWING_REL_RE = re.compile(rb'<Relationship [^>]*/>')
_SHEET_RELS_RE = re.compile(r"xl/worksheets/_rels/sheet(\d+)\.xml\.rels$")
_SHEET_XML_RE = re.compile(r"xl/worksheets/(sheet(\d+)\.xml)$")


def _strip_images(file_like):
    """엑셀 파일 안의 이미지(xl/media)와 그 이미지를 그리는 drawing 파츠를 제거한
    새 워크북 바이트를 반환한다. 실패하면 원본을 그대로 반환한다.

    실제 SUBMITTED 파일들은 원단 스와치 사진 등 이미지가 전체 용량의 60~85%를
    차지하는 경우가 많다 (샘플 파일 기준 확인됨). openpyxl은 셀 값만 읽을 때도
    이 이미지들을 전부 메모리에 올려서 파싱하는데, 우리는 텍스트/숫자 값만
    필요하고 이미지는 전혀 쓰지 않으므로, 읽기 전에 이미지 관련 파츠를 통째로
    떼어내면 메모리 사용량과 로딩 시간을 크게 줄일 수 있다 (파일 하나 기준
    테스트에서 3.3MB -> 109KB, 추출 결과는 완전히 동일하게 확인됨). 대용량
    파일(100MB대)을 Streamlit Cloud에 올렸을 때 메모리 부족으로 앱이 죽는
    문제의 주된 원인으로 보인다.

    openpyxl의 read_only=True 모드도 메모리를 아낄 수 있지만, 우리 코드는
    ws.cell(row=, column=)으로 특정 셀을 직접 찾아가는 방식을 여러 군데에서
    쓰는데 read_only 모드는 이런 임의 접근을 할 때마다 시트를 처음부터 다시
    훑어서(순차 접근 전용 구조) 오히려 훨씬 느려지고(테스트에서 수 분 이상
    걸려 타임아웃), 일부 빈 셀은 'column' 속성이 없는 EmptyCell로 나와 코드가
    깨지는 문제도 있어 채택하지 않았다. 이미지만 떼어내는 이 방식은 기존 코드
    구조를 그대로 유지하면서 용량 문제의 실제 원인(이미지)만 제거한다."""
    try:
        src = zipfile.ZipFile(file_like)
        names = set(src.namelist())
        if not any(n.startswith("xl/media/") for n in names):
            return file_like  # 이미지가 없으면 그대로 반환 (불필요한 작업 생략)

        sheet_rels = {n for n in names if _SHEET_RELS_RE.search(n)}
        new_entries = {}
        removed_rids_by_sheet: dict[str, set] = {}

        for relsname in sheet_rels:
            data = src.read(relsname)
            kept = []
            removed_ids = set()
            for m in _DRAWING_REL_RE.finditer(data):
                tag = m.group(0)
                if b'/drawing"' in tag or b'/vmlDrawing"' in tag:
                    idm = re.search(rb'Id="([^"]+)"', tag)
                    if idm:
                        removed_ids.add(idm.group(1).decode())
                else:
                    kept.append(tag)
            sheet_num = _SHEET_RELS_RE.search(relsname).group(1)
            removed_rids_by_sheet[sheet_num] = removed_ids
            new_entries[relsname] = (
                b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                + b"".join(kept) + b"</Relationships>"
            )

        for n in names:
            m = _SHEET_XML_RE.match(n)
            if not m:
                continue
            removed_ids = removed_rids_by_sheet.get(m.group(2))
            if not removed_ids:
                continue
            data = src.read(n)
            for rid in removed_ids:
                rid_b = rid.encode()
                data = re.sub(rb'<drawing r:id="' + re.escape(rid_b) + rb'"\s*/>', b"", data)
                data = re.sub(rb'<legacyDrawing r:id="' + re.escape(rid_b) + rb'"\s*/>', b"", data)
            new_entries[n] = data

        out_buf = io.BytesIO()
        with zipfile.ZipFile(out_buf, "w", zipfile.ZIP_DEFLATED) as out:
            for item in src.infolist():
                if item.filename.startswith("xl/media/") or item.filename.startswith("xl/drawings/"):
                    continue
                out.writestr(item, new_entries.get(item.filename, src.read(item.filename)))
        out_buf.seek(0)
        return out_buf
    except Exception:
        # 뭔가 예상 못한 파일 구조라 실패하면, 그냥 원본으로 평소처럼 진행한다
        # (용량 최적화가 실패해도 기능 자체는 항상 동작해야 하므로).
        try:
            file_like.seek(0)
        except Exception:
            pass
        return file_like

STOPWORDS = re.compile(
    r"^(fab ?trim|fabtrim|fab|trim|updated|update|submitted|submit|v|ver\d*|"
    r"draft|final|rev\d*|revised|p\d+)$",
    re.IGNORECASE,
)

# 시트 탭 이름에 적혀있는 샘플 단계 키워드. 크게 두 종류로 나뉜다:
# - Fit(핏 승인) 단계: P1/P2/P3/P4/P5~ (숫자는 계속 늘어날 수 있음), JSS, PP
# - Market(마켓/양산) 단계: SMS, GTM1, GTM2
# 한 시트 이름에 두 종류가 같이 있으면(예: '1197210-P4-SMS 10.14') 'Fit/Market'
# 형식으로 합쳐서 보여준다 (예: 'P4/SMS').
MARKET_STAGE_KEYWORDS = ["GTM2", "GTM1", "SMS"]
FIT_STAGE_LITERAL_KEYWORDS = ["JSS", "PP"]
_FIT_STAGE_P_RE = re.compile(r"\bP(\d{1,2})\b", re.IGNORECASE)


SEASON_TOKEN_RE = re.compile(r"^[SF]\d{2}$", re.IGNORECASE)  # S27, F27, S28 같은 시즌 표기

# 대문자 경계로 단어를 분리할 때, 브랜드/제품명이라 분리하면 안 되는 예외 단어 목록.
# (예: "FlyLux" -> "Fly Lux"로 잘못 쪼개지는 것을 방지)
PRESERVE_COMPOUND_WORDS = ["FlyLux"]


def _add_word_spacing(text: str) -> str:
    """띄워쓰기가 안 된 Style Description(예: 'SkysummitCapacityShort')에 대문자
    경계를 기준으로 띄워쓰기를 넣어준다 (예: 'Skysummit Capacity Short').
    PRESERVE_COMPOUND_WORDS에 있는 단어는 분리하지 않고 그대로 둔다."""
    if not text:
        return text
    protected = text
    placeholders = {}
    for i, w in enumerate(PRESERVE_COMPOUND_WORDS):
        pattern = re.compile(re.escape(w), re.IGNORECASE)

        def _sub(m, w=w, i=i):
            key = f"\x00{i}\x00"
            placeholders[key] = w
            return key

        protected = pattern.sub(_sub, protected)
    s = re.sub(r"(?<=[a-z])(?=[A-Z])", " ", protected)
    s = re.sub(r"(?<=[A-Za-z])(?=\d)", " ", s)
    s = re.sub(r"(?<=\d)(?=[A-Za-z])", " ", s)
    for key, w in placeholders.items():
        s = s.replace(key, w)
    return s


def _find_earliest_keyword(sheet_name: str, keywords: list) -> tuple:
    """keywords 중 sheet_name 안에서 가장 앞쪽(왼쪽)에 나오는 것을 (키워드, 위치)로 반환.
    하나도 없으면 None."""
    best = None
    for kw in keywords:
        m = re.search(rf"\b{re.escape(kw)}\b", sheet_name, re.IGNORECASE)
        if m and (best is None or m.start() < best[1]):
            best = (kw.upper(), m.start())
    return best


def extract_stage(sheet_name: str) -> str:
    """시트 탭 이름에서 Fit(핏 승인: P1~P5~/JSS/PP) 단계와 Market(마켓/양산:
    SMS/GTM1/GTM2) 단계를 각각 찾는다. 둘 다 있으면(예: '1197210-P4-SMS 10.14')
    'Fit/Market' 형식으로 합쳐서 반환한다 (예: 'P4/SMS'). 한쪽만 있으면 그 값만,
    둘 다 없으면 시트 이름에서 시즌 표기(S27/F27 등)는 제외한 다음 단어를 임시
    라벨로 사용한다."""
    market = _find_earliest_keyword(sheet_name, MARKET_STAGE_KEYWORDS)

    fit_candidates = []
    best_literal = _find_earliest_keyword(sheet_name, FIT_STAGE_LITERAL_KEYWORDS)
    if best_literal:
        fit_candidates.append(best_literal)
    for m in _FIT_STAGE_P_RE.finditer(sheet_name):
        fit_candidates.append((f"P{m.group(1)}", m.start()))
    fit = min(fit_candidates, key=lambda x: x[1]) if fit_candidates else None

    if fit and market:
        return f"{fit[0]}/{market[0]}"
    if fit:
        return fit[0]
    if market:
        return market[0]

    # 못 찾으면 시즌 표기(S27/F27)를 제외한 첫 영문 단어를 임시 라벨로 사용
    for m in re.finditer(r"[A-Za-z]{2,}\d{0,2}", sheet_name):
        token = m.group(0)
        if SEASON_TOKEN_RE.match(token):
            continue
        return token.upper()
    return "ETC"


@dataclass
class StyleInfo:
    season: str
    style_no: str
    description: str
    raw_filename: str


@dataclass
class DateBlock:
    """하나의 컬러웨이(colorway) x 하나의 제출일자 블록.

    좌측(내부)과 우측(오픈/개정) 두 계열의 FOB/CM/MARGIN%을 각각 따로 갖는다.
    내부 MARGIN%는 '1 - (내부 Net 합계 / 오픈 FOB)' 형태의 수식으로 계산되어 있는
    파일이 많아, CM을 수정했을 때도 재계산할 수 있도록 내부 Net 합계(internal_net)도
    함께 저장해둔다."""
    colorway: str
    date: Optional[dt.date]
    date_text: str
    fob: Optional[float]  # 내부(좌측) FOB
    cm: Optional[float]  # 내부(좌측) CM
    cm_right: Optional[float]  # 오픈(우측) CM
    margin: Optional[float]  # 내부(좌측) MARGIN%
    remark: str
    remark_is_yellow: bool
    sheet_name: str
    header_row: int
    cm_row: int
    left_ttl_col: int
    right_ttl_col: int
    diffs: list = field(default_factory=list)  # 이전 날짜 대비 변경점 (문자열 리스트)
    sheet_order: int = 0  # 시트 탭 순서(값이 클수록 최신). 날짜가 같을 때 동점 처리용
    fob_right: Optional[float] = None  # 오픈(우측) FOB
    margin_right: Optional[float] = None  # 오픈(우측) MARGIN% (파일에 없는 경우가 많음)
    internal_net: Optional[float] = None  # 'Net' 행의 내부(좌측) 합계 (CM 포함, 마진 재계산용)
    colorway_source: str = "default"  # 컬러웨이 이름을 어떻게 알아냈는지: 'label'/'keyword'/'default'


def parse_filename(filename: str) -> StyleInfo:
    """파일명에서 시즌 / 7자리 스타일넘버 / DESCRIPTION 을 추출한다.

    예) '1789534333884_S27-1188891_M_FlyLux_Sweatpant-_fabTrim_updated_V-SUBMITTED.xlsx'
        -> season='S27', style_no='1188891', description='M FlyLux Sweatpant'
    """
    base = filename.rsplit("/", 1)[-1]
    base = re.sub(r"\.xlsx?$", "", base, flags=re.IGNORECASE)
    # 맨 앞 타임스탬프 숫자열 제거 (예: 1789534333884_). 단, 스타일번호는 항상
    # 정확히 7자리(+ 아시아핏 접미 영문 한 글자)이므로, 맨 앞이 '7자리(+영문 한 글자)
    # 바로 뒤 구분자'모양이면 이건 타임스탬프가 아니라 스타일번호 그 자체이므로
    # 지우면 안 된다 (예: '1194162_M_RaceDaySinglet...'를 타임스탬프로 오인해서
    # 지워버리면 스타일번호를 통째로 잃어버리는 문제가 있었다).
    base = re.sub(r"^(?!\d{7}[A-Z]?_)\d{6,}_", "", base)

    # 시즌+스타일번호 패턴을 파일명 "맨 앞"에서만 찾지 않고 전체에서 찾는다.
    # 'addded_asia_htF27-1188892A_...'처럼 시즌/스타일 패턴 앞에 구분자 없이
    # 다른 태그가 붙어있는 경우가 있는데, 맨 앞만 보면 매칭에 실패해서 파일명
    # 전체가 그대로 DESCRIPTION으로 들어가 버리는 문제가 있었다.
    # 스타일번호(7자리) 바로 뒤에 구분자 없이 영문 대문자 한 글자가 붙어있으면
    # (예: '1188892A' - 아시아핏 버전 표기) 그 글자까지 스타일번호에 포함해서
    # 잡는다. 'A'가 붙은 스타일과 안 붙은 스타일은 서로 다른 스타일로 취급해야
    # 하기 때문이다.
    m = re.search(r"([SF]\d{2}(?:[-/][SF]\d{2})?)[-_]+(\d{7}[A-Z]?)[_-]*", base)
    if not m:
        # 시즌과 스타일번호가 서로 떨어져 있는 경우(예: 스타일번호가 맨 앞에,
        # 시즌 표기는 설명 뒤쪽에 따로 붙어있는 경우)나, 시즌 표기가 파일명에
        # 전혀 없는 경우를 대비해 시즌/스타일번호를 각각 독립적으로 찾는다.
        season_m = re.search(r"[SF]\d{2}(?:[-/][SF]\d{2})?", base)
        style_m = re.search(r"\d{7}[A-Z]?", base)
        season = season_m.group(0) if season_m else ""
        style_no = style_m.group(0) if style_m else ""

        # 찾아낸 시즌/스타일번호 부분은 DESCRIPTION에 섞여 들어가면 안 되므로
        # base에서 해당 구간만 잘라내고 나머지를 이어붙여 rest를 만든다.
        spans = sorted(s.span() for s in (season_m, style_m) if s)
        rest_parts = []
        pos = 0
        for start, end in spans:
            rest_parts.append(base[pos:start])
            pos = end
        rest_parts.append(base[pos:])
        rest = "".join(rest_parts)
    else:
        season, style_no = m.group(1), m.group(2)
        rest = base[m.end():]

    # 성별 접두어(M/W)가 언더스코어 없이 바로 뒤 대문자 단어에 붙어있는 경우
    # (예: 'MSTMNT3_Woven_Short', 'WSTMNT_Warm_Up_Jacket')를 대비해, 맨 앞의
    # M/W 접두어를 분리해준다. 이렇게 하지 않으면 같은 상품(STMNT Warm Up Jacket)이
    # 성별 인식/그룹핑에서 빠져 따로 떨어져 정렬된다.
    rest = re.sub(r"^([MW])([A-Z]{2,})", r"\1_\2", rest)

    tokens = re.split(r"[_\-\s]+", rest)
    desc_tokens = []
    for tok in tokens:
        if not tok:
            continue
        if STOPWORDS.match(tok):
            break
        desc_tokens.append(tok)
    description = " ".join(desc_tokens).strip()
    # 띄워쓰기가 안 된 채로 붙어있는 단어들(예: 'SkysummitCapacityShort')을
    # 대문자 경계 기준으로 띄워써서, 이미 띄워쓰기 되어있는 동일 상품명과
    # 같은 그룹으로 묶여 정렬될 수 있도록 한다.
    description = _add_word_spacing(description)
    description = re.sub(r"\s+", " ", description).strip()

    return StyleInfo(season=season, style_no=style_no, description=description, raw_filename=filename)


def _cell_fill_rgb(cell) -> Optional[str]:
    try:
        fill = cell.fill
        if fill and fill.fgColor and fill.fgColor.type == "rgb":
            return fill.fgColor.rgb
    except Exception:
        pass
    return None


def _is_yellow(cell) -> bool:
    rgb = _cell_fill_rgb(cell)
    return bool(rgb) and rgb.upper() in YELLOW_FILLS


# 날짜는 'CBS 9/9 $13.92' 처럼 슬래시로 적힌 경우와 'CBS 0909 $13.92' 처럼
# 슬래시 없이 4자리(MMDD)로 적힌 경우가 둘 다 있어 둘 다 인식한다.
CBS_RE = re.compile(r"CBS\s*([0-9]{1,2}/[0-9]{1,2}|[0-9]{4})\D*\$?\s*([0-9]+(?:\.[0-9]+)?)", re.IGNORECASE)


def _find_header_rows(ws):
    """'ITEM' 라벨이 있는 컬럼(D일)과 그 행(header_row)들을 모두 찾는다."""
    headers = []
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=min(ws.max_column, 10)):
        for cell in row:
            if isinstance(cell.value, str) and cell.value.strip().upper() == "ITEM":
                headers.append((cell.row, cell.column))
    return headers


def _ttl_and_remark_cols(ws, header_row: int):
    ttl_cols, remark_cols = [], []
    for cell in ws[header_row]:
        if isinstance(cell.value, str):
            v = cell.value.strip().upper()
            if v == "TTL":
                ttl_cols.append(cell.column)
            elif v == "REMARK":
                remark_cols.append(cell.column)
    ttl_cols.sort()
    remark_cols.sort()
    return ttl_cols, remark_cols


def _find_margin(ws, header_row: int, cbs_row: Optional[int], left_ttl_col: int):
    """블록 최종 합계 행(=CBS가 적힌 행)에서 마진율(%)을 찾는다.
    마진율은 왼쪽(제안가) 블록의 'LOSS' 헤더 열(TTL 바로 왼쪽 열)에, CBS와 같은 행에
    '%' 서식으로 적혀 있다 (예: PP S27 7.14 시트의 H41, H84 등)."""
    if cbs_row is None:
        return None
    loss_col = left_ttl_col - 1
    header_val = ws.cell(row=header_row, column=loss_col).value
    if not (isinstance(header_val, str) and header_val.strip().upper() == "LOSS"):
        # 혹시 열 위치가 다르면 헤더 행에서 TTL 왼쪽에 있는 LOSS 열을 다시 탐색
        loss_col = None
        for c in range(1, left_ttl_col):
            v = ws.cell(row=header_row, column=c).value
            if isinstance(v, str) and v.strip().upper() == "LOSS":
                loss_col = c
        if loss_col is None:
            return None
    cell = ws.cell(row=cbs_row, column=loss_col)
    if not isinstance(cell.value, (int, float)):
        return None
    if "%" not in (cell.number_format or ""):
        return None
    return float(cell.value)


def _find_cm_row(ws, item_col: int, start_row: int, end_row: int):
    for r in range(start_row, end_row + 1):
        v = ws.cell(row=r, column=item_col).value
        if isinstance(v, str) and v.strip().upper() == "CM":
            return r
    return None


def _find_net_row(ws, item_col: int, start_row: int, end_row: int):
    """ITEM 열에 'Net'이라고 적힌 행(내부 합계 행, CM 포함)을 찾는다."""
    for r in range(start_row, end_row + 1):
        v = ws.cell(row=r, column=item_col).value
        if isinstance(v, str) and v.strip().upper() == "NET":
            return r
    return None


STYLE_NO_LEADING_RE = re.compile(r"^\s*(\d{7}[A-Z]?)(?!\d)")


def _sketch_color_col(ws, header_row: int, max_col: int = 8) -> Optional[int]:
    """헤더 행에서 'SKETCH/COLOR' 라벨이 있는 열을 찾는다."""
    for c in range(1, max_col + 1):
        v = ws.cell(row=header_row, column=c).value
        if isinstance(v, str) and "SKETCH" in v.strip().upper():
            return c
    return None


def _declared_style_no(ws, header_row: int) -> Optional[str]:
    """블록의 SKETCH/COLOR 칸(예: '1184056 Trail Bottom ET PRT')맨 앞에 적힌
    7자리 스타일번호를 찾는다. 파일명의 스타일번호와 다르면 그 블록은 잘못 섞여
    들어간 것으로 보고 무시하기 위함.

    S/# 칸에는 'PRINT VERSION OF 1181433', 'REPEAT OF F26-1170233' 처럼 다른
    스타일번호를 참고용으로 언급하는 메모가 적히는 경우가 있어, 그 칸은 보지 않고
    SKETCH/COLOR 칸(숫자로 시작하는 셀)만 확인한다."""
    sc_col = _sketch_color_col(ws, header_row)
    if sc_col is None:
        return None
    for r in range(header_row + 1, header_row + 8):
        v = ws.cell(row=r, column=sc_col).value
        if v is None:
            continue
        m = STYLE_NO_LEADING_RE.match(str(v))
        if m:
            return m.group(1)
    return None


COLORWAY_LABEL_RE = re.compile(r"\bCOLORWAY\s*:\s*(.+)", re.IGNORECASE)


def _colorway_label(ws, header_row: int, end_row: int) -> Optional[str]:
    """블록 안에 'COLORWAY: BLACK', 'COLORWAY: DARK ARUGULA / FROST'처럼 명시적으로
    적힌 컬러웨이 이름이 있으면 그 이름을 그대로 반환한다 (보통 header_row 바로 위,
    J열 즈음에 있다). FlyLux처럼 SOLID/HEATHER만 구분되는 파일과 달리, '같은
    SOLID인데 블랙은 가격이 다르고 다른 컬러는 또 다른 가격'처럼 SOLID 안에서
    색상명으로만 구분되는 여러 컬러웨이가 있는 스타일(CBS 사이트 연동 파일 등)은
    이 명시적 라벨이 있어야 서로 다른 컬러웨이로 정확히 구분할 수 있다. 라벨이
    없으면 None을 반환해서, 호출하는 쪽이 기존 HEATHER/PRINT/SOLID 키워드 추정
    방식으로 넘어가게 한다."""
    for row in ws.iter_rows(min_row=max(1, header_row - 3), max_row=min(end_row, header_row + 6)):
        for cell in row:
            # read_only=True로 열었을 때, 지정한 max_row/max_col 범위가 시트의
            # 실제 데이터 범위(ws.max_row 등)를 넘어서면 openpyxl이 그 빈 칸을
            # 'EmptyCell'로 채워주는데, 이 EmptyCell은 'column'/'row' 속성이 없어서
            # (항상 value=None이라 어차피 아래 isinstance 체크에서 걸러지는 칸인데도)
            # cell.column에 바로 접근하면 AttributeError가 난다. getattr로 안전하게
            # 접근한다 (대용량 파일을 read_only 모드로 열 때 이 문제가 발생했었다).
            if getattr(cell, "column", None) == 1:
                continue
            if isinstance(cell.value, str):
                m = COLORWAY_LABEL_RE.search(cell.value)
                if m:
                    name = re.sub(r"\s+", " ", m.group(1)).strip().upper()
                    if name:
                        return name
    return None


def _colorway_from_block(ws, header_row: int, end_row: int, remark_cols: Optional[list] = None) -> tuple:
    """블록 내 원단 설명(주로 header_row 근처 R열 등)에서 컬러웨이를 추정한다.
    컬러 관련 표기가 전혀 없으면 SOLID로 본다 (PRINT/HEATHER는 항상 별도로
    명시적으로 표기되어 있다는 것이 확인된 규칙).

    'COLORWAY: <이름>'처럼 명시적인 라벨이 있으면 그걸 최우선으로 쓴다
    (_colorway_label 참고). 없을 때만 아래의 HEATHER/PRINT/SOLID 키워드 추정으로
    넘어간다.

    A열(S/#)은 제외하고 읽는다. 이 칸은 '이전 스타일 번호를 참고하라'는 식의
    메모(예: '1181430 M Trail Top ET PRT', 'S27-1182655 W (C/O 1173533)')가
    적혀있는 경우가 있는데, 특히 오래된(과거) 시트에서는 이 메모가 스타일이
    개명/변경되기 전의 옛 제품명을 그대로 담고 있어서, 여기 우연히 'PRT' 같은
    단어가 들어있으면 실제로는 PRINT가 아닌 컬러웨이(SOLID 등)를 PRINT로 잘못
    인식해버린다 — 그러면 최신 시트에서는 정상적으로 SOLID로 묶이는데, 옛
    시트 하나만 엉뚱하게 PRINT로 떨어져 나가 같은 컬러웨이인데도 가짜 컬러웨이
    행이 하나 더 생기는 문제가 있었다. B열(SKETCH/COLOR)은 그대로 둔다 —
    진짜로 PRINT 전용인 스타일(파일명 자체에 PRT가 들어간 경우 등)은 전체
    시트에서 일관되게 B열에 표기되어 있어, 이 신호까지 없애면 반대로 PRINT
    스타일을 SOLID로 잘못 인식하게 된다.

    REMARK 열(J/Q 등)도 키워드 추정 단계에서는 제외한다. REMARK 칸에는
    'Sunjin) Reflective Print - Layout', '2 panels screen print'처럼 로고/공정
    설명에 'print'라는 단어가 들어가는 경우가 있는데, 이건 원단 컬러웨이가
    PRINT라는 뜻이 아니라 프린팅 가공(공정) 이야기라서 그대로 두면 SOLID를
    PRINT로 잘못 인식해버린다. 단, 'COLORWAY: <이름>' 명시적 라벨은 보통 이
    REMARK 칸 근처(J열 등)에 적혀있으므로, 그 라벨을 찾는 _colorway_label은
    REMARK 열을 그대로 보고, 여기 키워드 블롭 추정 단계에서만 제외한다.

    반환값은 (컬러웨이 이름, 신뢰도) 튜플이다. 신뢰도는 'label'(명시적
    COLORWAY: 라벨), 'keyword'(HEATHER/PRINT 키워드 신호 있음), 'default'(아무
    신호도 없어 그냥 SOLID로 기본 처리한 것) 중 하나다. 'default'는 신뢰도가
    낮아서, 같은 파일 안에서 다른 시트는 명시적 라벨을 쓰는데 이 블록만 라벨이
    없는 경우 호출하는 쪽(parse_submitted_workbook)에서 '구분 불가'로 보고
    걸러낼 수 있도록 구분해둔다."""
    explicit = _colorway_label(ws, header_row, end_row)
    if explicit:
        return explicit, "label"
    skip_cols = {1} | set(remark_cols or [])
    texts = []
    for row in ws.iter_rows(min_row=max(1, header_row - 3), max_row=min(end_row, header_row + 6)):
        for cell in row:
            # _colorway_label과 같은 이유로 getattr로 안전하게 접근한다.
            if getattr(cell, "column", None) in skip_cols:
                continue
            if isinstance(cell.value, str):
                texts.append(cell.value)
    blob = " ".join(texts).upper()
    if "HEATHER" in blob:
        return "HEATHER", "keyword"
    if re.search(r"\bPRINT\b", blob) or re.search(r"\bPRT\b", blob):
        return "PRINT", "keyword"
    if "SOLID" in blob:
        return "SOLID", "keyword"
    return ("SOLID" if header_row < end_row else "COLOR 2"), "default"


def parse_date_text(date_text: str, fallback_year: Optional[int] = None) -> Optional[dt.date]:
    text = date_text.strip()
    m = re.match(r"^(\d{1,2})/(\d{1,2})$", text)
    if m:
        month, day = int(m.group(1)), int(m.group(2))
    else:
        # 슬래시 없이 'MMDD' 4자리로 적힌 경우 (예: '0909' -> 9/9, '0916' -> 9/16)
        m2 = re.match(r"^(\d{2})(\d{2})$", text)
        if not m2:
            return None
        month, day = int(m2.group(1)), int(m2.group(2))
    year = fallback_year or dt.date.today().year
    try:
        return dt.date(year, month, day)
    except ValueError:
        return None


def parse_sheet(ws, sheet_name: str, style_no: str):
    """워크시트 하나에서 컬러웨이별 DateBlock 리스트를 뽑는다.

    반환: (blocks, skip_notes) - skip_notes 는 파일명과 다른 스타일번호가 적혀 있어
    무시한 블록에 대한 안내 메시지 리스트."""
    blocks = []
    skip_notes = []
    header_rows = [r for r, c in _find_header_rows(ws)]
    if not header_rows:
        return blocks, skip_notes

    header_rows.sort()
    for idx, hr in enumerate(header_rows):
        item_col = 4  # 'ITEM' 은 통상 D열
        # 마지막 블록이면 시트의 맨 마지막 행까지 포함해야 하므로 ws.max_row + 1을 써서
        # 아래에서 (next_hr - 1)로 계산되는 블록의 끝 행이 ws.max_row 자체가 되도록 한다.
        # (CBS/마진%이 시트의 맨 마지막 행에 적혀있는 경우가 있어, 이 부분이 한 칸
        # 모자라게 계산되면 CBS/마진%를 못 찾는 문제가 있었다)
        next_hr = header_rows[idx + 1] if idx + 1 < len(header_rows) else ws.max_row + 1

        declared = _declared_style_no(ws, hr)
        if declared and style_no and declared != style_no:
            skip_notes.append(
                f"[{sheet_name}] 시트 내 스타일번호({declared})가 파일명 스타일번호({style_no})와 달라 해당 블록을 무시했습니다."
            )
            continue

        ttl_cols, remark_cols = _ttl_and_remark_cols(ws, hr)
        if not ttl_cols:
            continue
        left_ttl, right_ttl = ttl_cols[0], ttl_cols[-1]
        left_remark = remark_cols[0] if remark_cols else None
        right_remark = remark_cols[-1] if remark_cols else None

        cm_row = _find_cm_row(ws, item_col, hr + 1, next_hr - 1)
        if cm_row is None:
            continue

        cm_left = ws.cell(row=cm_row, column=left_ttl).value
        cm_right = ws.cell(row=cm_row, column=right_ttl).value if right_ttl != left_ttl else None

        remark_cell = ws.cell(row=cm_row, column=right_remark) if right_remark else None
        remark_text = remark_cell.value if remark_cell and isinstance(remark_cell.value, str) else ""
        remark_yellow = _is_yellow(remark_cell) if remark_cell is not None else False

        # CBS 날짜/가격 검색 (해당 블록 범위 내에서) - 찾은 행 번호도 함께 기억해둔다
        # (마진%이 CBS와 같은 행, 즉 그 블록의 최종 합계 행에 함께 적혀있기 때문)
        date_text, fob, cbs_row = "", None, None
        for row in ws.iter_rows(min_row=hr, max_row=next_hr - 1, max_col=ws.max_column):
            for cell in row:
                if isinstance(cell.value, str):
                    m = CBS_RE.search(cell.value)
                    if m:
                        date_text = m.group(1)
                        cbs_row = cell.row
                        try:
                            fob = float(m.group(2))
                        except ValueError:
                            fob = None
                        break
            if date_text:
                break

        margin = _find_margin(ws, hr, cbs_row, left_ttl)

        # 내부(좌측)/오픈(우측) FOB, MARGIN%을 각각 따로 읽는다.
        # FOB는 CBS 문구 옆 숫자보다 해당 행의 실제 셀 값이 더 정확하므로, 있으면 그걸 우선 사용한다.
        fob_right = None
        if cbs_row is not None:
            left_cell_val = ws.cell(row=cbs_row, column=left_ttl).value
            if isinstance(left_cell_val, (int, float)):
                fob = float(left_cell_val)
            if right_ttl != left_ttl:
                right_cell_val = ws.cell(row=cbs_row, column=right_ttl).value
                if isinstance(right_cell_val, (int, float)):
                    fob_right = float(right_cell_val)

        margin_right = _find_margin(ws, hr, cbs_row, right_ttl) if right_ttl != left_ttl else None

        # 내부 Net 합계(=CM 포함 내부 비용 합계) - CM을 수정했을 때 내부 MARGIN%을
        # '1 - ((내부Net - 기존CM + 새CM) / 오픈FOB)' 식으로 재계산할 수 있도록 저장해둔다.
        net_row = _find_net_row(ws, item_col, hr + 1, next_hr - 1)
        internal_net = None
        if net_row is not None:
            v = ws.cell(row=net_row, column=left_ttl).value
            if isinstance(v, (int, float)):
                internal_net = float(v)

        colorway, colorway_source = _colorway_from_block(ws, hr, next_hr - 1, remark_cols=remark_cols)
        # 같은 시트에 같은 컬러웨이가 중복되면 구분자 추가. '#숫자' 접미사를 뗀
        # 원래 이름 기준으로 개수를 세야 한다 (그냥 b.colorway와 비교하면, 이미
        # '#2'가 붙은 블록은 더 이상 원래 이름과 안 맞아서 세 번째 중복부터
        # '#3'이 아니라 다시 '#2'가 되어버려 서로 다른 블록인데 이름이 겹치는
        # 문제가 있었다).
        raw_colorway = colorway
        same_base_count = sum(
            1 for b in blocks if re.sub(r"\s*#\d+$", "", b.colorway) == raw_colorway
        )
        if same_base_count:
            colorway = f"{raw_colorway} #{same_base_count + 1}"

        blocks.append(
            DateBlock(
                colorway=colorway,
                date=None,
                date_text=date_text,
                fob=fob,
                cm=cm_left if isinstance(cm_left, (int, float)) else None,
                cm_right=cm_right if isinstance(cm_right, (int, float)) else None,
                margin=margin,
                remark=remark_text.strip() if remark_text else "",
                remark_is_yellow=remark_yellow,
                sheet_name=sheet_name,
                header_row=hr,
                cm_row=cm_row,
                left_ttl_col=left_ttl,
                right_ttl_col=right_ttl,
                fob_right=fob_right,
                margin_right=margin_right,
                internal_net=internal_net,
                colorway_source=colorway_source,
            )
        )
    return blocks, skip_notes


def _blocks_structurally_compatible(ws_a, ws_b, header_row_a: int, header_row_b: int, sample_rows: int = 10) -> bool:
    """두 블록이 같은 템플릿(행 배열)인지 대략 확인. ITEM/Detail 라벨 열이 서로 다른
    버전(예: 옛 P1/P2/P3 라운드 시트)이면 행 정렬이 어긋나 오탐 diff가 나오므로 걸러낸다."""
    matches, total = 0, 0
    for offset in range(1, sample_rows + 1):
        va = ws_a.cell(row=header_row_a + offset, column=4).value
        vb = ws_b.cell(row=header_row_b + offset, column=4).value
        if va is None and vb is None:
            continue
        total += 1
        if isinstance(va, str) and isinstance(vb, str) and va.strip().lower() == vb.strip().lower():
            matches += 1
        elif va == vb:
            matches += 1
    if total == 0:
        return True
    return (matches / total) >= 0.6


def _header_name_map(ws, header_row: int, max_col: int = 20):
    """헤더 행에서 {(열이름, L/R): 열번호} 매핑을 만든다. CIF 열을 기준으로
    왼쪽(제안가) / 오른쪽(실제/개정가) 블록을 구분해서, 두 시트의 컬럼 배치가
    (K/L 열 유무 등으로) 달라도 '같은 이름의 같은 쪽 열'끼리 비교할 수 있게 한다."""
    names = {}
    cif_col = None
    for c in range(1, max_col + 1):
        v = ws.cell(row=header_row, column=c).value
        if isinstance(v, str) and v.strip().upper() == "CIF" and cif_col is None:
            cif_col = c
    for c in range(1, max_col + 1):
        v = ws.cell(row=header_row, column=c).value
        if isinstance(v, str) and v.strip():
            side = "R" if (cif_col and c >= cif_col) else "L"
            names[(v.strip().upper(), side)] = c
    return names


def _diff_block_cells(ws_a, ws_b, header_row_a: int, header_row_b: int, end_row_a: int):
    """같은 컬러웨이 블록에서 노란색 & 값이 달라진 셀만 비교. 컬럼 이름(헤더) 기준으로
    매칭하여, 두 시트의 열 배치가 달라도 정확히 대응되는 항목끼리 비교한다."""
    if not _blocks_structurally_compatible(ws_a, ws_b, header_row_a, header_row_b):
        return None  # 구조가 달라 비교 불가

    map_a = _header_name_map(ws_a, header_row_a)
    map_b = _header_name_map(ws_b, header_row_b)
    common_keys = set(map_a) & set(map_b)
    # REMARK 열은 별도 로직(remark 필드)에서 이미 다루므로 diff 노이즈에서 제외
    common_keys = {k for k in common_keys if k[0] not in ("REMARK",)}

    diffs = []
    max_row_offset = end_row_a - header_row_a
    for offset in range(1, max_row_offset + 1):
        r_a = header_row_a + offset
        r_b = header_row_b + offset
        label = None
        for c in (4, 5, 3):  # D=ITEM, E=Detail, C=FABRIC
            v = ws_a.cell(row=r_a, column=c).value
            if isinstance(v, str) and v.strip():
                label = v.strip()
                break
        for name, side in common_keys:
            c_a, c_b = map_a[(name, side)], map_b[(name, side)]
            cell_a = ws_a.cell(row=r_a, column=c_a)
            cell_b = ws_b.cell(row=r_b, column=c_b)
            va, vb = cell_a.value, cell_b.value
            if va == vb:
                continue
            if not (_is_yellow(cell_a) or _is_yellow(cell_b)):
                continue
            if va is None and vb is None:
                continue
            tag = "개정" if side == "R" else "제안"
            diffs.append((f"{label or f'row{r_a}'} ({name.title()}/{tag})", va, vb))
    return diffs


def parse_submitted_workbook(path: str, filename_for_parsing: Optional[str] = None):
    """SUBMITTED 워크북 전체를 파싱해서 컬러웨이별 시간순 DateBlock 리스트를 반환.

    반환: (style_info, {colorway: [DateBlock, ...(날짜 오름차순)]}, skip_notes)
    """
    fname = filename_for_parsing or path
    style_info = parse_filename(fname)

    # 이미지(원단 스와치 사진 등)는 우리가 쓰지 않는데도 파일 용량의 대부분을
    # 차지하는 경우가 많아서, 읽기 전에 미리 떼어낸다 (_strip_images 참고).
    # 대용량 파일 업로드 시 메모리 부족으로 앱이 죽는 문제의 주된 원인이었다.
    wb = openpyxl.load_workbook(_strip_images(path), data_only=True)
    # 시트 탭 순서: 관찰된 실제 파일들은 "최신 -> 과거" 순으로 탭이 나열되어 있어
    # 역순으로 뒤집으면 과거->최신 시간 순서에 근접한다 (값이 클수록 최신/더 왼쪽 탭).
    # CBS 날짜가 비어있는 중간 협상 단계 시트가 있어 날짜만으로는 완전한 정렬이 어렵고,
    # 같은 날짜가 겹치는 경우의 동점 처리 기준으로도 사용한다.
    sheet_order = {name: idx for idx, name in enumerate(reversed(wb.sheetnames))}

    # 파일명에 시즌 표기가 전혀 없는 경우(예: '1193722A-_M_Skysummit_...'), 시트 탭
    # 이름(예: 'GTM2 S28-11.12')에서 시즌을 찾아 보완한다. 탭은 맨 왼쪽이 최신이므로
    # 맨 왼쪽 탭부터 순서대로 찾아서 가장 최근 제출 시점의 시즌을 쓴다.
    if not style_info.season:
        for sheet_name in wb.sheetnames:
            m = re.search(r"[SF]\d{2}", sheet_name)
            if m:
                style_info.season = m.group(0).upper()
                break

    all_blocks_by_colorway: dict[str, list[DateBlock]] = {}
    all_skip_notes: list[str] = []
    all_blocks_flat: list[DateBlock] = []

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        blocks, skip_notes = parse_sheet(ws, sheet_name, style_info.style_no)
        all_skip_notes.extend(skip_notes)
        for b in blocks:
            b.sheet_order = sheet_order.get(sheet_name, 0)
            all_blocks_flat.append(b)

    # 이 파일이 'COLORWAY: <이름>' 명시적 라벨 방식을 쓰는 파일인지 확인한다
    # (CBS 사이트 연동 파일 등 최근 템플릿에서 도입된 방식). 이런 파일은 최신
    # 시트에서는 라벨로 컬러웨이를 정확히 구분하지만, 라벨이 도입되기 전의
    # 옛 시트(SMS/PI 등)는 라벨이 없어 구분 신호가 전혀 없는 채로 그냥 기본값
    # 'SOLID'로 처리된다. 이 '구분 불가' 블록을 그대로 두면, 최신 시트에는 없는
    # 가짜 'SOLID' 컬러웨이 행이 하나 더 생겨서 옛(SMS 등) 데이터가 최신인 것처럼
    # 섞여 나오는 문제가 있었다. 그래서 파일 안에 라벨 방식 블록이 하나라도
    # 있으면, 신호가 전혀 없는 'default' 블록은 무시하고 경고만 남긴다.
    uses_label_convention = any(b.colorway_source == "label" for b in all_blocks_flat)
    for b in all_blocks_flat:
        if uses_label_convention and b.colorway_source == "default":
            all_skip_notes.append(
                f"[{b.sheet_name}] 컬러웨이를 구분할 신호(COLORWAY 라벨 등)가 없어 "
                f"해당 블록을 무시했습니다 (다른 시트는 COLORWAY 라벨을 쓰는 파일입니다)."
            )
            continue
        # normalize colorway name: strip numbering suffix used only for
        # within-sheet de-dup and merge back for cross-sheet grouping
        base_colorway = re.sub(r"\s*#\d+$", "", b.colorway)
        all_blocks_by_colorway.setdefault(base_colorway, []).append(b)

    # 날짜 파싱 및 정렬 (날짜가 있으면 날짜 우선, 없으면 시트 탭 순서로 보완;
    # 날짜가 같으면 시트 탭 순서(sheet_order)가 더 큰 쪽=더 왼쪽/최신 탭이 뒤로 온다)
    for colorway, blocks in all_blocks_by_colorway.items():
        for b in blocks:
            b.date = parse_date_text(b.date_text) if b.date_text else None
        blocks.sort(key=lambda b: (b.date or dt.date.min, b.sheet_order))

    # 단계별 차이점(diff) 계산 - 같은 컬러웨이 내 시간순으로 인접한 시트를 비교하고,
    # CBS 날짜가 없는 중간 단계의 변경점은 다음 확정(날짜 있는) 단계에 함께 모아 기재한다.
    for colorway, blocks in all_blocks_by_colorway.items():
        pending_notes: list[str] = []
        for i in range(1, len(blocks)):
            prev_b, cur_b = blocks[i - 1], blocks[i]
            if prev_b.sheet_name != cur_b.sheet_name:
                try:
                    ws_prev = wb[prev_b.sheet_name]
                    ws_cur = wb[cur_b.sheet_name]
                    end_row = prev_b.cm_row + 35  # 블록이 대략 CM행 기준 위아래 40행 내
                    diffs = _diff_block_cells(ws_prev, ws_cur, prev_b.header_row, cur_b.header_row, end_row)
                    if diffs is None:
                        pending_notes.append(f"[{prev_b.sheet_name}→{cur_b.sheet_name}] ⚠ 구조가 달라 자동 비교 생략 (직접 확인 필요)")
                    else:
                        for label, va, vb in diffs[:8]:
                            pending_notes.append(f"{label}: {va} -> {vb}")
                except Exception:
                    pass
            if cur_b.date and cur_b.fob is not None:
                cur_b.diffs = pending_notes
                pending_notes = []
        # 마지막까지 확정 안 된 변경점이 남아있으면 마지막 블록에 붙여준다
        if pending_notes and blocks:
            blocks[-1].diffs = (blocks[-1].diffs or []) + pending_notes

    return style_info, all_blocks_by_colorway, all_skip_notes
