"""해외주식(증권계좌) 입출금내역 → 세무사랑 일반전표 엑셀업로드 변환기.

증권사마다 입출금내역 엑셀 형식이 달라서 열 위치를 하드코딩하지 않는다:
  1) 열 이름 동의어 사전으로 헤더 행을 자동 탐지 (거래일자/적요/입금액/출금액/환율 …)
  2) '거래유형 분류'와 '계정과목 매핑'은 별도 규칙파일(전표규칙.xlsx)에서 읽는다.
     → 직원/사무실마다 계정과목이 달라도 규칙파일만 고치면 됨.
  3) 세무사랑 '엑셀자료일반전표전송' 서식 파일을 --template 으로 주면
     그 서식의 헤더(년도월일/구분/코드/계정과목/…)를 읽어 그대로 채워 넣는다.

사용법:
    python stock_voucher.py --init [규칙파일경로]          # 기본 규칙파일 생성
    python stock_voucher.py 입출금내역.xlsx [내역2.xls ...]
        [--rules 전표규칙.xlsx] [--template 엑셀자료일반전표전송.xls]
        [--out 출력.xls(x)] [--from YYYYMMDD --to YYYYMMDD]

출력: 전표업로드 시트(세무사랑 업로드용) + 미분류 시트(규칙에 안 걸린 거래
— 반드시 확인) + 제외 시트(규칙상 전표 제외 거래) + 요약 시트.
분류 안 된 거래는 전표를 만들지 않고 미분류로 뺀다.

미래에셋류 형식 대응 메모:
  - 매수는 '매수입고'(주식만 이동) + '매수출금'(현금 이동) 두 행 → 현금이 움직인
    행만 전표 대상(현금 0원 행은 자동 제외).
  - 현금 행에 환율이 0인 경우가 많음 → 같은 (일자,처리시각) 짝 행 → 같은 일자
    순으로 환율을 보충. 배당처럼 환율이 '단가' 열에 있는 행(수량 0)도 인식.
  - RP재투자 같은 내부거래는 거래유형 '제외'로 분류하면 전표에서 빠진다.
"""
from __future__ import annotations

import argparse
import re
import sys
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path

import xlrd
from openpyxl import Workbook, load_workbook

# ──────────────────────────────────────────────────────────────
# 입력(증권계좌 내역) 열 이름 동의어 — 규칙파일 '열이름' 시트로 추가 가능
# 순서 중요: 먼저 나온 필드가 열을 선점한다.
# ──────────────────────────────────────────────────────────────
COLUMN_SYNONYMS: dict[str, list[str]] = {
    "거래일자": ["거래일자", "거래일", "거래일시", "매매일자", "체결일자", "체결일",
                 "국내체결일", "일자", "날짜"],
    "적요":     ["적요", "거래내용", "거래내역", "거래명", "거래종류", "처리내용",
                 "거래유형", "입출금구분", "내용"],
    "종목명":   ["종목명", "상품명", "종목"],
    "종목번호": ["종목번호", "종목코드", "단축코드", "티커"],
    "통화":     ["통화코드", "통화구분", "거래통화", "통화", "화폐"],
    "환율":     ["적용환율", "체결환율", "기준환율", "환율"],
    "입금액":   ["입금액", "입금금액", "예수금입금"],
    "출금액":   ["출금액", "출금금액", "예수금출금"],
    "원화금액": ["원화환산금액", "원화거래금액", "원화정산금액", "원화금액"],
    "외화입출금액": ["외화입출금액"],
    "입출금액": ["입출금액"],
    "외화금액": ["외화거래금액", "외화정산금액", "외화금액"],
    "거래금액": ["거래금액", "정산금액", "거래대금", "발생금액", "금액"],
    "수수료":   ["매매수수료", "수수료"],
    "세금":     ["제세금합", "제세금액", "제세금", "거래세", "원천징수세액", "세금", "세액"],
    "수량":     ["수량", "체결수량"],
    "단가":     ["단가", "체결단가"],
    "시각":     ["처리시각", "거래시각", "체결시각"],
    "상대고객명": ["상대고객명", "상대명", "의뢰인명"],
}

# 부분일치 오인 방지: 열 이름에 이 단어가 있으면 해당 필드로 매칭하지 않음
NEGATIVE_HINTS: dict[str, list[str]] = {
    "입금액":   ["입출", "외화"],
    "출금액":   ["입출", "외화"],
    "입출금액": ["외화"],
    "거래금액": ["외화", "원화"],
    "수수료":   ["율", "률"],
    "종목명":   ["번호", "코드"],
    "환율":     [],
}

# 세무사랑 일반전표 서식(--template) 헤더 인식용 동의어
OUTPUT_SYNONYMS: dict[str, list[str]] = {
    "년도월일": ["년도월일", "년월일", "일자년월일"],
    "연도":     ["연도", "년도", "회계연도", "년"],
    "월":       ["월"],
    "일":       ["일"],
    "일자":     ["전표일자", "일자", "날짜", "거래일자"],
    "전표번호": ["전표번호", "전표NO", "번호"],
    "구분":     ["차대구분", "대차구분", "구분"],
    "거래처코드": ["거래처코드", "거래처번호"],
    "거래처명": ["거래처명", "거래처"],
    "계정코드": ["계정과목코드", "계정코드", "코드"],
    "계정과목": ["계정과목명", "계정과목", "계정명"],
    "적요":     ["적요내용", "적요명", "적요"],
    "차변금액": ["차변금액", "차변"],
    "대변금액": ["대변금액", "대변"],
    "금액":     ["금액"],          # 차/대 열이 없고 금액 단일 열인 서식용
}

OUTPUT_NEGATIVE_HINTS: dict[str, list[str]] = {
    "적요":   ["코드"],
    "구분":   ["현장", "거래처", "카드", "증빙"],
    "금액":   ["카드", "코드"],
    "일":     ["카드", "코드"],
}

KRW_NAMES = {"", "KRW", "원", "₩", "원화"}
EXCLUDE_TYPE = "제외"              # 이 거래유형으로 분류되면 전표를 만들지 않음

DEFAULT_RULES_NAME = "전표규칙.xlsx"


# ──────────────────────────────────────────────────────────────
# 공용 유틸
# ──────────────────────────────────────────────────────────────
def _norm(s) -> str:
    """열 이름 비교용 정규화: 공백/줄바꿈/괄호내용 제거."""
    s = re.sub(r"_x000D_", "", str(s or ""))
    s = re.sub(r"\([^)]*\)", "", s)
    return re.sub(r"\s+", "", s)


def _num(v) -> float:
    """'1,234', '(500)', '-' 등 섞인 금액 셀 → float."""
    if v is None or isinstance(v, bool):
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("원", "")
    if not s or s in {"-", "—", "."}:
        return 0.0
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    try:
        x = float(s)
    except ValueError:
        return 0.0
    return -x if neg else x


def _parse_date(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)) and 20000 < float(v) < 80000:   # 엑셀 날짜 일련번호
        return (datetime(1899, 12, 30) + timedelta(days=float(v))).date()
    digits = re.sub(r"\D", "", str(v or ""))
    if len(digits) >= 8:
        try:
            return date(int(digits[:4]), int(digits[4:6]), int(digits[6:8]))
        except ValueError:
            return None
    return None


def _clean_code(v) -> str:
    """계정코드 셀 → '103' (103.0 같은 float 방지)."""
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return str(v or "").strip()


def read_book(path) -> list[tuple[str, list[list]]]:
    """엑셀(.xls/.xlsx) → [(시트명, 값 2차원배열)]. 날짜셀은 datetime으로 변환."""
    path = Path(path)
    if path.suffix.lower() == ".xls":
        book = xlrd.open_workbook(str(path))
        out = []
        for sh in book.sheets():
            rows = []
            for r in range(sh.nrows):
                row = []
                for c in range(sh.ncols):
                    cell = sh.cell(r, c)
                    if cell.ctype == xlrd.XL_CELL_DATE:
                        row.append(xlrd.xldate.xldate_as_datetime(cell.value, book.datemode))
                    else:
                        row.append(cell.value)
                rows.append(row)
            out.append((sh.name, rows))
        return out
    wb = load_workbook(path, data_only=True, read_only=True)
    out = []
    for ws in wb.worksheets:
        out.append((ws.title, [list(r) for r in ws.iter_rows(values_only=True)]))
    wb.close()
    return out


def map_columns(row, synonyms, negatives=None) -> dict[str, int]:
    """헤더 행 하나에서 필드→열번호 매핑. 완전일치 우선, 부분일치 보조."""
    negatives = negatives or {}
    cells = [_norm(x) for x in row]
    colmap: dict[str, int] = {}
    used: set[int] = set()
    for exact in (True, False):
        for f, syns in synonyms.items():
            if f in colmap:
                continue
            bad = negatives.get(f, [])
            for i, cell in enumerate(cells):
                if i in used or not cell:
                    continue
                if any((cell == s) if exact else (s in cell) for s in syns):
                    if not exact and any(b in cell for b in bad):
                        continue
                    colmap[f] = i
                    used.add(i)
                    break
    return colmap


def detect_header(rows, synonyms, require, negatives=None, scan=50):
    """위쪽 scan행 중 매핑 점수가 가장 높은 행을 헤더로. (행번호, 매핑) 반환."""
    best = (None, {}, 0)
    for i, row in enumerate(rows[:scan]):
        m = map_columns(row, synonyms, negatives)
        if not all(any(f in m for f in grp) for grp in require):
            continue
        if len(m) > best[2]:
            best = (i, m, len(m))
    return best[0], best[1]


# ──────────────────────────────────────────────────────────────
# 규칙파일
# ──────────────────────────────────────────────────────────────
@dataclass
class ClassifyRule:
    priority: float
    target: str        # 적요 | 종목명 | 모두
    include: list[str]
    exclude: list[str]
    direction: str     # 입금 | 출금 | 무관
    txn_type: str


@dataclass
class MapLine:
    side: str          # 차변 | 대변
    code: str
    account: str
    source: str        # 금액원천 식: 금액 / 수수료 / 금액+수수료 …
    partner_code: str
    partner_name: str
    memo_fmt: str


@dataclass
class Rules:
    classify: list[ClassifyRule] = field(default_factory=list)
    mapping: dict[str, list[MapLine]] = field(default_factory=dict)
    settings: dict[str, str] = field(default_factory=dict)

    def setting(self, key, default=""):
        return str(self.settings.get(key, default)).strip() or default


def _split_kw(s) -> list[str]:
    return [w.strip() for w in str(s or "").replace("，", ",").split(",") if w.strip()]


def load_rules(path) -> Rules:
    rules = Rules()
    for name, rows in read_book(path):
        key = _norm(name)
        if "거래유형" in key:
            for r in rows[1:]:
                if len(r) < 6 or not str(r[5] or "").strip():
                    continue
                rules.classify.append(ClassifyRule(
                    priority=_num(r[0]) or 9999,
                    target=str(r[1] or "적요").strip(),
                    include=_split_kw(r[2]),
                    exclude=_split_kw(r[3]),
                    direction=str(r[4] or "무관").strip(),
                    txn_type=str(r[5]).strip(),
                ))
        elif "계정매핑" in key:
            for r in rows[1:]:
                if len(r) < 5 or not str(r[0] or "").strip():
                    continue
                t = str(r[0]).strip()
                if t[0] in "★※#":          # 안내문 행은 건너뜀
                    continue
                rules.mapping.setdefault(t, []).append(MapLine(
                    side=str(r[1] or "").strip(),
                    code=_clean_code(r[2]),
                    account=str(r[3] or "").strip(),
                    source=str(r[4] or "금액").strip() or "금액",
                    partner_code=_clean_code(r[5]) if len(r) > 5 else "",
                    partner_name=str(r[6] or "").strip() if len(r) > 6 else "",
                    memo_fmt=str(r[7] or "").strip() if len(r) > 7 else "",
                ))
        elif "설정" in key:
            for r in rows[1:]:
                if len(r) >= 2 and str(r[0] or "").strip():
                    rules.settings[str(r[0]).strip()] = "" if r[1] is None else str(r[1]).strip()
        elif "열이름" in key:
            for r in rows[1:]:
                if len(r) >= 2 and str(r[0] or "").strip() and str(r[1] or "").strip():
                    f, syn = str(r[0]).strip(), _norm(r[1])
                    if f in COLUMN_SYNONYMS and syn:
                        COLUMN_SYNONYMS[f].insert(0, syn)
    rules.classify.sort(key=lambda x: x.priority)
    return rules


# ──────────────────────────────────────────────────────────────
# 거래 추출
# ──────────────────────────────────────────────────────────────
@dataclass
class Txn:
    src: str           # 파일명[시트]
    row_no: int        # 원본 행 번호(1-base)
    date: date
    memo: str
    item: str          # 종목명
    item_code: str     # 종목번호(티커)
    counterparty: str  # 상대고객명
    currency: str
    fx_rate: float
    amount: float      # 원화 환산 현금이동액(항상 양수)
    fee: float
    tax: float
    direction: str     # 입금 | 출금 | ""
    raw: list
    warn: str = ""
    txn_type: str = ""


def extract_transactions(src_label, rows, colmap) -> list[Txn]:
    """헤더 아래 행들 → 거래 목록. 현금 이동이 0인 행(입고/출고 등)은 제외.

    외화 현금 행에 환율이 없으면 같은 (일자,처리시각) → 같은 일자의 다른 행에서
    보충한다(미래에셋류: 환율이 짝이 되는 입고/출고 행에만 찍히는 형식 대응).
    """
    def get(row, f):
        i = colmap.get(f)
        return row[i] if i is not None and i < len(row) else None

    hdr_i = colmap["_header_row"]
    raw = []
    fx_rows = []        # 환율 보충 색인 — 전표 대상이 아닌 행(입고/출고)의 환율도 쓴다
    for i, row in enumerate(rows[hdr_i + 1:], start=hdr_i + 2):
        d = _parse_date(get(row, "거래일자"))
        if d is None:                       # 합계행/빈행/반복 헤더 등
            continue
        memo = str(get(row, "적요") or "").strip()
        deposit, withdraw = abs(_num(get(row, "입금액"))), abs(_num(get(row, "출금액")))
        krw_cash = abs(_num(get(row, "입출금액")))
        f_cash = abs(_num(get(row, "외화입출금액")))
        tr_amt = _num(get(row, "거래금액"))
        krw_override = abs(_num(get(row, "원화금액")))
        foreign_amt = abs(_num(get(row, "외화금액")))
        fee, tax = abs(_num(get(row, "수수료"))), abs(_num(get(row, "세금")))
        currency = str(get(row, "통화") or "").strip().upper()
        fx = _num(get(row, "환율"))
        qty, price = _num(get(row, "수량")), _num(get(row, "단가"))
        tm = str(get(row, "시각") or "").strip()
        # 배당·환전류: 환율이 '단가' 열에 찍히는 형식(수량 0) 대응
        if fx <= 0 and qty == 0 and price > 0 and currency not in KRW_NAMES:
            fx = price
        if fx > 0:
            fx_rows.append((d, tm, i, fx))

        # 현금 이동액/방향 결정 (열 구성이 다른 형식들을 우선순위로 흡수)
        amount, direction, is_foreign = 0.0, "", False
        has_cash_cols = "입출금액" in colmap or "외화입출금액" in colmap

        def _already_krw(a):     # 외화금액 열과 값이 다르면 이미 원화로 적힌 형식
            return foreign_amt and abs(a - foreign_amt) > 0.005 * foreign_amt

        if deposit or withdraw:
            amount = deposit or withdraw
            direction = "입금" if deposit else "출금"
            is_foreign = currency not in KRW_NAMES and not _already_krw(amount)
        elif has_cash_cols:
            # 입출금액 계열 열이 있는 형식은 그 열만 현금으로 신뢰.
            # (매도'출고' 행처럼 거래금액만 찍힌 행은 현금이 아님 — 짝 '입금' 행이 따로 있음)
            if krw_cash:
                amount = krw_cash          # '입출금액' 열은 원화 현금
            elif f_cash:
                amount, is_foreign = f_cash, True
        elif tr_amt:
            amount = abs(tr_amt)
            if tr_amt < 0:
                direction = "출금"
            is_foreign = currency not in KRW_NAMES and not _already_krw(amount)
        elif krw_override:
            amount = krw_override
        if not amount:
            continue                        # 현금 이동 없는 행(입고/출고 등)은 전표 대상 아님
        if krw_override:
            amount, is_foreign = krw_override, False

        if not direction:                   # 적요 문구로 방향 추정
            has_in = ("입금" in memo) or ("입고" in memo)
            has_out = ("출금" in memo) or ("출고" in memo)
            if has_in != has_out:
                direction = "입금" if has_in else "출금"

        raw.append(dict(
            row_no=i, d=d, memo=memo, tm=tm,
            item=str(get(row, "종목명") or "").strip(),
            item_code=str(get(row, "종목번호") or "").strip(),
            counterparty=str(get(row, "상대고객명") or "").strip(),
            currency=currency, fx=fx, is_foreign=is_foreign,
            amount=amount, fee=fee, tax=tax, direction=direction, row=list(row),
        ))

    txns = []
    for r in raw:
        fx, warn = r["fx"], ""
        if r["is_foreign"] and fx <= 0:
            same_time = [x[3] for x in fx_rows if (x[0], x[1]) == (r["d"], r["tm"])]
            same_date = sorted((abs(x[2] - r["row_no"]), x[3]) for x in fx_rows if x[0] == r["d"])
            if same_time:
                fx = same_time[0]
            elif same_date:
                fx = same_date[0][1]
                warn = f"환율을 같은 날짜 다른 행({fx})에서 추정 — 확인 요망"
            else:
                warn = f"외화({r['currency']})인데 환율 없음 — 금액이 외화 그대로임"
        amount, fee, tax = r["amount"], r["fee"], r["tax"]
        if r["is_foreign"] and fx > 0:
            amount, fee, tax = amount * fx, fee * fx, tax * fx
        txns.append(Txn(
            src=src_label, row_no=r["row_no"], date=r["d"], memo=r["memo"],
            item=r["item"], item_code=r["item_code"], counterparty=r["counterparty"],
            currency=r["currency"], fx_rate=fx if r["is_foreign"] else 0.0,
            amount=round(amount), fee=round(fee), tax=round(tax),
            direction=r["direction"], raw=r["row"], warn=warn,
        ))
    return txns


def classify(txn: Txn, rules: Rules) -> str:
    for r in rules.classify:
        text = {"적요": txn.memo, "종목명": txn.item}.get(r.target, f"{txn.memo} {txn.item}")
        if r.include and not any(k in text for k in r.include):
            continue
        if r.exclude and any(k in text for k in r.exclude):
            continue
        if r.direction in ("입금", "출금") and txn.direction and txn.direction != r.direction:
            continue
        return r.txn_type
    return ""


# ──────────────────────────────────────────────────────────────
# 전표 생성
# ──────────────────────────────────────────────────────────────
@dataclass
class VoucherLine:
    date: date
    no: int            # 전표번호(일자별 순번, 같은 거래는 같은 번호)
    side: str          # 차변 | 대변
    code: str
    account: str
    partner_code: str
    partner_name: str
    memo: str
    debit: int
    credit: int
    txn: Txn


def _fmt(tmpl: str, t: Txn) -> str:
    """적요/거래처 서식 채우기: {적요} {종목명} {종목번호} {통화} {환율} {일자} {상대고객명}."""
    s = tmpl.format_map(defaultdict(str, 적요=t.memo, 종목명=t.item, 종목번호=t.item_code,
                                    통화=t.currency, 환율=t.fx_rate or "",
                                    일자=t.date.isoformat(), 상대고객명=t.counterparty))
    return re.sub(r"\s+", " ", s).strip()


def eval_source(expr: str, txn: Txn) -> tuple[int, str]:
    """금액원천 식 평가: '금액', '수수료', '금액+수수료', '금액-세금' 등."""
    values = {"금액": txn.amount, "수수료": txn.fee, "세금": txn.tax}
    total, warn = 0.0, ""
    for sign, name in re.findall(r"([+-]?)\s*([^+\-\s]+)", expr):
        if name not in values:
            warn = f"금액원천 '{name}' 인식 불가(금액/수수료/세금만 가능)"
            continue
        total += -values[name] if sign == "-" else values[name]
    return round(total), warn


def build_vouchers(txns: list[Txn], rules: Rules):
    lines, problems = [], []
    counters: dict[date, int] = {}
    default_fmt = rules.setting("적요서식기본", "{적요} {종목명}")
    for t in txns:
        maps = rules.mapping.get(t.txn_type)
        if not maps:
            problems.append((t, f"거래유형 '{t.txn_type}'의 계정매핑 없음"))
            continue
        counters[t.date] = counters.get(t.date, 0) + 1
        no = counters[t.date]
        debit_sum = credit_sum = 0
        made = []
        for m in maps:
            amt, warn = eval_source(m.source, t)
            if warn:
                problems.append((t, warn))
            if amt == 0:
                continue                    # 수수료/세금 0원 라인은 자동 생략
            is_debit = m.side.startswith("차")
            made.append(VoucherLine(
                date=t.date, no=no, side="차변" if is_debit else "대변",
                code=m.code, account=m.account,
                partner_code=_fmt(m.partner_code, t) if "{" in m.partner_code else m.partner_code,
                partner_name=_fmt(m.partner_name, t)[:30] if "{" in m.partner_name
                             else m.partner_name[:30],
                memo=_fmt(m.memo_fmt or default_fmt, t),
                debit=amt if is_debit else 0, credit=0 if is_debit else amt,
                txn=t,
            ))
            debit_sum += amt if is_debit else 0
            credit_sum += 0 if is_debit else amt
        if debit_sum != credit_sum:
            problems.append((t, f"대차 불일치: 차변 {debit_sum:,} ≠ 대변 {credit_sum:,}"))
        if t.warn:
            problems.append((t, t.warn))
        lines.extend(made)
    return lines, problems


# ──────────────────────────────────────────────────────────────
# 출력
# ──────────────────────────────────────────────────────────────
def line_fields(vl: VoucherLine, rules: Rules) -> dict[str, object]:
    deb_val = rules.setting("차변구분값", "3")
    crd_val = rules.setting("대변구분값", "4")
    gubun = deb_val if vl.side == "차변" else crd_val
    if gubun.isdigit():
        gubun = int(gubun)
    return {
        "년도월일": int(vl.date.strftime("%Y%m%d")),
        "연도": vl.date.year, "월": vl.date.month, "일": vl.date.day,
        "일자": vl.date.strftime("%Y-%m-%d"),
        "전표번호": vl.no, "구분": gubun,
        "계정코드": int(vl.code) if vl.code.isdigit() else vl.code,
        "계정과목": vl.account,
        "거래처코드": vl.partner_code or None, "거래처명": vl.partner_name or None,
        "적요": vl.memo,
        "차변금액": vl.debit or None, "대변금액": vl.credit or None,
        "금액": vl.debit or vl.credit,
    }


# 서식 파일이 없을 때 기본 출력 (세무사랑 '엑셀자료 일반전표전송' v1.2 열 배치)
DEFAULT_OUT_HEADER = [
    ("년도월일(숫자8)", "년도월일"), ("구분(숫자1)", "구분"), ("코드", "계정코드"),
    ("계정과목", "계정과목"), ("거래처코드", "거래처코드"), ("거래처명", "거래처명"),
    ("적요코드", None), ("적요명", "적요"), ("금액", "금액"),
]


def load_template(path):
    """세무사랑 서식 파일에서 (헤더 위 행들, 헤더행, 필드→열 매핑) 읽기."""
    for _, rows in read_book(path):
        hi, colmap = detect_header(
            rows, OUTPUT_SYNONYMS, negatives=OUTPUT_NEGATIVE_HINTS,
            require=[("년도월일", "월", "일자"), ("계정코드", "계정과목")])
        if hi is not None:
            return rows[:hi], rows[hi], colmap
    raise SystemExit(f"서식 파일에서 전표 헤더(년도월일/구분/코드 …)를 찾지 못했습니다: {path}")


def _save_wb(wb: Workbook, out_path: Path) -> Path:
    """xlsx 저장. 확장자가 .xls면 xlwt로 변환 저장(세무사랑 구서식 대응)."""
    out_path = Path(out_path)
    if out_path.suffix.lower() == ".xls":
        try:
            import xlwt
        except ImportError:
            out_path = out_path.with_suffix(".xlsx")
            print(f"※ xlwt 미설치 — .xlsx로 저장합니다(필요시 pip install xlwt): {out_path.name}")
            wb.save(out_path)
            return out_path
        book = xlwt.Workbook()
        for ws in wb.worksheets:
            sh = book.add_sheet(ws.title[:31])
            for ri, row in enumerate(ws.iter_rows(values_only=True)):
                for ci, v in enumerate(row):
                    if v is not None:
                        sh.write(ri, ci, v)
        book.save(str(out_path))
        return out_path
    wb.save(out_path)
    return out_path


def write_output(out_path, lines, unclassified, excluded, problems, rules, template=None):
    wb = Workbook()
    ws = wb.active
    ws.title = "전표업로드"

    if template:
        pre_rows, header, colmap = template
        for r in pre_rows:
            ws.append(list(r))
        ws.append(list(header))
        ncol = len(header)
        for vl in lines:
            f = line_fields(vl, rules)
            row = [None] * ncol
            for name, ci in colmap.items():
                if ci < ncol and f.get(name) is not None:
                    row[ci] = f[name]
            ws.append(row)
    else:
        ws.append([h for h, _ in DEFAULT_OUT_HEADER])
        for vl in lines:
            f = line_fields(vl, rules)
            ws.append([f.get(k) if k else None for _, k in DEFAULT_OUT_HEADER])

    def txn_row(t, reason):
        return [t.src, t.row_no, t.date.isoformat(), t.memo, t.item, t.direction,
                t.amount, t.fee, t.tax, reason]

    ws2 = wb.create_sheet("미분류")
    ws2.append(["원본파일", "행", "거래일자", "적요", "종목명", "방향", "금액(원화환산)",
                "수수료", "세금", "사유"])
    for t, reason in unclassified:
        ws2.append(txn_row(t, reason))
    for t, reason in problems:
        ws2.append(txn_row(t, reason))

    ws4 = wb.create_sheet("제외")
    ws4.append(["원본파일", "행", "거래일자", "적요", "종목명", "방향", "금액(원화환산)",
                "수수료", "세금", "사유"])
    for t in excluded:
        ws4.append(txn_row(t, "거래유형 '제외' 규칙"))

    ws3 = wb.create_sheet("요약")
    ws3.append(["거래유형", "건수", "금액합계(원)"])
    stat: dict[str, list] = {}
    for vl in lines:
        s = stat.setdefault(vl.txn.txn_type, [set(), 0])
        s[0].add((vl.txn.src, vl.txn.row_no))
        s[1] += vl.debit
    for t, cnt in sorted(stat.items()):
        ws3.append([t, len(cnt[0]), cnt[1]])
    ws3.append(["제외", len(excluded), None])
    ws3.append(["미분류/확인필요", len(unclassified) + len(problems), None])

    return _save_wb(wb, out_path)


# ──────────────────────────────────────────────────────────────
# 기본 규칙파일 생성 (--init)
# ──────────────────────────────────────────────────────────────
DEFAULT_CLASSIFY = [
    # 우선순위, 대상, 포함키워드(쉼표=또는), 제외키워드, 방향, 거래유형
    (5,  "적요", "RP재투자,RP매수,RP매도", "", "무관", "제외"),
    (7,  "적요", "환전차액", "", "입금", "환전차익"),
    (8,  "적요", "외화매수,외화매도,환전", "", "무관", "환전"),
    (10, "적요", "매수,매입", "취소", "출금", "주식매수"),
    (20, "적요", "매도", "취소", "입금", "주식매도"),
    (30, "적요", "배당,분배금", "세금,환급", "입금", "배당금입금"),
    (50, "적요", "이자,이용료", "", "입금", "이자수익"),
    (60, "적요", "수수료", "", "출금", "수수료"),
    (65, "적요", "환급", "", "무관", "제세금환급"),
    (70, "적요", "제세금,세금,소득세,배당세", "", "출금", "제세금"),
    (80, "적요", "입금", "매도,배당,이자", "입금", "계좌입금"),
    (85, "적요", "송금", "", "무관", "계좌출금"),
    (90, "적요", "출금", "매수,수수료,세금", "출금", "계좌출금"),
]

# ★ 계정코드/과목은 예시 — 사무실에서 쓰는 코드로 반드시 수정해서 쓸 것.
#   103 보통예금 자리는 보통 '증권사 예수금' 계정(사무실 관행에 맞게).
DEFAULT_MAPPING = [
    # 거래유형, 구분, 계정코드, 계정과목, 금액원천, 거래처코드, 거래처명, 적요서식
    ("주식매수", "차변", "107", "단기매매증권", "금액", "", "{종목번호}", "{종목명} 매수"),
    ("주식매수", "대변", "103", "보통예금", "금액", "", "", "{종목명} 매수"),
    ("주식매도", "차변", "103", "보통예금", "금액", "", "", "{종목명} 매도"),
    ("주식매도", "대변", "107", "단기매매증권", "금액", "", "{종목번호}", "{종목명} 매도"),
    ("배당금입금", "차변", "103", "보통예금", "금액", "", "", "{종목명} 배당금"),
    ("배당금입금", "차변", "136", "선납세금", "세금", "", "", "{종목명} 배당 원천세"),
    ("배당금입금", "대변", "424", "배당수익", "금액+세금", "", "{종목번호}", "{종목명} 배당금"),
    ("이자수익", "차변", "103", "보통예금", "금액", "", "", "{적요}"),
    ("이자수익", "차변", "136", "선납세금", "세금", "", "", "{적요} 원천세"),
    ("이자수익", "대변", "901", "이자수익", "금액+세금", "", "", "{적요}"),
    ("환전", "차변", "103", "보통예금", "금액", "", "", "환전 {적요}"),
    ("환전", "대변", "103", "보통예금", "금액", "", "", "환전 {적요}"),
    ("환전차익", "차변", "103", "보통예금", "금액", "", "", "{적요}"),
    ("환전차익", "대변", "907", "외환차익", "금액", "", "", "{적요}"),
    ("수수료", "차변", "831", "수수료비용", "금액", "", "", "{적요}"),
    ("수수료", "대변", "103", "보통예금", "금액", "", "", "{적요}"),
    ("제세금", "차변", "136", "선납세금", "금액", "", "", "{적요}"),
    ("제세금", "대변", "103", "보통예금", "금액", "", "", "{적요}"),
    ("제세금환급", "차변", "103", "보통예금", "금액", "", "", "{적요} {종목명}"),
    ("제세금환급", "대변", "136", "선납세금", "금액", "", "", "{적요} {종목명}"),
    ("계좌입금", "차변", "103", "보통예금", "금액", "", "", "{적요} {상대고객명}"),
    ("계좌입금", "대변", "103", "보통예금", "금액", "", "", "{적요} {상대고객명}"),
    ("계좌출금", "차변", "103", "보통예금", "금액", "", "", "{적요} {상대고객명}"),
    ("계좌출금", "대변", "103", "보통예금", "금액", "", "", "{적요} {상대고객명}"),
]

DEFAULT_SETTINGS = [
    ("차변구분값", "3", "세무사랑 전표 구분값 (3=차변)"),
    ("대변구분값", "4", "세무사랑 전표 구분값 (4=대변)"),
    ("적요서식기본", "{적요} {종목명}", "적요서식이 빈 매핑행에 쓸 기본 적요"),
]


def write_default_rules(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "1.거래유형"
    ws.append(["우선순위", "대상(적요·종목명·모두)", "포함키워드(쉼표=또는)",
               "제외키워드", "방향(입금·출금·무관)", "거래유형"])
    for r in DEFAULT_CLASSIFY:
        ws.append(list(r))
    ws.append([])
    ws.append(["★ 거래유형을 '제외'로 하면 그 거래는 전표를 만들지 않습니다(RP재투자 등 내부거래).",
               "", "", "", "", ""])

    ws = wb.create_sheet("2.계정매핑")
    ws.append(["거래유형", "구분(차변·대변)", "계정코드", "계정과목",
               "금액원천(금액·수수료·세금, +- 조합)", "거래처코드", "거래처명", "적요서식"])
    for r in DEFAULT_MAPPING:
        ws.append(list(r))
    ws.append([])
    ws.append(["★ 계정코드/과목은 예시입니다. 사무실 계정코드에 맞게 수정하세요.",
               "", "", "", "", "", "", ""])
    ws.append(["★ 한 거래유형에 여러 행 가능(복합분개). 0원이 되는 라인은 자동 생략.",
               "", "", "", "", "", "", ""])
    ws.append(["★ 적요서식·거래처명에 {적요} {종목명} {종목번호} {상대고객명} {일자} 사용 가능.",
               "", "", "", "", "", "", ""])

    ws = wb.create_sheet("3.설정")
    ws.append(["항목", "값", "설명"])
    for r in DEFAULT_SETTINGS:
        ws.append(list(r))

    ws = wb.create_sheet("4.열이름")
    ws.append(["필드", "추가 열이름", "설명: 증권사 엑셀의 열 이름이 자동인식 안 될 때 여기에 추가"])
    ws.append(["적요", "거래내용", "(예시) '거래내용' 열을 적요로 인식"])

    wb.save(path)
    return path


# ──────────────────────────────────────────────────────────────
# 메인
# ──────────────────────────────────────────────────────────────
def convert(inputs, rules_path, template_path=None, out_path=None,
            date_from=None, date_to=None):
    rules = load_rules(rules_path)
    if not rules.classify or not rules.mapping:
        raise SystemExit(f"규칙파일에 거래유형/계정매핑 시트가 없습니다: {rules_path}")

    txns: list[Txn] = []
    for p in inputs:
        p = Path(p)
        detected = []          # [시트명, rows, colmap, 중복판정용 키집합]
        for sheet, rows in read_book(p):
            hi, colmap = detect_header(
                rows, COLUMN_SYNONYMS, negatives=NEGATIVE_HINTS,
                require=[("거래일자",),
                         ("입금액", "출금액", "입출금액", "외화입출금액", "거래금액", "원화금액")])
            if hi is None:
                continue
            colmap["_header_row"] = hi
            keys = set()
            for r in rows[hi + 1:]:
                d = _parse_date(r[colmap["거래일자"]] if colmap["거래일자"] < len(r) else None)
                if d:
                    keys.add(tuple(str(r[c]) if c < len(r) else "" for c in
                              (colmap.get(f) for f in
                               ("거래일자", "적요", "외화금액", "거래금액", "입출금액",
                                "외화입출금액", "시각")) if c is not None))
            detected.append([sheet, rows, colmap, keys])
        if not detected:
            print(f"  ! {p.name}: 거래내역 헤더를 찾지 못했습니다."
                  f" 규칙파일 '4.열이름' 시트에 열 이름을 추가해 주세요.")
            continue
        # 같은 파일 안에서 다른 시트에 전부 포함되는 시트는 중복으로 보고 건너뜀
        # (합산 시트 + 원본 시트가 같이 있는 파일 대응 — 이중집계 방지)
        skip = set()
        for a, (sa, _, _, ka) in enumerate(detected):
            for b, (sb, _, _, kb) in enumerate(detected):
                if a == b or a in skip or b in skip or not ka:
                    continue
                if ka <= kb and (len(ka) < len(kb) or a > b):
                    skip.add(a)
                    print(f"  ! {p.name}[{sa}]: [{sb}] 시트에 전부 포함된 중복 시트 — 건너뜀")
                    break
        for a, (sheet, rows, colmap, _) in enumerate(detected):
            if a in skip:
                continue
            got = extract_transactions(f"{p.name}[{sheet}]", rows, colmap)
            print(f"  {p.name}[{sheet}]: 헤더 {colmap['_header_row'] + 1}행, 인식된 열 "
                  f"{sorted(k for k in colmap if not k.startswith('_'))}, 거래 {len(got)}건")
            txns.extend(got)

    if date_from or date_to:
        f = _parse_date(date_from) or date.min
        t = _parse_date(date_to) or date.max
        txns = [x for x in txns if f <= x.date <= t]
    txns.sort(key=lambda x: (x.date, x.src, x.row_no))

    unclassified, excluded, classified = [], [], []
    for t in txns:
        t.txn_type = classify(t, rules)
        if not t.txn_type:
            unclassified.append(t)
        elif t.txn_type == EXCLUDE_TYPE:
            excluded.append(t)
        else:
            classified.append(t)
    lines, problems = build_vouchers(classified, rules)

    template = load_template(template_path) if template_path else None
    if out_path is None:
        base = Path(inputs[0])
        ext = ".xls" if (template_path and str(template_path).lower().endswith(".xls")) else ".xlsx"
        out_path = base.with_name(f"[전표]{base.stem}{ext}")
    out = write_output(out_path, lines,
                       [(t, "분류규칙에 해당 없음") for t in unclassified],
                       excluded, problems, rules, template)

    print(f"\n거래 {len(txns)}건 → 전표 라인 {len(lines)}개"
          f" (제외 {len(excluded)}건, 미분류 {len(unclassified)}건, 확인필요 {len(problems)}건)")
    if unclassified or problems:
        print("※ '미분류' 시트를 꼭 확인하세요. 규칙파일 '1.거래유형'에 키워드를 추가하면 됩니다.")
    print(f"저장: {out}")
    return out, txns, lines, unclassified, excluded, problems


def main(argv=None):
    ap = argparse.ArgumentParser(description="해외주식 입출금내역 → 세무사랑 일반전표 변환")
    ap.add_argument("inputs", nargs="*", help="증권계좌 입출금내역 엑셀(.xls/.xlsx) 파일들")
    ap.add_argument("--init", action="store_true", help="기본 규칙파일 생성 후 종료")
    ap.add_argument("--rules", default=DEFAULT_RULES_NAME, help="규칙파일 경로")
    ap.add_argument("--template", help="세무사랑 '엑셀자료일반전표전송' 서식 파일")
    ap.add_argument("--out", help="출력 파일 경로(.xlsx 또는 .xls)")
    ap.add_argument("--from", dest="date_from", help="YYYYMMDD 이후 거래만")
    ap.add_argument("--to", dest="date_to", help="YYYYMMDD 이전 거래만")
    args = ap.parse_args(argv)

    if args.init:
        p = Path(args.rules if args.rules else DEFAULT_RULES_NAME)
        if p.exists():
            raise SystemExit(f"이미 있음: {p} (덮어쓰지 않습니다)")
        print("규칙파일 생성:", write_default_rules(p))
        return
    if not args.inputs:
        ap.print_help()
        return
    if not Path(args.rules).exists():
        raise SystemExit(f"규칙파일이 없습니다: {args.rules}\n"
                         f"  먼저 'python stock_voucher.py --init' 으로 만들어 수정하세요.")
    convert(args.inputs, args.rules, args.template, args.out,
            args.date_from, args.date_to)


if __name__ == "__main__":
    main()
