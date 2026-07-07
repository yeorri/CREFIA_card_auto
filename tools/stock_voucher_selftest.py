"""stock_voucher.py 셀프테스트.

서로 다른 형식의 가상 증권사 입출금내역 2종 + 세무사랑 서식 흉내 파일을 만들어
변환을 돌리고, 분류/대차일치/출력 매핑이 맞는지 확인한다. (외부 파일 불필요)

    python tools/stock_voucher_selftest.py
"""
from __future__ import annotations

import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from openpyxl import Workbook, load_workbook

import stock_voucher as sv


def make_broker_a(path):
    """형식 A: 안내문 2행 + 입금액/출금액 분리, 외화금액+환율 (키움류 흉내)."""
    wb = Workbook()
    ws = wb.active
    ws.append(["해외주식 입출금 거래내역"])
    ws.append(["조회기간: 2026-04-01 ~ 2026-05-31"])
    ws.append(["거래일자", "적요", "종목명", "통화", "외화금액", "환율",
               "입금액", "출금액", "수수료", "제세금"])
    ws.append(["2026-04-03", "해외주식매수", "APPLE INC", "USD", 1000, 1350.0,
               "", 1350000, 1350, 0])
    ws.append(["2026-04-15", "해외주식매도", "APPLE INC", "USD", 500, 1360.0,
               680000, "", 680, 100])
    ws.append(["2026-04-20", "배당금입금", "MICROSOFT", "USD", 30, 1355.0,
               40650, "", 0, 6097])
    ws.append(["2026-05-02", "외화매수환전", "", "KRW", "", "",
               "", 2000000, 0, 0])
    ws.append(["2026-05-30", "알수없는거래XYZ", "", "KRW", "", "",
               12345, "", 0, 0])
    ws.append(["합계", "", "", "", "", "", 732995, 3351350, "", ""])
    wb.save(path)


def make_broker_b(path):
    """형식 B: 열 순서/이름 다름, 거래금액 단일 열(부호로 방향) (타 증권사 흉내)."""
    wb = Workbook()
    ws = wb.active
    ws.append(["계좌거래내역서"])
    ws.append(["거래내용", "체결일자", "상품명", "거래금액", "매매수수료", "거래통화"])
    ws.append(["주식매수", "20260410", "TESLA INC", -500000, 500, "KRW"])
    ws.append(["예탁금이용료입금", "20260430", "", 1200, 0, "KRW"])
    ws.append(["대체출금", "20260510", "", -300000, 0, "KRW"])
    wb.save(path)


def make_template(path):
    """세무사랑 '엑셀자료일반전표전송' 서식 흉내(열 순서 임의)."""
    wb = Workbook()
    ws = wb.active
    ws.append(["※ 일반전표 엑셀 업로드 서식"])
    ws.append(["월", "일", "전표번호", "구분", "계정코드", "계정과목",
               "거래처코드", "거래처명", "적요", "차변금액", "대변금액"])
    wb.save(path)


def run():
    tmp = Path(tempfile.mkdtemp(prefix="sv_test_"))
    a, b = tmp / "brokerA.xlsx", tmp / "brokerB.xlsx"
    tpl, rules = tmp / "template.xlsx", tmp / "rules.xlsx"
    make_broker_a(a)
    make_broker_b(b)
    make_template(tpl)
    sv.write_default_rules(rules)

    out, txns, lines, unclassified, problems = sv.convert(
        [a, b], rules, template_path=tpl, out_path=tmp / "out.xlsx")

    # 1) 거래 인식: A 5건 + B 3건 (합계행/안내문 제외)
    assert len(txns) == 8, f"거래 인식 {len(txns)}건 (기대 8)"
    # 2) 미분류: '알수없는거래XYZ' 1건만
    assert len(unclassified) == 1 and "알수없는" in unclassified[0].memo, \
        [t.memo for t in unclassified]
    # 3) 분류 확인
    types = {(t.memo): t.txn_type for t in txns}
    assert types["해외주식매수"] == "해외주식매수"
    assert types["주식매수"] == "해외주식매수"
    assert types["해외주식매도"] == "해외주식매도"
    assert types["배당금입금"] == "배당금입금"
    assert types["외화매수환전"] == "환전"          # '매수'보다 제외키워드 '환전' 우선
    assert types["예탁금이용료입금"] == "이자수익"
    assert types["대체출금"] == "계좌출금"
    # 4) 전표 대차 일치 (전표번호 단위)
    per_no = {}
    for vl in lines:
        k = (vl.date, vl.no)
        d, c = per_no.get(k, (0, 0))
        per_no[k] = (d + vl.debit, c + vl.credit)
    for k, (d, c) in per_no.items():
        assert d == c, f"{k} 대차불일치 {d} != {c}"
    # 5) 외화 환산: 매수 1000 USD * 1350 = 1,350,000
    buy = [t for t in txns if t.memo == "해외주식매수"][0]
    assert buy.amount == 1350000 and buy.fee == 1350
    # 6) 서식 출력 검증: 헤더행 아래에 값이 서식 열 위치대로 들어갔는지
    wb = load_workbook(out)
    ws = wb["전표업로드"]
    rows = list(ws.iter_rows(values_only=True))
    assert rows[1][0] == "월" and rows[1][10] == "대변금액"
    first = rows[2]
    assert first[0] == 4 and first[1] == 3          # 4월 3일
    assert first[3] in (3, 4)                        # 구분값
    assert (first[9] or 0) + (first[10] or 0) > 0    # 차변 또는 대변 금액
    # 미분류 시트 내용
    ws2 = wb["미분류"]
    assert ws2.max_row >= 2
    print("\n셀프테스트 통과 ✓  (임시폴더:", tmp, ")")


if __name__ == "__main__":
    run()
