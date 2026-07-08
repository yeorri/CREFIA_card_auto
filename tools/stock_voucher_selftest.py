"""stock_voucher.py 셀프테스트.

서로 다른 형식의 가상 증권사 입출금내역 3종(+세무사랑 서식 2종)을 만들어
변환을 돌리고, 분류/환율보충/대차일치/서식 매핑이 맞는지 확인한다.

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
    """형식 A: 안내문 2행 + 입금액/출금액 분리, 외화금액+환율 열."""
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
    ws.append(["2026-05-30", "알수없는거래XYZ", "", "KRW", "", "",
               12345, "", 0, 0])
    ws.append(["합계", "", "", "", "", "", 732995, 1350000, "", ""])
    wb.save(path)


def make_broker_b(path):
    """형식 B: 열 순서/이름 다름, 거래금액 단일 열(부호로 방향)."""
    wb = Workbook()
    ws = wb.active
    ws.append(["계좌거래내역서"])
    ws.append(["거래내용", "체결일자", "상품명", "거래금액", "매매수수료", "거래통화"])
    ws.append(["주식매수", "20260410", "TESLA INC", -500000, 500, "KRW"])
    ws.append(["예탁금이용료입금", "20260430", "", 1200, 0, "KRW"])
    ws.append(["대체출금", "20260510", "", -300000, 0, "KRW"])
    wb.save(path)


def make_broker_c(path):
    """형식 C: 미래에셋풍 — 매수가 입고+출금 2행, 현금행 환율 0(짝 행에 있음),
    배당 환율은 단가 열, 원화현금은 '입출금액', RP재투자 내부거래."""
    wb = Workbook()
    ws = wb.active
    ws.append(["010-2438-45593"])
    ws.append(["거래일자", "거래종류", "종목번호", "거래금액", "예수금잔고",
               "외화거래금액", "외화예수금", "수수료", "거래번호", "수량", "단가",
               "종목명", "입출금액", "외화입출금액", "제세금합", "통화코드",
               "상대고객명", "처리시각", "환율"])
    # 매수입고(현금 0 → 전표 제외) + 매수출금(환율은 입고 행에서 보충)
    ws.append(["2026/06/01", "해외주식매수입고", "SATA", "", "", 16801.68, 0, 42,
               1, 168, 100.01, "스트라이브 우선주", "", 0, 0, "USD", "", "07:14:22", 1505.8])
    ws.append(["2026/06/01", "해외주식매수출금", "USD018400003", "", "", 16801.68, 0, 42,
               2, 0, 0, "미국달러", "", 16843.68, 0, "USD", "", "07:14:22", 0])
    # 배당: 환율이 '단가' 열(수량 0)
    ws.append(["2026/06/05", "배당금외화입금", "JEPQ", "", "", 2.26, 1.92, 0,
               1, 0, 1528.6, "JP MORGAN NASDAQ", "", 1.92, 0.34, "USD", "", "16:31:41", 0])
    # 원화 현금(입출금액), 상대고객명 메모
    ws.append(["2026/06/15", "은행이체입금", "", 10000000, 10054250, 0, 0, 0,
               1, 0, 0, "", 10000000, 0, 0, "", "대표자대여금", "13:44:06", 0])
    # RP재투자(내부거래) → 제외 규칙
    ws.append(["2026/06/26", "외화RP재투자매수", "USDRPH01", "", "", 34664.29, 3230, 0,
               7, 34664.29, 0, "수시RP(USD)", "", 34664.29, 0, "USD", "", "15:08:57", 0])
    # 국내 ETF 매도: '출고' 행은 거래금액만(현금 아님 — 제외돼야 함), '입금' 행이 현금
    ws.append(["2026/06/16", "주식매도출고", "A379810", 65039000, "", 0, 0, 90820,
               1, 2600, 25015, "KODEX 나스닥100", "", 0, 0, "", "", "00:48:10", 0])
    ws.append(["2026/06/16", "주식매도입금", "A379810", 65039000, "", 0, 0, 90820,
               2, 0, 0, "KODEX 나스닥100", 64948180, 0, 0, "", "", "00:48:10", 0])
    # 현지과세환급금(원화 현금)
    ws.append(["2026/06/20", "해외주식현지과세환급금", "JEPQ", 150, "", 0, 0, 0,
               1, 0, 0, "JP MORGAN NASDAQ", 150, 0, 0, "", "", "12:00:00", 0])
    # 중복 시트(부분집합) — 자동 제외돼야 함
    ws2 = wb.create_sheet("복사본")
    for row in ws.iter_rows(values_only=True):
        ws2.append(list(row))
    ws2.delete_rows(4, ws2.max_row - 4)     # 일부 행만 남긴 부분집합
    wb.save(path)


def make_template_simple(path):
    """차변/대변 열이 따로 있는 임의 서식."""
    wb = Workbook()
    ws = wb.active
    ws.append(["※ 일반전표 엑셀 업로드 서식"])
    ws.append(["월", "일", "전표번호", "구분", "계정코드", "계정과목",
               "거래처코드", "거래처명", "적요", "차변금액", "대변금액"])
    wb.save(path)


def make_template_semusarang(path):
    """세무사랑 '엑셀자료 일반전표전송' v1.2 실제 열 배치(금액 단일 열)."""
    wb = Workbook()
    ws = wb.active
    ws.append(["엑셀자료 일반전표전송"])
    for _ in range(8):
        ws.append([])
    ws.append(["년도월일   (숫자8)", "구 분  (숫자1)", "코드", "계정과목", "거래처코드",
               "거 래 처 명\n(30자리)", "적요코드", "적  요  명", "금    액",
               "부서명\n(15자리)", "사원명\n(15자리)", "현장구분", "현장\n코드",
               "현 장 명\n(25자리)", "거래처구분", "등록,계좌,카드번호"])
    wb.save(path)


def run():
    tmp = Path(tempfile.mkdtemp(prefix="sv_test_"))
    a, b, c = tmp / "brokerA.xlsx", tmp / "brokerB.xlsx", tmp / "brokerC.xlsx"
    tpl1, tpl2, rules = tmp / "tpl_simple.xlsx", tmp / "tpl_semu.xlsx", tmp / "rules.xlsx"
    for f, mk in [(a, make_broker_a), (b, make_broker_b), (c, make_broker_c),
                  (tpl1, make_template_simple), (tpl2, make_template_semusarang)]:
        mk(f)
    sv.write_default_rules(rules)

    out, txns, lines, unclassified, excluded, problems = sv.convert(
        [a, b, c], rules, template_path=tpl2, out_path=tmp / "out.xlsx")

    # 1) 거래 인식: A 4건 + B 3건 + C 6건(입고/매도출고 등 현금0 행과 복사본 시트 제외)
    assert len(txns) == 13, f"거래 인식 {len(txns)}건 (기대 13)"
    assert not any("복사본" in t.src for t in txns), "부분집합 시트가 제외되지 않음"
    # 2) 미분류: '알수없는거래XYZ' 1건 / 제외: RP재투자 1건
    assert len(unclassified) == 1 and "알수없는" in unclassified[0].memo
    assert len(excluded) == 1 and "RP재투자" in excluded[0].memo
    # 3) 분류 확인
    types = {t.memo: t.txn_type for t in txns}
    assert types["해외주식매수"] == "주식매수"
    assert types["해외주식매수출금"] == "주식매수"
    assert types["주식매수"] == "주식매수"
    assert types["해외주식매도"] == "주식매도"
    assert types["주식매도입금"] == "주식매도"
    assert "주식매도출고" not in types            # 현금 아님 → 전표 대상 제외
    assert types["배당금외화입금"] == "배당금입금"
    assert types["해외주식현지과세환급금"] == "제세금환급"
    assert types["예탁금이용료입금"] == "이자수익"
    assert types["대체출금"] == "계좌출금"
    assert types["은행이체입금"] == "계좌입금"
    sell = next(t for t in txns if t.memo == "주식매도입금")
    assert sell.amount == 64948180                # 입출금액(순액) 기준, 거래금액 아님
    # 4) 환율 보충: 매수출금(환율 0) → 짝 행 1505.8 / 배당 → 단가 1528.6
    buy_c = next(t for t in txns if t.memo == "해외주식매수출금")
    assert buy_c.amount == round(16843.68 * 1505.8), buy_c.amount
    div_c = next(t for t in txns if t.memo == "배당금외화입금")
    assert div_c.amount == round(1.92 * 1528.6) and div_c.tax == round(0.34 * 1528.6)
    # 5) 이중환산 방지: A 매수(출금액 1,350,000 이미 원화)
    buy_a = next(t for t in txns if t.memo == "해외주식매수")
    assert buy_a.amount == 1350000 and buy_a.fee == 1350
    # 6) 전표 대차 일치 (전표번호 단위)
    per_no = {}
    for vl in lines:
        d, cr = per_no.get((vl.date, vl.no), (0, 0))
        per_no[(vl.date, vl.no)] = (d + vl.debit, cr + vl.credit)
    for k, (d, cr) in per_no.items():
        assert d == cr, f"{k} 대차불일치 {d} != {cr}"
    # 7) 배당 복합분개: 예수금(순액) + 선납세금(세금) / 배당수익(총액)
    div_lines = [vl for vl in lines if vl.txn is div_c]
    assert {vl.account for vl in div_lines} == {"보통예금", "선납세금", "배당수익"}
    assert sum(vl.credit for vl in div_lines) == div_c.amount + div_c.tax
    assert any(vl.partner_name == "JEPQ" for vl in div_lines)   # 거래처명={종목번호}
    # 8) 세무사랑 서식 출력: 년도월일(8자리)·구분·코드·금액 열 위치
    wb = load_workbook(out)
    rows = list(wb["전표업로드"].iter_rows(values_only=True))
    hdr = rows[9]
    assert "년도월일" in str(hdr[0]) and "금" in str(hdr[8])
    first = rows[10]
    assert first[0] == 20260403 and first[1] in (3, 4)          # A 매수 4/3
    assert isinstance(first[2], int) and first[8] > 0            # 코드, 금액
    assert wb["제외"].max_row == 2
    # 9) 차/대변 분리형 서식도 확인
    out2, *_ = sv.convert([a], rules, template_path=tpl1, out_path=tmp / "out2.xlsx")
    rows2 = list(load_workbook(out2)["전표업로드"].iter_rows(values_only=True))
    assert rows2[1][0] == "월" and rows2[1][10] == "대변금액"
    assert rows2[2][0] == 4 and (rows2[2][9] or 0) + (rows2[2][10] or 0) > 0

    print("\n셀프테스트 통과 ✓  (임시폴더:", tmp, ")")


if __name__ == "__main__":
    run()
