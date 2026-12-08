from dataclasses import replace
from openpyxl import Workbook
import pytest
from sheetclaim import Claim, verify


@pytest.fixture
def accounts(tmp_path):
    path = tmp_path / "accounts.xlsx"
    book = Workbook()
    s = book.active
    s.title = "Report"
    for address, value in {"A1": "단위: 백만원", "B2": "3개월", "D2": "연간",
                           "B3": 2025, "D3": 2025, "A4": "매출", "B4": 77,
                           "D4": 282, "A5": "Earnings per share:", "A6": "Diluted",
                           "D6": 13.64, "A7": "마진", "D7": 0.25, "A8": "합계",
                           "D8": "=SUM(D4:D6)"}.items():
        s[address] = value
    s.merge_cells("B2:C2")
    s.merge_cells("D2:E2")
    s["D7"].number_format = "0%"
    book.save(path)
    return path


def test_period_with_evidence(accounts):
    c = Claim("Report", "B4", "매출", 77, "million", 2025, 12)
    result = verify(accounts, c)
    assert result.status == "mismatch" and result.evidence["B2"] == "3개월"
    assert verify(accounts, replace(c, months=3)).status == "match"
    assert verify(accounts, replace(c, value=282000000, unit="one", cell="D4")).status == "match"


@pytest.mark.parametrize("metric,cell,num,unit", [
    ("Earnings per share Diluted", "D6", 13.64, "per_share"),
    ("마진", "D7", 25, "percent"),
])
def test_units(accounts, metric, cell, num, unit):
    c = Claim("Report", cell, metric, num, unit, 2025, 12)
    assert verify(accounts, c).status == "match"
    assert verify(accounts, replace(c, unit="million")).status == "mismatch"


def test_missing_units_and_formula(accounts):
    c = Claim("Report", "D4", "매출", 282, "million", 2025, 12)
    assert verify(accounts, c, region="A2:D4").status == "insufficient"
    assert verify(accounts, replace(c, cell="D8")).status == "insufficient"
    assert verify(accounts, replace(c, metric="다른 항목")).status == "mismatch"


def korean_quarters(tmp_path, heading="당3분기", merged=False):
    path = tmp_path / "quarterly.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.title = "손익계산서"
    for address, value in {"A1": "(단위: 백만원)", "B3": heading, "C3": heading,
                           "B4": "3개월", "C4": "누적", "B5": "2025", "C5": "2025",
                           "A7": "매출액", "B7": 1000, "C7": 2900}.items():
        sheet[address] = value
    if merged:
        sheet.merge_cells("B3:C3")
    book.save(path)
    return path


@pytest.mark.parametrize("heading,months", [
    ("당1분기", 3), ("당2분기", 6), ("반기", 6), ("당3분기", 9), ("당4분기", 12),
])
@pytest.mark.parametrize("merged", [False, True])
def test_korean_cumulative_quarter(tmp_path, heading, months, merged):
    path = korean_quarters(tmp_path, heading, merged)
    claim = Claim("손익계산서", "C7", "매출액", 2900, "million", 2025, months)
    result = verify(path, claim)
    assert result.status == "match", result.as_dict()
    assert result.evidence["C4"] == "누적"
    assert result.evidence["B3" if merged else "C3"] == heading
    wrong = verify(path, replace(claim, months=6 if months == 3 else 3))
    assert wrong.status == "mismatch"
    assert f"Source period length is {months}" in wrong.reasons


def test_cumulative_does_not_change_the_quarter_column(tmp_path):
    path = korean_quarters(tmp_path)
    quarterly = Claim("손익계산서", "B7", "매출액", 1000, "million", 2025, 3)
    assert verify(path, quarterly).status == "match"
    assert verify(path, replace(quarterly, months=9)).status == "mismatch"


def test_cumulative_without_a_quarter_number_is_insufficient(tmp_path):
    path = korean_quarters(tmp_path, "분기보고서")
    claim = Claim("손익계산서", "C7", "매출액", 2900, "million", 2025, 3)
    result = verify(path, claim)
    assert result.status == "insufficient"
    assert "Missing or ambiguous period length" in result.reasons


def test_cumulative_can_use_explicit_months(tmp_path):
    from openpyxl import load_workbook

    path = korean_quarters(tmp_path, "분기보고서")
    book = load_workbook(path)
    book.active["C4"] = "누적 9개월"
    book.save(path)
    claim = Claim("손익계산서", "C7", "매출액", 2900, "million", 2025, 9)
    assert verify(path, claim).status == "match"


def test_conflicting_cumulative_evidence_is_insufficient(tmp_path):
    from openpyxl import load_workbook

    path = korean_quarters(tmp_path)
    book = load_workbook(path)
    book.active["C4"] = "누적 6개월"
    book.save(path)
    claim = Claim("손익계산서", "C7", "매출액", 2900, "million", 2025, 9)
    assert verify(path, claim).status == "insufficient"


def test_cumulative_needs_its_quarter_header_in_the_region(tmp_path):
    path = korean_quarters(tmp_path)
    claim = Claim("손익계산서", "C7", "매출액", 2900, "million", 2025, 3)
    result = verify(path, claim, region="A4:C7")
    assert "Missing or ambiguous period length" in result.reasons
