"""The formula engine against Excel's own results (each expected value is what Excel gives for the same formula)."""

import datetime as dt
import math

import pytest

from bludocs import formula as fx


class Grid:
    """A small Book: {sheet: {"A1": value or "=formula"}}."""

    def __init__(self, sheets):
        self.sheets = {}
        for name, cells in sheets.items():
            self.sheets[name] = {}
            for ref, value in cells.items():
                r = fx.parse_ref(ref)
                self.sheets[name][(r.row1, r.col1)] = value

    def sheet_names(self):
        return list(self.sheets)

    def raw(self, sheet, row, col):
        return self.sheets[sheet].get((row, col))

    def extent(self, sheet):
        cells = self.sheets[sheet]
        return (max((r for r, _ in cells), default=1), max((c for _, c in cells), default=1))


DATA = {
    "Sales": {"A1": "Item", "B1": "Qty", "C1": "Price", "D1": "Total",
              "A2": "Rice", "B2": 10, "C2": 62.5, "D2": "=B2*C2",
              "A3": "Oil", "B3": 3, "C3": 180, "D3": "=B3*C3",
              "A4": "Salt", "B4": 5, "C4": 20, "D4": "=B4*C4",
              "A5": "Sugar", "B5": "n/a", "C5": 95, "D5": "=IFERROR(B5*C5,0)",
              "D6": "=SUM(D2:D5)", "E1": True, "E2": None},
    "My Sheet": {"A1": 2, "A2": "=Sales!D6/A1", "B1": "='Sales'!B2+1", "C1": "=A2"},
}


@pytest.fixture()
def ev():
    return fx.Evaluator(Grid(DATA), today=dt.date(2026, 11, 4))


def val(ev, formula, sheet="Sales"):
    return ev.formula(formula, sheet)


@pytest.mark.parametrize("formula, expected", [
    ("=1+2*3", 7), ("=(1+2)*3", 9), ("=2^3^2", 64), ("=-2^2", 4), ("=10/4", 2.5), ("=50%", 0.5),
    ("=5-3-1", 1), ("=\"a\"&\"b\"&1", "ab1"), ("=1=1", True), ("=\"A\"=\"a\"", True), ("=2<>2", False),
    ("=3>=3", True), ("=\"b\">\"a\"", True), ("=1<\"a\"", True), ("=TRUE+1", 2), ("=\"3\"+4", 7),
    ("=SUM(B2:B5)", 18), ("=SUM(B2:B5,2,\"3\")", 23), ("=SUM(D2:D5)", 1265), ("=D6", 1265),
    ("=AVERAGE(B2:B5)", 6), ("=MIN(C2:C5)", 20), ("=MAX(C2:C5)", 180), ("=COUNT(B2:B5)", 3),
    ("=COUNTA(A1:A5)", 5), ("=COUNTBLANK(E1:E3)", 2), ("=MEDIAN(1,3,2,4)", 2.5), ("=PRODUCT(2,3,4)", 24),
    ("=ROUND(2.345,2)", 2.35), ("=ROUND(-2.5,0)", -3), ("=ROUND(1234.5,-2)", 1200), ("=ROUNDUP(2.01,0)", 3),
    ("=ROUNDDOWN(-2.99,0)", -2), ("=INT(-2.5)", -3), ("=MOD(-3,2)", 1), ("=MOD(7,-3)", -2), ("=ABS(-4)", 4),
    ("=SQRT(16)", 4), ("=POWER(2,10)", 1024), ("=CEILING(2.1,0.5)", 2.5), ("=FLOOR(2.9,1)", 2),
    ("=SUMPRODUCT(B2:B4,C2:C4)", 1265), ("=LARGE(C2:C5,2)", 95), ("=SMALL(C2:C5,1)", 20),
    ("=RANK(180,C2:C5)", 1), ("=RANK(20,C2:C5,1)", 1),
    ("=SUMIF(B2:B5,\">4\")", 15), ("=SUMIF(A2:A5,\"Rice\",D2:D5)", 625), ("=SUMIF(A2:A5,\"S*\",B2:B5)", 5),
    ("=COUNTIF(C2:C5,\">=95\")", 2), ("=COUNTIF(A2:A5,\"<>Oil\")", 3), ("=COUNTIF(A2:A5,\"?ice\")", 1),
    ("=AVERAGEIF(B2:B5,\">4\")", 7.5), ("=SUMIFS(D2:D5,B2:B5,\">4\",C2:C5,\"<100\")", 725),
    ("=COUNTIFS(B2:B5,\">1\",C2:C5,\">50\")", 2),
    ("=IF(B2>5,\"big\",\"small\")", "big"), ("=IF(B3>5,\"big\")", False), ("=IF(1,,2)", 0),
    ("=IFERROR(1/0,\"none\")", "none"), ("=AND(TRUE,1)", True), ("=OR(FALSE,0)", False), ("=NOT(0)", True),
    ("=CHOOSE(2,\"a\",\"b\",\"c\")", "b"), ("=ISBLANK(E2)", True), ("=ISNUMBER(B5)", False),
    ("=ISTEXT(B5)", True), ("=ISERROR(1/0)", True), ("=ISNA(NA())", True),
    ("=VLOOKUP(\"Oil\",A2:C5,3,FALSE)", 180), ("=VLOOKUP(\"oil\",A2:D5,4,0)", 540),
    ("=HLOOKUP(\"Price\",A1:D3,2,FALSE)", 62.5), ("=MATCH(\"Salt\",A2:A5,0)", 3), ("=MATCH(100,{10,50,100,200})", 3),
    ("=MATCH(60,{10,50,100,200},1)", 2), ("=INDEX(A2:D5,2,4)", 540), ("=INDEX(C2:C5,3)", 20),
    ("=ROWS(A2:D5)", 4), ("=COLUMNS(A2:D5)", 4),
    ("=CONCATENATE(A2,\" \",B2)", "Rice 10"), ("=LEN(\"বাংলা\")", 5), ("=LEFT(\"OceanBlu\",5)", "Ocean"),
    ("=RIGHT(\"OceanBlu\",3)", "Blu"), ("=MID(\"OceanBlu\",6,3)", "Blu"), ("=UPPER(\"blu\")", "BLU"),
    ("=PROPER(\"ocean blu docs\")", "Ocean Blu Docs"), ("=TRIM(\"  a   b  \")", "a b"), ("=REPT(\"-\",3)", "---"),
    ("=SUBSTITUTE(\"a-b-c\",\"-\",\"+\")", "a+b+c"), ("=SUBSTITUTE(\"a-b-c\",\"-\",\"+\",2)", "a-b+c"),
    ("=VALUE(\"1,234.5\")", 1234.5), ("=EXACT(\"a\",\"A\")", False),
    ("=TEXT(1234.567,\"#,##0.00\")", "1,234.57"), ("=TEXT(0.256,\"0.0%\")", "25.6%"),
    ("=TEXT(DATE(2026,11,4),\"yyyy-mm-dd\")", "2026-11-04"), ("=TEXT(DATE(2026,11,4),\"d mmm yyyy\")", "4 Nov 2026"),
    ("=DATE(2026,11,4)", 46330), ("=DATE(2026,13,1)", 46388), ("=YEAR(46330)", 2026), ("=MONTH(46330)", 11),
    ("=DAY(46330)", 4), ("=WEEKDAY(46330)", 4), ("=WEEKDAY(46330,2)", 3), ("=EDATE(DATE(2026,1,31),1)", 46081),
    ("=TODAY()", 46330),
    ("=PMT(0.1/12,12,-10000)", 879.1588723), ("=FV(0.05,10,-100)", 1257.789254), ("=PV(0.08,5,-1000)", 3992.710037),
    ("=NPV(0.1,100,100)", 173.553719),
    ("='My Sheet'!A2", 632.5), ("='My Sheet'!B1", 11), ("=SUM(Sales!B:B)", 18), ("=SUM(2:2)", 697.5),
])
def test_excel_results(ev, formula, expected):
    got = val(ev, formula)
    if isinstance(expected, float) or isinstance(expected, int) and not isinstance(expected, bool):
        assert isinstance(got, float), (formula, got)
        assert math.isclose(got, expected, rel_tol=1e-9, abs_tol=1e-6), (formula, got)
    else:
        assert got == expected, (formula, got)


@pytest.mark.parametrize("formula, code", [
    ("=1/0", "#DIV/0!"), ("=\"a\"+1", "#VALUE!"), ("=SQRT(-1)", "#NUM!"), ("=VLOOKUP(\"Tea\",A2:C5,2,FALSE)", "#N/A"),
    ("=NoSuchSheet!A1", "#REF!"), ("=FOO(1)", "#NAME?"), ("=SUM(B2:B5)+B5*1", "#VALUE!"), ("=INDEX(A2:B3,5,1)", "#REF!"),
    ("=AVERAGE(E2:E3)", "#DIV/0!"), ("=NA()", "#N/A"),
])
def test_errors(ev, formula, code):
    got = val(ev, formula)
    assert isinstance(got, fx.Error) and got.code == code, (formula, got)


def test_loops_are_refs():
    grid = Grid({"S": {"A1": "=B1+1", "B1": "=A1+1", "C1": "=C1"}})
    ev = fx.Evaluator(grid)
    assert ev.cell("S", 1, 1) == fx.REF
    assert ev.cell("S", 1, 3) == fx.REF


def test_cross_sheet_chain():
    ev = fx.Evaluator(Grid(DATA))
    assert ev.cell("My Sheet", 1, 3) == 632.5


@pytest.mark.parametrize("formula", [
    "=HYPERLINK(\"http://x\",\"y\")", "=WEBSERVICE(\"http://x\")", "=INDIRECT(\"A1\")", "=CALL(\"x\")",
    "=[Book1.xlsx]Sheet1!A1", "=cmd|' /C calc'!A0", "=FILTERXML(1,2)", "=MyName+1", "=SUM(Nowhere!A1)",
    "=" + "1+" * 1200 + "1",
])
def test_check_refuses(formula):
    with pytest.raises(fx.FormulaError):
        fx.check(formula, ["Sales", "My Sheet"])


@pytest.mark.parametrize("formula", [
    "=SUM(A1:A9)", "='My Sheet'!A1*2", "=IF(Sales!B2>5,\"big\",\"small\")", "=VLOOKUP(A2,Sales!A:D,4,FALSE)",
    "=ROUND(AVERAGE(B2:B9),2)", "=TEXT(TODAY(),\"d mmm yyyy\")", "=SUMIFS(D:D,A:A,\"Rice\")",
])
def test_check_allows(formula):
    fx.check(formula, ["Sales", "My Sheet"])


@pytest.mark.parametrize("formula, rows, cols, expected", [
    ("=B2*C2", 1, 0, "=B3*C3"), ("=$B$2*C2", 3, 1, "=$B$2*D5"), ("=SUM(B$2:B5)", 1, 1, "=SUM(C$2:C6)"),
    ("=Sales!A1&\"A1\"", 1, 0, "=Sales!A2&\"A1\""), ("=A1", -1, 0, "=#REF!"), ("=LOG10(A1)", 0, 1, "=LOG10(B1)"),
])
def test_shift(formula, rows, cols, expected):
    assert fx.shift(formula, rows, cols) == expected


@pytest.mark.parametrize("value, fmt, text", [
    (1234.5, "#,##0.00", "1,234.50"), (-1234.5, "#,##0.00", "-1,234.50"), (0.125, "0.0%", "12.5%"),
    (1500, '"৳"#,##0.00;-"৳"#,##0.00', "৳1,500.00"), (-1500, '"৳"#,##0.00;-"৳"#,##0.00', "-৳1,500.00"),
    (46330, "d mmm yyyy", "4 Nov 2026"), (46330.5, "yyyy-mm-dd hh:mm", "2026-11-04 12:00"), (42, "General", "42"),
    (3.0, "0", "3"), (0.5, "#,##0", "1"),
])
def test_number_formats(value, fmt, text):
    assert fx.format_number(value, fmt) == text
