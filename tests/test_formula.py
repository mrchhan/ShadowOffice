import pytest

from shadowoffice.formula import Sheet, cell_name, parse_ref


def sheet(**cells):
    s = Sheet()
    for k, v in cells.items():
        r, c = parse_ref(k)
        s.set(r, c, v)
    return s


def ev(s, ref):
    return s.display_value(*parse_ref(ref))


def test_refs():
    assert parse_ref("B3") == (2, 1) and cell_name(2, 1) == "B3" and parse_ref("$AA$10") == (9, 26)


def test_arithmetic_precedence():
    s = sheet(A1="=1+2*3", A2="=(1+2)*3", A3="=2^3^2", A4="=-2^2", A5="=10%", A6="=10/4")
    assert [ev(s, f"A{i}") for i in range(1, 7)] == [7, 9, 64, 4, 0.1, 2.5]


def test_sum_and_ranges():
    s = sheet(A1=1, A2=2, A3=3, A4="text", B1="=SUM(A1:A4)", B2="=AVERAGE(A1:A4)", B3="=MAX(A1:A3)", B4="=COUNT(A1:A4)", B5="=COUNTA(A1:A4)")
    assert [ev(s, f"B{i}") for i in range(1, 6)] == [6, 2, 3, 3, 4]


def test_if_and_text():
    s = sheet(A1=5, B1='=IF(A1>3,"big","small")', B2='=UPPER("ab")&"-"&LEN("abc")', B3='=LEFT("hello",2)&RIGHT("hello",2)&MID("hello",2,3)')
    assert ev(s, "B1") == "big" and ev(s, "B2") == "AB-3"
    assert ev(s, "B3") == "heloell"


def test_errors():
    s = sheet(A1="=1/0", A2="=A2+1", A3="=NOPE(1)", A4='=1+"x"', A5="=IFERROR(A1,0)", A6="=A1+1", A7="=SQRT(-1)")
    assert ev(s, "A1") == "#DIV/0!" and ev(s, "A2") == "#CIRC!" and ev(s, "A3") == "#NAME?" and ev(s, "A4") == "#VALUE!"
    assert ev(s, "A5") == 0 and ev(s, "A6") == "#DIV/0!" and ev(s, "A7") == "#NUM!"


def test_lookup_sumif_countif():
    s = sheet(A1="a", B1=10, A2="b", B2=20, A3="a", B3=30, D1='=VLOOKUP("b",A1:B3,2,FALSE)', D2='=SUMIF(A1:A3,"a",B1:B3)',
              D3='=COUNTIF(B1:B3,">15")', D4='=VLOOKUP("zz",A1:B3,2,FALSE)')
    assert ev(s, "D1") == 20 and ev(s, "D2") == 40 and ev(s, "D3") == 2 and ev(s, "D4") == "#N/A"


def test_change_recalculates():
    s = sheet(A1=1, A2="=A1*2")
    assert ev(s, "A2") == 2
    s.set(0, 0, 10)
    assert ev(s, "A2") == 20


def test_round_and_mod():
    s = sheet(A1="=ROUND(2.5,0)", A2="=ROUND(-2.5,0)", A3="=ROUND(1.005,2)", A4="=MOD(-3,5)", A5="=MEDIAN(1,2,3,10)")
    assert ev(s, "A1") == 3 and ev(s, "A2") == -3 and ev(s, "A4") == 2 and ev(s, "A5") == 2.5


def test_no_code_execution():
    s = sheet(A1='=__import__("os").system("echo hi")', A2="=1;2")
    assert ev(s, "A1") == "#NAME?" and ev(s, "A2") == "#NAME?"
