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


# ---- 0.2.0 additions -------------------------------------------------------------------------------------------
def book(**sheets):
    from shadowoffice.formula import Sheet
    bk, out = {}, {}
    for name, cells in sheets.items():
        sh = Sheet(name, bk)
        bk[name] = sh
        out[name] = sh
        for k, v in cells.items():
            r, c = parse_ref(k)
            sh.set(r, c, v)
    return out


def test_cross_sheet_references_and_ranges():
    b = book(Data=dict(A1=10, A2=20, A3=30, B1="x", B2="y", B3="x"), Sum=dict(A1="=SUM(Data!A1:A3)", A2="=Data!A2*2", A3="=Nope!A1",
                                                                          A4="='Data'!A1+1"))
    assert [ev(b["Sum"], r) for r in ("A1", "A2", "A3", "A4")] == [60, 40, "#REF!", 11]
    b["Data"].set(0, 0, 100)                                   # change on one sheet recalculates the other
    assert ev(b["Sum"], "A1") == 150


def test_conditional_aggregates():
    b = book(D=dict(A1=10, A2=20, A3=30, A4=40, B1="x", B2="y", B3="x", B4="y", C1="=SUMIFS(A1:A4,B1:B4,\"x\")",
                    C2='=COUNTIFS(A1:A4,">15",B1:B4,"y")', C3='=AVERAGEIF(B1:B4,"x",A1:A4)', C4='=COUNTIF(B1:B4,"?")',
                    C5='=SUMIF(A1:A4,">=20")', C6='=COUNTIF(B1:B4,"<>x")'))
    d = b["D"]
    assert [ev(d, f"C{i}") for i in range(1, 7)] == [40, 2, 20, 4, 90, 2]


def test_lookup_family():
    b = book(D=dict(A1="a", A2="b", A3="c", B1=1, B2=2, B3=3, C1='=INDEX(B1:B3,MATCH("c",A1:A3,0))', C2='=XLOOKUP("b",A1:A3,B1:B3)',
                    C3='=XLOOKUP("z",A1:A3,B1:B3,"none")', C4="=MATCH(2.5,B1:B3,1)", C5="=INDEX(A1:B3,2,2)", C6='=MATCH("z",A1:A3,0)',
                    C7="=CHOOSE(2,10,20,30)", C8="=ROWS(A1:B3)*COLUMNS(A1:B3)"))
    d = b["D"]
    assert [ev(d, f"C{i}") for i in range(1, 9)] == [3, 2, "none", 2, 2, "#N/A", 20, 6]


def test_text_math_stats_functions():
    b = book(D=dict(A1=3, A2=1, A3=2, A4=10, B1="=LARGE(A1:A4,2)", B2="=SMALL(A1:A4,1)", B3="=RANK(2,A1:A4)",
                    B4="=ROUNDUP(2.121,2)", B5="=ROUNDDOWN(-2.129,2)", B6="=CEILING(4.2,0.5)", B7="=FLOOR(4.7,0.5)",
                    B8='=PROPER("hello world")&"|"&SUBSTITUTE("a-b-c","-","+",2)&"|"&REPT("ab",2)&"|"&TEXTJOIN("-",TRUE,"a","","b")',
                    B9="=STDEV(A1:A4)", B10="=SUMPRODUCT(A1:A2,A3:A4)", B11="=PRODUCT(A1:A3)", B12='=IFNA(MATCH("q",A1:A2,0),"no")',
                    B13="=ISNUMBER(A1)&ISBLANK(Z9)&ISTEXT(\"a\")&ISERROR(1/0)"))
    d = b["D"]
    assert ev(d, "B1") == 3 and ev(d, "B2") == 1 and ev(d, "B3") == 3 and ev(d, "B4") == 2.13 and ev(d, "B5") == -2.12
    assert ev(d, "B6") == 4.5 and ev(d, "B7") == 4.5
    assert ev(d, "B8") == "Hello World|a-b+c|abab|a-b"
    assert abs(ev(d, "B9") - 4.08248290463863) < 1e-9 and ev(d, "B10") == 3 * 2 + 1 * 10 and ev(d, "B11") == 6 and ev(d, "B12") == "no"
    assert ev(d, "B13") == "TRUETRUETRUETRUE"


def test_dates():
    b = book(D=dict(A1="=DATE(2026,12,6)", B1="=YEAR(A1)&\"-\"&MONTH(A1)&\"-\"&DAY(A1)", C1='=TEXT(A1,"dd/mm/yyyy")', D1="=A1+1",
                    E1='=TEXT(1234.5,"#,##0.00")&" "&TEXT(0.256,"0.0%")', F1="=DATE(2026,14,1)", G1="=WEEKDAY(A1)"))
    d = b["D"]
    from shadowoffice.formula import DateValue
    assert isinstance(d.display_value(0, 0), DateValue) and ev(d, "B1") == "2026-12-6" and ev(d, "C1") == "06/12/2026"
    assert ev(d, "D1") == ev(d, "A1") + 1 and ev(d, "E1") == "1,234.50 25.6%"
    assert ev(d, "F1") == ev(book(X=dict(A1="=DATE(2027,2,1)"))["X"], "A1")
    assert ev(d, "G1") == 1                                      # 6 Dec 2026 is a Sunday


def test_insert_delete_shift_formulas():
    from shadowoffice.formula import adjust_formula
    assert adjust_formula("=SUM(A1:A5)+B3", "S", "S", 0, 1, 1) == "=SUM(A1:A6)+B4"            # insert a row at row 2
    assert adjust_formula("=SUM(A1:A5)+B3", "S", "S", 0, 1, -2) == "=SUM(A1:A3)+#REF!"         # delete rows 2-3
    assert adjust_formula("=A1+C1", "S", "S", 1, 1, 1) == "=A1+D1"                              # insert a column at B
    assert adjust_formula("=Data!A5+A5", "S", "Data", 0, 0, 1) == "=Data!A6+A5"                 # only refs to the changed sheet move
    assert adjust_formula('="A5"&A5', "S", "S", 0, 0, 1) == '="A5"&A6'                           # text is left alone
    b = book(Data=dict(A1=1, A2=2, A3=3), S=dict(A1="=SUM(Data!A1:A3)"))
    b["Data"].shift_axis(0, 1, 1)
    assert b["S"].raw(0, 0) == "=SUM(Data!A1:A4)" and ev(b["S"], "A1") == 6
