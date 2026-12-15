import assert from "node:assert/strict";
import test from "node:test";
import {
  FUNCTION_NAMES,
  adjustFormulaForStructuralChange,
  createCalculator,
  dateToSerial,
  formatFormulaValue,
  formatNumber,
  isFormulaError,
  renameSheetInFormula,
  translateFormula,
  validateFormula,
} from "./formula.ts";

function sheet(id, name, cells, rowCount = 100, colCount = 26) {
  return {
    id,
    name,
    cells,
    rowCount,
    colCount,
    colWidths: {},
    rowHeights: {},
    columnStyles: {},
    merges: [],
    freeze: { rows: 0, cols: 0 },
    conditionalFormats: [],
    validations: [],
    filter: null,
    banding: null,
  };
}

function workbook(...sheets) {
  return {
    version: 1,
    id: "wb",
    name: "Test",
    sheets,
    activeSheetId: sheets[0].id,
    templates: [],
    defaultTemplateId: null,
    updatedAt: "2026-12-15T00:00:00.000Z",
  };
}

const clients = sheet("s1", "Clients", {
  A1: { v: "Name" }, B1: { v: "Status" }, C1: { v: "Amount" }, D1: { v: "Region" },
  A2: { v: "Acme" }, B2: { v: "Pending" }, C2: { v: 100 }, D2: { v: "North" },
  A3: { v: "Beta" }, B3: { v: "Done" }, C3: { v: 250 }, D3: { v: "South" },
  A4: { v: "Gamma" }, B4: { v: "pending" }, C4: { v: 50 }, D4: { v: "North" },
  A5: { v: "Delta" }, B5: { v: "Done" }, C5: { v: "75" }, D5: { v: "East" },
  E1: { v: 10 }, E2: { v: 4 },
});
const other = sheet("s2", "Q1 Sales", { A1: { v: 7 }, A2: { v: 3 }, B1: { f: "=Clients!C3*2" } });

function evalIn(formula, sheetId = "s1", wb = workbook(clients, other)) {
  return createCalculator(wb).evaluate(sheetId, formula);
}

test("arithmetic, precedence, unary, percent, concatenation", () => {
  assert.equal(evalIn("=1+2*3"), 7);
  assert.equal(evalIn("=(1+2)*3"), 9);
  assert.equal(evalIn("=-2^2"), 4);
  assert.equal(evalIn("=2^3^2"), 64);
  assert.equal(evalIn("=50%"), 0.5);
  assert.equal(evalIn("=\"a\"&1&TRUE"), "a1TRUE");
  assert.equal(evalIn("=\"say \"\"hi\"\"\""), 'say "hi"');
  assert.deepEqual(evalIn("=1/0"), { error: "#DIV/0!" });
  assert.deepEqual(evalIn("=\"x\"+1"), { error: "#VALUE!" });
  assert.equal(evalIn("=\"1,200\"+1"), 1201);
  assert.equal(evalIn("=1+2=3"), true);
  assert.equal(evalIn("=\"abc\"=\"ABC\""), true);
  assert.equal(evalIn("=\"b\">\"A\""), true);
  assert.equal(formatFormulaValue(evalIn("=0.1+0.2")), "0.3");
});

test("cell refs, ranges, whole columns, and empty cells", () => {
  assert.equal(evalIn("=E1+E2"), 14);
  assert.equal(evalIn("=Z99+1"), 1);
  assert.equal(evalIn("=Z99&\"x\""), "x");
  assert.equal(evalIn("=SUM(C2:C5)"), 400); // text "75" in a range is ignored
  assert.equal(evalIn("=SUM(C:C)"), 400);
  assert.equal(evalIn("=SUM(C2,C5)"), 100);
  assert.equal(evalIn("=SUM(1,\"2\",TRUE)"), 4);
  assert.equal(evalIn("=COUNTA(A:A)"), 5);
  assert.equal(evalIn("=COUNT(C2:C5)"), 3);
  assert.equal(evalIn("=COUNTBLANK(A1:A7)"), 2);
  assert.equal(evalIn("=AVERAGE(C2:C4)"), 400 / 3);
  assert.equal(evalIn("=MAX(C2:C5)-MIN(C2:C5)"), 200);
  assert.equal(evalIn("=MEDIAN(1,3,2,4)"), 2.5);
  assert.deepEqual(evalIn("=C2:C5"), { error: "#VALUE!" });
});

test("cross-sheet references with quoted names", () => {
  assert.equal(evalIn("='Q1 Sales'!A1+'q1 sales'!A2"), 10);
  assert.equal(evalIn("=SUM('Q1 Sales'!A1:A2)"), 10);
  assert.equal(createCalculator(workbook(clients, other)).getValue("s2", 0, 1), 500);
  assert.deepEqual(evalIn("=Missing!A1"), { error: "#REF!" });
});

test("cycles return #CIRC! and long chains do not overflow the stack", () => {
  const cyc = sheet("c", "Cyc", { A1: { f: "=B1+1" }, B1: { f: "=A1+1" }, C1: { f: "=C1" } });
  const calc = createCalculator(workbook(cyc));
  assert.ok(isFormulaError(calc.getValue("c", 0, 0)));
  assert.deepEqual(calc.getValue("c", 0, 2), { error: "#CIRC!" });

  const cells = { A1: { v: 1 } };
  for (let r = 2; r <= 30_000; r++) cells[`A${r}`] = { f: `=A${r - 1}+1` };
  const chain = sheet("ch", "Chain", cells, 30_000, 5);
  assert.equal(createCalculator(workbook(chain)).getValue("ch", 29_999, 0), 30_000);
});

test("conditional aggregates with criteria and wildcards", () => {
  assert.equal(evalIn("=COUNTIF(B2:B5,\"pending\")"), 2);
  assert.equal(evalIn("=COUNTIF(B2:B5,\"Pend*\")"), 2);
  assert.equal(evalIn("=COUNTIF(B2:B5,\"<>Done\")"), 2);
  assert.equal(evalIn("=COUNTIF(C2:C5,\">60\")"), 3); // numeric text "75" counts
  assert.equal(evalIn("=SUMIF(B2:B5,\"Done\",C2:C5)"), 250);
  assert.equal(evalIn("=SUMIF(C2:C5,\">=100\")"), 350);
  assert.equal(evalIn("=SUMIFS(C2:C5,B2:B5,\"Pending\",D2:D5,\"North\")"), 150);
  assert.equal(evalIn("=COUNTIFS(B2:B5,\"Done\",D2:D5,\"South\")"), 1);
  assert.equal(evalIn("=AVERAGEIF(D2:D5,\"North\",C2:C5)"), 75);
  assert.equal(evalIn("=AVERAGEIFS(C2:C5,B2:B5,\"Pending\")"), 75);
  assert.equal(evalIn("=MAXIFS(C2:C5,D2:D5,\"North\")"), 100);
  assert.equal(evalIn("=MINIFS(C2:C5,D2:D5,\"North\")"), 50);
  assert.equal(evalIn("=MAXIFS(C2:C5,D2:D5,\"West\")"), 0);
  assert.deepEqual(evalIn("=AVERAGEIF(D2:D5,\"West\",C2:C5)"), { error: "#DIV/0!" });
});

test("logical and information functions", () => {
  assert.equal(evalIn("=IF(C2>60,\"High\",\"Low\")"), "High");
  assert.equal(evalIn("=IF(FALSE,1)"), false);
  assert.equal(evalIn("=IFS(C4>100,\"A\",C4>40,\"B\")"), "B");
  assert.deepEqual(evalIn("=IFS(FALSE,1)"), { error: "#N/A" });
  assert.equal(evalIn("=IFERROR(1/0,\"n/a\")"), "n/a");
  assert.equal(evalIn("=IFNA(VLOOKUP(\"zzz\",A2:C5,2,FALSE),\"none\")"), "none");
  assert.equal(evalIn("=AND(TRUE,1,C2>0)"), true);
  assert.equal(evalIn("=OR(FALSE,0)"), false);
  assert.equal(evalIn("=XOR(TRUE,TRUE,TRUE)"), true);
  assert.equal(evalIn("=NOT(0)"), true);
  assert.equal(evalIn("=ISBLANK(Z1)"), true);
  assert.equal(evalIn("=ISNUMBER(C2)"), true);
  assert.equal(evalIn("=ISTEXT(C5)"), true);
  assert.equal(evalIn("=ISERROR(1/0)"), true);
});

test("math functions", () => {
  assert.equal(evalIn("=ROUND(2.5,0)"), 3);
  assert.equal(evalIn("=ROUND(-2.5,0)"), -3);
  assert.equal(evalIn("=ROUND(1.005,2)"), 1.01);
  assert.equal(evalIn("=ROUND(1234,-2)"), 1200);
  assert.equal(evalIn("=ROUNDUP(1.21,1)"), 1.3);
  assert.equal(evalIn("=ROUNDDOWN(-1.29,1)"), -1.2);
  assert.equal(evalIn("=INT(-1.5)"), -2);
  assert.equal(evalIn("=MOD(-3,2)"), 1);
  assert.equal(evalIn("=POWER(2,10)"), 1024);
  assert.deepEqual(evalIn("=SQRT(-1)"), { error: "#NUM!" });
  assert.equal(evalIn("=PRODUCT(2,3,4)"), 24);
  assert.equal(evalIn("=ABS(-4)"), 4);
});

test("text functions", () => {
  assert.equal(evalIn("=CONCAT(A2:A3,\"!\")"), "AcmeBeta!");
  assert.equal(evalIn("=CONCATENATE(A2,\"-\",D2)"), "Acme-North");
  assert.equal(evalIn("=TEXTJOIN(\", \",TRUE,A2:A5,Z1)"), "Acme, Beta, Gamma, Delta");
  assert.equal(evalIn("=LEFT(\"Hello\",2)&RIGHT(\"Hello\")&MID(\"Hello\",2,3)"), "Heoell");
  assert.equal(evalIn("=LEN(\"abc\")"), 3);
  assert.equal(evalIn("=UPPER(\"a\")&LOWER(\"B\")&PROPER(\"hello wORLD\")"), "AbHello World");
  assert.equal(evalIn("=TRIM(\"  a   b  \")"), "a b");
  assert.equal(evalIn("=SUBSTITUTE(\"a-b-c\",\"-\",\"+\")"), "a+b+c");
  assert.equal(evalIn("=SUBSTITUTE(\"a-b-c\",\"-\",\"+\",2)"), "a-b+c");
  assert.equal(evalIn("=FIND(\"l\",\"Hello\")"), 3);
  assert.deepEqual(evalIn("=FIND(\"L\",\"Hello\")"), { error: "#VALUE!" });
  assert.equal(evalIn("=SEARCH(\"L*o\",\"Hello\")"), 3);
  assert.equal(evalIn("=VALUE(\"$1,234.5\")"), 1234.5);
});

test("TEXT and number formats", () => {
  assert.equal(evalIn("=TEXT(1234.567,\"#,##0.00\")"), "1,234.57");
  assert.equal(evalIn("=TEXT(1234.567,\"$#,##0.00\")"), "$1,234.57");
  assert.equal(evalIn("=TEXT(-5,\"$#,##0.00\")"), "-$5.00");
  assert.equal(evalIn("=TEXT(0.256,\"0.0%\")"), "25.6%");
  assert.equal(evalIn("=TEXT(0.25,\"0%\")"), "25%");
  assert.equal(evalIn("=TEXT(3.7,\"0\")"), "4");
  assert.equal(evalIn("=TEXT(3.14159,\"0.00\")"), "3.14");
  assert.equal(evalIn("=TEXT(1234567,\"#,##0\")"), "1,234,567");
  const serial = dateToSerial(2026, 12, 15);
  assert.equal(evalIn(`=TEXT(${serial},"yyyy-mm-dd")`), "2026-12-15");
  assert.equal(evalIn(`=TEXT(${serial},"dd/mm/yyyy")`), "15/12/2026");
  assert.equal(evalIn(`=TEXT(${serial},"mm/dd/yyyy")`), "12/15/2026");
  assert.equal(evalIn(`=TEXT(${serial},"dd-mmm-yyyy")`), "15-Dec-2026");
  assert.equal(evalIn(`=TEXT(${serial},"mmm d, yyyy")`), "Dec 15, 2026");
  assert.equal(formatNumber(5551234567, "(000) 000-0000"), "(555) 123-4567");
  assert.equal(formatNumber(1500, "[$€-407]#,##0.00"), "€1,500.00");
  assert.equal(formatNumber(-12, "#,##0;(#,##0)"), "(12)");
  assert.equal(formatNumber(serial + 0.75, "h:mm AM/PM"), "6:00 PM");
});

test("dates", () => {
  assert.equal(dateToSerial(2026, 12, 15), 46371);
  assert.equal(dateToSerial(1900, 1, 1), 1);
  assert.equal(dateToSerial(1900, 3, 1), 61);
  assert.equal(evalIn("=DATE(2026,12,15)"), 46371);
  assert.equal(evalIn("=DATE(2026,13,1)"), dateToSerial(2027, 1, 1));
  assert.equal(evalIn("=YEAR(46371)&\"-\"&MONTH(46371)&\"-\"&DAY(46371)"), "2026-12-15");
  assert.equal(evalIn("=YEAR(\"2026-01-31\")"), 2026);
  assert.equal(evalIn("=WEEKDAY(46371)"), 3); // Tuesday
  assert.equal(evalIn("=WEEKDAY(46371,2)"), 2);
  assert.equal(evalIn("=EOMONTH(DATE(2026,1,15),1)"), dateToSerial(2026, 2, 28));
  assert.equal(evalIn("=EDATE(DATE(2026,1,31),1)"), dateToSerial(2026, 2, 28));
  assert.equal(evalIn("=DATEDIF(DATE(2020,5,10),DATE(2026,12,15),\"Y\")"), 6);
  assert.equal(evalIn("=DATEDIF(DATE(2020,5,10),DATE(2026,12,15),\"M\")"), 79);
  assert.equal(evalIn("=DATEDIF(DATE(2026,1,20),DATE(2026,3,5),\"MD\")"), 13);
  assert.equal(evalIn("=DAYS(DATE(2026,12,25),DATE(2026,12,15))"), 10);
  const today = new Date();
  assert.equal(evalIn("=TODAY()"), dateToSerial(today.getFullYear(), today.getMonth() + 1, today.getDate()));
  assert.ok(evalIn("=NOW()") >= evalIn("=TODAY()"));
});

test("lookups", () => {
  assert.equal(evalIn("=VLOOKUP(\"beta\",A2:C5,3,FALSE)"), 250);
  assert.equal(evalIn("=VLOOKUP(\"G*\",A2:C5,2,FALSE)"), "pending");
  assert.deepEqual(evalIn("=VLOOKUP(\"x\",A2:C5,2,FALSE)"), { error: "#N/A" });
  assert.deepEqual(evalIn("=VLOOKUP(\"Acme\",A2:C5,9,FALSE)"), { error: "#REF!" });
  const tiers = sheet("t", "Tiers", {
    A1: { v: 0 }, B1: { v: "Bronze" }, A2: { v: 100 }, B2: { v: "Silver" }, A3: { v: 500 }, B3: { v: "Gold" },
    D1: { v: "x" }, E1: { v: "y" }, D2: { v: 1 }, E2: { v: 2 },
  });
  const wb = workbook(tiers);
  assert.equal(evalIn("=VLOOKUP(250,A1:B3,2)", "t", wb), "Silver");
  assert.equal(evalIn("=VLOOKUP(250,A1:B3,2,TRUE)", "t", wb), "Silver");
  assert.equal(evalIn("=HLOOKUP(\"y\",D1:E2,2,FALSE)", "t", wb), 2);
  assert.equal(evalIn("=MATCH(500,A1:A3,0)", "t", wb), 3);
  assert.equal(evalIn("=MATCH(499,A1:A3)", "t", wb), 2);
  assert.equal(evalIn("=INDEX(A1:B3,2,2)", "t", wb), "Silver");
  assert.equal(evalIn("=INDEX(A1:A3,3)", "t", wb), 500);
  assert.deepEqual(evalIn("=INDEX(A1:B3,4,1)", "t", wb), { error: "#REF!" });
  assert.equal(evalIn("=INDEX(B1:B3,MATCH(100,A1:A3,0))", "t", wb), "Silver");
  assert.equal(evalIn("=XLOOKUP(\"Gamma\",A2:A5,C2:C5)"), 50);
  assert.equal(evalIn("=XLOOKUP(\"nope\",A2:A5,C2:C5,\"missing\")"), "missing");
  assert.equal(evalIn("=XLOOKUP(250,A1:A3,B1:B3,,-1)", "t", wb), "Silver");
  assert.equal(evalIn("=XLOOKUP(250,A1:A3,B1:B3,,1)", "t", wb), "Gold");
  assert.equal(evalIn("=XLOOKUP(\"y\",D1:E1,D2:E2)", "t", wb), 2);
});

test("validateFormula gives friendly errors", () => {
  assert.deepEqual(validateFormula("=SUM(A1:A3)"), { ok: true });
  assert.deepEqual(validateFormula("SUM(A1:A3)*2"), { ok: true });
  assert.equal(validateFormula("=FOO(1)").ok, false);
  assert.match(validateFormula("=FOO(1)").error, /FOO is not a supported function/);
  assert.match(validateFormula("=Pending").error, /not a recognized name/);
  assert.match(validateFormula("=SUM(1").error, /closing parenthesis/);
  assert.match(validateFormula("=\"abc").error, /closing quote/);
  assert.match(validateFormula("=IF()").error, /IF expects 1 to 3/);
  assert.equal(validateFormula("=").ok, false);
  assert.deepEqual(evalIn("=FOO(1)"), { error: "#NAME?" });
  assert.ok(FUNCTION_NAMES.includes("XLOOKUP"));
  assert.ok(FUNCTION_NAMES.includes("MINIFS") && FUNCTION_NAMES.includes("MAXIFS"));
});

test("translateFormula shifts relative refs only", () => {
  assert.equal(translateFormula("=C2*D2", 1, 0), "=C3*D3");
  assert.equal(translateFormula("=$C$2*D$2+$E2", 3, 1), "=$C$2*E$2+$E5");
  assert.equal(translateFormula("=SUM(B2:B10)", 0, 2), "=SUM(D2:D10)");
  assert.equal(translateFormula("=SUM(A:A)", 5, 1), "=SUM(B:B)");
  assert.equal(translateFormula("=A1+1", -1, 0), "=#REF!+1");
  assert.equal(translateFormula("='Q1 Sales'!A1 & \"A1\"", 1, 0), "='Q1 Sales'!A2 & \"A1\"");
});

test("adjustFormulaForStructuralChange handles inserts and deletes", () => {
  const base = { formulaSheetName: "Clients", targetSheetName: "Clients" };
  assert.equal(adjustFormulaForStructuralChange("=SUM(C2:C5)", { ...base, axis: "row", index: 2, count: 2 }), "=SUM(C2:C7)");
  assert.equal(adjustFormulaForStructuralChange("=C5", { ...base, axis: "row", index: 0, count: 1 }), "=C6");
  assert.equal(adjustFormulaForStructuralChange("=$C$5", { ...base, axis: "row", index: 0, count: 1 }), "=$C$6");
  assert.equal(adjustFormulaForStructuralChange("=C5+C1", { ...base, axis: "row", index: 4, count: -1 }), "=#REF!+C1");
  assert.equal(adjustFormulaForStructuralChange("=SUM(C2:C5)", { ...base, axis: "row", index: 2, count: -2 }), "=SUM(C2:C3)");
  assert.equal(adjustFormulaForStructuralChange("=SUM(C2:C5)", { ...base, axis: "row", index: 0, count: -2 }), "=SUM(C1:C3)");
  assert.equal(adjustFormulaForStructuralChange("=SUM(C2:C3)", { ...base, axis: "row", index: 1, count: -2 }), "=SUM(#REF!)");
  assert.equal(adjustFormulaForStructuralChange("=SUM(B:D)", { ...base, axis: "col", index: 2, count: -1 }), "=SUM(B:C)");
  assert.equal(adjustFormulaForStructuralChange("=SUM(B:D)", { ...base, axis: "row", index: 0, count: 3 }), "=SUM(B:D)");
  assert.equal(adjustFormulaForStructuralChange("=E1", { ...base, axis: "col", index: 0, count: 2 }), "=G1");
  // Refs to another sheet are untouched; explicit refs to the target sheet move.
  assert.equal(
    adjustFormulaForStructuralChange("=A5+Clients!A5", { formulaSheetName: "Summary", targetSheetName: "Clients", axis: "row", index: 0, count: 1 }),
    "=A5+Clients!A6",
  );
});

test("renameSheetInFormula quotes names when needed", () => {
  assert.equal(renameSheetInFormula("=Clients!A1+clients!B2+A1", "Clients", "Client List"), "='Client List'!A1+'Client List'!B2+A1");
  assert.equal(renameSheetInFormula("='Q1 Sales'!A1", "Q1 Sales", "Sales"), "=Sales!A1");
  assert.equal(renameSheetInFormula("='Q1 Sales'!A1", "Q1 Sales", "Bob's"), "='Bob''s'!A1");
});

test("performance: 50k formula cells evaluate quickly", () => {
  const cells = {};
  for (let r = 1; r <= 25_000; r++) {
    cells[`A${r}`] = { v: r };
    cells[`B${r}`] = { f: `=A${r}*2` };
    cells[`C${r}`] = { f: `=IF(B${r}>100,"big","small")` };
  }
  cells.D1 = { f: "=SUM(B:B)" };
  cells.D2 = { f: "=COUNTIF(C:C,\"big\")" };
  const big = sheet("big", "Big", cells, 25_000, 5);
  const start = performance.now();
  const calc = createCalculator(workbook(big));
  assert.equal(calc.getValue("big", 0, 3), 25_000 * 25_001);
  assert.equal(calc.getValue("big", 1, 3), 25_000 - 50);
  const elapsed = performance.now() - start;
  assert.ok(elapsed < 3000, `took ${elapsed}ms`);
});
