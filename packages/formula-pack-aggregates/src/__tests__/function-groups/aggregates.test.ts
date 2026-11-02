import { describe, it } from "vitest";
import { SpreadsheetError } from "@msheet/core/errors";
import {
  ErrorType,
  approx,
  dateSerial,
  err,
  runAuditCase,
  type AuditFormulaCase,
} from "../harness";

type NamedAuditCase = [description: string, spec: AuditFormulaCase];

function runCases(cases: NamedAuditCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => runAuditCase(spec));
  });
}

const sumGrid = [
  [1, 11, 21],
  [2, 12, 22],
  [3, 13, 23],
  [4, 14, 24],
  [5, 15, 25],
  [6, 16, 26],
  [7, 17, 27],
  [8, 18, 28],
  [9, 19, 29],
  [10, 20, 30],
];

const propertyCommissionGrid = [
  [null, null, null],
  [100000, 7000, 250000],
  [200000, 14000, null],
  [300000, 21000, null],
  [400000, 28000, null],
];

const foodSalesGrid = [
  [null, null, null],
  ["Vegetables", "Tomatoes", 2300],
  ["Vegetables", "Celery", 5500],
  ["Fruits", "Oranges", 800],
  [null, "Butter", 400],
  ["Vegetables", "Carrots", 4200],
  ["Fruits", "Apples", 1200],
];

const sumIfsGrid = [
  [null, null, null],
  [5, "Apples", "Tom"],
  [4, "Apples", "Sarah"],
  [15, "Artichokes", "Tom"],
  [3, "Artichokes", "Sarah"],
  [22, "Bananas", "Tom"],
  [12, "Bananas", "Sarah"],
  [10, "Carrots", "Tom"],
  [33, "Carrots", "Sarah"],
];

const averageGrid = [
  [null, null, null],
  [10, 15, 32],
  [7, null, null],
  [9, null, null],
  [27, null, null],
  [2, null, null],
];

const regionProfitsGrid = [
  [null, null],
  ["East", 45678],
  ["West", 23789],
  ["North", -4789],
  ["South (New Office)", 0],
  ["MidWest", 9678],
];

const averageIfsQuizGrid = [
  [null, "First", "Second", "Final"],
  [null, "Quiz", "Quiz", "Exam"],
  [null, "Grade", "Grade", "Grade"],
  ["Emilio", 75, 85, 87],
  ["Julie", 94, 80, 88],
  ["Hans", 86, 93, "Incomplete"],
  ["Frederique", "Incomplete", 75, 75],
];

const averageIfsHousingGrid = [
  [null, null, null, null, null],
  ["Cozy Rambler", 230000, "Issaquah", 3, "No"],
  ["Snug Bungalow", 197000, "Bellevue", 2, "Yes"],
  ["Cool Cape Codder", 345678, "Bellevue", 4, "Yes"],
  ["Splendid Split Level", 321900, "Issaquah", 2, "Yes"],
  ["Exclusive Tudor", 450000, "Bellevue", 5, "Yes"],
  ["Classy Colonial", 395000, "Bellevue", 4, "No"],
];

const minMaxGrid = [
  [null],
  [10],
  [7],
  [9],
  [27],
  [2],
];

const countGrid = [
  [null],
  [dateSerial(2008, 12, 8)],
  [null],
  [19],
  [22.24],
  [true],
];

const countIfGrid = [
  [null, null],
  ["apples", 32],
  ["oranges", 54],
  ["peaches", 75],
  ["apples", 86],
];

const countIfsQuotaGrid = [
  [null, null, null, null],
  ["Davidoski", "Yes", "No", "No"],
  ["Burke", "Yes", "Yes", "No"],
  ["Sundaram", "Yes", "Yes", "Yes"],
  ["Levitan", "No", "Yes", "Yes"],
];

const countIfsDateGrid = [
  [null, null],
  [1, dateSerial(2011, 5, 1)],
  [2, dateSerial(2011, 5, 2)],
  [3, dateSerial(2011, 5, 3)],
  [4, dateSerial(2011, 5, 4)],
  [5, dateSerial(2011, 5, 5)],
  [6, dateSerial(2011, 5, 6)],
];

const countAGrid = [
  [null],
  [39790],
  [19],
  [22.24],
  [true],
  [new SpreadsheetError(ErrorType.DIV0)],
];

const countBlankGrid = [
  [null, null],
  [null, 6],
  [null, 27],
  [4, 34],
];

const subtotalGrid = [
  [null],
  [120],
  [10],
  [150],
  [23],
];
const subtotalDispatchCells = {
  "0,0": 1,
  "1,0": 2,
  "2,0": 3,
  "3,0": null,
  "4,0": "hello",
};

const aggregateGrid = [
  [new SpreadsheetError(ErrorType.DIV0), 82],
  [72, 65],
  [30, 95],
  [new SpreadsheetError(ErrorType.NUM), 63],
  [31, 53],
  [96, 71],
  [32, 55],
  [81, 83],
  [33, 100],
  [53, 91],
  [34, 89],
];

const productGrid = [
  [null],
  [5],
  [15],
  [30],
];

const aggregateCoercionGrid = [
  ["5"],
  [10],
  [true],
  [2],
];

const maxCoercionGrid = [
  ["5"],
  [0.5],
  [true],
  [0.3],
];

const averageIfBooleanGrid = [
  [10, "meat"],
  [true, "meat"],
  [20, "meat"],
];

const sumIfsShapeMismatchCells = {
  "0,0": 1,
  "1,0": 2,
  "2,0": 3,
  "0,1": 5,
  "1,1": 6,
};

const blankCriteriaCells = {
  "0,1": 0,
  "1,1": 1,
  "2,1": 0,
  "0,2": 10,
  "1,2": 20,
  "2,2": 30,
};

const blankCriteriaRangeCells = {
  "1,1": 1,
  "0,2": 10,
  "1,2": 20,
  "2,2": 30,
};

const usDateContext = {
  locale: "en-US",
  dateOrderPreference: "mdy" as const,
};
const frenchDialect = { decimalSeparator: "," };
const frenchContext = { decimalSeparator: "," };

describe("conformity audit: batch 1 aggregates", () => {
  describe("SUM - Microsoft Support", () => {
    runCases([
      ["sums a single vertical range example", { formula: "=SUM(A2:A10)", grid: sumGrid, expected: 54 }],
      ["sums multiple ranges in one call", { formula: "=SUM(A2:A10,C2:C10)", grid: sumGrid, expected: 288 }],
      ["sums a list of scalar cell arguments", { formula: "=SUM(A1,A2,A3,B1,B2,B3)", grid: sumGrid, expected: 42 }],
      ["sums multiple disjoint ranges", { formula: "=SUM(A1:A3,B1:B3)", grid: sumGrid, expected: 42 }],
      ["sums a single row range", { formula: "=SUM(A6:C6)", grid: sumGrid, expected: 48 }],
      ["ignores referenced text numerals and logicals", { formula: "=SUM(A1:A4)", grid: aggregateCoercionGrid, expected: 12 }],
    ]);
  });

  describe("SUMIF - Microsoft Support", () => {
    runCases([
      ["sums commissions above a property threshold", { formula: '=SUMIF(A2:A5,">160000",B2:B5)', grid: propertyCommissionGrid, expected: 63000 }],
      ["sums matching source values when sum_range is omitted", { formula: '=SUMIF(A2:A5,">160000")', grid: propertyCommissionGrid, expected: 900000 }],
      ["sums an exact numeric criterion match", { formula: "=SUMIF(A2:A5,300000,B2:B5)", grid: propertyCommissionGrid, expected: 21000 }],
      ["sums using a cell-built comparison criterion", { formula: '=SUMIF(A2:A5,">"&C2,B2:B5)', grid: propertyCommissionGrid, expected: 49000 }],
      ["sums a text category match", { formula: '=SUMIF(A2:A7,"Fruits",C2:C7)', grid: foodSalesGrid, expected: 2000 }],
      ["sums another text category match", { formula: '=SUMIF(A2:A7,"Vegetables",C2:C7)', grid: foodSalesGrid, expected: 12000 }],
      ["sums wildcard text matches", { formula: '=SUMIF(B2:B7,"*es",C2:C7)', grid: foodSalesGrid, expected: 4300 }],
      ["sums blank-category rows", { formula: '=SUMIF(A2:A7,"",C2:C7)', grid: foodSalesGrid, expected: 400 }],
    ]);
  });

  describe("SUMIFS - Microsoft Support", () => {
    runCases([
      ["sums rows matching wildcard and salesperson criteria", { formula: '=SUMIFS(A2:A9,B2:B9,"=A*",C2:C9,"Tom")', grid: sumIfsGrid, expected: 20 }],
      ["sums rows excluding bananas for Tom", { formula: '=SUMIFS(A2:A9,B2:B9,"<>Bananas",C2:C9,"Tom")', grid: sumIfsGrid, expected: 30 }],
      ["sums wildcard question-mark matches from the remarks example", { formula: '=SUMIFS(A2:A9,B2:B9,"=A*",C2:C9,"To?")', grid: sumIfsGrid, expected: 20 }],
      ["treats an omitted criteria argument as zero", { formula: '=SUMIFS(C1:C3,A1:A3,"A",B1:B3,)', grid: [["A", 0, 10], ["A", 1, 20], ["B", 0, 30]], expected: 10 }],
      ["returns value error on mismatched range shapes", { formula: '=SUMIFS(A1:A3,B1:B2,">0")', cells: sumIfsShapeMismatchCells, expected: err(ErrorType.VALUE) }],
    ]);
  });

  describe("AVERAGE - Microsoft Support", () => {
    runCases([
      ["averages a single range", { formula: "=AVERAGE(A2:A6)", grid: averageGrid, expected: 11 }],
      ["averages a range plus a direct scalar", { formula: "=AVERAGE(A2:A6,5)", grid: averageGrid, expected: 10 }],
      ["averages a row slice", { formula: "=AVERAGE(A2:C2)", grid: averageGrid, expected: 19 }],
      ["ignores direct logical and quoted numeric arguments", { formula: '=AVERAGE(TRUE,10,"12")', expected: 10 }],
      ["ignores referenced text numerals and logicals", { formula: "=AVERAGE(A1:A4)", grid: aggregateCoercionGrid, expected: 6 }],
    ]);
  });

  describe("AVERAGEIF - Microsoft Support", () => {
    runCases([
      ["averages commissions below the threshold", { formula: '=AVERAGEIF(B2:B5,"<23000")', grid: propertyCommissionGrid, expected: 14000 }],
      ["averages property values below the threshold", { formula: '=AVERAGEIF(A2:A5,"<250000")', grid: propertyCommissionGrid, expected: 150000 }],
      ["returns divide-by-zero when nothing matches", { formula: '=AVERAGEIF(A2:A5,"<95000")', grid: propertyCommissionGrid, expected: err(ErrorType.DIV0) }],
      ["averages commissions based on another range", { formula: '=AVERAGEIF(A2:A5,">250000",B2:B5)', grid: propertyCommissionGrid, expected: 24500 }],
      ["averages wildcard region matches", { formula: '=AVERAGEIF(A2:A6,"=*West",B2:B6)', grid: regionProfitsGrid, expected: 16733.5 }],
      ["excludes new-office rows with a wildcard pattern", { formula: '=AVERAGEIF(A2:A6,"<>*(New Office)",B2:B6)', grid: regionProfitsGrid, expected: 18589 }],
      ["treats an empty criteria reference as zero", { formula: "=AVERAGEIF(B1:B3,A1,C1:C3)", cells: blankCriteriaCells, expected: 20 }],
      ["ignores TRUE/FALSE cells in the range per Microsoft documentation", { formula: '=AVERAGEIF(A1:A3,">0",A1:A3)', grid: averageIfBooleanGrid, expected: 15 }],
    ]);
  });

  describe("AVERAGEIFS - Microsoft Support", () => {
    runCases([
      ["averages the first-quiz example exactly as listed on the page", { formula: '=AVERAGEIFS(B2:B5,B2:B5,">70",B2:B5,"<90")', grid: averageIfsQuizGrid, expected: 75 }],
      ["returns divide-by-zero when the second-quiz filter matches nothing", { formula: '=AVERAGEIFS(C2:C5,C2:C5,">95")', grid: averageIfsQuizGrid, expected: err(ErrorType.DIV0) }],
      ["averages final-exam scores after excluding incomplete entries", { formula: '=AVERAGEIFS(D2:D5,D2:D5,"<>Incomplete",D2:D5,">80")', grid: averageIfsQuizGrid, expected: 87.5 }],
      ["averages Bellevue homes with at least three bedrooms and a garage", { formula: '=AVERAGEIFS(B2:B7,C2:C7,"Bellevue",D2:D7,">2",E2:E7,"Yes")', grid: averageIfsHousingGrid, expected: 397839 }],
      ["averages Issaquah homes with up to three bedrooms and no garage", { formula: '=AVERAGEIFS(B2:B7,C2:C7,"Issaquah",D2:D7,"<=3",E2:E7,"No")', grid: averageIfsHousingGrid, expected: 230000 }],
      // Excel 16.114.1, probed 2026-11-02: blank criteria cells are not 0, despite the support page.
      ["does not treat blank criteria-range cells as zero", { formula: '=AVERAGEIFS(C1:C3,B1:B3,0)', cells: blankCriteriaRangeCells, expected: err(ErrorType.DIV0) }],
      ["treats an omitted criteria argument as zero", { formula: '=AVERAGEIFS(C1:C3,A1:A3,"A",B1:B3,)', grid: [["A", 0, 10], ["A", 1, 20], ["B", 0, 30]], expected: 10 }],
    ]);
  });

  describe("MIN - Microsoft Support", () => {
    runCases([
      ["returns the minimum from the page range example", { formula: "=MIN(A2:A6)", grid: minMaxGrid, expected: 2 }],
      ["returns the minimum when including a direct zero", { formula: "=MIN(A2:A6,0)", grid: minMaxGrid, expected: 0 }],
      ["ignores referenced text numerals and logicals", { formula: "=MIN(A1:A4)", grid: aggregateCoercionGrid, expected: 2 }],
    ]);
  });

  describe("MAX - Microsoft Support", () => {
    runCases([
      ["returns the maximum from the page range example", { formula: "=MAX(A2:A6)", grid: minMaxGrid, expected: 27 }],
      ["returns the maximum when including a direct scalar", { formula: "=MAX(A2:A6,30)", grid: minMaxGrid, expected: 30 }],
      ["ignores referenced text numerals and logicals", { formula: "=MAX(A1:A4)", grid: maxCoercionGrid, expected: 0.5 }],
    ]);
  });

  describe("COUNT - Microsoft Support", () => {
    runCases([
      ["counts numeric and date cells in the example range", { formula: "=COUNT(A2:A6)", grid: countGrid, expected: 3 }],
      ["counts only numeric cells in the shorter slice", { formula: "=COUNT(A5:A6)", grid: countGrid, expected: 1 }],
      ["counts the direct scalar argument in addition to the range", { formula: "=COUNT(A2:A6,2)", grid: countGrid, expected: 4 }],
      ["expands a computed array (SEQUENCE) elementwise", { formula: "=COUNT(SEQUENCE(3))", expected: 3 }],
    ]);
  });

  describe("COUNTIF - Microsoft Support", () => {
    runCases([
      ["counts exact text matches", { formula: '=COUNTIF(A2:A5,"apples")', grid: countIfGrid, expected: 2 }],
      ["counts a match using a criteria reference", { formula: "=COUNTIF(A2:A5,A4)", grid: countIfGrid, expected: 1 }],
      ["adds two COUNTIF calls to count multiple text values", { formula: "=COUNTIF(A2:A5,A2)+COUNTIF(A2:A5,A3)", grid: countIfGrid, expected: 3 }],
      ["counts numeric values above a threshold", { formula: '=COUNTIF(B2:B5,">55")', grid: countIfGrid, expected: 2 }],
      ["counts values not equal to a referenced number", { formula: '=COUNTIF(B2:B5,"<>"&B4)', grid: countIfGrid, expected: 3 }],
      ["subtracts two COUNTIF calls to isolate a numeric band", { formula: '=COUNTIF(B2:B5,">=32")-COUNTIF(B2:B5,"<=85")', grid: countIfGrid, expected: 1 }],
      ["counts any text with the wildcard asterisk example", { formula: '=COUNTIF(A2:A5,"*")', grid: countIfGrid, expected: 4 }],
      ["counts fixed-length wildcard matches", { formula: '=COUNTIF(A2:A5,"?????es")', grid: countIfGrid, expected: 2 }],
      ["counts the remark-page single-character wildcard example", { formula: '=COUNTIF(A2:A5,"apple?")', grid: countIfGrid, expected: 2 }],
    ]);
  });

  describe("COUNTIFS - Microsoft Support", () => {
    runCases([
      ["counts yes values across a single row", { formula: '=COUNTIFS(B2:D2,"=Yes")', grid: countIfsQuotaGrid, expected: 1 }],
      ["counts rows where Q1 and Q2 are both yes", { formula: '=COUNTIFS(B2:B5,"=Yes",C2:C5,"=Yes")', grid: countIfsQuotaGrid, expected: 2 }],
      ["counts matching quota positions across two rows", { formula: '=COUNTIFS(B5:D5,"=Yes",B3:D3,"=Yes")', grid: countIfsQuotaGrid, expected: 1 }],
      ["counts values between two numeric criteria", { formula: '=COUNTIFS(A2:A7,"<6",A2:A7,">1")', grid: countIfsDateGrid, expected: 4 }],
      ["counts rows matching numeric and date criteria together", { formula: '=COUNTIFS(A2:A7,"<5",B2:B7,"<5/3/2011")', grid: countIfsDateGrid, context: usDateContext, expected: 2 }],
      ["counts rows using criteria references instead of literals", { formula: '=COUNTIFS(A2:A7,"<"&A6,B2:B7,"<"&B4)', grid: countIfsDateGrid, expected: 2 }],
      ["treats an empty criteria reference as zero", { formula: "=COUNTIFS(B1:B3,A1)", cells: blankCriteriaCells, expected: 2 }],
      ["treats an omitted criteria argument as zero", { formula: '=COUNTIFS(A1:A3,"A",B1:B3,)', grid: [["A", 0], ["A", 1], ["B", 0]], expected: 1 }],
    ]);
  });

  describe("COUNTA - Microsoft Support", () => {
    runCases([
      ["counts all nonblank values in the example range", { formula: "=COUNTA(A2:A6)", grid: countAGrid, expected: 5 }],
      ["expands a computed array (SEQUENCE) elementwise", { formula: "=COUNTA(SEQUENCE(3))", expected: 3 }],
    ]);
  });

  describe("COUNTBLANK - Microsoft Support", () => {
    runCases([
      ["counts blank cells in the documented two-column range", { formula: "=COUNTBLANK(A2:B4)", grid: countBlankGrid, expected: 2 }],
      ["expands a computed array (SEQUENCE) elementwise", { formula: "=COUNTBLANK(SEQUENCE(3))", expected: 0 }],
    ]);
  });

  describe("SUBTOTAL - Microsoft Support", () => {
    runCases([
      ["sums with function_num 9", { formula: "=SUBTOTAL(9,A2:A5)", grid: subtotalGrid, expected: 303 }],
      ["averages with function_num 1", { formula: "=SUBTOTAL(1,A2:A5)", grid: subtotalGrid, expected: 75.75 }],
    ]);
  });

  describe("AGGREGATE - Microsoft Support", () => {
    runCases([
      ["returns the max while ignoring errors", { formula: "=AGGREGATE(4,6,A1:A11)", grid: aggregateGrid, expected: 96 }],
      ["returns the third-largest value while ignoring errors", { formula: "=AGGREGATE(14,6,A1:A11,3)", grid: aggregateGrid, expected: 72 }],
      ["returns the third-smallest value while ignoring errors", { formula: "=AGGREGATE(15,6,A1:A11,3)", grid: aggregateGrid, expected: 32 }],
      ["returns the inclusive percentile while ignoring errors", { formula: "=AGGREGATE(16,6,A1:A11,0.75)", grid: aggregateGrid, expected: 72 }],
      ["returns the inclusive quartile while ignoring errors", { formula: "=AGGREGATE(17,6,A1:A11,3)", grid: aggregateGrid, expected: 72 }],
      ["returns the exclusive percentile while ignoring errors", { formula: "=AGGREGATE(18,6,A1:A11,0.75)", grid: aggregateGrid, expected: 76.5 }],
      ["returns the exclusive quartile while ignoring errors", { formula: "=AGGREGATE(19,6,A1:A11,3)", grid: aggregateGrid, expected: 76.5 }],
      ["rejects out-of-range option argument", { formula: "=AGGREGATE(4,99,A1:A11)", grid: aggregateGrid, expected: err(ErrorType.VALUE) }],
      ["rejects call with missing reference argument", { formula: "=AGGREGATE(4,6)", grid: aggregateGrid, expected: err(ErrorType.VALUE) }],
      ["returns the median across both reference arguments while ignoring errors", { formula: "=AGGREGATE(12,6,A1:A11,B1:B11)", grid: aggregateGrid, expected: 68 }],
    ]);
  });

  describe("PRODUCT - Microsoft Support", () => {
    runCases([
      ["multiplies the documented input range", { formula: "=PRODUCT(A2:A4)", grid: productGrid, expected: 2250 }],
      ["multiplies the range and a direct scalar", { formula: "=PRODUCT(A2:A4,2)", grid: productGrid, expected: 4500 }],
      ["ignores referenced text numerals and logicals", { formula: "=PRODUCT(A1:A4)", grid: aggregateCoercionGrid, expected: 20 }],
    ]);
  });

  describe("runtime regression coverage", () => {
    runCases([
      ["sums a simple vertical range", {
        formula: "=SUM(A1:A3)",
        cells: { "0,0": 1, "1,0": 2, "2,0": 3 },
        expected: 6,
      }],
      ["resolves localized French SUM with semicolon separators", {
        formula: "=SOMME(A1;B1;C1)",
        cells: { "0,0": 1, "0,1": 2, "0,2": 3 },
        dialect: frenchDialect,
        context: frenchContext,
        expected: 6,
      }],
      ["accepts decimal commas in localized French SUM calls", {
        formula: "=SOMME(1,5;2)",
        dialect: frenchDialect,
        context: frenchContext,
        expected: 3.5,
      }],
      ["supports the AVG alias over ranges", {
        formula: "=AVG(A1:A3)",
        cells: { "0,0": 10, "1,0": 20, "2,0": 30 },
        expected: 20,
      }],
      ["returns min and max over simple ranges", {
        formula: "=MIN(A1:A3)+MAX(A1:A3)",
        cells: { "0,0": 5, "1,0": 2, "2,0": 8 },
        expected: 10,
      }],
      ["counts only numeric cells in simple references", {
        formula: "=COUNT(A1:A3)",
        cells: { "0,0": 1, "1,0": "hello", "2,0": 3 },
        expected: 2,
      }],
      ["counts any non-empty value, including empty text and errors", {
        formula: "=COUNTA(A1:A5)",
        cells: {
          "0,0": 1,
          "1,0": null,
          "2,0": "",
          "3,0": new SpreadsheetError(ErrorType.REF),
          "4,0": false,
        },
        expected: 4,
      }],
      ["counts blank cells and empty text", {
        formula: "=COUNTBLANK(A1:A4)",
        cells: {
          "0,0": null,
          "1,0": "",
          "2,0": 0,
          "3,0": false,
        },
        expected: 2,
      }],
      ["resolves localized French COUNTBLANK dotted names", {
        formula: "=NB.VIDE(A1:A3)",
        cells: { "1,0": "" },
        dialect: frenchDialect,
        context: frenchContext,
        expected: 3,
      }],
      ["multiplies numeric values and ignores non-numeric references", {
        formula: "=PRODUCT(A1:A3, 2)",
        cells: { "0,0": 3, "1,0": "hello", "2,0": null },
        expected: 6,
      }],
      ["applies single-criteria aggregate functions", {
        formula: '=SUMIF(A1:A4, ">3", B1:B4)+COUNTIF(A1:A4, ">=3")+AVERAGEIF(B1:B4, ">15")',
        cells: {
          "0,0": 1,
          "1,0": 3,
          "2,0": 5,
          "3,0": 7,
          "0,1": 10,
          "1,1": 20,
          "2,1": 30,
          "3,1": 40,
        },
        expected: 103,
      }],
      ["criteria functions support wildcards, blanks, and criteria references", {
        formula: '=COUNTIF(A1:A4, "ap*")+COUNTIF(A1:A4, "")+COUNTIF(A1:A4, C1)+SUMIF(A1:A4, "ap*", B1:B4)',
        cells: {
          "0,0": "apples",
          "1,0": "apricots",
          "2,0": "bananas",
          "3,0": null,
          "0,1": 1,
          "1,1": 2,
          "2,1": 3,
          "3,1": 4,
          "0,2": "ap*",
        },
        expected: 8,
      }],
      ["applies multi-criteria aggregate functions", {
        formula: '=SUMIFS(C1:C4, A1:A4, "A*", B1:B4, "Tom")+COUNTIFS(A1:A4, "A*", B1:B4, "Tom")+AVERAGEIFS(C1:C4, B1:B4, "Tom", C1:C4, ">6")',
        cells: {
          "0,0": "Apples",
          "1,0": "Apples",
          "2,0": "Bananas",
          "3,0": "Carrots",
          "0,1": "Tom",
          "1,1": "Sarah",
          "2,1": "Tom",
          "3,1": "Tom",
          "0,2": 5,
          "1,2": 4,
          "2,2": 22,
          "3,2": 10,
        },
        expected: 22,
      }],
      ["aligns optional SUMIF and AVERAGEIF result ranges from their top-left cell", {
        formula: '=SUMIF(A1:A3, ">1", B1)+AVERAGEIF(A1:A3, ">1", B1)',
        cells: {
          "0,0": 1,
          "1,0": 2,
          "2,0": 3,
          "0,1": 10,
          "1,1": 20,
          "2,1": 30,
        },
        expected: 75,
      }],
      ["rejects invalid 100-series SUBTOTAL function numbers", {
        formula: "=SUBTOTAL(112, A1:A3)",
        cells: { "0,0": 1, "1,0": 2, "2,0": 3 },
        expected: err(ErrorType.VALUE),
      }],
      ["resolves localized French criteria and aggregate names", {
        formula: '=SOMME.SI(A1:A3;"po*";B1:B3)+NB.SI(A1:A3;"po*")+MOYENNE.SI(B1:B3;">15")+SOUS.TOTAL(9;B1:B3)+AGREGAT(9;6;B1:B3)',
        cells: {
          "0,0": "pommes",
          "1,0": "poires",
          "2,0": "pomelos",
          "0,1": 10,
          "1,1": 20,
          "2,1": 30,
        },
        dialect: frenchDialect,
        context: frenchContext,
        expected: 208,
      }],
      ["COUNT counts direct scalar expressions but ignores text and error references", {
        formula: '=COUNT(TRUE, "1"&"2", 34, A1, A2, A3)',
        cells: {
          "0,0": "7",
          "1,0": 4,
          "2,0": new SpreadsheetError(ErrorType.NA),
        },
        expected: 4,
      }],
      ["COUNT ignores direct errors and error values inside references", {
        formula: "=COUNT(1/0, A1:A3)",
        cells: {
          "0,0": new SpreadsheetError(ErrorType.NA),
          "1,0": 9,
          "2,0": "4",
        },
        expected: 1,
      }],
      ["COUNT recognizes direct numeric and temporal text expressions but not referenced text", {
        formula: '=COUNT("1234.5", "02/01/2024", A1:A2)',
        cells: {
          "0,0": "1234.5",
          "1,0": "02/01/2024",
        },
        context: { locale: "en-GB", dateOrderPreference: "browser" },
        expected: 2,
      }],
    ]);

    describe("SUBTOTAL dispatch", () => {
      runCases([
        ["dispatches AVERAGE", { formula: "=SUBTOTAL(1, A1:A5)", cells: subtotalDispatchCells, expected: 2 }],
        ["dispatches COUNT", { formula: "=SUBTOTAL(2, A1:A5)", cells: subtotalDispatchCells, expected: 3 }],
        ["dispatches COUNTA", { formula: "=SUBTOTAL(3, A1:A5)", cells: subtotalDispatchCells, expected: 4 }],
        ["dispatches MAX", { formula: "=SUBTOTAL(4, A1:A5)", cells: subtotalDispatchCells, expected: 3 }],
        ["dispatches MIN", { formula: "=SUBTOTAL(5, A1:A5)", cells: subtotalDispatchCells, expected: 1 }],
        ["dispatches PRODUCT", { formula: "=SUBTOTAL(6, A1:A5)", cells: subtotalDispatchCells, expected: 6 }],
        ["dispatches STDEV.S", { formula: "=SUBTOTAL(7, A1:A5)", cells: subtotalDispatchCells, expected: 1 }],
        ["dispatches STDEV.P", { formula: "=SUBTOTAL(8, A1:A5)", cells: subtotalDispatchCells, expected: approx(Math.sqrt(2 / 3)) }],
        ["dispatches SUM", { formula: "=SUBTOTAL(9, A1:A5)", cells: subtotalDispatchCells, expected: 6 }],
        ["dispatches VAR.S", { formula: "=SUBTOTAL(10, A1:A5)", cells: subtotalDispatchCells, expected: 1 }],
        ["dispatches VAR.P", { formula: "=SUBTOTAL(11, A1:A5)", cells: subtotalDispatchCells, expected: approx(2 / 3) }],
        ["dispatches 100-series AVERAGE", { formula: "=SUBTOTAL(101, A1:A5)", cells: subtotalDispatchCells, expected: 2 }],
        ["dispatches 100-series COUNT", { formula: "=SUBTOTAL(102, A1:A5)", cells: subtotalDispatchCells, expected: 3 }],
        ["dispatches 100-series COUNTA", { formula: "=SUBTOTAL(103, A1:A5)", cells: subtotalDispatchCells, expected: 4 }],
        ["dispatches 100-series MAX", { formula: "=SUBTOTAL(104, A1:A5)", cells: subtotalDispatchCells, expected: 3 }],
        ["dispatches 100-series MIN", { formula: "=SUBTOTAL(105, A1:A5)", cells: subtotalDispatchCells, expected: 1 }],
        ["dispatches 100-series PRODUCT", { formula: "=SUBTOTAL(106, A1:A5)", cells: subtotalDispatchCells, expected: 6 }],
        ["dispatches 100-series STDEV.S", { formula: "=SUBTOTAL(107, A1:A5)", cells: subtotalDispatchCells, expected: 1 }],
        ["dispatches 100-series STDEV.P", { formula: "=SUBTOTAL(108, A1:A5)", cells: subtotalDispatchCells, expected: approx(Math.sqrt(2 / 3)) }],
        ["dispatches 100-series SUM", { formula: "=SUBTOTAL(109, A1:A5)", cells: subtotalDispatchCells, expected: 6 }],
        ["dispatches 100-series VAR.S", { formula: "=SUBTOTAL(110, A1:A5)", cells: subtotalDispatchCells, expected: 1 }],
        ["dispatches 100-series VAR.P", { formula: "=SUBTOTAL(111, A1:A5)", cells: subtotalDispatchCells, expected: approx(2 / 3) }],
      ]);
    });

    describe("AGGREGATE runtime behavior", () => {
      runCases([
        ["can ignore errors for SUM", {
          formula: "=AGGREGATE(9, 6, A1:A3)",
          cells: { "0,0": 1, "1,0": new SpreadsheetError(ErrorType.NA), "2,0": 3 },
          expected: 4,
        }],
        ["propagates errors when options do not ignore them", {
          formula: "=AGGREGATE(9, 4, A1:A3)",
          cells: { "0,0": 1, "1,0": new SpreadsheetError(ErrorType.NA), "2,0": 3 },
          expected: err(ErrorType.NA),
        }],
        ["ignores nested aggregate formulas when requested", {
          formula: "=SUBTOTAL(9, A1:A4)+AGGREGATE(9, 0, A1:A4)",
          cells: { "0,0": 1, "1,0": 2, "2,0": 3, "3,0": 6 },
          context: { cellInputs: { "3,0": "=SUBTOTAL(9,A1:A3)" } },
          expected: 12,
        }],
        ["includes nested aggregate formulas when options allow them", {
          formula: "=AGGREGATE(9, 4, A1:A4)",
          cells: { "0,0": 1, "1,0": 2, "2,0": 3, "3,0": 6 },
          context: { cellInputs: { "3,0": "=SUBTOTAL(9,A1:A3)" } },
          expected: 12,
        }],
        ["honors filtered and hidden rows for SUBTOTAL and AGGREGATE reference arguments", {
          formula: "=SUBTOTAL(9, A1:A4)+SUBTOTAL(109, A1:A4)+AGGREGATE(9, 5, A1:A4)+AGGREGATE(15, 5, A1:A4, 2)+AGGREGATE(9, 4, A1:A4)",
          cells: { "0,0": 1, "1,0": 2, "2,0": 3, "3,0": 4 },
          context: { filteredRows: [2], hiddenRows: [1] },
          expected: 31,
        }],
      ]);

      const aggregateDispatchCells = {
        "0,0": 1,
        "1,0": 2,
        "2,0": 2,
        "3,0": 4,
        "4,0": 5,
        "5,0": null,
        "6,0": "hello",
      };

      runCases([
        ["dispatches AVERAGE", { formula: "=AGGREGATE(1, 6, A1:A7)", cells: aggregateDispatchCells, expected: 2.8 }],
        ["dispatches COUNT", { formula: "=AGGREGATE(2, 6, A1:A7)", cells: aggregateDispatchCells, expected: 5 }],
        ["dispatches COUNTA", { formula: "=AGGREGATE(3, 6, A1:A7)", cells: aggregateDispatchCells, expected: 6 }],
        ["dispatches MAX", { formula: "=AGGREGATE(4, 6, A1:A7)", cells: aggregateDispatchCells, expected: 5 }],
        ["dispatches MIN", { formula: "=AGGREGATE(5, 6, A1:A7)", cells: aggregateDispatchCells, expected: 1 }],
        ["dispatches PRODUCT", { formula: "=AGGREGATE(6, 6, A1:A7)", cells: aggregateDispatchCells, expected: 80 }],
        ["dispatches STDEV.S", { formula: "=AGGREGATE(7, 6, A1:A7)", cells: aggregateDispatchCells, expected: approx(Math.sqrt(2.7)) }],
        ["dispatches STDEV.P", { formula: "=AGGREGATE(8, 6, A1:A7)", cells: aggregateDispatchCells, expected: approx(Math.sqrt(2.16)) }],
        ["dispatches SUM", { formula: "=AGGREGATE(9, 6, A1:A7)", cells: aggregateDispatchCells, expected: 14 }],
        ["dispatches VAR.S", { formula: "=AGGREGATE(10, 6, A1:A7)", cells: aggregateDispatchCells, expected: 2.7 }],
        ["dispatches VAR.P", { formula: "=AGGREGATE(11, 6, A1:A7)", cells: aggregateDispatchCells, expected: 2.16 }],
        ["dispatches MEDIAN", { formula: "=AGGREGATE(12, 6, A1:A7)", cells: aggregateDispatchCells, expected: 2 }],
        ["dispatches MODE.SNGL", { formula: "=AGGREGATE(13, 6, A1:A7)", cells: aggregateDispatchCells, expected: 2 }],
        ["dispatches LARGE", { formula: "=AGGREGATE(14, 6, A1:A7, 2)", cells: aggregateDispatchCells, expected: 4 }],
        ["dispatches SMALL", { formula: "=AGGREGATE(15, 6, A1:A7, 2)", cells: aggregateDispatchCells, expected: 2 }],
        ["dispatches PERCENTILE.INC", { formula: "=AGGREGATE(16, 6, A1:A7, 0.75)", cells: aggregateDispatchCells, expected: 4 }],
        ["dispatches QUARTILE.INC", { formula: "=AGGREGATE(17, 6, A1:A7, 3)", cells: aggregateDispatchCells, expected: 4 }],
        ["dispatches PERCENTILE.EXC", { formula: "=AGGREGATE(18, 6, A1:A7, 0.75)", cells: aggregateDispatchCells, expected: 4.5 }],
        ["dispatches QUARTILE.EXC", { formula: "=AGGREGATE(19, 6, A1:A7, 3)", cells: aggregateDispatchCells, expected: 4.5 }],
      ]);
    });
  });
});
