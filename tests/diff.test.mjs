import * as XLSX from "xlsx";
import { diffWorkbooks, diffSheets, filterChanges, sheetHeaders } from "../src/lib/diffWorkbook.ts";
import { changesToCsv, diffToHtml } from "../src/lib/export.ts";

function book(sheets) {
  const wb = XLSX.utils.book_new();
  for (const [name, rows] of Object.entries(sheets)) {
    const ws = XLSX.utils.aoa_to_sheet(rows);
    XLSX.utils.book_append_sheet(wb, ws, name);
  }
  return wb;
}

const assert = (cond, msg) => {
  if (!cond) {
    console.error("FAIL:", msg);
    process.exit(1);
  }
};

function sheet(rows) {
  return XLSX.utils.aoa_to_sheet(rows);
}

function put(ws, addr, v, f) {
  ws[addr] = f ? { t: "n", f, v } : { t: "n", v };
}

/* ------------------------------------------------------------------ */
/* 1. Cell-coordinate mode (default, unchanged behaviour)              */
/* ------------------------------------------------------------------ */

const v1 = book({
  Revenue: [
    ["Item", "Q1", "Q2", "Total"],
    ["Widgets", 100, 200, null],
    ["Gadgets", 50, 75, null],
  ],
  OldSheet: [["x"], [1]],
});

const v2 = book({
  Revenue: [
    ["Item", "Q1", "Q2", "Total"],
    ["Widgets", 100, 250, null],
    ["Gadgets", 50, 75, null],
  ],
  NewSheet: [["y"], [2]],
});

v1.Sheets.Revenue.D2 = { t: "n", f: "B2+C2", v: 300 };
v1.Sheets.Revenue.D3 = { t: "n", f: "B3+C3", v: 125 };
v2.Sheets.Revenue.D2 = { t: "n", f: "B2+C2*1.1", v: 375 };
v2.Sheets.Revenue.D3 = { t: "n", f: "B3+C3", v: 125 };
delete v2.Sheets.Revenue.A3;
delete v2.Sheets.Revenue.B3;
delete v2.Sheets.Revenue.C3;
delete v2.Sheets.Revenue.D3;

const result = diffWorkbooks(v1, v2);
assert(result.mode === "cells", "default mode is cell coordinates");
assert(result.sheets.every((s) => s.mode === "cells"), "every sheet defaults to cells");
const flat = result.sheets.flatMap((s) => s.changes.map((c) => ({ ...c })));

console.log("cell-mode summary:", JSON.stringify(result.summary));
console.log("sheets:", result.sheets.map((s) => `${s.name}:${s.status}:${s.summary.total}`).join(" | "));

const valueChange = flat.find((c) => c.ref === "C2");
assert(valueChange && valueChange.kind === "value", "C2 should be a value change");
assert(valueChange.oldValue === "200" && valueChange.newValue === "250", "C2 old/new values");

const formulaChange = flat.find((c) => c.ref === "D2" && c.kind === "formula");
assert(formulaChange, "D2 should be a formula change");
assert(formulaChange.formulaTokens.some((t) => t.op === "insert"), "formula diff has insert token");
assert(formulaChange.formulaTokens.map((t) => t.text).join("") === "B2+C2*1.1", "reconstructed new formula");

assert(result.sheets.find((s) => s.name === "OldSheet").status === "removed", "OldSheet removed");
assert(result.sheets.find((s) => s.name === "NewSheet").status === "added", "NewSheet added");
assert(flat.some((c) => c.ref === "A3" && c.kind === "removed"), "A3 removed");
assert(result.summary.sheetsChanged === 3, "3 sheets changed");

assert(filterChanges(flat, "values").every((c) => c.kind === "value"), "values filter");
const onlyFormulas = filterChanges(flat, "formulas");
assert(onlyFormulas.length === 1 && onlyFormulas[0].ref === "D2", "formulas filter");
assert(
  filterChanges(flat, "structural").every((c) => c.kind === "added" || c.kind === "removed"),
  "structural filter"
);

/* ------------------------------------------------------------------ */
/* 2. Key-column mode                                                  */
/* ------------------------------------------------------------------ */

// v1: Widgets, Gadgets, Cable, Bolt
const keyV1 = sheet([
  ["Item", "Q1", "Q2", "Total"],
  ["Widgets", 100, 200, null],
  ["Gadgets", 50, 75, null],
  ["Cable", 25, 30, null],
  ["Bolt", 10, 20, null],
]);
put(keyV1, "D2", 300, "B2+C2");
put(keyV1, "D3", 125, "B3+C3");
put(keyV1, "D4", 55, "B4+C4");
put(keyV1, "D5", 30, "B5+C5");

// v2: inserted row at the top; Widgets/Cable merely move; Gadgets changed;
// Bolt removed; Nut added.
const keyV2 = sheet([
  ["Item", "Q1", "Q2", "Total"],
  ["Inserted", 1, 1, null],
  ["Widgets", 100, 200, null],
  ["Gadgets", 50, 80, null],
  ["Cable", 25, 30, null],
  ["Nut", 5, 5, null],
]);
put(keyV2, "D2", 2, "B2+C2");
put(keyV2, "D3", 300, "B3+C3");
put(keyV2, "D4", 130, "B4+C4*1.1");
put(keyV2, "D5", 55, "B5+C5");
put(keyV2, "D6", 10, "B6+C6");

const keyResult = diffWorkbooks(
  { SheetNames: ["Inventory"], Sheets: { Inventory: keyV1 } },
  { SheetNames: ["Inventory"], Sheets: { Inventory: keyV2 } },
  { keyColumns: { Inventory: "Item" } }
);
const keySheet = keyResult.sheets[0];
const keyChanges = keySheet.changes;

console.log("key-mode summary:", JSON.stringify(keyResult.summary));
console.log(
  "key-mode changes:",
  keyChanges.map((c) => `${c.key ?? "-"}!${c.ref}:${c.kind}${c.rowMoved ? "(moved)" : ""}`).join(" | ")
);

// Header-name resolution, not just column letters.
assert(keyResult.mode === "key", "workbook mode is key");
assert(keySheet.mode === "key", "sheet mode is key");
assert(keySheet.keyColumn === "A", `resolved key column letter, got ${keySheet.keyColumn}`);
assert(keySheet.keyHeader === "Item", "resolved key header");

// (a) Inserting a row at the top must not shift/flag unrelated rows.
assert(!keyChanges.some((c) => c.key === "Cable"), "Cable is unchanged despite moving 4 -> 5");
assert(!keyChanges.some((c) => c.key === "Widgets"), "Widgets is unchanged despite moving 2 -> 3");
assert(
  keyChanges.every((c) => c.key !== "Cable" || c.kind === "value"),
  "no phantom formula churn on shifted rows"
);

// (b) Added row: key only in v2.
const addedRows = keyChanges.filter((c) => c.kind === "row-added");
assert(addedRows.length === 2, `expected 2 added rows, got ${addedRows.length}`);
const inserted = addedRows.find((c) => c.key === "Inserted");
assert(inserted, "Inserted row detected as added row");
assert(inserted.v2Row === 2, `Inserted is v2 row 2, got ${inserted.v2Row}`);
assert(inserted.newValue.includes("Q1=1"), "added row carries a cell summary");
assert(addedRows.some((c) => c.key === "Nut"), "Nut row added");

// (c) Removed row: key only in v1.
const removedRows = keyChanges.filter((c) => c.kind === "row-removed");
assert(removedRows.length === 1 && removedRows[0].key === "Bolt", "Bolt row removed");
assert(removedRows[0].v1Row === 5, `Bolt is v1 row 5, got ${removedRows[0].v1Row}`);
assert(removedRows[0].oldValue.includes("Q2=20"), "removed row carries a cell summary");

// (d) Value + formula change on a moved row, with row tracking.
const gadgetChanges = keyChanges.filter((c) => c.key === "Gadgets");
assert(gadgetChanges.length === 2, `Gadgets has 2 changes, got ${gadgetChanges.length}`);
const gadgetValue = gadgetChanges.find((c) => c.kind === "value");
assert(gadgetValue, "Gadgets value change detected");
assert(gadgetValue.oldValue === "75" && gadgetValue.newValue === "80", "Gadgets Q2 75 -> 80");
assert(gadgetValue.v1Row === 3 && gadgetValue.v2Row === 4, "Gadgets tracked 3 -> 4");
assert(gadgetValue.rowMoved === true, "Gadgets flagged as moved");

const gadgetFormula = gadgetChanges.find((c) => c.kind === "formula");
assert(gadgetFormula, "Gadgets formula change detected on moved row");
assert(gadgetFormula.rowMoved === true, "formula change flagged moved");
assert(gadgetFormula.formulaTokens.some((t) => t.op === "insert"), "formula change keeps inline diff");
assert(
  gadgetFormula.formulaTokens
    .filter((t) => t.op !== "delete")
    .map((t) => t.text)
    .join("") === "B4+C4*1.1",
  "formula token diff reconstructs new formula"
);
assert(
  gadgetFormula.formulaTokens.filter((t) => t.op !== "insert").map((t) => t.text).join("") === "B3+C3",
  "formula token diff preserves the full old formula"
);
assert(
  gadgetFormula.formulaTokens.some((t) => t.op === "delete"),
  "formula change records removed tokens"
);

// Summary counts.
assert(keySheet.summary.values === 1, "1 value change");
assert(keySheet.summary.formulas === 1, "1 formula change");
assert(keySheet.summary.rowsAdded === 2, "2 rows added");
assert(keySheet.summary.rowsRemoved === 1, "1 row removed");
assert(keySheet.summary.rowsMoved === 1, "1 matched row moved");
assert(keyResult.summary.rowsMoved === 1, "workbook summary carries moved rows");

// Column-letter form also works, and filters include new row kinds as structural.
const byLetter = diffSheets("Inventory", keyV1, keyV2, "A");
assert(byLetter.mode === "key" && byLetter.keyColumn === "A", "column letter 'A' resolves");
const structural = filterChanges(keyChanges, "structural");
assert(structural.every((c) => c.kind === "added" || c.kind === "removed" || c.kind === "row-added" || c.kind === "row-removed"), "structural filter includes rows");
assert(structural.some((c) => c.kind === "row-added"), "structural filter includes added rows");

// Headers helper used by the UI selector.
const headers = sheetHeaders(keyV1);
assert(headers.length === 4 && headers[0].header === "Item" && headers[0].letter === "A", "sheetHeaders lists row-1 headers");

/* ------------------------------------------------------------------ */
/* 3. Exports carry key/row info in key mode                           */
/* ------------------------------------------------------------------ */

const keyCsv = changesToCsv(keyChanges, "key");
const headerLine = keyCsv.split("\r\n")[0];
assert(headerLine.startsWith("Key,v1 Row,v2 Row,Row Status,"), `key-mode CSV header, got: ${headerLine}`);
const gadgetLine = keyCsv.split("\r\n").find((l) => l.startsWith("Gadgets,"));
assert(gadgetLine && gadgetLine.includes("moved"), "CSV marks moved rows");
const htmlOut = diffToHtml(keyResult, "v1.xlsx", "v2.xlsx");
assert(htmlOut.includes("<th>Key</th>"), "HTML report has a Key column");
assert(htmlOut.includes("matched by Item (A)"), "HTML report names the key column");
assert(htmlOut.includes("moved"), "HTML report shows moved indicator");
assert(htmlOut.includes("key-column matching"), "HTML report labels the matching mode");

console.log("ALL ASSERTIONS PASSED");
