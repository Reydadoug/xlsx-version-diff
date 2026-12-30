import * as XLSX from "xlsx";
import diff from "fast-diff";

export type ChangeKind = "value" | "formula" | "added" | "removed" | "row-added" | "row-removed";

export interface DiffToken {
  op: "equal" | "insert" | "delete";
  text: string;
}

export interface CellChange {
  sheet: string;
  ref: string;
  kind: ChangeKind;
  oldValue?: string;
  newValue?: string;
  oldFormula?: string;
  newFormula?: string;
  /** Only set for formula changes: token-level diff of oldFormula -> newFormula. */
  formulaTokens?: DiffToken[];
  /** Key-column value of the matched row (key-column mode only). */
  key?: string;
  /** 1-based row number in v1 (matched or removed rows). */
  v1Row?: number;
  /** 1-based row number in v2 (matched or added rows). */
  v2Row?: number;
  /** True when the matched row sits at a different row number in v2. */
  rowMoved?: boolean;
}

export interface SheetSummary {
  total: number;
  values: number;
  formulas: number;
  added: number;
  removed: number;
  rowsAdded: number;
  rowsRemoved: number;
  rowsMoved: number;
}

export interface DiffSummary extends SheetSummary {
  sheetsChanged: number;
  sheetsAdded: number;
  sheetsRemoved: number;
}

export type SheetStatus = "unchanged" | "changed" | "added" | "removed";

export type MatchMode = "cells" | "key";

export interface SheetDiff {
  name: string;
  status: SheetStatus;
  changes: CellChange[];
  summary: SheetSummary;
  /** "cells" = fixed cell coordinates (default); "key" = matched by a key column. */
  mode: MatchMode;
  /** Resolved key column letter, when mode is "key". */
  keyColumn?: string;
  /** Row-1 header text of the key column, when one was found. */
  keyHeader?: string;
}

export interface WorkbookDiff {
  sheets: SheetDiff[];
  summary: DiffSummary;
  /** "key" only when every sheet in the diff is key-matched. */
  mode: MatchMode | "mixed";
}

export interface DiffOptions {
  /** Sheet name -> key column (column letter like "A" or a row-1 header name). */
  keyColumns?: Record<string, string | undefined>;
}

export interface ResolvedKeyColumn {
  index: number;
  letter: string;
  header?: string;
}

interface CellSnap {
  value: string;
  formula: string | null;
}

interface RowSnap {
  /** 0-based row index. */
  row: number;
  cells: Map<number, CellSnap>;
  key: string;
}

function emptySummary(): SheetSummary {
  return {
    total: 0,
    values: 0,
    formulas: 0,
    added: 0,
    removed: 0,
    rowsAdded: 0,
    rowsRemoved: 0,
    rowsMoved: 0,
  };
}

/** Human-readable cell value: prefer the formatted text SheetJS computed. */
function displayValue(cell: XLSX.CellObject | undefined): string {
  if (!cell) return "";
  if (typeof cell.w === "string") return cell.w;
  const v = cell.v;
  if (v === undefined || v === null) return "";
  if (v instanceof Date) return v.toISOString();
  return String(v);
}

function formulaOf(cell: XLSX.CellObject): string | null {
  if (typeof cell.f !== "string" || cell.f.length === 0) return null;
  // Some producers keep a leading "="; normalise it away.
  return cell.f.startsWith("=") ? cell.f.slice(1) : cell.f;
}

/** Snapshot every populated cell in a worksheet, keyed by A1 address. */
function snapshotSheet(ws: XLSX.WorkSheet): Map<string, CellSnap> {
  const out = new Map<string, CellSnap>();
  const ref = ws["!ref"];
  if (!ref) return out;

  const range = XLSX.utils.decode_range(ref);
  for (let r = range.s.r; r <= range.e.r; r++) {
    for (let c = range.s.c; c <= range.e.c; c++) {
      const addr = XLSX.utils.encode_cell({ r, c });
      const cell = ws[addr] as XLSX.CellObject | undefined;
      if (!cell) continue;
      const formula = formulaOf(cell);
      const value = displayValue(cell);
      if (formula === null && cell.v === undefined) continue;
      out.set(addr, { value, formula });
    }
  }
  return out;
}

function normalizeKey(value: string): string {
  return value.trim().replace(/\s+/g, " ");
}

/** Columns presented in row 1 (the header row) of a worksheet. */
export function sheetHeaders(ws: XLSX.WorkSheet | undefined): Array<{ letter: string; header: string }> {
  const out: Array<{ letter: string; header: string }> = [];
  if (!ws) return out;
  const ref = ws["!ref"];
  if (!ref) return out;
  const range = XLSX.utils.decode_range(ref);
  if (range.s.r > 0) return out;
  for (let c = range.s.c; c <= range.e.c; c++) {
    const cell = ws[XLSX.utils.encode_cell({ r: 0, c })] as XLSX.CellObject | undefined;
    const header = cell ? normalizeKey(displayValue(cell)) : "";
    if (!header) continue;
    out.push({ letter: XLSX.utils.encode_col(c), header });
  }
  return out;
}

/**
 * Resolve a key column: first as a row-1 header name (case/whitespace
 * insensitive), then as a column letter such as "A" or "AB".
 */
export function resolveKeyColumn(
  oldSheet: XLSX.WorkSheet | undefined,
  newSheet: XLSX.WorkSheet | undefined,
  keyColumn: string
): ResolvedKeyColumn | null {
  const wanted = normalizeKey(keyColumn).toLowerCase();
  if (!wanted) return null;

  for (const ws of [oldSheet, newSheet]) {
    if (!ws) continue;
    for (const { letter, header } of sheetHeaders(ws)) {
      if (normalizeKey(header).toLowerCase() === wanted) {
        return { index: XLSX.utils.decode_col(letter), letter, header };
      }
    }
  }

  const trimmed = keyColumn.trim();
  if (/^[A-Za-z]{1,3}$/.test(trimmed)) {
    const index = XLSX.utils.decode_col(trimmed.toUpperCase());
    if (index >= 0) {
      const letter = XLSX.utils.encode_col(index);
      const headerCell = oldSheet?.[XLSX.utils.encode_cell({ r: 0, c: index })] as
        | XLSX.CellObject
        | undefined;
      const header = headerCell ? normalizeKey(displayValue(headerCell)) : "";
      return { index, letter, header: header || undefined };
    }
  }
  return null;
}

function snapshotRowCells(ws: XLSX.WorkSheet, r: number, fromCol: number, toCol: number): Map<number, CellSnap> {
  const cells = new Map<number, CellSnap>();
  for (let c = fromCol; c <= toCol; c++) {
    const cell = ws[XLSX.utils.encode_cell({ r, c })] as XLSX.CellObject | undefined;
    if (!cell) continue;
    const formula = formulaOf(cell);
    const value = displayValue(cell);
    if (formula === null && cell.v === undefined) continue;
    cells.set(c, { value, formula });
  }
  return cells;
}

/** Data rows (row 1 onwards) with their key-column value. */
function snapshotDataRows(ws: XLSX.WorkSheet, keyCol: number): { rows: RowSnap[]; maxCol: number } {
  const rows: RowSnap[] = [];
  const ref = ws["!ref"];
  if (!ref) return { rows, maxCol: keyCol };
  const range = XLSX.utils.decode_range(ref);
  for (let r = Math.max(1, range.s.r); r <= range.e.r; r++) {
    const cells = snapshotRowCells(ws, r, range.s.c, range.e.c);
    if (cells.size === 0) continue;
    const keyCell = cells.get(keyCol);
    rows.push({ row: r, cells, key: keyCell ? normalizeKey(keyCell.value) : "" });
  }
  return { rows, maxCol: range.e.c };
}

function headerCells(ws: XLSX.WorkSheet, maxCol: number): Map<number, CellSnap> {
  const ref = ws["!ref"];
  if (!ref) return new Map();
  const range = XLSX.utils.decode_range(ref);
  if (range.s.r > 0) return new Map();
  return snapshotRowCells(ws, 0, range.s.c, Math.max(range.e.c, maxCol));
}

function tokenize(oldText: string, newText: string): DiffToken[] {
  // fast-diff encodes -1 delete, 0 equal, 1 insert.
  const parts = diff(oldText, newText) as Array<[number, string]>;
  const tokens: DiffToken[] = [];
  for (const [op, text] of parts) {
    if (!text) continue;
    tokens.push({
      op: op === -1 ? "delete" : op === 1 ? "insert" : "equal",
      text,
    });
  }
  return tokens;
}

function sortRefs(refs: Iterable<string>): string[] {
  return [...refs].sort((a, b) => {
    const da = XLSX.utils.decode_cell(a);
    const db = XLSX.utils.decode_cell(b);
    return da.r - db.r || da.c - db.c;
  });
}

/**
 * Express a formula's A1 references relative to the cell that holds it.
 * Two formulas that only differ because their row moved get the same key,
 * which is what keeps pure row insertions quiet in key-column mode.
 */
function formulaRelativeKey(formula: string, row: number, col: number): string {
  let out = "";
  let i = 0;
  while (i < formula.length) {
    const ch = formula[i];
    if (ch === '"' || ch === "'" || ch === "[") {
      const close = ch === '"' ? '"' : ch === "'" ? "'" : "]";
      let j = i + 1;
      while (j < formula.length) {
        if (formula[j] === close) {
          if (close !== "]" && formula[j + 1] === close) {
            j += 2;
            continue;
          }
          j++;
          break;
        }
        j++;
      }
      out += formula.slice(i, j);
      i = j;
      continue;
    }
    const rest = formula.slice(i);
    const m = /^(\$?)([A-Za-z]{1,3})(\$?)(\d+)/.exec(rest);
    if (m) {
      const prev = i > 0 ? formula[i - 1] : "";
      const trailing = rest[m[0].length] ?? "";
      const prevOk = !/[A-Za-z0-9_$.]/.test(prev);
      const trailingOk = !/[A-Za-z0-9_(]/.test(trailing);
      if (prevOk && trailingOk) {
        const absCol = m[1] === "$";
        const absRow = m[3] === "$";
        const refCol = XLSX.utils.decode_col(m[2].toUpperCase());
        const refRow = parseInt(m[4], 10) - 1;
        const colPart = absCol ? `C${refCol + 1}` : `C[${refCol - col}]`;
        const rowPart = absRow ? `R${refRow + 1}` : `R[${refRow - row}]`;
        out += rowPart + colPart;
        i += m[0].length;
        continue;
      }
    }
    out += ch;
    i++;
  }
  return out;
}

function pairChange(
  sheetName: string,
  ref: string,
  left: CellSnap | undefined,
  right: CellSnap | undefined
): CellChange | null {
  if (left && !right) {
    return {
      sheet: sheetName,
      ref,
      kind: "removed",
      oldValue: left.value,
      oldFormula: left.formula ?? undefined,
    };
  }
  if (!left && right) {
    return {
      sheet: sheetName,
      ref,
      kind: "added",
      newValue: right.value,
      newFormula: right.formula ?? undefined,
    };
  }
  if (!left || !right) return null;

  if (left.formula !== right.formula) {
    return {
      sheet: sheetName,
      ref,
      kind: "formula",
      oldValue: left.value,
      newValue: right.value,
      oldFormula: left.formula ?? undefined,
      newFormula: right.formula ?? undefined,
      formulaTokens: tokenize(left.formula ?? "", right.formula ?? ""),
    };
  }
  if (left.value !== right.value) {
    return {
      sheet: sheetName,
      ref,
      kind: "value",
      oldValue: left.value,
      newValue: right.value,
      oldFormula: left.formula ?? undefined,
      newFormula: right.formula ?? undefined,
    };
  }
  return null;
}

function countChange(summary: SheetSummary, kind: ChangeKind): void {
  switch (kind) {
    case "value":
      summary.values++;
      break;
    case "formula":
      summary.formulas++;
      break;
    case "added":
      summary.added++;
      break;
    case "removed":
      summary.removed++;
      break;
    case "row-added":
      summary.rowsAdded++;
      break;
    case "row-removed":
      summary.rowsRemoved++;
      break;
  }
}

function sheetStatus(
  oldSheet: XLSX.WorkSheet | undefined,
  newSheet: XLSX.WorkSheet | undefined,
  changeCount: number
): SheetStatus {
  if (oldSheet && newSheet) return changeCount ? "changed" : "unchanged";
  return oldSheet ? "removed" : "added";
}

function diffSheetsByCell(
  sheetName: string,
  oldSheet: XLSX.WorkSheet | undefined,
  newSheet: XLSX.WorkSheet | undefined
): SheetDiff {
  const a = oldSheet ? snapshotSheet(oldSheet) : new Map<string, CellSnap>();
  const b = newSheet ? snapshotSheet(newSheet) : new Map<string, CellSnap>();

  const refs = sortRefs(new Set<string>([...a.keys(), ...b.keys()]));
  const changes: CellChange[] = [];
  const summary = emptySummary();

  for (const ref of refs) {
    const change = pairChange(sheetName, ref, a.get(ref), b.get(ref));
    if (!change) continue;
    changes.push(change);
    countChange(summary, change.kind);
  }

  summary.total = changes.length;
  return {
    name: sheetName,
    status: sheetStatus(oldSheet, newSheet, changes.length),
    changes,
    summary,
    mode: "cells",
  };
}

function groupByKey(rows: RowSnap[]): Map<string, RowSnap[]> {
  const out = new Map<string, RowSnap[]>();
  for (const row of rows) {
    const list = out.get(row.key);
    if (list) list.push(row);
    else out.set(row.key, [row]);
  }
  return out;
}

function summarizeRow(snap: RowSnap, headers: Map<number, string>): string {
  const parts: string[] = [];
  const cols = [...snap.cells.keys()].sort((x, y) => x - y);
  for (const c of cols) {
    const cell = snap.cells.get(c);
    if (!cell) continue;
    const label = headers.get(c) || XLSX.utils.encode_col(c);
    const value = cell.formula ? `=${cell.formula}` : cell.value;
    parts.push(`${label}=${value}`);
    if (parts.length >= 8) break;
  }
  const text = parts.join("; ");
  return text.length > 400 ? text.slice(0, 397) + "…" : text;
}

function emitMatchedRow(
  sheetName: string,
  a: RowSnap,
  b: RowSnap,
  maxCol: number,
  changes: CellChange[],
  summary: SheetSummary
): void {
  const moved = a.row !== b.row;
  let rowTouched = false;

  for (let c = 0; c <= maxCol; c++) {
    const left = a.cells.get(c);
    const right = b.cells.get(c);
    if (!left && !right) continue;

    const ref = right
      ? XLSX.utils.encode_cell({ r: b.row, c })
      : XLSX.utils.encode_cell({ r: a.row, c });

    let change = pairChange(sheetName, ref, left, right);

    // A shifted row legitimately rewrites its relative references. If the
    // relative structure is identical, treat it as a move, not an edit.
    if (change && change.kind === "formula" && left?.formula && right?.formula) {
      const sameRelative =
        formulaRelativeKey(left.formula, a.row, c) === formulaRelativeKey(right.formula, b.row, c);
      if (sameRelative) {
        change =
          left.value !== right.value
            ? {
                sheet: sheetName,
                ref,
                kind: "value",
                oldValue: left.value,
                newValue: right.value,
                oldFormula: left.formula ?? undefined,
                newFormula: right.formula ?? undefined,
              }
            : null;
      }
    }

    if (!change) continue;

    change.key = a.key;
    change.v1Row = a.row + 1;
    change.v2Row = b.row + 1;
    change.rowMoved = moved;
    changes.push(change);
    countChange(summary, change.kind);
    rowTouched = true;
  }

  if (rowTouched && moved) summary.rowsMoved++;
}

function addedRowChange(
  sheetName: string,
  snap: RowSnap,
  keyCol: number,
  headers: Map<number, string>
): CellChange {
  return {
    sheet: sheetName,
    ref: XLSX.utils.encode_cell({ r: snap.row, c: keyCol }),
    kind: "row-added",
    key: snap.key,
    v2Row: snap.row + 1,
    newValue: summarizeRow(snap, headers),
  };
}

function removedRowChange(
  sheetName: string,
  snap: RowSnap,
  keyCol: number,
  headers: Map<number, string>
): CellChange {
  return {
    sheet: sheetName,
    ref: XLSX.utils.encode_cell({ r: snap.row, c: keyCol }),
    kind: "row-removed",
    key: snap.key,
    v1Row: snap.row + 1,
    oldValue: summarizeRow(snap, headers),
  };
}

function diffSheetsByKey(
  sheetName: string,
  oldSheet: XLSX.WorkSheet,
  newSheet: XLSX.WorkSheet,
  resolved: ResolvedKeyColumn
): SheetDiff {
  const keyCol = resolved.index;
  const oldData = snapshotDataRows(oldSheet, keyCol);
  const newData = snapshotDataRows(newSheet, keyCol);
  const maxCol = Math.max(oldData.maxCol, newData.maxCol);
  const changes: CellChange[] = [];
  const summary = emptySummary();

  // The header row is compared by coordinate so renamed columns stay visible.
  const oldHeader = headerCells(oldSheet, maxCol);
  const newHeader = headerCells(newSheet, maxCol);
  for (let c = 0; c <= maxCol; c++) {
    const change = pairChange(
      sheetName,
      XLSX.utils.encode_cell({ r: 0, c }),
      oldHeader.get(c),
      newHeader.get(c)
    );
    if (!change) continue;
    changes.push(change);
    countChange(summary, change.kind);
  }

  const headers = new Map<number, string>();
  for (let c = 0; c <= maxCol; c++) {
    const cell = oldHeader.get(c) ?? newHeader.get(c);
    if (cell && cell.value) headers.set(c, normalizeKey(cell.value));
  }

  const v1Rows = oldData.rows.filter((r) => r.key !== "");
  const v2Rows = newData.rows.filter((r) => r.key !== "");
  const v1Map = groupByKey(v1Rows);
  const v2Map = groupByKey(v2Rows);

  const orderedKeys: string[] = [];
  const seen = new Set<string>();
  for (const row of [...v1Rows, ...v2Rows]) {
    if (seen.has(row.key)) continue;
    seen.add(row.key);
    orderedKeys.push(row.key);
  }

  for (const key of orderedKeys) {
    const list1 = v1Map.get(key) ?? [];
    const list2 = v2Map.get(key) ?? [];
    const matched = Math.min(list1.length, list2.length);

    for (let i = 0; i < matched; i++) {
      emitMatchedRow(sheetName, list1[i], list2[i], maxCol, changes, summary);
    }
    for (let i = matched; i < list1.length; i++) {
      changes.push(removedRowChange(sheetName, list1[i], keyCol, headers));
      countChange(summary, "row-removed");
    }
    for (let i = matched; i < list2.length; i++) {
      changes.push(addedRowChange(sheetName, list2[i], keyCol, headers));
      countChange(summary, "row-added");
    }
  }

  summary.total = changes.length;
  return {
    name: sheetName,
    status: sheetStatus(oldSheet, newSheet, changes.length),
    changes,
    summary,
    mode: "key",
    keyColumn: resolved.letter,
    keyHeader: resolved.header,
  };
}

export function diffSheets(
  sheetName: string,
  oldSheet: XLSX.WorkSheet | undefined,
  newSheet: XLSX.WorkSheet | undefined,
  keyColumn?: string
): SheetDiff {
  if (keyColumn && oldSheet && newSheet) {
    const resolved = resolveKeyColumn(oldSheet, newSheet, keyColumn);
    if (resolved) {
      return diffSheetsByKey(sheetName, oldSheet, newSheet, resolved);
    }
  }
  return diffSheetsByCell(sheetName, oldSheet, newSheet);
}

/** Compare two parsed workbooks (SheetJS Workbook objects). Pure and synchronous. */
export function diffWorkbooks(
  oldWorkbook: XLSX.WorkBook,
  newWorkbook: XLSX.WorkBook,
  options: DiffOptions = {}
): WorkbookDiff {
  const keyColumns = options.keyColumns ?? {};
  const oldNames = oldWorkbook.SheetNames ?? [];
  const newNames = newWorkbook.SheetNames ?? [];
  const ordered: string[] = [...oldNames];
  for (const name of newNames) if (!ordered.includes(name)) ordered.push(name);

  const sheets: SheetDiff[] = ordered.map((name) =>
    diffSheets(name, oldWorkbook.Sheets[name], newWorkbook.Sheets[name], keyColumns[name])
  );

  const summary: DiffSummary = {
    ...emptySummary(),
    sheetsChanged: sheets.filter((s) => s.status !== "unchanged").length,
    sheetsAdded: sheets.filter((s) => s.status === "added").length,
    sheetsRemoved: sheets.filter((s) => s.status === "removed").length,
  };

  for (const sheet of sheets) {
    summary.values += sheet.summary.values;
    summary.formulas += sheet.summary.formulas;
    summary.added += sheet.summary.added;
    summary.removed += sheet.summary.removed;
    summary.rowsAdded += sheet.summary.rowsAdded;
    summary.rowsRemoved += sheet.summary.rowsRemoved;
    summary.rowsMoved += sheet.summary.rowsMoved;
    summary.total += sheet.summary.total;
  }

  const modes = new Set(sheets.map((s) => s.mode));
  const mode: WorkbookDiff["mode"] = modes.size === 1 ? [...modes][0] : "mixed";

  return { sheets, summary, mode };
}

export interface ParsedWorkbook {
  workbook: XLSX.WorkBook;
  sheetCount: number;
}

/** Parse workbook bytes entirely in memory. No network, no disk writes. */
export function parseWorkbook(data: ArrayBuffer, fileName: string): ParsedWorkbook {
  const workbook = XLSX.read(new Uint8Array(data), {
    type: "array",
    cellFormula: true,
    cellDates: true,
    cellNF: true,
    cellText: true,
    dense: false,
    WTF: false,
    // CSV files have no sheet names; give them a stable label.
    ...(fileName.toLowerCase().endsWith(".csv") ? {} : {}),
  });
  if (!workbook.SheetNames || workbook.SheetNames.length === 0) {
    throw new Error(`No sheets found in ${fileName}.`);
  }
  return { workbook, sheetCount: workbook.SheetNames.length };
}

export function filterChanges(
  changes: CellChange[],
  filter: "all" | "values" | "formulas" | "structural"
): CellChange[] {
  switch (filter) {
    case "values":
      return changes.filter((c) => c.kind === "value");
    case "formulas":
      return changes.filter((c) => c.kind === "formula");
    case "structural":
      return changes.filter(
        (c) => c.kind === "added" || c.kind === "removed" || c.kind === "row-added" || c.kind === "row-removed"
      );
    default:
      return changes;
  }
}
