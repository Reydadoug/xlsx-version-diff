import type { CellChange, MatchMode, WorkbookDiff } from "./diffWorkbook";

function csvEscape(value: string): string {
  if (/[",\n\r]/.test(value)) return `"${value.replace(/"/g, '""')}"`;
  return value;
}

function rowLabel(change: CellChange): string {
  const parts: string[] = [];
  if (change.v1Row !== undefined) parts.push(`v1:${change.v1Row}`);
  if (change.v2Row !== undefined) parts.push(`v2:${change.v2Row}`);
  return parts.join(" → ");
}

export function changesToCsv(changes: CellChange[], mode: MatchMode = "cells"): string {
  const base = ["Sheet", "Cell", "Type", "Old Value", "New Value", "Old Formula", "New Formula"];
  const keyed = ["Key", "v1 Row", "v2 Row", "Row Status"];
  // Key/row columns lead when key matching is active so the identity is readable.
  const header = mode === "key" ? [...keyed, ...base] : base;

  const rows = changes.map((c) => {
    const baseCells = [
      c.sheet,
      c.ref,
      c.kind,
      c.oldValue ?? "",
      c.newValue ?? "",
      c.oldFormula ? `=${c.oldFormula}` : "",
      c.newFormula ? `=${c.newFormula}` : "",
    ];
    if (mode !== "key") return baseCells;
    const keyedCells = [
      c.key ?? "",
      c.v1Row !== undefined ? String(c.v1Row) : "",
      c.v2Row !== undefined ? String(c.v2Row) : "",
      c.kind === "row-added" ? "added row" : c.kind === "row-removed" ? "removed row" : c.rowMoved ? "moved" : "matched",
    ];
    return [...keyedCells, ...baseCells];
  });

  return [header, ...rows].map((r) => r.map(csvEscape).join(",")).join("\r\n") + "\r\n";
}

function htmlEscape(value: string): string {
  return value
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function changeRowHtml(c: CellChange, keyMode: boolean): string {
  const oldText = c.kind === "row-removed" ? c.oldValue ?? "" : c.oldFormula ? "=" + c.oldFormula : c.oldValue ?? "";
  const newText = c.kind === "row-added" ? c.newValue ?? "" : c.newFormula ? "=" + c.newFormula : c.newValue ?? "";
  const rowInfo = rowLabel(c);
  const moved = c.rowMoved ? "moved" : "";
  const identity = keyMode
    ? `<td class="key"><code>${htmlEscape(c.key ?? "")}</code></td>
  <td class="rows">${htmlEscape(rowInfo)}${moved ? ` <span class="moved">moved</span>` : ""}</td>`
    : "";
  return `<tr class="${c.kind}">
  ${identity}<td>${htmlEscape(c.ref)}</td>
  <td>${htmlEscape(c.kind)}</td>
  <td>${htmlEscape(oldText)}</td>
  <td>${htmlEscape(newText)}</td>
</tr>`;
}

export function diffToHtml(diff: WorkbookDiff, oldName: string, newName: string): string {
  const s = diff.summary;
  const keyMode = diff.mode === "key";
  const sections = diff.sheets
    .filter((sheet) => sheet.changes.length > 0)
    .map((sheet) => {
      const rows = sheet.changes.map((c) => changeRowHtml(c, keyMode)).join("\n");
      const keyNote = sheet.mode === "key"
        ? `<span class="keynote">matched by ${htmlEscape(sheet.keyHeader ?? "column")} (${htmlEscape(sheet.keyColumn ?? "")})</span>`
        : "";
      const head = keyMode
        ? `<tr><th>Key</th><th>v1 row → v2 row</th><th>Cell</th><th>Type</th><th>Old</th><th>New</th></tr>`
        : `<tr><th>Cell</th><th>Type</th><th>Old</th><th>New</th></tr>`;
      return `<section>
<h2>${htmlEscape(sheet.name)} <span class="badge">${htmlEscape(sheet.status)}</span> ${keyNote}</h2>
<table>
<thead>${head}</thead>
<tbody>
${rows}
</tbody>
</table>
</section>`;
    })
    .join("\n");

  return `<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<title>XLSX Version Diff — ${htmlEscape(oldName)} → ${htmlEscape(newName)}</title>
<style>
  body { font-family: -apple-system, "Segoe UI", Roboto, sans-serif; margin: 2rem; color: #16181d; background: #ffffff; }
  h1 { font-size: 1.35rem; margin: 0 0 .25rem; }
  .meta { color: #5b6472; font-size: .85rem; margin-bottom: 1.5rem; }
  .summary { display: flex; flex-wrap: wrap; gap: .5rem; margin-bottom: 1.75rem; }
  .stat { border: 1px solid #dfe3ea; border-radius: 6px; padding: .5rem .75rem; font-size: .8rem; }
  .stat b { font-size: 1.05rem; display: block; }
  h2 { font-size: 1rem; margin: 1.5rem 0 .5rem; }
  .badge { font-size: .7rem; text-transform: uppercase; letter-spacing: .04em; color: #5b6472; border: 1px solid #dfe3ea; border-radius: 99px; padding: .1rem .45rem; vertical-align: middle; }
  .keynote { font-size: .72rem; color: #5b6472; font-weight: 400; margin-left: .4rem; }
  table { border-collapse: collapse; width: 100%; font-size: .82rem; }
  th, td { border-bottom: 1px solid #e7eaf0; padding: .35rem .5rem; text-align: left; vertical-align: top; }
  th { background: #f4f6fa; font-weight: 600; }
  tr.value td { background: #fffbeb; }
  tr.formula td { background: #eef4ff; }
  tr.added td, tr.row-added td { background: #ecfdf3; }
  tr.removed td, tr.row-removed td { background: #fef2f2; }
  td.key code { font-family: ui-monospace, SFMono-Regular, Menlo, monospace; font-weight: 600; }
  td.rows { color: #5b6472; font-size: .76rem; white-space: nowrap; }
  .moved { background: #e8f0ff; color: #23408f; border-radius: 99px; padding: .05rem .35rem; font-size: .68rem; }
  code { font-family: ui-monospace, SFMono-Regular, Menlo, monospace; }
  @media (prefers-color-scheme: dark) {
    body { background: #0e1116; color: #e6ebf2; }
    .meta, .keynote, td.rows, .badge { color: #93a0b0; }
    .stat { border-color: #263041; }
    .badge { border-color: #263041; }
    th, td { border-bottom-color: #202838; }
    th { background: #171d27; }
    tr.value td { background: #2a2412; }
    tr.formula td { background: #16203a; }
    tr.added td, tr.row-added td { background: #10261a; }
    tr.removed td, tr.row-removed td { background: #2a1416; }
    .moved { background: #182644; color: #9fbcff; }
  }
</style>
</head>
<body>
<h1>XLSX Version Diff</h1>
<div class="meta">${htmlEscape(oldName)} → ${htmlEscape(newName)} · ${diff.mode === "key" ? "key-column matching" : "cell-coordinate matching"} · generated ${new Date().toISOString()}</div>
<div class="summary">
  <div class="stat"><b>${s.sheetsChanged}</b>sheets changed</div>
  <div class="stat"><b>${s.values}</b>value diffs</div>
  <div class="stat"><b>${s.formulas}</b>formula diffs</div>
  <div class="stat"><b>${s.added}</b>cells added</div>
  <div class="stat"><b>${s.removed}</b>cells removed</div>
  <div class="stat"><b>${s.rowsAdded}</b>rows added</div>
  <div class="stat"><b>${s.rowsRemoved}</b>rows removed</div>
  <div class="stat"><b>${s.rowsMoved}</b>rows moved</div>
</div>
${sections || "<p>No differences found.</p>"}
</body>
</html>
`;
}

export function downloadText(fileName: string, text: string, mime: string): void {
  const blob = new Blob([text], { type: mime });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  a.remove();
  // Give the browser a tick to start the download before revoking.
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}
