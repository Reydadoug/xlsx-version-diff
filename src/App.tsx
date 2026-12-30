import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import type { WorkBook } from "xlsx";
import type { ChangeKind, CellChange, SheetDiff, WorkbookDiff } from "./lib/diffWorkbook";
import { diffWorkbooks, filterChanges, parseWorkbook, sheetHeaders } from "./lib/diffWorkbook";
import { changesToCsv, diffToHtml, downloadText } from "./lib/export";

type Version = "v1" | "v2";
type FilterKey = "all" | "values" | "formulas" | "structural";

interface LoadedFile {
  name: string;
  workbook: WorkBook;
  sheetCount: number;
}

const ACCEPT = ".xlsx,.xlsm,.xls,.ods,.csv";

const THEME_STORAGE_KEY = "xvd-theme";

type Theme = "light" | "dark";

function systemTheme(): Theme {
  if (typeof window !== "undefined" && typeof window.matchMedia === "function") {
    return window.matchMedia("(prefers-color-scheme: dark)").matches ? "dark" : "light";
  }
  return "light";
}

function initialTheme(): Theme {
  try {
    const saved = window.localStorage.getItem(THEME_STORAGE_KEY);
    if (saved === "light" || saved === "dark") return saved;
  } catch {
    // localStorage can be unavailable (privacy mode); fall back to the OS.
  }
  return systemTheme();
}

const KIND_LABEL: Record<ChangeKind, string> = {
  value: "Value",
  formula: "Formula",
  added: "Cell added",
  removed: "Cell removed",
  "row-added": "Row added",
  "row-removed": "Row removed",
};

function DropZone({
  which,
  file,
  onFile,
  onError,
}: {
  which: Version;
  file: LoadedFile | null;
  onFile: (version: Version, file: File) => void;
  onError: (message: string) => void;
}) {
  const [over, setOver] = useState(false);
  const inputRef = useRef<HTMLInputElement>(null);

  const handleFiles = useCallback(
    (files: FileList | null) => {
      const picked = files?.[0];
      if (!picked) return;
      const ext = picked.name.slice(picked.name.lastIndexOf(".")).toLowerCase();
      if (!ACCEPT.split(",").includes(ext)) {
        onError(`${picked.name}: unsupported file type. Allowed: ${ACCEPT}`);
        return;
      }
      onFile(which, picked);
    },
    [which, onFile, onError]
  );

  return (
    <div
      className={`dropzone${over ? " over" : ""}${file ? " loaded" : ""}`}
      onDragOver={(e) => {
        e.preventDefault();
        setOver(true);
      }}
      onDragLeave={() => setOver(false)}
      onDrop={(e) => {
        e.preventDefault();
        setOver(false);
        handleFiles(e.dataTransfer.files);
      }}
      onClick={() => inputRef.current?.click()}
      role="button"
      tabIndex={0}
      onKeyDown={(e) => {
        if (e.key === "Enter" || e.key === " ") inputRef.current?.click();
      }}
    >
      <input
        ref={inputRef}
        type="file"
        accept={ACCEPT}
        hidden
        onChange={(e) => {
          handleFiles(e.target.files);
          e.target.value = "";
        }}
      />
      <span className="dz-tag">{which.toUpperCase()}</span>
      {file ? (
        <>
          <span className="dz-name" title={file.name}>
            {file.name}
          </span>
          <span className="dz-meta">
            {file.sheetCount} sheet{file.sheetCount === 1 ? "" : "s"}
          </span>
        </>
      ) : (
        <>
          <span className="dz-name">Drop workbook here</span>
          <span className="dz-meta">or click to choose</span>
        </>
      )}
    </div>
  );
}

function FormulaTokens({ change }: { change: CellChange }) {
  if (change.kind !== "formula") {
    const shown = change.kind === "removed" ? change.oldFormula : change.newFormula;
    return <code>{shown ? `=${shown}` : shown ?? ""}</code>;
  }
  return (
    <code>
      =
      {change.formulaTokens?.map((t, i) => (
        <span key={i} className={`tok ${t.op}`}>
          {t.text}
        </span>
      ))}
    </code>
  );
}

function oldCell(c: CellChange): string {
  if (c.kind === "formula") return c.oldFormula ? `=${c.oldFormula}` : c.oldValue ?? "";
  return c.oldValue ?? "";
}

function newCell(c: CellChange): string {
  if (c.kind === "formula") return c.newFormula ? `=${c.newFormula}` : c.newValue ?? "";
  return c.newValue ?? "";
}

export default function App() {
  const [v1, setV1] = useState<LoadedFile | null>(null);
  const [v2, setV2] = useState<LoadedFile | null>(null);
  const [diff, setDiff] = useState<WorkbookDiff | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);
  const [activeSheet, setActiveSheet] = useState<string | null>(null);
  const [filter, setFilter] = useState<FilterKey>("all");
  // Per-sheet key column selection. "" / absent = cell coordinates (default).
  const [keyBySheet, setKeyBySheet] = useState<Record<string, string>>({});
  const [theme, setTheme] = useState<Theme>(initialTheme);

  useEffect(() => {
    document.documentElement.dataset.theme = theme;
    document.documentElement.style.colorScheme = theme;
  }, [theme]);

  const toggleTheme = useCallback(() => {
    setTheme((prev) => {
      const next: Theme = prev === "dark" ? "light" : "dark";
      try {
        window.localStorage.setItem(THEME_STORAGE_KEY, next);
      } catch {
        // Persisting is best-effort; the theme still applies for this session.
      }
      return next;
    });
  }, []);


  const handleFile = useCallback(async (which: Version, file: File) => {
    setError(null);
    setBusy(true);
    try {
      const buf = await file.arrayBuffer();
      const parsed = parseWorkbook(buf, file.name);
      const loaded: LoadedFile = {
        name: file.name,
        workbook: parsed.workbook,
        sheetCount: parsed.sheetCount,
      };
      if (which === "v1") setV1(loaded);
      else setV2(loaded);
    } catch (e) {
      setError(e instanceof Error ? e.message : String(e));
    } finally {
      setBusy(false);
    }
  }, []);

  const runDiff = useCallback(
    (keyColumns: Record<string, string>, keepSheet?: boolean) => {
      if (!v1 || !v2) return;
      setError(null);
      try {
        const result = diffWorkbooks(v1.workbook, v2.workbook, { keyColumns });
        setDiff(result);
        if (keepSheet) {
          setActiveSheet((prev) =>
            prev && result.sheets.some((s) => s.name === prev) ? prev : result.sheets[0]?.name ?? null
          );
        } else {
          setActiveSheet(result.sheets[0]?.name ?? null);
        }
      } catch (e) {
        setError(e instanceof Error ? e.message : String(e));
      }
    },
    [v1, v2]
  );

  // Re-run automatically whenever the match mode changes (and on first load).
  useEffect(() => {
    if (v1 && v2) runDiff(keyBySheet, true);
    // keyBySheet is the trigger; runDiff is stable enough for this interaction.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [keyBySheet]);

  const reset = useCallback(() => {
    setV1(null);
    setV2(null);
    setDiff(null);
    setError(null);
    setActiveSheet(null);
    setFilter("all");
    setKeyBySheet({});
  }, []);

  const selectedSheet: SheetDiff | undefined = useMemo(
    () => diff?.sheets.find((s) => s.name === activeSheet),
    [diff, activeSheet]
  );

  // Header columns from row 1 of the active sheet (v1 preferred, then v2).
  const headerOptions = useMemo(() => {
    if (!v1 || !v2 || !activeSheet) return [];
    const ws = v1.workbook.Sheets[activeSheet] ?? v2.workbook.Sheets[activeSheet];
    return sheetHeaders(ws);
  }, [v1, v2, activeSheet]);

  const activeKeyMode = selectedSheet?.mode === "key";

  const visibleChanges: CellChange[] = useMemo(
    () => (selectedSheet ? filterChanges(selectedSheet.changes, filter) : []),
    [selectedSheet, filter]
  );

  const visibleChangesBySheet: Record<string, CellChange[]> = useMemo(() => {
    const out: Record<string, CellChange[]> = {};
    for (const sheet of diff?.sheets ?? []) out[sheet.name] = filterChanges(sheet.changes, filter);
    return out;
  }, [diff, filter]);

  const allVisibleCount = useMemo(
    () => Object.values(visibleChangesBySheet).reduce((n, list) => n + list.length, 0),
    [visibleChangesBySheet]
  );

  const exportCsv = () => {
    if (!diff) return;
    const name = `xlsx-diff-${v1?.name.replace(/\.[^.]+$/, "") || "v1"}-vs-${v2?.name.replace(/\.[^.]+$/, "") || "v2"}.csv`;
    // The active sheet drives the identity columns: if it is key-matched, emit key/row columns.
    const changes = visibleChanges.length ? visibleChanges : selectedSheet ? [] : [];
    const target = changes.length ? changes : (selectedSheet ? visibleChanges : []);
    const mode = activeKeyMode ? "key" : "cells";
    downloadText(name, changesToCsv(target, mode), "text/csv;charset=utf-8");
  };

  const exportHtml = () => {
    if (!diff) return;
    const name = `xlsx-diff-${v1?.name.replace(/\.[^.]+$/, "") || "v1"}-vs-${v2?.name.replace(/\.[^.]+$/, "") || "v2"}.html`;
    downloadText(name, diffToHtml(diff, v1?.name ?? "v1", v2?.name ?? "v2"), "text/html;charset=utf-8");
  };

  const s = diff?.summary;

  return (
    <div className="app">
      <header className="topbar">
        <div className="brand">
          <span className="logo">Δ</span>
          <div>
            <h1>XLSX Version Diff</h1>
            <p className="sub">Cell-level and formula-level diffs. Runs entirely on this machine.</p>
          </div>
        </div>
        <div className="topbar-actions">
          <button
            className="theme-toggle"
            onClick={toggleTheme}
            aria-label={`Switch to ${theme === "dark" ? "light" : "dark"} mode`}
            title={`Switch to ${theme === "dark" ? "light" : "dark"} mode`}
          >
            <span aria-hidden="true">{theme === "dark" ? "☀" : "☾"}</span>
            {theme === "dark" ? "Light" : "Dark"}
          </button>
          <div className="offline-pill">100% offline</div>
        </div>
      </header>

      <main className="content">
        <section className="loaders">
          <DropZone which="v1" file={v1} onFile={handleFile} onError={setError} />
          <div className="arrow" aria-hidden="true">→</div>
          <DropZone which="v2" file={v2} onFile={handleFile} onError={setError} />
        </section>

        <div className="actions">
          <button
            className="primary"
            disabled={!v1 || !v2 || busy}
            onClick={() => runDiff(keyBySheet, true)}
          >
            Compare workbooks
          </button>
          <button className="ghost" onClick={reset} disabled={!v1 && !v2 && !diff}>
            Reset
          </button>
          {busy && <span className="hint">Reading workbook…</span>}
        </div>

        {error && (
          <div className="error" role="alert">
            {error}
          </div>
        )}

        {diff && s && (
          <>
            <section className="summary" aria-label="Diff summary">
              <div className="stat">
                <b>{s.sheetsChanged}</b>
                <span>sheets changed</span>
              </div>
              <div className="stat value">
                <b>{s.values}</b>
                <span>value diffs</span>
              </div>
              <div className="stat formula">
                <b>{s.formulas}</b>
                <span>formula diffs</span>
              </div>
              <div className="stat added">
                <b>{s.added + s.rowsAdded}</b>
                <span>{s.rowsAdded ? "cells/rows added" : "cells added"}</span>
              </div>
              <div className="stat removed">
                <b>{s.removed + s.rowsRemoved}</b>
                <span>{s.rowsRemoved ? "cells/rows removed" : "cells removed"}</span>
              </div>
              {s.rowsMoved > 0 && (
                <div className="stat moved">
                  <b>{s.rowsMoved}</b>
                  <span>matched rows moved</span>
                </div>
              )}
            </section>

            <section className="workspace">
              <aside className="sidebar">
                <div className="sidebar-head">Sheets</div>
                <ul className="sheet-list">
                  {diff.sheets.map((sheet) => (
                    <li key={sheet.name}>
                      <button
                        className={`sheet-item${sheet.name === activeSheet ? " active" : ""}`}
                        onClick={() => setActiveSheet(sheet.name)}
                      >
                        <span className="sheet-name" title={sheet.name}>
                          {sheet.name}
                        </span>
                        {sheet.mode === "key" && (
                          <span className="key-dot" title={`Matched by ${sheet.keyHeader ?? sheet.keyColumn}`}>
                            #
                          </span>
                        )}
                        <span className={`chip ${sheet.status}`}>
                          {sheet.status === "unchanged" ? "same" : sheet.status}
                        </span>
                        <span className="sheet-count">{sheet.summary.total}</span>
                      </button>
                    </li>
                  ))}
                </ul>
              </aside>

              <div className="main-panel">
                <div className="toolbar">
                  <div className="filters" role="group" aria-label="Filter changes">
                    {(
                      [
                        ["all", "All"],
                        ["values", "Values changed"],
                        ["formulas", "Formulas changed"],
                        ["structural", "Added / removed"],
                      ] as Array<[FilterKey, string]>
                    ).map(([key, label]) => (
                      <button
                        key={key}
                        className={`filter${filter === key ? " active" : ""}`}
                        onClick={() => setFilter(key)}
                      >
                        {label}
                      </button>
                    ))}
                  </div>

                  <label className="match-by" title="Compare rows by identity instead of row position">
                    <span>Match by</span>
                    <select
                      value={keyBySheet[activeSheet ?? ""] ?? ""}
                      onChange={(e) => {
                        const value = e.target.value;
                        if (!activeSheet) return;
                        setKeyBySheet((prev) => ({ ...prev, [activeSheet]: value }));
                      }}
                      disabled={!activeSheet}
                    >
                      <option value="">Cell coordinates (default)</option>
                      {headerOptions.map((h) => (
                        <option key={h.letter} value={h.letter}>
                          {h.header} (column {h.letter})
                        </option>
                      ))}
                    </select>
                  </label>

                  <div className="exports">
                    <button className="ghost" onClick={exportCsv} disabled={allVisibleCount === 0}>
                      Export CSV
                    </button>
                    <button className="ghost" onClick={exportHtml}>
                      Export HTML
                    </button>
                  </div>
                </div>

                <div className="table-wrap">
                  {!selectedSheet ? (
                    <p className="empty">Select a sheet.</p>
                  ) : visibleChanges.length === 0 ? (
                    <p className="empty">
                      {selectedSheet.changes.length === 0
                        ? "No differences in this sheet."
                        : "No changes match this filter."}
                    </p>
                  ) : (
                    <table className="diff-table">
                      <thead>
                        <tr>
                          {activeKeyMode && <th>Key</th>}
                          {activeKeyMode && <th>Rows</th>}
                          <th>Cell</th>
                          <th>Type</th>
                          <th>Old value / formula</th>
                          <th>New value / formula</th>
                        </tr>
                      </thead>
                      <tbody>
                        {visibleChanges.map((c, i) => (
                          <tr key={`${c.sheet}:${c.ref}:${c.kind}:${i}`} className={c.kind}>
                            {activeKeyMode && (
                              <td className="key-cell">
                                <code>{c.key ?? ""}</code>
                              </td>
                            )}
                            {activeKeyMode && (
                              <td className="row-cell">
                                {c.v1Row !== undefined && c.v2Row !== undefined
                                  ? `${c.v1Row} → ${c.v2Row}`
                                  : c.v1Row !== undefined
                                    ? `${c.v1Row} →`
                                    : `→ ${c.v2Row}`}
                                {c.rowMoved && <span className="moved-pill">moved</span>}
                              </td>
                            )}
                            <td className="ref">{c.ref}</td>
                            <td>
                              <span className={`type ${c.kind}`}>{KIND_LABEL[c.kind]}</span>
                            </td>
                            <td className="val old">{oldCell(c)}</td>
                            <td className="val new">
                              {c.kind === "formula" ? <FormulaTokens change={c} /> : newCell(c)}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  )}
                </div>
              </div>
            </section>
          </>
        )}

        {!diff && (
          <section className="intro">
            <h2>How it works</h2>
            <ol>
              <li>Drop the earlier workbook on the left and the newer one on the right.</li>
              <li>Press <em>Compare workbooks</em>. Nothing leaves this machine.</li>
              <li>Filter by values, formulas, or added/removed cells, then export CSV or HTML.</li>
            </ol>
            <p className="fineprint">
              Supported: .xlsx, .xlsm, .xls, .ods, .csv. Formulas are compared as written, with inline token
              diffs. Values are compared as displayed.
            </p>
          </section>
        )}
      </main>
    </div>
  );
}
