import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { Dropzone } from './components/Dropzone';
import { FileCard } from './components/FileCard';
import { MergeOptions } from './components/MergeOptions';
import { Alert, Check, Close, Download, Search, Shield, SheetIcon } from './components/icons';
import { downloadBlob, forgetWorkbook, mergeSheets, parseFile } from './lib/excel';
import type { ExcelFile, MergeSettings, SelectedSheet } from './types';

const DEFAULT_SETTINGS: MergeSettings = {
  mode: 'append',
  preserveHeaders: true,
  headerRows: 1,
  addSourceFile: true,
  addSourceSheet: true,
  skipEmptyRows: true,
  prefixSheetNames: false,
  fileName: 'consolidated_export',
};

export default function App() {
  const [files, setFiles] = useState<ExcelFile[]>([]);
  const [settings, setSettings] = useState<MergeSettings>(DEFAULT_SETTINGS);
  const [query, setQuery] = useState('');
  const [busy, setBusy] = useState(false);
  const [progress, setProgress] = useState(0);
  const [error, setError] = useState<string | null>(null);

  const matches = (sheetName: string, q: string) => sheetName.toLowerCase().includes(q);

  /**
   * The search term drives selection: every sheet whose name matches is checked,
   * everything else is cleared. It only re-runs when the term itself changes, so
   * manual checkbox tweaks afterwards survive until the term is edited again.
   */
  useEffect(() => {
    const q = query.trim().toLowerCase();
    setFiles((prev) =>
      prev.map((file) => ({
        ...file,
        sheets: file.sheets.map((s) => ({ ...s, selected: q ? matches(s.name, q) : false })),
      })),
    );
  }, [query]);

  // Files can finish parsing after a term was typed; read it from a ref so the
  // async callback below doesn't capture a stale value.
  const queryRef = useRef(query);
  queryRef.current = query;

  const addFiles = useCallback((incoming: File[]) => {
    setError(null);
    const pending: ExcelFile[] = incoming.map((file) => ({
      id: crypto.randomUUID(),
      name: file.name,
      size: file.size,
      status: 'parsing',
      sheets: [],
      stylesPreserved: true,
    }));
    setFiles((prev) => [...prev, ...pending]);

    incoming.forEach((file, i) => {
      const { id } = pending[i];
      parseFile(file, id).then((parsed) => {
        // Apply the active search term to sheets that arrive after it was typed.
        const q = queryRef.current.trim().toLowerCase();
        const next = q
          ? { ...parsed, sheets: parsed.sheets.map((s) => ({ ...s, selected: matches(s.name, q) })) }
          : parsed;
        setFiles((prev) => prev.map((f) => (f.id === id ? next : f)));
      });
    });
  }, []);

  const removeFile = useCallback((fileId: string) => {
    forgetWorkbook(fileId);
    setFiles((prev) => prev.filter((f) => f.id !== fileId));
  }, []);

  const toggleSheet = useCallback((fileId: string, sheetName: string) => {
    setFiles((prev) =>
      prev.map((f) =>
        f.id === fileId
          ? {
              ...f,
              sheets: f.sheets.map((s) =>
                s.name === sheetName ? { ...s, selected: !s.selected } : s,
              ),
            }
          : f,
      ),
    );
  }, []);

  const setAllSheets = useCallback((fileId: string, selected: boolean) => {
    setFiles((prev) =>
      prev.map((f) =>
        f.id === fileId ? { ...f, sheets: f.sheets.map((s) => ({ ...s, selected })) } : f,
      ),
    );
  }, []);

  const selection = useMemo<SelectedSheet[]>(
    () =>
      files.flatMap((file) =>
        file.status === 'ready'
          ? file.sheets
              .filter((s) => s.selected)
              .map((s) => ({ fileId: file.id, fileName: file.name, sheetName: s.name }))
          : [],
      ),
    [files],
  );

  const matchCount = useMemo(() => {
    const q = query.trim().toLowerCase();
    if (!q) return 0;
    return files.reduce(
      (n, f) => n + f.sheets.filter((s) => matches(s.name, q)).length,
      0,
    );
  }, [files, query]);

  const parsing = files.some((f) => f.status === 'parsing');
  const readyFiles = files.filter((f) => f.status === 'ready').length;

  const generate = async () => {
    setBusy(true);
    setError(null);
    setProgress(0);
    try {
      const result = await mergeSheets({
        selection,
        settings,
        onProgress: (done, total) => setProgress(Math.round((done / total) * 100)),
      });
      downloadBlob(result.blob, result.fileName);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Something went wrong while merging.');
    } finally {
      setBusy(false);
      setProgress(0);
    }
  };

  const summary = () => {
    if (error)
      return (
        <span className="error-text">
          <Alert size={14} />
          {error}
        </span>
      );
    if (busy) return `Merging… ${progress}%`;
    if (parsing) return 'Reading files…';
    if (selection.length === 0) return 'Select at least one sheet to continue.';
    const target =
      settings.mode === 'append'
        ? 'one consolidated sheet'
        : `${selection.length} tab${selection.length === 1 ? '' : 's'}`;
    return (
      <>
        <strong>{selection.length}</strong> sheet{selection.length === 1 ? '' : 's'} from{' '}
        <strong>{readyFiles}</strong> file{readyFiles === 1 ? '' : 's'} → {target}
      </>
    );
  };

  return (
    <div className="app">
      <header className="app-header">
        <div className="brand">
          <span className="brand-mark">
            <SheetIcon size={22} />
          </span>
          <div>
            <h1>Excel Merger</h1>
            <p className="tagline">Combine sheets from multiple workbooks into one file.</p>
          </div>
        </div>
        <span className="pill">
          <Shield />
          Everything runs in your browser — no uploads to a server
        </span>
      </header>

      <section className="step">
        <div className="step-head">
          <span className="step-num">1</span>
          <h2>Add your files</h2>
          {files.length > 0 && (
            <span className="count">
              {files.length} file{files.length === 1 ? '' : 's'}
            </span>
          )}
        </div>
        <Dropzone onFiles={addFiles} />
      </section>

      <section className="step">
        <div className="step-head">
          <span className="step-num">2</span>
          <h2>Pick the sheets to include</h2>
          {selection.length > 0 && <span className="count">{selection.length} selected</span>}
        </div>
        {files.length === 0 ? (
          <p className="empty-note">Sheets from your files will show up here.</p>
        ) : (
          <>
            <div className="search-row">
              <span className="search-icon">
                <Search />
              </span>
              <input
                type="text"
                className="search-input"
                placeholder="Search sheet name…"
                value={query}
                onChange={(e) => setQuery(e.target.value)}
                aria-label="Search sheet names across all files"
              />
              {query && (
                <button
                  type="button"
                  className="search-clear"
                  onClick={() => setQuery('')}
                  aria-label="Clear search"
                  title="Clear search"
                >
                  <Close />
                </button>
              )}
            </div>
            {query.trim() && (
              <p className={matchCount === 0 ? 'search-note none' : 'search-note'}>
                {matchCount === 0 ? (
                  <>
                    <Alert size={14} />
                    No sheet name contains “{query.trim()}”.
                  </>
                ) : (
                  <>
                    <Check size={13} />
                    <span>
                      Selected <strong>{matchCount}</strong> sheet{matchCount === 1 ? '' : 's'}{' '}
                      matching “{query.trim()}”. Editing the search resets the selection.
                    </span>
                  </>
                )}
              </p>
            )}
            {files.map((file) => (
              <FileCard
                key={file.id}
                file={file}
                query={query}
                onToggleSheet={toggleSheet}
                onSetAll={setAllSheets}
                onRemove={removeFile}
              />
            ))}
          </>
        )}
      </section>

      <section className="step">
        <div className="step-head">
          <span className="step-num">3</span>
          <h2>Choose how to merge</h2>
        </div>
        <MergeOptions
          settings={settings}
          onChange={(patch) => setSettings((prev) => ({ ...prev, ...patch }))}
        />
      </section>

      <div className="action-bar">
        <div className="progress">
          <div style={{ width: busy ? `${progress}%` : '0%' }} />
        </div>
        <div className="inner">
          <span className="summary">{summary()}</span>
          <button
            type="button"
            className="primary"
            disabled={busy || parsing || selection.length === 0}
            onClick={generate}
          >
            {busy ? <div className="spinner" /> : <Download />}
            {busy ? 'Generating…' : 'Generate & Download Excel'}
          </button>
        </div>
      </div>
    </div>
  );
}
