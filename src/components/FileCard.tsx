import { useEffect, useRef, useState } from 'react';
import type { ExcelFile } from '../types';
import { ChevronRight, SheetIcon, Trash } from './icons';

function formatSize(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${Math.round(bytes / 1024)} KB`;
  return `${(bytes / 1024 / 1024).toFixed(1)} MB`;
}

/** Wraps every case-insensitive occurrence of `query` in a <mark>. */
function Highlight({ text, query }: { text: string; query: string }) {
  const q = query.trim();
  if (!q) return <>{text}</>;

  const parts: React.ReactNode[] = [];
  const haystack = text.toLowerCase();
  const needle = q.toLowerCase();
  let at = 0;

  for (;;) {
    const found = haystack.indexOf(needle, at);
    if (found === -1) break;
    if (found > at) parts.push(text.slice(at, found));
    parts.push(<mark key={found}>{text.slice(found, found + needle.length)}</mark>);
    at = found + needle.length;
  }
  if (at === 0) return <>{text}</>;
  if (at < text.length) parts.push(text.slice(at));
  return <>{parts}</>;
}

interface Props {
  file: ExcelFile;
  query: string;
  onToggleSheet: (fileId: string, sheetName: string) => void;
  onSetAll: (fileId: string, selected: boolean) => void;
  onRemove: (fileId: string) => void;
}

export function FileCard({ file, query, onToggleSheet, onSetAll, onRemove }: Props) {
  const [open, setOpen] = useState(true);
  const masterRef = useRef<HTMLInputElement>(null);

  const selected = file.sheets.filter((s) => s.selected).length;
  const total = file.sheets.length;

  const q = query.trim().toLowerCase();
  const isMatch = (name: string) => q !== '' && name.toLowerCase().includes(q);
  const hasMatch = file.sheets.some((s) => isMatch(s.name));
  // Don't hide matches behind a collapsed card.
  const expanded = open || hasMatch;

  useEffect(() => {
    if (masterRef.current) masterRef.current.indeterminate = selected > 0 && selected < total;
  }, [selected, total]);

  const subtitle = () => {
    if (file.status === 'parsing') return 'Reading…';
    if (file.status === 'error') return file.error;
    return `${formatSize(file.size)} · ${selected} of ${total} sheet${total === 1 ? '' : 's'} selected`;
  };

  return (
    <div className={file.status === 'error' ? 'file-card error' : 'file-card'}>
      <div className="file-row">
        <span className="file-avatar">
          {file.status === 'parsing' ? <div className="spinner" /> : <SheetIcon />}
        </span>

        {file.status === 'ready' ? (
          <>
            <button
              type="button"
              className={expanded ? 'disclosure open' : 'disclosure'}
              onClick={() => setOpen(!expanded)}
              aria-expanded={expanded}
              aria-label={expanded ? 'Collapse sheets' : 'Expand sheets'}
            >
              <ChevronRight />
            </button>
            <input
              ref={masterRef}
              type="checkbox"
              checked={selected === total && total > 0}
              onChange={(e) => onSetAll(file.id, e.target.checked)}
              aria-label={`Select all sheets in ${file.name}`}
            />
          </>
        ) : null}

        <span className="file-meta">
          <span className="name" title={file.name}>
            {file.name}
          </span>
          <span className="sub">
            {subtitle()}
            {file.status === 'ready' && !file.stylesPreserved && (
              <span
                className="tag"
                title="Formatting can only be read from .xlsx and .xlsm files — this one contributes its values."
              >
                values only
              </span>
            )}
          </span>
        </span>

        <span className="file-actions">
          {file.status === 'ready' && (
            <button type="button" className="link-btn" onClick={() => onSetAll(file.id, selected !== total)}>
              {selected === total ? 'Deselect all' : 'Select all'}
            </button>
          )}
          <button
            type="button"
            className="icon-btn"
            onClick={() => onRemove(file.id)}
            aria-label={`Remove ${file.name}`}
            title="Remove file"
          >
            <Trash />
          </button>
        </span>
      </div>

      {expanded && file.status === 'ready' && (
        <div className="sheet-list">
          {file.sheets.map((sheet) => (
            <label
              key={sheet.name}
              className={[
                'sheet-item',
                sheet.rows === 0 ? 'empty' : '',
                isMatch(sheet.name) ? 'matched' : '',
              ]
                .filter(Boolean)
                .join(' ')}
            >
              <input
                type="checkbox"
                checked={sheet.selected}
                onChange={() => onToggleSheet(file.id, sheet.name)}
              />
              <span className="sheet-name" title={sheet.name}>
                <Highlight text={sheet.name} query={query} />
              </span>
              <span className="dims">
                {sheet.rows === 0 ? 'empty' : `${sheet.rows} × ${sheet.cols}`}
              </span>
            </label>
          ))}
        </div>
      )}
    </div>
  );
}
