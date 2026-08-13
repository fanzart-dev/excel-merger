import { useEffect, useRef, useState } from 'react';
import type { ExcelFile } from '../types';
import { ChevronRight, Trash } from './icons';

function formatSize(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${Math.round(bytes / 1024)} KB`;
  return `${(bytes / 1024 / 1024).toFixed(1)} MB`;
}

interface Props {
  file: ExcelFile;
  onToggleSheet: (fileId: string, sheetName: string) => void;
  onSetAll: (fileId: string, selected: boolean) => void;
  onRemove: (fileId: string) => void;
}

export function FileCard({ file, onToggleSheet, onSetAll, onRemove }: Props) {
  const [open, setOpen] = useState(true);
  const masterRef = useRef<HTMLInputElement>(null);

  const selected = file.sheets.filter((s) => s.selected).length;
  const total = file.sheets.length;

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
        {file.status === 'parsing' ? (
          <div className="spinner" />
        ) : file.status === 'ready' ? (
          <>
            <button
              type="button"
              className={open ? 'disclosure open' : 'disclosure'}
              onClick={() => setOpen((v) => !v)}
              aria-expanded={open}
              aria-label={open ? 'Collapse sheets' : 'Expand sheets'}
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
          <span className="sub">{subtitle()}</span>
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

      {open && file.status === 'ready' && (
        <div className="sheet-list">
          {file.sheets.map((sheet) => (
            <label
              key={sheet.name}
              className={sheet.rows === 0 ? 'sheet-item empty' : 'sheet-item'}
            >
              <input
                type="checkbox"
                checked={sheet.selected}
                onChange={() => onToggleSheet(file.id, sheet.name)}
              />
              <span className="sheet-name" title={sheet.name}>
                {sheet.name}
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
