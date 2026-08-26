import type { ReactNode } from 'react';
import type { MergeSettings } from '../types';
import { Check, StackIcon, TabsIcon } from './icons';

interface Props {
  settings: MergeSettings;
  onChange: (patch: Partial<MergeSettings>) => void;
}

function Toggle({
  checked,
  onChange,
  title,
  hint,
}: {
  checked: boolean;
  onChange: (v: boolean) => void;
  title: ReactNode;
  hint?: ReactNode;
}) {
  return (
    <label className="opt-row">
      <span className="switch">
        <input type="checkbox" checked={checked} onChange={(e) => onChange(e.target.checked)} />
        <span className="track" />
      </span>
      <span className="opt-text">
        <span className="opt-title">{title}</span>
        {hint && <span className="hint">{hint}</span>}
      </span>
    </label>
  );
}

export function MergeOptions({ settings, onChange }: Props) {
  const isAppend = settings.mode === 'append';

  return (
    <>
      <div className="mode-grid">
        <label className={isAppend ? 'mode-card active' : 'mode-card'}>
          <input
            type="radio"
            name="mode"
            checked={isAppend}
            onChange={() => onChange({ mode: 'append' })}
          />
          <span className="mode-check">
            <Check />
          </span>
          <span className="mode-icon">
            <StackIcon />
          </span>
          <span>
            <span className="title">Single consolidated sheet</span>
            <span className="desc">
              Stacks every selected sheet into one worksheet, keeping fonts, colours, row
              heights and column widths.
            </span>
          </span>
        </label>

        <label className={!isAppend ? 'mode-card active' : 'mode-card'}>
          <input
            type="radio"
            name="mode"
            checked={!isAppend}
            onChange={() => onChange({ mode: 'multi' })}
          />
          <span className="mode-check">
            <Check />
          </span>
          <span className="mode-icon">
            <TabsIcon />
          </span>
          <span>
            <span className="title">Multi-sheet workbook</span>
            <span className="desc">
              Keeps each sheet as its own tab, exactly as it looks in the original file.
            </span>
          </span>
        </label>
      </div>

      <div className="sub-options">
        {isAppend ? (
          <>
            <Toggle
              checked={settings.preserveHeaders}
              onChange={(v) => onChange({ preserveHeaders: v })}
              title="Preserve headers"
              hint="Keep the first sheet's header and drop it from the rest"
            />

            {settings.preserveHeaders && (
              <div className="nested">
                <label htmlFor="headerRows">Header rows per sheet</label>
                <input
                  id="headerRows"
                  type="number"
                  min={1}
                  max={10}
                  value={settings.headerRows}
                  onChange={(e) =>
                    onChange({ headerRows: Math.min(10, Math.max(1, Number(e.target.value) || 1)) })
                  }
                />
              </div>
            )}

            <Toggle
              checked={settings.addSourceFile}
              onChange={(v) => onChange({ addSourceFile: v })}
              title="Add a Source File column"
              hint="Trace every row back to the file it came from"
            />

            <Toggle
              checked={settings.addSourceSheet}
              onChange={(v) => onChange({ addSourceSheet: v })}
              title="Add a Source Sheet column"
            />

            <Toggle
              checked={settings.skipEmptyRows}
              onChange={(v) => onChange({ skipEmptyRows: v })}
              title="Skip blank rows"
            />
          </>
        ) : (
          <Toggle
            checked={settings.prefixSheetNames}
            onChange={(v) => onChange({ prefixSheetNames: v })}
            title="Prefix tab names with the file name"
            hint="Duplicate names are auto-numbered either way"
          />
        )}

        <div className="name-row">
          <label htmlFor="outName">Output file</label>
          <span className="field">
            <input
              id="outName"
              type="text"
              value={settings.fileName}
              placeholder="consolidated_export"
              onChange={(e) => onChange({ fileName: e.target.value })}
            />
            <span className="ext">.xlsx</span>
          </span>
        </div>
      </div>
    </>
  );
}
