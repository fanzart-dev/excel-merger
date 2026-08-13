import type { MergeSettings } from '../types';

interface Props {
  settings: MergeSettings;
  onChange: (patch: Partial<MergeSettings>) => void;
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
          <span>
            <span className="title">Single consolidated sheet</span>
            <span className="desc">Stack the rows from every selected sheet into one worksheet.</span>
          </span>
        </label>

        <label className={!isAppend ? 'mode-card active' : 'mode-card'}>
          <input
            type="radio"
            name="mode"
            checked={!isAppend}
            onChange={() => onChange({ mode: 'multi' })}
          />
          <span>
            <span className="title">Multi-sheet workbook</span>
            <span className="desc">Keep each sheet as its own tab, formatting intact.</span>
          </span>
        </label>
      </div>

      <div className="sub-options">
        {isAppend ? (
          <>
            <label className="check-row">
              <input
                type="checkbox"
                checked={settings.preserveHeaders}
                onChange={(e) => onChange({ preserveHeaders: e.target.checked })}
              />
              <span>
                Preserve headers <span className="hint">— keep the first sheet's header, drop the rest</span>
              </span>
            </label>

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

            <label className="check-row">
              <input
                type="checkbox"
                checked={settings.addSourceFile}
                onChange={(e) => onChange({ addSourceFile: e.target.checked })}
              />
              <span>
                Add a <em>Source File</em> column
              </span>
            </label>

            <label className="check-row">
              <input
                type="checkbox"
                checked={settings.addSourceSheet}
                onChange={(e) => onChange({ addSourceSheet: e.target.checked })}
              />
              <span>
                Add a <em>Source Sheet</em> column
              </span>
            </label>

            <label className="check-row">
              <input
                type="checkbox"
                checked={settings.skipEmptyRows}
                onChange={(e) => onChange({ skipEmptyRows: e.target.checked })}
              />
              <span>Skip blank rows</span>
            </label>
          </>
        ) : (
          <label className="check-row">
            <input
              type="checkbox"
              checked={settings.prefixSheetNames}
              onChange={(e) => onChange({ prefixSheetNames: e.target.checked })}
            />
            <span>
              Prefix tab names with the file name{' '}
              <span className="hint">— duplicates are auto-numbered either way</span>
            </span>
          </label>
        )}

        <div className="name-row">
          <label htmlFor="outName">Output file name</label>
          <input
            id="outName"
            type="text"
            value={settings.fileName}
            placeholder="consolidated_export"
            onChange={(e) => onChange({ fileName: e.target.value })}
          />
          <span className="hint">.xlsx</span>
        </div>
      </div>
    </>
  );
}
