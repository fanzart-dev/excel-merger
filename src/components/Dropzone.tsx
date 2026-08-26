import { useRef, useState } from 'react';
import { Upload } from './icons';

const ACCEPT = '.xlsx,.xls,.xlsm,.xlsb,.csv';
const VALID = /\.(xlsx|xls|xlsm|xlsb|csv)$/i;

export function Dropzone({ onFiles }: { onFiles: (files: File[]) => void }) {
  const [over, setOver] = useState(false);
  const inputRef = useRef<HTMLInputElement>(null);

  const accept = (list: FileList | null) => {
    if (!list) return;
    const files = Array.from(list).filter((f) => VALID.test(f.name));
    if (files.length) onFiles(files);
  };

  return (
    <div
      className={over ? 'dropzone over' : 'dropzone'}
      onDragOver={(e) => {
        e.preventDefault();
        setOver(true);
      }}
      onDragLeave={() => setOver(false)}
      onDrop={(e) => {
        e.preventDefault();
        setOver(false);
        accept(e.dataTransfer.files);
      }}
      onClick={() => inputRef.current?.click()}
      onKeyDown={(e) => {
        if (e.key === 'Enter' || e.key === ' ') {
          e.preventDefault();
          inputRef.current?.click();
        }
      }}
      role="button"
      tabIndex={0}
      aria-label="Upload Excel files"
    >
      <span className="dropzone-icon">
        <Upload />
      </span>
      <span className="headline">
        Drop Excel files here or <span className="browse">browse</span>
      </span>
      <span className="formats">.xlsx, .xls, .xlsm, .xlsb and .csv — as many as you like</span>
      <input
        ref={inputRef}
        type="file"
        multiple
        accept={ACCEPT}
        hidden
        onChange={(e) => {
          accept(e.target.files);
          e.target.value = '';
        }}
      />
    </div>
  );
}
