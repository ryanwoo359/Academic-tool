// Choosing a file: the big drop area (nothing loaded yet), or the compact
// "Upload new file" button next to the loaded file's name. Choosing a file
// starts straight away; a file can also be dropped anywhere on the window (App.tsx).
import { useRef } from "react";

import { Icon } from "./icons";

export interface UploadProps {
  accept: string; // e.g. ".xlsx,.xlsm"
  busy: boolean;
  onFile: (file: File) => void;
}

function FileInput({ accept, onFile }: Omit<UploadProps, "busy">) {
  const input = useRef<HTMLInputElement>(null);
  return (
    <input ref={input} className="file-input" type="file" accept={accept}
           onChange={(e) => {
             const file = e.target.files?.[0];
             if (file) onFile(file);
             if (input.current) input.current.value = ""; // choosing the same file again still uploads it
           }} />
  );
}

export function Dropzone({ accept, busy, onFile, hint, busyLabel }: UploadProps & { hint: string; busyLabel: string }) {
  return (
    <div className="upload">
      <label className="dropzone">
        <FileInput accept={accept} onFile={onFile} />
        <Icon name="upload" className="dropzone-icon" />
        <span className="dropzone-title">Drop a file here, or <u>browse</u></span>
        <span className="dropzone-hint">{hint} · up to 50 MB</span>
        {/* shown while body.uploading is set (see App.tsx and app.css) */}
        <span className="dropzone-busy" aria-live="polite">{busy && <><span className="spinner" aria-hidden="true" /> {busyLabel}</>}</span>
      </label>
    </div>
  );
}

export function CompactUpload({ accept, busy, onFile, name }: UploadProps & { name: string }) {
  return (
    <div className="upload upload-compact">
      <span className="file-chip" title={name}>
        <Icon name="file" />
        <span>{name}</span>
      </span>
      <label className="btn secondary">
        <FileInput accept={accept} onFile={onFile} />
        <Icon name="upload" />
        <span className="btn-label">{busy ? "Uploading…" : "Upload new file"}</span>
      </label>
    </div>
  );
}
