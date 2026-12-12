// A button that makes a file and saves it (desktop.ts), showing a spinner meanwhile and
// a message when it's done.
import { useState } from "react";

import { saveFile } from "../desktop";
import type { FileOut } from "../engine/download";
import { Icon } from "./icons";
import { useToast } from "./ui";

export function DownloadButton({ label, title, secondary, make }: {
  label: string;
  title?: string; // a hint shown when pointed at
  secondary?: boolean;
  make: () => FileOut | Promise<FileOut>;
}) {
  const notify = useToast();
  const [busy, setBusy] = useState(false);
  const run = async () => {
    if (busy) return;
    setBusy(true);
    try {
      const { message, error } = await saveFile(await make());
      notify(message, error);
    } catch (e) {
      notify(`Could not make the file: ${(e as Error).message}`, true);
    } finally {
      setBusy(false);
    }
  };
  return (
    <button type="button" className={`btn${secondary ? " secondary" : ""}`} title={title} onClick={run} disabled={busy}>
      {busy ? <span className="spinner" aria-hidden="true" /> : <Icon name="download" />}
      <span className="btn-text">{label}</span>
    </button>
  );
}
