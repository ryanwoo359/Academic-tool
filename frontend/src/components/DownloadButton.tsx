// A button that makes a file and saves it (desktop.ts), showing a spinner meanwhile and
// a message when it's done.
import { useId, useState } from "react";

import { saveFile } from "../desktop";
import type { FileOut } from "../engine/download";
import { Icon } from "./icons";
import { Tooltip, tooltipProps, type TooltipAlign } from "./Tooltip";
import { useToast } from "./ui";

export function DownloadButton({ label, title, secondary, iconOnly, align = "right", make }: {
  label: string;
  title?: string; // with iconOnly, the hint under the label in the tooltip
  secondary?: boolean;
  iconOnly?: boolean; // just the icon, with the label in a tooltip
  align?: TooltipAlign;
  make: () => FileOut | Promise<FileOut>;
}) {
  const tipId = useId();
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
  const icon = busy ? <span className="spinner" aria-hidden="true" /> : <Icon name="download" />;
  const className = `btn${secondary ? " secondary" : ""}${iconOnly ? " icon-only" : ""}`;
  if (iconOnly) {
    return (
      <span className="tooltip-anchor">
        <button type="button" className={className} {...tooltipProps(tipId, label, title)} onClick={run} disabled={busy}>{icon}</button>
        <Tooltip id={tipId} label={busy ? "Making the file…" : label} hint={title} align={align} />
      </span>
    );
  }
  return (
    <button type="button" className={className} title={title} onClick={run} disabled={busy}>
      {icon}
      <span className="btn-text">{label}</span>
    </button>
  );
}
