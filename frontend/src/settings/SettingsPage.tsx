// Settings: appearance (System / Light / Dark) and the export folder downloads are saved to.
import { useEffect, useRef, useState } from "react";
import type { KeyboardEvent } from "react";

import { Icon, type IconName } from "../components/icons";
import { PageHead, useToast } from "../components/ui";
import { applyTheme, exportFolder, inDesktopApp, savedTheme, type FolderStatus, type Theme } from "../desktop";

/** A tiny picture of the app in light or dark (fixed colors, whatever the current theme). */
function Preview({ kind }: { kind: "light" | "dark" }) {
  return (
    <span className={`pv pv-${kind}`} aria-hidden="true">
      <span className="pv-side"><i className="pv-dot" /><i /><i /></span>
      <span className="pv-main"><i className="pv-title" /><span className="pv-card"><i /><i /><i className="pv-short" /></span></span>
    </span>
  );
}

const THEMES: { theme: Theme; label: string; icon: IconName }[] = [
  { theme: "system", label: "System", icon: "monitor" },
  { theme: "light", label: "Light", icon: "sun" },
  { theme: "dark", label: "Dark", icon: "moon" },
];

function Appearance() {
  const [theme, setTheme] = useState<Theme>(savedTheme);
  const buttons = useRef<(HTMLButtonElement | null)[]>([]);

  const choose = (t: Theme) => {
    setTheme(t);
    applyTheme(t);
  };

  // Arrow keys move between the choices (standard radio-group behaviour).
  const onKey = (e: KeyboardEvent) => {
    const step = ({ ArrowRight: 1, ArrowDown: 1, ArrowLeft: -1, ArrowUp: -1 } as Record<string, number>)[e.key];
    if (!step) return;
    e.preventDefault();
    const i = (THEMES.findIndex((t) => t.theme === theme) + step + THEMES.length) % THEMES.length;
    choose(THEMES[i].theme);
    buttons.current[i]?.focus();
  };

  return (
    <section className="settings-section" aria-labelledby="themeLabel">
      <div className="settings-head">
        <h2 id="themeLabel">Appearance</h2>
        <p className="muted">Choose how UCSF Tool looks. <b>System</b> follows your computer's light or dark setting.</p>
      </div>
      <div className="theme-options" role="radiogroup" aria-labelledby="themeLabel" onKeyDown={onKey}>
        {THEMES.map((t, i) => (
          <button key={t.theme} ref={(el) => { buttons.current[i] = el; }} type="button" className="theme-option" role="radio"
                  aria-checked={theme === t.theme} tabIndex={theme === t.theme ? 0 : -1} data-theme-choice={t.theme}
                  onClick={() => choose(t.theme)}>
            {t.theme === "system"
              ? <span className="pv-stack"><Preview kind="light" /><Preview kind="dark" /></span>
              : <Preview kind={t.theme} />}
            <span className="theme-option-label">
              <Icon name={t.icon} />
              {t.label}
              <Icon name="check" className="check" />
            </span>
          </button>
        ))}
      </div>
    </section>
  );
}

type FolderState = "loading" | "empty" | "set" | "missing" | "unavailable";

function ExportFolder() {
  const notify = useToast();
  const [status, setStatus] = useState<FolderStatus | null>(null);
  const [working, setWorking] = useState(false);
  const desktop = inDesktopApp();

  useEffect(() => {
    if (!desktop) return;
    exportFolder("get_export_folder").then(setStatus, () => setStatus({ folder: null, available: false }));
  }, [desktop]);

  const run = async (command: "choose_export_folder" | "clear_export_folder") => {
    setWorking(true);
    try {
      const reply = await exportFolder(command);
      if (reply.error) notify(reply.error, true);
      else if (!reply.cancelled) setStatus(reply);
    } catch {
      notify("Couldn't change the export location.", true);
    } finally {
      setWorking(false);
    }
  };

  const state: FolderState = !desktop ? "unavailable" : !status ? "loading"
    : !status.folder ? "empty" : status.available ? "set" : "missing";
  const text: Record<FolderState, [string, string]> = {
    loading: ["Loading…", ""],
    unavailable: ["Only in the desktop app", "In a web browser, downloads go wherever the browser saves files."],
    empty: ["Not set", "You'll choose where to save each download."],
    set: [status?.folder ?? "", "Downloads are saved here. A file with the same name is never replaced; the new one gets a number, like (2)."],
    missing: [status?.folder ?? "", "This folder can't be found (renamed, deleted, or on a drive that isn't connected). Until it's back, you'll choose where to save each download."],
  };
  const [path, hint] = text[state];

  return (
    <section className="settings-section" aria-labelledby="exportLabel">
      <div className="settings-head">
        <h2 id="exportLabel">Export location</h2>
        <p className="muted">Downloads are saved straight to this folder. Leave it empty to choose where to save each file.</p>
      </div>
      <div className="export-folder" data-state={state}>
        <span className="export-icon" aria-hidden="true"><Icon name="folder" /></span>
        <div className="export-text">
          <span className="export-path" aria-live="polite" title={status?.folder ?? undefined}>{path}</span>
          <span className="export-hint muted">{hint}</span>
        </div>
        <div className="export-actions">
          <button type="button" className="btn secondary" disabled={!desktop || working || state === "loading"}
                  onClick={() => run("choose_export_folder")}>
            {state === "set" || state === "missing" ? "Change…" : "Choose folder…"}
          </button>
          {status?.folder && (
            <button type="button" className="link-btn" disabled={working} onClick={() => run("clear_export_folder")}>Clear</button>
          )}
        </div>
      </div>
    </section>
  );
}

export function SettingsPage() {
  return (
    <>
      <PageHead title="Settings" intro="Preferences are saved on this computer." />
      <Appearance />
      <ExportFolder />
    </>
  );
}
