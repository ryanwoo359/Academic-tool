// Settings: appearance (System / Light / Dark) and the export folder downloads are saved to.
import { useEffect, useRef, useState } from "react";
import { flushSync } from "react-dom";
import type { KeyboardEvent } from "react";

import { Icon, type IconName } from "../components/icons";
import { PageHead, useToast } from "../components/ui";
import { applyMotion, applyTheme, exportFolder, inDesktopApp, motionReduced, savedMotion, savedTheme, type FolderStatus, type Motion, type Theme } from "../desktop";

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
  // The whole window cross-fades from the old appearance to the new one, where the browser
  // can (View Transitions); elsewhere, or with reduce motion, it simply switches.
  const choose = (t: Theme) => {
    if (t === theme) return;
    const swap = () => {
      flushSync(() => setTheme(t)); // the new look must be on screen when the fade's "after" picture is taken
      applyTheme(t);
    };
    const doc = document as Document & { startViewTransition?: (update: () => void) => unknown };
    if (doc.startViewTransition && !motionReduced()) doc.startViewTransition(swap);
    else swap();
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

const MOTIONS: { motion: Motion; label: string }[] = [
  { motion: "system", label: "System" },
  { motion: "reduce", label: "On" },
  { motion: "full", label: "Off" },
];

/** Whether the computer itself asks for less motion (kept up to date while Settings is open). */
function useSystemReduce(): boolean {
  const query = () => window.matchMedia?.("(prefers-reduced-motion: reduce)");
  const [reduce, setReduce] = useState(() => !!query()?.matches);
  useEffect(() => {
    const q = query();
    if (!q) return;
    const update = () => setReduce(q.matches);
    q.addEventListener("change", update);
    return () => q.removeEventListener("change", update);
  }, []);
  return reduce;
}

function MotionSetting() {
  const [motion, setMotion] = useState<Motion>(savedMotion);
  const system = useSystemReduce();
  const buttons = useRef<(HTMLButtonElement | null)[]>([]);

  const choose = (m: Motion) => {
    setMotion(m);
    applyMotion(m);
  };
  const onKey = (e: KeyboardEvent) => {
    const step = ({ ArrowRight: 1, ArrowDown: 1, ArrowLeft: -1, ArrowUp: -1 } as Record<string, number>)[e.key];
    if (!step) return;
    e.preventDefault();
    const i = (MOTIONS.findIndex((m) => m.motion === motion) + step + MOTIONS.length) % MOTIONS.length;
    choose(MOTIONS[i].motion);
    buttons.current[i]?.focus();
  };
  const hint = {
    system: `Following your computer, which currently has reduce motion turned ${system ? "on" : "off"}.`,
    reduce: "Animations are turned off: panels and selections change instantly.",
    full: "Animations are on, whatever your computer's setting.",
  }[motion];

  return (
    <section className="settings-section" aria-labelledby="motionLabel">
      <div className="settings-head">
        <h2 id="motionLabel">Motion</h2>
        <p className="muted">Turn off sliding and fading animations, such as the sidebar collapsing.</p>
      </div>
      <div className="setting-row">
        <div className="setting-text">
          <span className="setting-name" id="reduceMotionLabel">Reduce motion</span>
          <span className="setting-hint muted" id="reduceMotionHint" aria-live="polite">{hint}</span>
        </div>
        <div className="choice-group" role="radiogroup" aria-labelledby="reduceMotionLabel" aria-describedby="reduceMotionHint" onKeyDown={onKey}>
          {MOTIONS.map((m, i) => (
            <button key={m.motion} ref={(el) => { buttons.current[i] = el; }} type="button" role="radio"
                    aria-checked={motion === m.motion} tabIndex={motion === m.motion ? 0 : -1} onClick={() => choose(m.motion)}>
              {m.label}
            </button>
          ))}
        </div>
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
      <MotionSetting />
      <ExportFolder />
    </>
  );
}
