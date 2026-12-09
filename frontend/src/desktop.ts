// Talking to the desktop app (src-tauri/src/main.rs): saving files, the export folder,
// and the window's title bar. In a plain browser (`npm run dev`) files download instead.

import type { FileOut } from "./engine/download";
import { XLSX_TYPE } from "./engine/excel";

type Invoke = (cmd: string, args?: unknown, options?: { headers: Record<string, string> }) => Promise<unknown>;

interface TauriGlobal {
  core?: { invoke?: Invoke };
  window?: { getCurrentWindow?: () => { setTheme: (theme: "light" | "dark" | null) => Promise<void> } };
}

const tauri = () => (window as unknown as { __TAURI__?: TauriGlobal }).__TAURI__;

/** The desktop app's command runner, or null in a plain browser. */
export function desktopInvoke(): Invoke | null {
  const invoke = tauri()?.core?.invoke;
  return invoke ? invoke.bind(tauri()?.core) : null;
}

export const inDesktopApp = () => desktopInvoke() !== null;

interface SaveReply { saved?: string; name?: string; folder?: string; missingFolder?: string; cancelled?: boolean; error?: string }

const folderName = (path: string) => path.split(/[\\/]/).filter(Boolean).pop() ?? path;

/** Save a file: straight into the export folder chosen in Settings, or where the user picks
 *  in the Save dialog. Returns the message to show ("" when the user cancelled). */
export async function saveFile(file: FileOut): Promise<{ message: string; error: boolean }> {
  const invoke = desktopInvoke();
  if (!invoke) {
    const url = URL.createObjectURL(new Blob([file.data], { type: XLSX_TYPE }));
    const a = Object.assign(document.createElement("a"), { href: url, download: file.name });
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 60_000);
    return { message: `Downloaded ${file.name}`, error: false };
  }
  let reply: SaveReply;
  try {
    // the file goes as raw bytes; its name (any characters) in a header
    reply = (await invoke("save_file", file.data, { headers: { "x-file-name": encodeURIComponent(file.name) } })) as SaveReply;
  } catch {
    return { message: "Could not save the file.", error: true };
  }
  if (reply.cancelled) return { message: "", error: false };
  if (reply.error || !reply.name) return { message: reply.error ?? "Could not save the file.", error: true };
  if (reply.folder) return { message: `Saved ${reply.name} to ${folderName(reply.folder)}`, error: false };
  if (reply.missingFolder) {
    return {
      message: `Saved ${reply.name}. Your export folder (${folderName(reply.missingFolder)}) wasn't found, so you were asked where to save. Check Settings.`,
      error: true,
    };
  }
  return { message: `Saved ${reply.name}`, error: false };
}

// --------------------------------------------------------------------------
// Export folder (Settings)
// --------------------------------------------------------------------------
export interface FolderStatus { folder: string | null; available: boolean }
type FolderReply = FolderStatus & { cancelled?: boolean; error?: string };

export async function exportFolder(command: "get_export_folder" | "choose_export_folder" | "clear_export_folder"): Promise<FolderReply> {
  const invoke = desktopInvoke();
  if (!invoke) throw new Error("Only in the desktop app");
  return (await invoke(command)) as FolderReply;
}

// --------------------------------------------------------------------------
// Appearance
// --------------------------------------------------------------------------
export type Theme = "system" | "light" | "dark";

export function savedTheme(): Theme {
  try {
    const t = localStorage.getItem("theme");
    return t === "light" || t === "dark" ? t : "system";
  } catch {
    return "system";
  }
}

/** Apply and remember the appearance; the desktop window's title bar follows it. */
export function applyTheme(theme: Theme, remember = true): void {
  const root = document.documentElement;
  if (theme === "system") root.removeAttribute("data-theme");
  else root.setAttribute("data-theme", theme);
  if (remember) {
    try {
      if (theme === "system") localStorage.removeItem("theme");
      else localStorage.setItem("theme", theme);
    } catch {
      /* storage unavailable */
    }
  }
  try {
    tauri()?.window?.getCurrentWindow?.().setTheme(theme === "system" ? null : theme).catch(() => {});
  } catch {
    /* not in the desktop app */
  }
}

// --------------------------------------------------------------------------
// Small remembered settings (per computer)
// --------------------------------------------------------------------------
export function readSetting(key: string): string | null {
  try {
    return localStorage.getItem(key);
  } catch {
    return null;
  }
}

export function writeSetting(key: string, value: string): void {
  try {
    localStorage.setItem(key, value);
  } catch {
    /* storage unavailable */
  }
}

// --------------------------------------------------------------------------
// Motion
// --------------------------------------------------------------------------
/** "system" follows the computer's reduce-motion setting; "reduce" and "full" override it. */
export type Motion = "system" | "reduce" | "full";

const systemReduce = () => window.matchMedia?.("(prefers-reduced-motion: reduce)");
let followSystem: (() => void) | null = null;

export function savedMotion(): Motion {
  try {
    const m = localStorage.getItem("motion");
    return m === "reduce" || m === "full" ? m : "system";
  } catch {
    return "system";
  }
}

/** True when animations should be skipped (what the stylesheet sees as html[data-reduce-motion]). */
export function motionReduced(): boolean {
  return document.documentElement.hasAttribute("data-reduce-motion");
}

/** Apply and remember the motion choice. With "system", it keeps following the computer's setting. */
export function applyMotion(motion: Motion, remember = true): void {
  const query = systemReduce();
  const update = () => {
    const reduce = motion === "reduce" || (motion === "system" && !!query?.matches);
    document.documentElement.toggleAttribute("data-reduce-motion", reduce);
  };
  if (followSystem) query?.removeEventListener("change", followSystem);
  followSystem = motion === "system" ? update : null;
  if (followSystem) query?.addEventListener("change", followSystem);
  update();
  if (remember) {
    try {
      if (motion === "system") localStorage.removeItem("motion");
      else localStorage.setItem("motion", motion);
    } catch {
      /* storage unavailable */
    }
  }
}
