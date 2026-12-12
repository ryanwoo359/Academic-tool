// A toolbar button that opens a panel underneath it. Clicking outside or pressing Escape closes it.
// The panel drops open and, on closing, plays the same motion back before it goes (app.css).
// With `label` the button shows only its icon, and `label` is its name for screen readers.
import { useEffect, useRef, useState } from "react";
import type { ReactNode } from "react";

import { motionReduced } from "../desktop";
import { Icon } from "./icons";

export function Popover({ button, title, label, className = "", panelClass = "", align = "right", caret = false, children }: {
  button: ReactNode; // what the button shows
  title?: string; // a plain browser tooltip (buttons with text)
  label?: string; // an icon-only button's name (for screen readers)
  className?: string; // extra classes for the button
  panelClass?: string;
  align?: "left" | "right"; // which edge of the button the panel lines up with
  caret?: boolean; // show a drop-down arrow on the button
  children: ReactNode | ((close: () => void) => ReactNode);
}) {
  const [open, setOpen] = useState(false);
  const [shown, setShown] = useState(false); // stays true while the panel plays its closing animation
  const ref = useRef<HTMLDivElement>(null);
  useEffect(() => {
    if (open) setShown(true);
    else if (motionReduced()) setShown(false); // no animation to wait for
  }, [open]);

  useEffect(() => {
    if (!open) return;
    const onDown = (e: MouseEvent) => { if (!ref.current?.contains(e.target as Node)) setOpen(false); };
    const onKey = (e: KeyboardEvent) => { if (e.key === "Escape") setOpen(false); };
    document.addEventListener("mousedown", onDown);
    document.addEventListener("keydown", onKey);
    return () => {
      document.removeEventListener("mousedown", onDown);
      document.removeEventListener("keydown", onKey);
    };
  }, [open]);

  const close = () => setOpen(false);
  return (
    <div className={`popover${open ? " open" : ""}`} ref={ref}>
      <button type="button" className={`popover-button ${className}`.trim()} aria-expanded={open}
              {...(label ? { "aria-label": label } : { title })}
              onClick={() => setOpen((o) => !o)}>
        {button}
        {caret && <Icon name="chevron" className="caret" />}
      </button>
      {(open || shown) && (
        <div className={`popover-panel align-${align} ${panelClass}${open ? "" : " closing"}`.trim()} role="dialog"
             onAnimationEnd={(e) => { if (!open && e.target === e.currentTarget) setShown(false); }}>
          {typeof children === "function" ? children(close) : children}
        </div>
      )}
    </div>
  );
}
