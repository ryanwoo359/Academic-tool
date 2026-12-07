// A toolbar button that opens a panel underneath it. Clicking outside or pressing Escape closes it.
import { useEffect, useRef, useState } from "react";
import type { ReactNode } from "react";

import { Icon } from "./icons";

export function Popover({ button, title, className = "", panelClass = "", align = "right", caret = false, children }: {
  button: ReactNode; // what the button shows
  title?: string;
  className?: string; // extra classes for the button
  panelClass?: string;
  align?: "left" | "right"; // which edge of the button the panel lines up with
  caret?: boolean; // show a drop-down arrow on the button
  children: ReactNode | ((close: () => void) => ReactNode);
}) {
  const [open, setOpen] = useState(false);
  const ref = useRef<HTMLDivElement>(null);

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
      <button type="button" className={`popover-button ${className}`.trim()} title={title} aria-expanded={open}
              onClick={() => setOpen((o) => !o)}>
        {button}
        {caret && <Icon name="chevron" className="caret" />}
      </button>
      {open && (
        <div className={`popover-panel align-${align} ${panelClass}`.trim()} role="dialog">
          {typeof children === "function" ? children(close) : children}
        </div>
      )}
    </div>
  );
}
