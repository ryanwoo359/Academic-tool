// A toolbar button that opens a panel underneath it. Clicking outside or pressing Escape closes it.
// With `label` the button shows only its icon, and a tooltip gives the label (and `hint`).
import { useEffect, useId, useRef, useState } from "react";
import type { ReactNode } from "react";

import { Icon } from "./icons";
import { Tooltip, tooltipProps } from "./Tooltip";

export function Popover({ button, title, label, hint, className = "", panelClass = "", align = "right", caret = false, children }: {
  button: ReactNode; // what the button shows
  title?: string; // a plain browser tooltip (buttons with text)
  label?: string; // an icon-only button's name, shown in its tooltip
  hint?: string; // a short explanation under the label in the tooltip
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

  const tipId = useId();
  const close = () => setOpen(false);
  const trigger = (
    <button type="button" className={`popover-button ${className}`.trim()} aria-expanded={open}
            {...(label ? tooltipProps(tipId, label, hint) : { title })}
            onClick={() => setOpen((o) => !o)}>
      {button}
      {caret && <Icon name="chevron" className="caret" />}
    </button>
  );
  return (
    <div className={`popover${open ? " open" : ""}`} ref={ref}>
      {label ? (
        <span className="tooltip-anchor">
          {trigger}
          <Tooltip id={tipId} label={label} hint={hint} align={align} />
        </span>
      ) : trigger}
      {open && (
        <div className={`popover-panel align-${align} ${panelClass}`.trim()} role="dialog">
          {typeof children === "function" ? children(close) : children}
        </div>
      )}
    </div>
  );
}
