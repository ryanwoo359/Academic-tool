// The label of an icon-only button (and a short hint under it), shown below the button while the
// mouse is on it or it has keyboard focus. Put the button and the Tooltip in a .tooltip-anchor,
// and give the button aria-label={label} and aria-describedby={id} (see tooltipProps).
import { useEffect, useRef } from "react";

export type TooltipAlign = "left" | "right" | "center";

const EDGE = 8; // px kept clear of the window's edges

export function Tooltip({ id, label, hint, align = "center" }: {
  id: string;
  label: string;
  hint?: string;
  align?: TooltipAlign; // which edge of the button it lines up with; it's moved back into the window if it would stick out
}) {
  const ref = useRef<HTMLSpanElement>(null);

  // Each time it's about to show, nudge it sideways so it stays inside the window
  // (the toolbar wraps in narrow windows, putting buttons near either edge).
  useEffect(() => {
    const tip = ref.current, anchor = tip?.parentElement;
    if (!tip || !anchor) return;
    const fit = () => {
      tip.style.setProperty("--tip-shift", "0px");
      const r = tip.getBoundingClientRect(), right = document.documentElement.clientWidth - EDGE;
      const shift = r.left < EDGE ? EDGE - r.left : r.right > right ? right - r.right : 0;
      tip.style.setProperty("--tip-shift", `${Math.round(shift)}px`);
    };
    anchor.addEventListener("mouseenter", fit);
    anchor.addEventListener("focusin", fit);
    return () => {
      anchor.removeEventListener("mouseenter", fit);
      anchor.removeEventListener("focusin", fit);
    };
  }, []);

  return (
    <span ref={ref} className={`tooltip align-${align}`} role="tooltip" aria-hidden="true">
      <b>{label}</b>
      {hint && <span id={id}>{hint}</span>}
    </span>
  );
}

/** The accessible name and description of a button with a Tooltip. */
export const tooltipProps = (id: string, label: string, hint?: string) => ({
  "aria-label": label,
  "aria-describedby": hint ? id : undefined,
});
