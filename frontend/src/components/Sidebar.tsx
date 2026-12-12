// The sidebar: logo, the two tools (Summatives with its Statistics page tucked under it),
// Settings, and collapsing to a slim strip of icons (remembered).
import { useEffect, useLayoutEffect, useRef, useState } from "react";

import { motionReduced, readSetting, writeSetting } from "../desktop";
import { Icon } from "./icons";

export type Page = "summatives" | "statistics" | "formatives" | "settings";

const SUMMATIVE_PAGES: Page[] = ["statistics"]; // shown under Summatives

function NavLink({ page, label, href, current, within = false, hidden = false }: {
  page: Page; label: string; href: string; current: Page; within?: boolean; hidden?: boolean;
}) {
  const active = page === current;
  return (
    <a href={href} data-tab={page} data-tip={label} tabIndex={hidden ? -1 : undefined} aria-current={active ? "page" : undefined}
       className={active ? "active" : within ? "within" : undefined}>
      <Icon name={page} />
      <span>{label}</span>
    </a>
  );
}

export function Sidebar({ current }: { current: Page }) {
  // index.html sets the class before the first paint, so the sidebar doesn't flicker
  const [collapsed, setCollapsed] = useState(() => document.documentElement.classList.contains("sidebar-collapsed"));
  // Before the browser draws: the new width and, when it changed (not the first draw), the page's
  // slide to follow the sidebar's edge (.sidebar-sliding, see "Keeping the page smooth" in app.css).
  const slideEnd = useRef<number>();
  const shown = useRef(collapsed); // what's on screen, so only a real change slides
  useLayoutEffect(() => {
    const root = document.documentElement;
    root.classList.toggle("sidebar-collapsed", collapsed);
    writeSetting("sidebarCollapsed", collapsed ? "1" : "0");
    if (shown.current === collapsed) return;
    shown.current = collapsed;
    if (motionReduced()) return;
    root.classList.add("sidebar-sliding");
    window.clearTimeout(slideEnd.current);
    slideEnd.current = window.setTimeout(() => root.classList.remove("sidebar-sliding"), 300); // the slide is 220 ms
  }, [collapsed]);

  // Collapsed, each icon's name shows beside it at once when pointed at or reached with the
  // keyboard (a browser tooltip would only come after the system's delay). It's fixed to the
  // window so the sidebar's edge doesn't clip it.
  const [tip, setTip] = useState<{ text: string; x: number; y: number } | null>(null);
  useEffect(() => setTip(null), [collapsed]);
  const showTip = (e: { target: EventTarget }) => {
    const el = (e.target as Element).closest<HTMLElement>("[data-tip]");
    if (!el || !collapsed || !matchMedia("(min-width: 721px)").matches) return setTip(null); // the top bar shows the names
    const r = el.getBoundingClientRect();
    setTip({ text: el.dataset.tip ?? "", x: r.right + 10, y: r.top + r.height / 2 });
  };
  const hideTip = () => setTip(null);

  // Summatives' group of pages opens and closes (remembered), and opens by itself when you go
  // to one of its pages. While it's closed the parent link stands for them.
  const [open, setOpen] = useState(() => readSetting("summativesOpen") !== "0");
  useEffect(() => { if (SUMMATIVE_PAGES.includes(current)) setOpen(true); }, [current]);
  useEffect(() => writeSetting("summativesOpen", open ? "1" : "0"), [open]);
  const target: Page = !open && SUMMATIVE_PAGES.includes(current) ? "summatives" : current;

  // The current page's highlight is one box that slides to the link you pick. It's placed without
  // sliding when the app opens, and follows the links while the sidebar collapses or resizes.
  const aside = useRef<HTMLElement>(null);
  const [box, setBox] = useState<{ x: number; y: number; w: number; h: number; moving: boolean } | null>(null);
  const shownPage = useRef<Page | null>(null); // the link the highlight is on
  useLayoutEffect(() => {
    const side = aside.current;
    if (!side) return;
    const measure = () => {
      const link = side.querySelector<HTMLElement>(`a[data-tab="${target}"]`);
      if (!link) return null;
      const s = side.getBoundingClientRect(), r = link.getBoundingClientRect();
      return { x: r.left - s.left + side.scrollLeft, y: r.top - s.top + side.scrollTop, w: r.width, h: r.height };
    };
    const first = measure();
    setBox(first && { ...first, moving: shownPage.current !== null && shownPage.current !== target });
    shownPage.current = target;
    const observer = new ResizeObserver(() => {
      const b = measure();
      setBox((old) => (!b ? null : old && old.x === b.x && old.y === b.y && old.w === b.w && old.h === b.h ? old : { ...b, moving: false }));
    });
    observer.observe(side);
    side.querySelectorAll("a[data-tab], .nav-sub").forEach((a) => observer.observe(a)); // .nav-sub: links below move as it opens
    return () => observer.disconnect();
  }, [target]);

  return (
    <aside className="sidebar" id="sidebar" ref={aside} onPointerOver={showTip} onPointerLeave={hideTip} onFocus={showTip} onBlur={hideTip}>
      {tip && <span className="nav-tip" role="tooltip" style={{ left: tip.x, top: tip.y }}>{tip.text}</span>}
      {box && (
        <span aria-hidden="true" className={`nav-highlight${box.moving ? " moving" : ""}`}
              style={{ transform: `translate(${box.x}px, ${box.y}px)`, width: box.w, height: box.h }} />
      )}
      <div className="brand">
        <img className="brand-logo for-light" src="logo-light-mode.png" alt="UCSF" />
        <img className="brand-logo for-dark" src="logo-dark-mode.png" alt="UCSF" />
        <span className="brand-name">Tool</span>
      </div>

      <p className="nav-heading">Tools</p>
      <nav className="nav" aria-label="Tools">
        <div className={`nav-group${open ? " open" : ""}`}>
          <div className="nav-group-head">
            <NavLink page="summatives" label="Summatives" href="#/" current={current} within={target !== current} />
            <button type="button" className="nav-group-toggle" aria-expanded={open} aria-controls="nav-sub-summatives"
                    title={open ? "Hide Summatives pages" : "Show Summatives pages"} onClick={() => setOpen((o) => !o)}>
              <Icon name="chevron" />
            </button>
          </div>
          <div className="nav-sub" id="nav-sub-summatives">
            <div className="nav-sub-items">
              <NavLink page="statistics" label="Statistics" href="#/statistics" current={current} hidden={!open} />
            </div>
          </div>
        </div>
        <NavLink page="formatives" label="Formatives" href="#/formatives" current={current} />
      </nav>

      <nav className="nav nav-bottom" aria-label="App">
        <NavLink page="settings" label="Settings" href="#/settings" current={current} />
      </nav>

      <button type="button" className="sidebar-toggle" aria-controls="sidebar" aria-expanded={!collapsed}
              data-tip="Expand sidebar" onClick={() => setCollapsed((c) => !c)}>
        <Icon name="sidebar" />
        <span>{collapsed ? "Expand" : "Collapse"}</span>
      </button>
    </aside>
  );
}
