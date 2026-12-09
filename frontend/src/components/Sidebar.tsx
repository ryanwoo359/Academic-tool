// The sidebar: logo, the two tools, Settings, and collapsing to a slim strip of icons (remembered).
import { useLayoutEffect, useRef, useState } from "react";

import { motionReduced, writeSetting } from "../desktop";
import { Icon } from "./icons";

export type Page = "summatives" | "formatives" | "settings";

const LINKS: { page: Page; label: string; href: string }[] = [
  { page: "summatives", label: "Summatives", href: "#/" },
  { page: "formatives", label: "Formatives", href: "#/formatives" },
];

function NavLink({ page, label, href, current }: { page: Page; label: string; href: string; current: Page }) {
  const active = page === current;
  return (
    <a href={href} data-tab={page} title={label} className={active ? "active" : undefined} aria-current={active ? "page" : undefined}>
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

  return (
    <aside className="sidebar" id="sidebar">
      <div className="brand">
        <img className="brand-logo for-light" src="logo-light-mode.png" alt="UCSF" />
        <img className="brand-logo for-dark" src="logo-dark-mode.png" alt="UCSF" />
        <span className="brand-name">Tool</span>
      </div>

      <p className="nav-heading">Tools</p>
      <nav className="nav" aria-label="Tools">
        {LINKS.map((l) => <NavLink key={l.page} {...l} current={current} />)}
      </nav>

      <nav className="nav nav-bottom" aria-label="App">
        <NavLink page="settings" label="Settings" href="#/settings" current={current} />
      </nav>

      <button type="button" className="sidebar-toggle" aria-controls="sidebar" aria-expanded={!collapsed}
              title={collapsed ? "Expand sidebar" : "Collapse sidebar"} onClick={() => setCollapsed((c) => !c)}>
        <Icon name="collapse" />
        <span>{collapsed ? "Expand" : "Collapse"}</span>
      </button>
    </aside>
  );
}
