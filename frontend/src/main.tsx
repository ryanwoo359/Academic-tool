// Entry point: draws the app into <div id="root"> (index.html).
import { StrictMode } from "react";
import { createRoot } from "react-dom/client";

import { App } from "./App";
import { applyMotion, applyTheme, savedMotion, savedTheme } from "./desktop";
import "./styles/app.css";

applyTheme(savedTheme(), false); // match the desktop window's title bar to the saved appearance
applyMotion(savedMotion(), false);

createRoot(document.getElementById("root") as HTMLElement).render(
  <StrictMode>
    <App />
  </StrictMode>,
);
