// Builds the app (index.html + src/) into frontend/dist, which the desktop app
// (src-tauri) bundles. `npm run dev` serves it at http://localhost:5173 for
// `tauri dev` or a browser.
import react from "@vitejs/plugin-react";
import { fileURLToPath } from "node:url";
import { defineConfig } from "vitest/config";

const here = (p: string) => fileURLToPath(new URL(p, import.meta.url));

export default defineConfig({
  root: here("."),
  base: "./",
  plugins: [react()],
  server: { port: 5173, strictPort: true },
  build: {
    outDir: here("dist"),
    emptyOutDir: true,
    target: "safari14", // macOS 11 WebKit, the oldest the app supports
    chunkSizeWarningLimit: 2000, // ExcelJS is about 1 MB; it's loaded from disk, not the internet
  },
  test: { environment: "node", include: ["src/**/*.test.ts"] },
});
