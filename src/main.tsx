import "./utils/pdfCompat";
import { createRoot } from "react-dom/client";
import { registerSW } from "virtual:pwa-register";
import App from "./App.tsx";
import { ErrorBoundary } from "./components/ErrorBoundary";
import { runOneTimeCleanStartIfNeeded } from "./utils/workbookStorage";
import "./index.css";

// Purge stale pre-loaded workbooks/rows once on upgrade so the app opens clean for fresh uploads
runOneTimeCleanStartIfNeeded();

// Register service worker for web PWA offline caching only (Electron serves bundled local files directly)
const isDesktopShell =
  typeof window !== "undefined" &&
  Boolean((window as unknown as { sheetBridgeDesktop?: { isElectron?: boolean } }).sheetBridgeDesktop?.isElectron);

if (
  typeof window !== "undefined" &&
  !isDesktopShell &&
  import.meta.env.PROD &&
  (window.location.protocol === "https:" || window.location.protocol === "http:")
) {
  registerSW({ immediate: true });
}

createRoot(document.getElementById("root")!).render(
  <ErrorBoundary>
    <App />
  </ErrorBoundary>
);
