import { StrictMode } from "react";
import { createRoot } from "react-dom/client";
import "./index.css";
import {installFileDragGuard} from "./file-drag-guard";

// For the page's whole life, a file dropped anywhere never makes the browser navigate to or download it.
installFileDragGuard();

if (import.meta.env.DEV) performance.mark("msheet:entry");
const root = createRoot(document.getElementById("root")!);

function StartupError() {
  return (
    <div className="flex h-screen items-center justify-center bg-white text-sm text-red-600" role="alert">
      Unable to load spreadsheet.
    </div>
  );
}

function showStartupError(error: unknown) {
  if (import.meta.env.DEV) performance.mark("msheet:startup-error");
  console.error(error);
  root.render(
    <StrictMode>
      <StartupError />
    </StrictMode>,
  );
}

async function start() {
  // Dev-only kit gallery (`?kit`). The DEV guard keeps the dynamic import out of production builds entirely.
  if (import.meta.env.DEV && new URLSearchParams(location.search).has("kit")) {
    const {KitGallery} = await import("./ui/kit/KitGallery");
    root.render(<StrictMode><KitGallery /></StrictMode>);
    return;
  }
  const {mountWorkbookWorkspace} = await import("./mount-workbook-workspace");
  if (import.meta.env.DEV) performance.mark("msheet:workspace-module-loaded");
  const dispose = await mountWorkbookWorkspace(root);
  import.meta.hot?.dispose(dispose);
}
void start().catch(showStartupError);
