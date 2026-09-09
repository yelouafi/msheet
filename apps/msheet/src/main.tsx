import { StrictMode } from "react";
import { createRoot } from "react-dom/client";
import "./index.css";

const root = createRoot(document.getElementById("root")!);

function StartupError() {
  return (
    <div className="flex h-screen items-center justify-center bg-white text-sm text-red-600" role="alert">
      Unable to load spreadsheet.
    </div>
  );
}

function showStartupError(error: unknown) {
  console.error(error);
  root.render(
    <StrictMode>
      <StartupError />
    </StrictMode>,
  );
}

async function start() {
  if (import.meta.env.MODE === "workbook-runtime"
    || (import.meta.env.DEV && new URLSearchParams(window.location.search).get("workbookRuntime") === "1")) {
    const {mountWorkbookWorkspace} = await import("./mount-workbook-workspace");
    const dispose = await mountWorkbookWorkspace(root);
    import.meta.hot?.dispose(dispose);
  } else {
    const [{default: App}, {initializeSpreadsheetStore}] = await Promise.all([
      import("./App"), import("./store/spreadsheet-store"),
    ]);
    await initializeSpreadsheetStore();
    root.render(<StrictMode><App /></StrictMode>);
  }
}
void start().catch(showStartupError);
