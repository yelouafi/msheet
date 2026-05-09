import { StrictMode } from "react";
import { createRoot } from "react-dom/client";
import App from "./App";
import "./index.css";
import { initializeSpreadsheetStore } from "./store/spreadsheet-store";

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

const runtimeReadyPromise = initializeSpreadsheetStore();

root.render(
  <StrictMode>
    <App />
  </StrictMode>,
);

void runtimeReadyPromise.catch(showStartupError);
