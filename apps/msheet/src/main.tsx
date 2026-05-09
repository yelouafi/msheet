import { StrictMode } from "react";
import { createRoot } from "react-dom/client";
import "./index.css";
import { initializeSpreadsheetStore } from "./store/spreadsheet-store";

const root = createRoot(document.getElementById("root")!);

function StartupFallback() {
  return (
    <div className="flex h-screen items-center justify-center bg-white text-sm text-gray-500">
      Loading spreadsheet...
    </div>
  );
}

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

root.render(
  <StrictMode>
    <StartupFallback />
  </StrictMode>,
);

const appPromise = import("./App");
const runtimeReadyPromise = initializeSpreadsheetStore();

void appPromise
  .then(({ default: App }) => {
    root.render(
      <StrictMode>
        <App />
      </StrictMode>,
    );
  })
  .catch(showStartupError);

void runtimeReadyPromise.catch(showStartupError);
