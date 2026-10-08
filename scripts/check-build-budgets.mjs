import { readdir, readFile, stat } from "node:fs/promises";
import path from "node:path";
import { gzipSync } from "node:zlib";

const ASSET_DIRECTORY = path.resolve("apps/msheet/dist/assets");

// These ceilings retain the production baseline with small regression headroom.
// 2026-09-10: restored desktop menus and existing icons add ~9.8 kB gzip;
// measured total 1,074,048 bytes. Allow 1.08 MB; other ceilings are unchanged.
// AutoSum toolbar parity adds 1,198 gzip bytes through a shared picker;
// measured total 1,081,192 bytes. Allow 1.082 MB; other ceilings are unchanged.
// Reusing the autosave worker with request correlation and drained disposal adds
// 580 gzip bytes; measured total 1,082,091 bytes. Allow 1.083 MB.
// Restored inspector collapse/expand and persistent resizing add 1,000 gzip
// bytes; measured total 1,083,091 bytes. Allow 1.084 MB.
// Restored row/column Pivot member controls across runtime/session/renderer/UI
// add 1,167 gzip bytes; measured total 1,084,347 bytes. Allow 1.085 MB.
// Restored Pivot region selection, duplicate defaults and percentage completion
// add 1,143 gzip bytes; measured total 1,085,490 bytes. Allow 1.086 MB.
// Lazy numeric defaults, focus/summary and selected Pivot member grouping add
// 1,065 gzip bytes; measured total 1,086,555 bytes. Allow 1.087 MB.
// Tighten them when a deliberate code-splitting change lands.
const BUDGETS = Object.freeze({
  largestJavaScriptBytes: 1_650_000,
  largestJavaScriptGzipBytes: 400_000,
  totalJavaScriptBytes: 4_300_000,
  // Field-header controls and sort/filter dialogs add 3,511 gzip bytes over
  // the preceding 1,087,047-byte total. Measured total: 1,090,558 bytes.
  // Pointer field dragging, insertion commands and edge scrolling add 1,663
  // gzip bytes. Measured total: 1,092,221 bytes. Other ceilings are unchanged.
  // Report-filter popups, report outlines, refresh-all and lifecycle/input fixes
  // add 1,406 gzip bytes; measured total 1,093,627 bytes.
  // Selection summaries, general number-format controls and retained Pivot
  // member formats add 514 gzip bytes; measured total 1,094,141 bytes.
  // Custom-format active-cell/sample preview adds 202 gzip bytes; measured
  // total 1,094,603 bytes. Source startup diagnostics are development-only.
  // Automatic row sizing, atomic measurement preparation and sparse candidate
  // caching add 3,643 gzip bytes. Measured total: 1,097,988 bytes.
  // Initial/font reflow and exact history composition reach 1,098,961 bytes.
  // Atomic measured restoration adds 481 gzip bytes, reaching 1,099,442.
  // Allow the measured lifecycle feature; all other ceilings stay unchanged.
  // Durable automatic minima and XLSX loss diagnostics add 694 gzip bytes,
  // reaching 1,100,136. Allow 1.101 MB; all other ceilings stay unchanged.
  // Current-host conditional-format priority, panel reads and drag ownership
  // add 280 gzip bytes, reaching 1,101,073. Other ceilings stay unchanged.
  // Restored context-menu duplicate cleanup adds 67 gzip bytes, reaching
  // 1,103,060. Allow 100 bytes for this entry point; other ceilings are unchanged.
  // Restored table context commands and selection completion add 289 gzip
  // bytes, reaching 1,103,365. Allow 300 bytes; other ceilings are unchanged.
  // Restored pane-aware table edge selection adds 1,045 gzip bytes, reaching
  // 1,104,428. Allow 1,100 bytes; other ceilings are unchanged.
  // Restored specific numeric-grouping rejection feedback adds 37 gzip bytes,
  // reaching 1,104,503. Allow 100 bytes; other ceilings are unchanged.
  // Restored active Pivot condition summaries and modal semantics add 205 gzip
  // bytes, reaching 1,104,785. Allow 200 bytes; other ceilings are unchanged.
  // Restored initial value/count focus in Pivot dialogs adds 16 gzip bytes,
  // reaching 1,104,801. Allow 50 bytes; other ceilings are unchanged.
  // Specific invalid measure-caption feedback adds 25 gzip bytes; measured
  // total 1,104,870. Add a 50-byte allowance; all other limits are unchanged.
  // Dedicated document loading avoids mutation effect records; allow 400 gzip
  // bytes for the measured loading speedup. Other ceilings are unchanged.
  // Bounded native export transfer adds 1,662 gzip bytes and limits individual
  // cell-vector handoffs to 256 records. Allow 1,700 bytes; other limits stand.
  // Yielding document preparation and incremental array ownership add 405 gzip
  // bytes. Allow 400 bytes beyond the previous ceiling; other limits stand.
  // Projection finalization avoids unused effect capture for an 88-byte gzip
  // addition. Allow 100 bytes; autosave timing limits remain unchanged.
  // Direct literal reconstruction adds 93 gzip bytes while reducing native
  // validation time. Allow 100 bytes; timing limits remain unchanged.
  // Preparation-local formula program lookup reuse adds 27 gzip bytes, reaching
  // 1,107,923. Allow 50 bytes; responsiveness limits remain unchanged.
  totalJavaScriptGzipBytes: 1_107_950,
  largestCssBytes: 75_000,
});

function formatBytes(bytes) {
  return `${(bytes / 1_000).toFixed(1)} kB`;
}

async function collectAssets(extension) {
  let names;
  try {
    names = await readdir(ASSET_DIRECTORY);
  } catch (error) {
    if (error && typeof error === "object" && error.code === "ENOENT") {
      throw new Error(
        "Missing apps/msheet/dist/assets. Run the production build before checking bundle budgets.",
      );
    }
    throw error;
  }

  return Promise.all(names
    .filter((name) => name.endsWith(extension))
    .sort()
    .map(async (name) => {
      const filePath = path.join(ASSET_DIRECTORY, name);
      const [fileStats, contents] = await Promise.all([
        stat(filePath),
        readFile(filePath),
      ]);
      return {
        name,
        bytes: fileStats.size,
        gzipBytes: gzipSync(contents).byteLength,
      };
    }));
}

function sum(items, key) {
  return items.reduce((total, item) => total + item[key], 0);
}

function largest(items, key) {
  return items.reduce((current, item) => (
    !current || item[key] > current[key] ? item : current
  ), undefined);
}

const [javascript, css] = await Promise.all([
  collectAssets(".js"),
  collectAssets(".css"),
]);

if (javascript.length === 0) {
  throw new Error("The production build contains no JavaScript assets.");
}

const largestJavaScript = largest(javascript, "bytes");
const largestGzippedJavaScript = largest(javascript, "gzipBytes");
const largestCss = largest(css, "bytes");
const totals = {
  javascriptBytes: sum(javascript, "bytes"),
  javascriptGzipBytes: sum(javascript, "gzipBytes"),
};

const failures = [];
function enforce(label, actual, budget) {
  if (actual > budget) {
    failures.push(`${label}: ${formatBytes(actual)} exceeds ${formatBytes(budget)}`);
  }
}

enforce(
  `Largest JavaScript asset (${largestJavaScript.name})`,
  largestJavaScript.bytes,
  BUDGETS.largestJavaScriptBytes,
);
enforce(
  `Largest gzipped JavaScript asset (${largestGzippedJavaScript.name})`,
  largestGzippedJavaScript.gzipBytes,
  BUDGETS.largestJavaScriptGzipBytes,
);
enforce(
  "Total JavaScript",
  totals.javascriptBytes,
  BUDGETS.totalJavaScriptBytes,
);
enforce(
  "Total gzipped JavaScript",
  totals.javascriptGzipBytes,
  BUDGETS.totalJavaScriptGzipBytes,
);
if (largestCss) {
  enforce(
    `Largest CSS asset (${largestCss.name})`,
    largestCss.bytes,
    BUDGETS.largestCssBytes,
  );
}

console.log(JSON.stringify({
  budgets: BUDGETS,
  measured: {
    largestCss: largestCss
      ? { name: largestCss.name, bytes: largestCss.bytes }
      : null,
    largestJavaScript: {
      name: largestJavaScript.name,
      bytes: largestJavaScript.bytes,
    },
    largestGzippedJavaScript: {
      name: largestGzippedJavaScript.name,
      bytes: largestGzippedJavaScript.gzipBytes,
    },
    totalJavaScriptBytes: totals.javascriptBytes,
    totalJavaScriptGzipBytes: totals.javascriptGzipBytes,
  },
}, null, 2));

if (failures.length > 0) {
  throw new Error(`Production bundle budget failed:\n- ${failures.join("\n- ")}`);
}

console.log("Production bundle budget passed.");
