import { readdir, readFile, stat } from "node:fs/promises";
import path from "node:path";
import { gzipSync } from "node:zlib";

const ASSET_DIRECTORY = path.resolve("apps/msheet/dist/assets");

// Bundle budget policy: these ceilings change only in a commit whose message
// justifies the increase and states the measured before/after. Agents must not
// raise a ceiling on their own initiative; stop and ask the owner instead.
// Earlier per-feature raises: `git log -p scripts/check-build-budgets.mjs`.
const BUDGETS = Object.freeze({
  largestJavaScriptBytes: 1_650_000,
  largestJavaScriptGzipBytes: 400_000,
  totalJavaScriptBytes: 4_300_000,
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
