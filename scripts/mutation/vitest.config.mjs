import {existsSync} from "node:fs";
import {join} from "node:path";
import {loadConfigFromFile, mergeConfig} from "vite";

// Shared Stryker vitest config: the package's own vitest/vite config (if any) with
// test.include narrowed to MUTATION_TESTS (comma separated, relative to the package).
// Stryker runs this from the sandbox copy of the package, so cwd is the package root.
const cwd = process.cwd();
const own = ["vitest.config.ts", "vitest.config.mts", "vitest.config.js", "vite.config.ts", "vite.config.mts"].map(name => join(cwd, name)).find(existsSync);
const base = own ? (await loadConfigFromFile({command: "serve", mode: "test"}, own, cwd))?.config ?? {} : {};
const include = process.env.MUTATION_TESTS?.split(",").filter(Boolean);
// Assign after merging: mergeConfig concatenates arrays, which would keep the package's own include.
const merged = mergeConfig(base, {});
export default include ? {...merged, test: {...merged.test, include}} : merged;
