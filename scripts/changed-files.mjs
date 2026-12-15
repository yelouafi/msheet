import {spawnSync} from "node:child_process";
import {root} from "./workspaces.mjs";

const git = (cwd, ...gitArgs) => {
  const result = spawnSync("git", gitArgs, {cwd, encoding: "utf8"});
  if (result.status !== 0) throw Error(`git ${gitArgs.join(" ")} failed: ${result.stderr.trim()}`);
  return result.stdout.split("\n").filter(Boolean);
};

// Default base: merge-base with the upstream branch, else HEAD.
export function defaultBase(cwd = root) {
  const upstream = spawnSync("git", ["rev-parse", "--verify", "--quiet", "@{upstream}"], {cwd, encoding: "utf8"});
  return upstream.status === 0 ? git(cwd, "merge-base", "HEAD", "@{upstream}")[0] : "HEAD";
}

// Files changed since `base` (default: defaultBase()) plus uncommitted and untracked ones.
// Deleted paths are included (their workspace still needs checking); consumers that read
// file contents must skip paths that no longer exist.
export function changedFiles(base, cwd = root) {
  base ??= defaultBase(cwd);
  const files = [...new Set([
    ...git(cwd, "diff", "--name-only", base),
    ...git(cwd, "ls-files", "--others", "--exclude-standard"),
  ])].sort();
  return {base, files};
}

// The workspace owning a file (longest matching directory), or undefined.
export function ownerWorkspace(workspaces, file) {
  return workspaces.filter(workspace => file.startsWith(`${workspace.dir}/`)).sort((a, b) => b.dir.length - a.dir.length)[0];
}

export function parseBaseFlag(args) {
  const index = args.indexOf("--base");
  if (index < 0) return undefined;
  if (!args[index + 1]) throw Error("--base requires a ref");
  return args[index + 1];
}

export const isTestFile = file => /\.test\.tsx?$/.test(file);
export const isSourceFile = file => /^(packages\/[^/]+|apps\/msheet)\/src\/.*\.tsx?$/.test(file) && !isTestFile(file) && !/(^|\/)__tests__\//.test(file) && !/\.d\.ts$/.test(file);
// Test files that lint:tests inspects. apps/msheet/tests/webview holds bun scenario wrappers.
export const isLintableTestFile = file => /\.test\.tsx?$/.test(file) && !file.startsWith("apps/msheet/tests/webview/");

// Root files whose change can affect every workspace: manifests, lockfile, base tsconfig, base vitest/vite config.
export const isGlobalConfigFile = file => /^(package\.json|package-lock\.json|tsconfig[^/]*\.json|vitest[^/]*\.[cm]?[jt]s|vite\.config\.[cm]?[jt]s)$/.test(file);
