import {ownerWorkspace} from "../changed-files.mjs";

// Groups repo-relative source files by owning workspace -> Map(workspace name -> {workspace, files: [pkg-relative]}).
export function groupByWorkspace(workspaces, files) {
  const groups = new Map(), unowned = [];
  for (const file of files) {
    const workspace = ownerWorkspace(workspaces, file);
    if (!workspace) { unowned.push(file); continue; }
    if (!groups.has(workspace.name)) groups.set(workspace.name, {workspace, files: []});
    groups.get(workspace.name).files.push(file.slice(workspace.dir.length + 1));
  }
  return {groups, unowned};
}

const lineOf = (source, offsetLine) => source.split("\n")[offsetLine - 1] ?? "";
const slice = (source, {start, end}) => {
  const lines = source.split("\n");
  if (start.line === end.line) return lines[start.line - 1].slice(start.column - 1, end.column - 1);
  return [lines[start.line - 1].slice(start.column - 1), ...lines.slice(start.line, end.line - 1), lines[end.line - 1].slice(0, end.column - 1)].join("\n");
};
const flat = text => String(text ?? "").replace(/\s+/g, " ").trim();
const clip = (text, max = 80) => text.length > max ? `${text.slice(0, max - 1)}…` : text;

// Survived and NoCoverage mutants from a Stryker mutation-testing-elements JSON report.
export function survivorsFromReport(report, prefix = "") {
  const rows = [];
  for (const [file, data] of Object.entries(report.files ?? {})) {
    for (const mutant of data.mutants) {
      if (mutant.status !== "Survived" && mutant.status !== "NoCoverage") continue;
      rows.push({
        file: `${prefix}${file}`,
        line: mutant.location.start.line,
        status: mutant.status,
        mutator: mutant.mutatorName,
        original: clip(flat(slice(data.source, mutant.location))),
        replacement: clip(flat(mutant.replacement)),
      });
    }
  }
  return rows.sort((a, b) => a.file.localeCompare(b.file) || a.line - b.line);
}

export function formatSurvivor(row) {
  return `${row.file}:${row.line}  ${row.mutator}  ${row.original} → ${row.replacement}${row.status === "NoCoverage" ? "  [no coverage]" : ""}`;
}

export function countStatuses(report) {
  const counts = {};
  for (const data of Object.values(report.files ?? {})) for (const mutant of data.mutants) counts[mutant.status] = (counts[mutant.status] ?? 0) + 1;
  return counts;
}
