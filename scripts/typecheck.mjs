import {spawn} from "node:child_process";
import {existsSync} from "node:fs";
import {availableParallelism} from "node:os";
import {join} from "node:path";
import {fileURLToPath} from "node:url";
import {readWorkspaces, root} from "./workspaces.mjs";

// `tsc --noEmit` for every workspace, or only the named ones. Cross-package
// imports resolve to sources (package exports point at src), so no build order
// is needed and workspaces are checked in parallel.
const tsc = join(root, "node_modules/.bin/tsc");
export async function typecheck(names = []) {
  const {workspaces, byName} = readWorkspaces();
  for (const name of names) if (!byName.has(name)) throw Error(`Unknown workspace: ${name}`);
  const targets = workspaces.filter(workspace => (names.length === 0 || names.includes(workspace.name)) && existsSync(join(root, workspace.dir, "tsconfig.json")));
  const failures = [], queue = [...targets];
  const worker = async () => {
    for (let workspace; (workspace = queue.shift());) {
      const output = [];
      const code = await new Promise(done => {
        const child = spawn(tsc, ["-p", "tsconfig.json", "--noEmit"], {cwd: join(root, workspace.dir)});
        child.stdout.on("data", chunk => output.push(chunk));
        child.stderr.on("data", chunk => output.push(chunk));
        child.on("close", done);
      });
      if (code !== 0) failures.push(`== ${workspace.name} ==\n${Buffer.concat(output)}`);
    }
  };
  await Promise.all(Array.from({length: Math.min(availableParallelism(), targets.length)}, worker));
  if (failures.length > 0) throw Error(`Typecheck failed:\n${failures.join("\n")}`);
  console.log(`Typecheck passed for ${targets.length} workspace(s).`);
}

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  try {
    await typecheck(process.argv.slice(2));
  } catch (error) {
    console.error(error.message);
    process.exitCode = 1;
  }
}
