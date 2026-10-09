/** A green process must prove that its required Bun suite actually ran. */
export function readE2eSummary(output, code, timedOut = false) {
  output = output.replace(/\x1b\[[0-?]*[ -/]*[@-~]/g, "");
  const count = label => Number(output.match(new RegExp(`^\\s+(\\d+) ${label}\\s*$`, "m"))?.[1] ?? 0);
  const passes = count("pass"), skips = count("skip"), failures = count("fail");
  const filtered = count("filtered out"), todos = count("todo"), assertions = count("expect\\(\\) calls");
  const reported = /^Ran \d+ tests? across \d+ files?\./m.test(output);
  return {ok: !timedOut && code === 0 && reported && passes > 0 && skips === 0 && failures === 0 && filtered === 0 && todos === 0,
    code, timedOut, passes, skips, failures, filtered, todos, assertions};
}
