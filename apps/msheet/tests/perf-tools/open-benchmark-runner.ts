export const OPEN_PATHS = ["native", "xlsx", "reopen"] as const;
export type OpenPath = typeof OPEN_PATHS[number];
type OpenCase = {name: string; rows: number; profile: string; paths?: readonly OpenPath[]};
export type OpenBenchmarkResult = Record<string, unknown> & {
  name: string; cells: number; profile: string; path: OpenPath; status: "ok" | "error";
};

/** Construction, serialization and browser failures belong to their case/path;
 * one failure must not discard measurements of the remaining work. */
export async function runOpenBenchmarkCases<Case extends OpenCase, Fixture>(cases: readonly Case[], handlers: {
  construct(testCase: Case): Promise<Fixture>;
  exportFixture(fixture: Fixture, path: "native" | "xlsx", testCase: Case): Promise<void>;
  beforeMeasurements(): void;
  measure(testCase: Case, path: OpenPath): Promise<Record<string, unknown>>;
  record(result: OpenBenchmarkResult): Promise<void>;
}) {
  for (const testCase of cases) {
    const {name, rows, profile} = testCase;
    const paths = testCase.paths ?? OPEN_PATHS;
    const result = (path: OpenPath, error: unknown): OpenBenchmarkResult =>
      ({name, cells: rows * 10, profile, path, status: "error", error: String(error)});
    let fixture: Fixture;
    try {fixture = await handlers.construct(testCase);}
    catch (error) {
      for (const path of paths) await handlers.record(result(path, error));
      continue;
    }
    const errors = new Map<"native" | "xlsx", unknown>();
    for (const path of ["native", "xlsx"] as const) {
      if (!paths.some(selected => (selected === "reopen" ? "native" : selected) === path)) continue;
      try {await handlers.exportFixture(fixture, path, testCase);}
      catch (error) {errors.set(path, error);}
    }
    handlers.beforeMeasurements();
    for (const path of paths) {
      const format = path === "reopen" ? "native" : path;
      if (errors.has(format)) {await handlers.record(result(path, errors.get(format))); continue;}
      let measured: OpenBenchmarkResult;
      try {measured = {...await handlers.measure(testCase, path), name, cells: rows * 10, profile, path, status: "ok"};}
      catch (error) {measured = result(path, error);}
      await handlers.record(measured);
    }
  }
}
