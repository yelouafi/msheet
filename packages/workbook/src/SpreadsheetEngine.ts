import { WorkbookKernel } from "./WorkbookKernel";
import {
  SPREADSHEET_ENGINE_METHOD_NAMES,
  SPREADSHEET_ENGINE_OBJECT_RETURN_OWNERSHIP,
  type SpreadsheetEngineApi,
} from "./spreadsheet-engine-api";
import { getReadonlyRuntimeView } from "./readonly-runtime-view";
import type { EngineOptions, WorkbookDocument } from "./workbook-kernel-shared";

export type * from "./workbook-kernel-shared";
export type { SpreadsheetEngineApi, WorkbookReadView } from "./spreadsheet-engine-api";

/**
 * Public workbook façade. Its API is declared separately from the kernel
 * implementation and its runtime methods are bound to one private kernel.
 */
export interface SpreadsheetEngine extends SpreadsheetEngineApi {}

type BoundKernelMethod = (...args: any[]) => any;

const LIVE_DOCUMENT_READ_METHODS = new Set<keyof SpreadsheetEngineApi>(
  Object.entries(SPREADSHEET_ENGINE_OBJECT_RETURN_OWNERSHIP)
    .filter(([, ownership]) => ownership === "runtime-membrane")
    .map(([methodName]) => methodName as keyof SpreadsheetEngineApi),
);

export class SpreadsheetEngine {
  readonly #kernel: WorkbookKernel;

  constructor(options: ConstructorParameters<typeof WorkbookKernel>[0] = {}) {
    this.#kernel = new WorkbookKernel(options);
    for (const methodName of SPREADSHEET_ENGINE_METHOD_NAMES) {
      const method = this.#kernel[methodName] as unknown as BoundKernelMethod;
      Object.defineProperty(this, methodName, {
        configurable: true,
        enumerable: false,
        value: LIVE_DOCUMENT_READ_METHODS.has(methodName)
          ? (...args: unknown[]) => getReadonlyRuntimeView(method.apply(this.#kernel, args))
          : method.bind(this.#kernel),
        writable: true,
      });
    }
  }

  static fromDocument(
    document: WorkbookDocument,
    options: Omit<EngineOptions, "initialDocument"> = {},
  ): SpreadsheetEngine {
    return new SpreadsheetEngine({ ...options, initialDocument: document });
  }
}
