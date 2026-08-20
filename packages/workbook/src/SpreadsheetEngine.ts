import { WorkbookKernel } from "./WorkbookKernel";
import {
  SPREADSHEET_ENGINE_METHOD_NAMES,
  type SpreadsheetEngineApi,
} from "./spreadsheet-engine-api";

export type * from "./workbook-kernel-shared";
export type { SpreadsheetEngineApi } from "./spreadsheet-engine-api";

/**
 * Public workbook façade. Its API is declared separately from the kernel
 * implementation and its runtime methods are bound to one private kernel.
 */
export interface SpreadsheetEngine extends SpreadsheetEngineApi {}

type BoundKernelMethod = (...args: any[]) => any;

export class SpreadsheetEngine {
  private readonly kernel: WorkbookKernel;

  constructor(options: ConstructorParameters<typeof WorkbookKernel>[0] = {}) {
    this.kernel = new WorkbookKernel(options);
    for (const methodName of SPREADSHEET_ENGINE_METHOD_NAMES) {
      const method = this.kernel[methodName] as unknown as BoundKernelMethod;
      Object.defineProperty(this, methodName, {
        configurable: true,
        enumerable: false,
        value: method.bind(this.kernel),
        writable: true,
      });
    }
  }
}
