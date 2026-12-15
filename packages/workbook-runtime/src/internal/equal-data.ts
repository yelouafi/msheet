import {isDependencyCapability} from "./dependency-trace";
import {isReadIndexPage} from "./read-index";
import {isStoredProgramRoot} from "./stored-program-root";
import {isCellStoreRoot} from "./cell-store-root";

/** Compare already owned plain data. Used within a touched cell/record, never
 * as a workbook-wide diff or a substitute for tracked storage changes. */
export function equalData(left: unknown, right: unknown): boolean {
  if (Object.is(left, right)) return true;
  if (!left || !right || typeof left !== "object" || typeof right !== "object") return false;
  if (isDependencyCapability(left) || isDependencyCapability(right) || isReadIndexPage(left) || isReadIndexPage(right) || isCellStoreRoot(left) || isCellStoreRoot(right) || isStoredProgramRoot(left) || isStoredProgramRoot(right)) return false;
  if (Array.isArray(left) !== Array.isArray(right)) return false;
  if (Array.isArray(left) && Array.isArray(right) && left.length !== right.length) return false;
  const leftKeys = Object.keys(left);
  const rightKeys = Object.keys(right);
  if (leftKeys.length !== rightKeys.length) return false;
  return leftKeys.every(key => Object.hasOwn(right, key)
    && equalData((left as Record<string, unknown>)[key], (right as Record<string, unknown>)[key]));
}
