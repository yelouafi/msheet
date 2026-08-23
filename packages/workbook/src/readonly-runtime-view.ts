/**
 * A deep read-only view used at the public Workbook boundary.
 *
 * The view is lazy: nested values are wrapped only when read, and every raw
 * object has one stable proxy identity for the lifetime of that published
 * document object. These are runtime read views, not structured-clone inputs.
 * Callers that need an owned, cloneable value must
 * use `createDocumentSnapshot()`, `createCellSnapshot()`, or
 * `createWorkbookDocument()`.
 */
export type WorkbookReadView<Value> = DeepReadonly<Value>;

const readonlyRuntimeViews = new WeakMap<object, object>();

function rejectWorkbookReadViewMutation(): never {
  throw new TypeError(
    "Workbook read views are read-only; use a SpreadsheetEngine command or an explicit snapshot API.",
  );
}

function isPlainWorkbookRecord(value: object): boolean {
  if (Array.isArray(value)) return false;
  const prototype = Reflect.getPrototypeOf(value);
  if (prototype === null || prototype === Object.prototype) return true;
  const constructorDescriptor = Reflect.getOwnPropertyDescriptor(
    prototype,
    "constructor",
  );
  return !constructorDescriptor || constructorDescriptor.value === Object;
}

/** Return a stable, lazy, runtime-enforced read-only view of `value`. */
export function getReadonlyRuntimeView<Value>(value: Value): WorkbookReadView<Value> {
  if ((typeof value !== "object" && typeof value !== "function") || value === null) {
    return value as WorkbookReadView<Value>;
  }
  // Domain functions remain callable. Workbook document state contains plain
  // data; proxying callable values would alter their receiver semantics.
  if (typeof value === "function") return value as WorkbookReadView<Value>;

  const target = value as object;
  const cached = readonlyRuntimeViews.get(target);
  if (cached) return cached as WorkbookReadView<Value>;

  let view: object;
  view = new Proxy(target, {
    defineProperty: rejectWorkbookReadViewMutation,
    deleteProperty: rejectWorkbookReadViewMutation,
    get(current, property, receiver) {
      const descriptor = Reflect.getOwnPropertyDescriptor(current, property);
      if (!descriptor && isPlainWorkbookRecord(current)) {
        // Workbook keyed collections are data records, not prototype-backed
        // dictionaries. Do not surface inherited cells/sheets after ambient
        // prototype pollution.
        return undefined;
      }
      if (
        descriptor
        && descriptor.configurable === false
        && "value" in descriptor
        && descriptor.writable === false
        && typeof descriptor.value === "object"
        && descriptor.value !== null
      ) {
        // A Proxy may not substitute a wrapped value for a non-configurable,
        // non-writable object-valued property. Workbook documents use ordinary
        // configurable data properties, so fail closed for hostile inputs.
        throw new TypeError("Workbook read views cannot expose an invariant raw object property.");
      }
      return getReadonlyRuntimeView(Reflect.get(current, property, receiver));
    },
    getPrototypeOf(current) {
      const prototype = Reflect.getPrototypeOf(current);
      if (prototype === null) return null;
      if (isPlainWorkbookRecord(current)) {
        if (!Reflect.isExtensible(current)) {
          // Returning anything other than the exact prototype would violate
          // Proxy invariants. Engine-owned Workbook records are extensible;
          // fail closed for hostile non-extensible inputs.
          throw new TypeError("Workbook read views cannot expose an invariant mutable prototype.");
        }
        return null;
      }
      // Preserve branded/class and Array prototype identity (`instanceof`,
      // built-in methods). Durable keyed Workbook collections are plain
      // records and take the protected branch above.
      return prototype;
    },
    getOwnPropertyDescriptor(current, property) {
      const descriptor = Reflect.getOwnPropertyDescriptor(current, property);
      if (!descriptor) return undefined;
      if (
        descriptor.configurable === false
        && "value" in descriptor
        && descriptor.writable === false
        && typeof descriptor.value === "object"
        && descriptor.value !== null
      ) {
        throw new TypeError("Workbook read views cannot expose an invariant raw object property.");
      }
      if ("value" in descriptor) {
        return {
          ...descriptor,
          value: getReadonlyRuntimeView(descriptor.value),
          ...(descriptor.configurable ? { writable: false } : {}),
        };
      }
      if (!descriptor.configurable) {
        // Non-configurable accessors cannot be substituted without violating
        // Proxy invariants. Workbook document fields are configurable.
        throw new TypeError("Workbook read views cannot expose an invariant accessor property.");
      }
      return {
        ...descriptor,
        get: descriptor.get
          ? () => getReadonlyRuntimeView(Reflect.get(current, property, view))
          : undefined,
        set: undefined,
      };
    },
    preventExtensions: rejectWorkbookReadViewMutation,
    set: rejectWorkbookReadViewMutation,
    setPrototypeOf: rejectWorkbookReadViewMutation,
  });
  readonlyRuntimeViews.set(target, view);
  return view as WorkbookReadView<Value>;
}
import type { DeepReadonly } from "@msheet/core/readonly";
