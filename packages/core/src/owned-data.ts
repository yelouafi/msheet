export type Immutable<T> = T extends object
  ? { readonly [Key in keyof T]: Immutable<T[Key]> }
  : T;

// Only values sealed here may be shared without copying. Object.freeze alone
// cannot establish ownership: a frozen caller object may contain mutable data.
const owned = new WeakSet<object>();

/**
 * Own and seal a data graph without retaining caller references or invoking
 * accessors. Callers must encode branded values as plain data before
 * crossing this boundary. Functions, Maps, Sets and mutable class instances
 * cannot hide inside an otherwise frozen published version.
 */
export function ownData<T>(input: T): Immutable<T> {
  const copies = new WeakMap<object, object>();
  const visiting = new WeakSet<object>();
  function visit(value: unknown): unknown {
    if (value === null || typeof value !== "object") {
      if (typeof value === "function" || typeof value === "symbol") {
        throw new TypeError("Owned data contain data only.");
      }
      return value;
    }
    if (owned.has(value)) return value;
    if (visiting.has(value)) throw new TypeError("Owned data must be acyclic.");
    const previous = copies.get(value);
    if (previous) return previous;
    const array = Array.isArray(value);
    const prototype = Object.getPrototypeOf(value);
    if (prototype !== null && prototype !== Object.prototype && !(array && prototype === Array.prototype)) {
      throw new TypeError("Owned data require plain records and arrays.");
    }
    const copy: object = array ? [] : Object.create(null);
    copies.set(value, copy);
    visiting.add(value);
    for (const key of Reflect.ownKeys(value)) {
      if (typeof key === "symbol") throw new TypeError("Owned data cannot contain symbol keys.");
      const descriptor = Object.getOwnPropertyDescriptor(value, key)!;
      if (!("value" in descriptor)) throw new TypeError("Owned data cannot contain accessors.");
      if (array && key === "length") continue;
      Object.defineProperty(copy, key, {
        value: visit(descriptor.value), enumerable: true, configurable: false, writable: false,
      });
    }
    if (array) Object.defineProperty(copy, "length", { value: (value as unknown[]).length });
    visiting.delete(value);
    Object.freeze(copy);
    owned.add(copy);
    return copy;
  }
  return visit(input) as Immutable<T>;
}
