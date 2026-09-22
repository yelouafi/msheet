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
  // Most internal calls encounter a scalar or a branch already sealed here.
  // Neither needs per-traversal alias/cycle tracking allocations.
  if (input === null || typeof input !== "object") {
    if (typeof input === "function" || typeof input === "symbol") throw new TypeError("Owned data contain data only.");
    return input as Immutable<T>;
  }
  if (owned.has(input)) return input as Immutable<T>;
  // A null entry marks an active traversal; completed entries preserve aliases.
  const copies = new WeakMap<object, object | null>();
  function visit(value: unknown): unknown {
    if (value === null || typeof value !== "object") {
      if (typeof value === "function" || typeof value === "symbol") {
        throw new TypeError("Owned data contain data only.");
      }
      return value;
    }
    if (owned.has(value)) return value;
    const previous = copies.get(value);
    if (previous === null) throw new TypeError("Owned data must be acyclic.");
    if (previous !== undefined) return previous;
    const array = Array.isArray(value);
    const prototype = Object.getPrototypeOf(value);
    if (prototype !== null && prototype !== Object.prototype && !(array && prototype === Array.prototype)) {
      throw new TypeError("Owned data require plain records and arrays.");
    }
    const copy: object = array ? [] : Object.create(null);
    copies.set(value, null);
    for (const key of Reflect.ownKeys(value)) {
      if (typeof key === "symbol") throw new TypeError("Owned data cannot contain symbol keys.");
      const descriptor = Object.getOwnPropertyDescriptor(value, key)!;
      if (!("value" in descriptor)) throw new TypeError("Owned data cannot contain accessors.");
      if (array && key === "length") continue;
      const captured = visit(descriptor.value);
      if (array) Object.defineProperty(copy, key, {
        value: captured, enumerable: true, configurable: false, writable: false,
      });
      // Record copies have no prototype, so assignment cannot invoke an
      // inherited setter (including __proto__). Freeze seals all fields below.
      else (copy as Record<string, unknown>)[key] = captured;
    }
    if (array) Object.defineProperty(copy, "length", { value: (value as unknown[]).length });
    copies.set(value, copy);
    Object.freeze(copy);
    owned.add(copy);
    return copy;
  }
  return visit(input) as Immutable<T>;
}

/** Incrementally own array entries without a second whole-array capture. The
 * draft never escapes; finish seals it and revokes the builder's write access. */
export function createOwnedArrayBuilder<T>() {
  let draft: Immutable<T>[] | null = [];
  return {
    append(value: T | Immutable<T>): void {
      if (!draft) throw new Error("Owned array builder is closed.");
      const captured = ownData(value) as Immutable<T>;
      // Define an own element without invoking inherited numeric setters.
      Object.defineProperty(draft, draft.length, {value: captured, enumerable: true, writable: true, configurable: true});
    },
    finish(): readonly Immutable<T>[] {
      if (!draft) throw new Error("Owned array builder is closed.");
      const result = draft;
      Object.freeze(result); owned.add(result); draft = null;
      return result;
    },
  };
}
