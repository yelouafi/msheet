export type Immutable<T> = T extends object
  ? { readonly [Key in keyof T]: Immutable<T[Key]> }
  : T;

// Only values sealed here may be shared without copying. Object.freeze alone
// cannot establish ownership: a frozen caller object may contain mutable data.
// The base returns our private copy so the derived field brands that copy,
// without changing its prototype or retaining it in a global registry.
class OwnedBase {
  constructor(copy: object) { return copy; }
}
class OwnedBrand extends OwnedBase {
  #owned = true;
  static add(copy: object): void { new OwnedBrand(copy); }
  static has(value: object): boolean { return #owned in value; }
}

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
  if (OwnedBrand.has(input)) return input as Immutable<T>;
  // Projection/document records usually contain scalars and already owned data.
  // Such a record cannot introduce aliases or cycles requiring a traversal map.
  // Capture descriptors exactly as in visit(); a fresh nested graph falls back
  // to the complete traversal below without publishing the partial copy.
  if (!Array.isArray(input)) {
    const prototype = Object.getPrototypeOf(input);
    if (prototype === null || prototype === Object.prototype) {
      let copy: Record<string, unknown> | undefined;
      let shallow = true;
      for (const key of Reflect.ownKeys(input)) {
        if (typeof key === "symbol") throw new TypeError("Owned data cannot contain symbol keys.");
        const descriptor = Object.getOwnPropertyDescriptor(input, key)!;
        if (!("value" in descriptor)) throw new TypeError("Owned data cannot contain accessors.");
        const value: unknown = descriptor.value;
        if (typeof value === "function" || typeof value === "symbol") throw new TypeError("Owned data contain data only.");
        if (value !== null && typeof value === "object" && !OwnedBrand.has(value)) {shallow = false; break;}
        (copy ??= Object.setPrototypeOf({}, null))[key] = value;
      }
      if (shallow) {
        const captured = copy ?? Object.setPrototypeOf({}, null);
        OwnedBrand.add(captured); Object.freeze(captured); return captured as Immutable<T>;
      }
    }
  }
  // A null entry marks an active traversal; completed entries preserve aliases.
  const copies = new WeakMap<object, object | null>();
  function visit(value: unknown): unknown {
    if (value === null || typeof value !== "object") {
      if (typeof value === "function" || typeof value === "symbol") {
        throw new TypeError("Owned data contain data only.");
      }
      return value;
    }
    if (OwnedBrand.has(value)) return value;
    const previous = copies.get(value);
    if (previous === null) throw new TypeError("Owned data must be acyclic.");
    if (previous !== undefined) return previous;
    const array = Array.isArray(value);
    const prototype = Object.getPrototypeOf(value);
    if (prototype !== null && prototype !== Object.prototype && !(array && prototype === Array.prototype)) {
      throw new TypeError("Owned data require plain records and arrays.");
    }
    const copy: object = array ? [] : Object.setPrototypeOf({}, null);
    // The copy is private until sealed. A temporary null prototype lets normal
    // assignment create array entries without inherited setters or a descriptor
    // allocation per entry; publication restores the ordinary array prototype.
    if (array) Object.setPrototypeOf(copy, null);
    copies.set(value, null);
    for (const key of Reflect.ownKeys(value)) {
      if (typeof key === "symbol") throw new TypeError("Owned data cannot contain symbol keys.");
      const descriptor = Object.getOwnPropertyDescriptor(value, key)!;
      if (!("value" in descriptor)) throw new TypeError("Owned data cannot contain accessors.");
      if (array && key === "length") continue;
      const captured = visit(descriptor.value);
      (copy as Record<string, unknown>)[key] = captured;
    }
    if (array) {
      Object.defineProperty(copy, "length", {value: (value as unknown[]).length});
      Object.setPrototypeOf(copy, Array.prototype);
    }
    copies.set(value, copy);
    OwnedBrand.add(copy);
    Object.freeze(copy);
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
      // Seal entries as they arrive, without invoking inherited index setters.
      // Document planners already yield between append batches; finish must not
      // revisit a whole large array in one synchronous Object.freeze traversal.
      Object.defineProperty(draft, draft.length, {value: captured, enumerable: true, writable: false, configurable: false});
    },
    finish(): readonly Immutable<T>[] {
      if (!draft) throw new Error("Owned array builder is closed.");
      const result = draft;
      OwnedBrand.add(result);
      Object.defineProperty(result, "length", {writable: false});
      Object.preventExtensions(result);
      draft = null;
      return result;
    },
  };
}
