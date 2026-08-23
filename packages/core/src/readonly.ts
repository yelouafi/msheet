/** Recursive input-only view used across headless package boundaries. */
export type DeepReadonly<Value> =
  Value extends (...args: any[]) => any ? Value
    : Value extends readonly (infer Entry)[]
      ? readonly DeepReadonly<Entry>[]
      : Value extends object
        ? { readonly [Key in keyof Value]: DeepReadonly<Value[Key]> }
        : Value;
