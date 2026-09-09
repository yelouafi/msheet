/** Preserve identity while consumers retain a view, without making a scan retain
 * every materialized view for the lifetime of its snapshot. Keys are released
 * after collection too; an old finalizer must not delete a replacement entry. */
export function createWeakValueCache<K, V extends object>() {
  const entries = new Map<K, WeakRef<V>>();
  const collected = new FinalizationRegistry<{key: K; reference: WeakRef<V>}>(({key, reference}) => {
    if (entries.get(key) === reference) entries.delete(key);
  });
  return {
    get(key: K): V | undefined {return entries.get(key)?.deref();},
    set(key: K, value: V): void {
      const previous = entries.get(key);
      if (previous) collected.unregister(previous);
      const reference = new WeakRef(value);
      entries.set(key, reference);
      collected.register(value, {key, reference}, reference);
    },
  };
}
