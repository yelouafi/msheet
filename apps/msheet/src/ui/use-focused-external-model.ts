import {
  useCallback,
  useRef,
  useSyncExternalStore,
} from "react";

type FocusedExternalStoreSubscribe = (listener: () => void) => () => void;

interface CachedSnapshot<TSnapshot> {
  key: string | undefined;
  value: TSnapshot;
}

export function getJsonSnapshotKey(snapshot: unknown): string | undefined {
  return JSON.stringify(snapshot);
}

export function useFocusedExternalModel<TSnapshot>(
  subscribe: FocusedExternalStoreSubscribe,
  getSnapshot: () => TSnapshot,
  getSnapshotKey: (snapshot: TSnapshot) => string | undefined = getJsonSnapshotKey,
): TSnapshot {
  const cachedSnapshotRef = useRef<CachedSnapshot<TSnapshot> | null>(null);
  const getCachedSnapshot = useCallback(() => {
    const nextSnapshot = getSnapshot();
    const nextKey = getSnapshotKey(nextSnapshot);
    const cachedSnapshot = cachedSnapshotRef.current;
    if (cachedSnapshot && cachedSnapshot.key === nextKey) {
      return cachedSnapshot.value;
    }

    cachedSnapshotRef.current = {
      key: nextKey,
      value: nextSnapshot,
    };
    return nextSnapshot;
  }, [
    getSnapshot,
    getSnapshotKey,
  ]);

  return useSyncExternalStore(
    subscribe,
    getCachedSnapshot,
    getCachedSnapshot,
  );
}
