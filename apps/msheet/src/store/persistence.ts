import type {NativeWorkbookDocumentV1 as PersistedState} from "@msheet/msheet-format";
import {
  publishUiFeedback,
  setWorkbookSaveState,
  type WorkbookSaveState,
} from "../ui-feedback";
import {
  IndexedDbPersistenceBackend,
  LocalStoragePersistenceBackend,
  type BrowserPersistenceBackend,
} from "../browser-persistence/backend";
import {
  PersistedStateSerializationCancelledError,
  serializePersistedState,
  type PersistedStateSerializationOptions,
} from "../browser-persistence/serialization";

const STORAGE_KEY = "msheet-data";
const RECOVERY_AUTHORITY_KEY = "msheet-data-recovery-authoritative";
const RECOVERY_AUTHORITATIVE_VALUE = "1";
const RECOVERY_NON_AUTHORITATIVE_VALUE = "0";
const SAVE_DEBOUNCE_MS = 500;
const LEGACY_RECOVERY_MAX_CHARACTERS = 4_000_000;

interface PendingSave {
  createState: () => PersistedState;
  due: boolean;
  revision: number;
}

export interface PersistenceCoordinatorOptions {
  backend: BrowserPersistenceBackend;
  debounceMs?: number;
  legacyStorage?: Pick<Storage, "getItem"> & Partial<Pick<Storage, "setItem">>;
  onSaveFailure?: () => void;
  onSaveStateChange?: (state: WorkbookSaveState) => void;
  serialization?: PersistedStateSerializationOptions;
}

function normalizePersistedState(data: PersistedState & { activeSheetId?: string }): PersistedState | null {
  if (!data.sheets || !data.sheetOrder) return null;
  return {
    sheets: data.sheets,
    sheetOrder: data.sheetOrder,
    config: data.config,
    namedRanges: data.namedRanges ?? {},
    tables: data.tables ?? {},
    pivotSources: data.pivotSources ?? {},
    pivotTables: data.pivotTables ?? {},
    sheetObjects: data.sheetObjects ?? {},
    locale: data.locale,
    functionLanguage: data.functionLanguage,
    dateOrderPreference: data.dateOrderPreference,
    decimalSeparator: data.decimalSeparator,
    thousandsSeparator: data.thousandsSeparator,
    currencySymbol: data.currencySymbol,
    customColors: data.customColors,
  };
}

function parsePersistedState(raw: string | null): PersistedState | null {
  if (!raw) return null;
  try {
    return normalizePersistedState(
      JSON.parse(raw) as PersistedState & { activeSheetId?: string },
    );
  } catch {
    return null;
  }
}

export class PersistenceCoordinator {
  private readonly backend: BrowserPersistenceBackend;
  private readonly debounceMs: number;
  private readonly legacyStorage: (
    Pick<Storage, "getItem"> & Partial<Pick<Storage, "setItem">>
  ) | undefined;
  private readonly onSaveFailure: () => void;
  private readonly onSaveStateChange: (state: WorkbookSaveState) => void;
  private readonly serialization: PersistedStateSerializationOptions;
  private inFlight: Promise<void> | null = null;
  private pending: PendingSave | null = null;
  private revision = 0;
  private saveTimer: ReturnType<typeof setTimeout> | null = null;
  private readonly idleResolvers = new Set<() => void>();

  constructor(options: PersistenceCoordinatorOptions) {
    this.backend = options.backend;
    this.debounceMs = options.debounceMs ?? SAVE_DEBOUNCE_MS;
    this.legacyStorage = options.legacyStorage;
    this.onSaveFailure = options.onSaveFailure ?? (() => {});
    this.onSaveStateChange = options.onSaveStateChange ?? (() => {});
    this.serialization = options.serialization ?? {};
  }

  async load(): Promise<PersistedState | null> {
    let primaryRaw: string | null = null;
    try {
      primaryRaw = await this.backend.load();
    } catch {
      // The legacy snapshot below remains a recovery path when IndexedDB is
      // unavailable or its current record cannot be read.
    }
    const primaryState = parsePersistedState(primaryRaw);

    if (this.isRecoveryCopyAuthoritative()) {
      const recovery = this.loadRecoveryCopy();
      if (recovery) {
        try {
          await this.backend.save(recovery.raw);
          this.setRecoveryCopyAuthority(false);
        } catch {
          // Keep the recovery copy authoritative until IndexedDB accepts it.
        }
        return recovery.state;
      }
      this.setRecoveryCopyAuthority(false);
    }

    if (primaryState) return primaryState;

    const legacy = this.loadRecoveryCopy();
    if (!legacy) return null;

    // Keep the old localStorage value as a recovery copy. Complete the small
    // one-time migration before startup continues so an immediate reload
    // cannot race the IndexedDB transaction.
    try {
      await this.backend.save(legacy.raw);
    } catch {
      // The valid legacy snapshot can still start the workbook even when the
      // preferred backend is temporarily unavailable.
    }
    return legacy.state;
  }

  schedule(createState: () => PersistedState): void {
    this.revision += 1;
    this.pending = {
      createState,
      due: false,
      revision: this.revision,
    };
    if (this.saveTimer) globalThis.clearTimeout(this.saveTimer);
    this.onSaveStateChange("saving");
    this.saveTimer = globalThis.setTimeout(() => {
      this.saveTimer = null;
      if (this.pending) this.pending.due = true;
      this.pump();
    }, this.debounceMs);
  }

  replace(state: PersistedState): void {
    this.revision += 1;
    if (this.saveTimer) {
      globalThis.clearTimeout(this.saveTimer);
      this.saveTimer = null;
    }
    this.pending = {
      createState: () => state,
      due: true,
      revision: this.revision,
    };
    this.onSaveStateChange("saving");
    this.pump();
  }

  waitForIdle(): Promise<void> {
    if (!this.inFlight && !this.pending && !this.saveTimer) {
      return Promise.resolve();
    }
    return new Promise((resolve) => this.idleResolvers.add(resolve));
  }

  dispose(): void {
    this.revision += 1;
    if (this.saveTimer) globalThis.clearTimeout(this.saveTimer);
    this.saveTimer = null;
    this.pending = null;
    this.resolveIdleWaitersIfIdle();
  }

  private pump(): void {
    if (this.inFlight || !this.pending?.due) return;
    const job = this.pending;
    this.pending = null;
    this.inFlight = this.save(job)
      .then((saved) => {
        if (saved && job.revision === this.revision && !this.pending) {
          this.onSaveStateChange("saved");
        }
      })
      .catch((error: unknown) => {
        const cancelled = error instanceof PersistedStateSerializationCancelledError;
        if (!cancelled && job.revision === this.revision) {
          this.onSaveStateChange("error");
          this.onSaveFailure();
        }
      })
      .finally(() => {
        this.inFlight = null;
        this.pump();
        this.resolveIdleWaitersIfIdle();
      });
  }

  private async save(job: PendingSave): Promise<boolean> {
    const state = job.createState();
    if (job.revision !== this.revision) return false;
    const serialized = await serializePersistedState(state, {
      ...this.serialization,
      shouldContinue: () => (
        job.revision === this.revision
        && (this.serialization.shouldContinue?.() ?? true)
      ),
    });
    if (job.revision !== this.revision) return false;
    try {
      await this.backend.save(serialized);
    } catch (error) {
      if (!this.saveRecoveryCopy(serialized, true)) throw error;
      return job.revision === this.revision;
    }
    this.saveRecoveryCopy(serialized, false);
    return job.revision === this.revision;
  }

  private isRecoveryCopyAuthoritative(): boolean {
    try {
      return this.legacyStorage?.getItem(RECOVERY_AUTHORITY_KEY)
        === RECOVERY_AUTHORITATIVE_VALUE;
    } catch {
      return false;
    }
  }

  private loadRecoveryCopy(): { raw: string; state: PersistedState } | null {
    let raw: string | null = null;
    try {
      raw = this.legacyStorage?.getItem(STORAGE_KEY) ?? null;
    } catch {
      return null;
    }
    const state = parsePersistedState(raw);
    return state && raw ? { raw, state } : null;
  }

  private setRecoveryCopyAuthority(authoritative: boolean): boolean {
    if (!this.legacyStorage?.setItem) return false;
    try {
      this.legacyStorage.setItem(
        RECOVERY_AUTHORITY_KEY,
        authoritative
          ? RECOVERY_AUTHORITATIVE_VALUE
          : RECOVERY_NON_AUTHORITATIVE_VALUE,
      );
      return true;
    } catch {
      return false;
    }
  }

  private saveRecoveryCopy(serialized: string, authoritative: boolean): boolean {
    if (
      serialized.length > LEGACY_RECOVERY_MAX_CHARACTERS
      || !this.legacyStorage?.setItem
    ) {
      if (!authoritative) this.setRecoveryCopyAuthority(false);
      return false;
    }
    try {
      this.legacyStorage.setItem(STORAGE_KEY, serialized);
    } catch {
      if (!authoritative) this.setRecoveryCopyAuthority(false);
      // IndexedDB remains authoritative after a successful primary write. If
      // it failed, the caller will surface the error because no fallback saved.
      return false;
    }
    return this.setRecoveryCopyAuthority(authoritative);
  }

  private resolveIdleWaitersIfIdle(): void {
    if (this.inFlight || this.pending || this.saveTimer) return;
    for (const resolve of this.idleResolvers) resolve();
    this.idleResolvers.clear();
  }
}

function reportSaveFailure(): void {
  publishUiFeedback({ code: "saveFailed" });
}

function getStorage(): Storage | null {
  try {
    return typeof localStorage === "undefined" ? null : localStorage;
  } catch {
    return null;
  }
}

function createDefaultCoordinator(): PersistenceCoordinator {
  const storage = getStorage();
  if (typeof indexedDB !== "undefined") {
    return new PersistenceCoordinator({
      backend: new IndexedDbPersistenceBackend(indexedDB),
      legacyStorage: storage ?? undefined,
      onSaveFailure: reportSaveFailure,
      onSaveStateChange: setWorkbookSaveState,
    });
  }

  const unavailableStorage: BrowserPersistenceBackend = {
    load: async () => null,
    save: async () => {
      throw new Error("Browser persistence is unavailable.");
    },
  };
  return new PersistenceCoordinator({
    backend: storage
      ? new LocalStoragePersistenceBackend(storage, STORAGE_KEY)
      : unavailableStorage,
    onSaveFailure: reportSaveFailure,
    onSaveStateChange: setWorkbookSaveState,
  });
}

let defaultCoordinator: PersistenceCoordinator | null = null;

function getDefaultCoordinator(): PersistenceCoordinator {
  defaultCoordinator ??= createDefaultCoordinator();
  return defaultCoordinator;
}

/** Reads the legacy synchronous recovery snapshot. */
export function loadState(): PersistedState | null {
  try {
    return parsePersistedState(getStorage()?.getItem(STORAGE_KEY) ?? null);
  } catch {
    return null;
  }
}

export function loadBrowserState(): Promise<PersistedState | null> {
  return getDefaultCoordinator().load();
}

export function replaceRecoveryState(state: PersistedState): void {
  getDefaultCoordinator().replace(state);
}

export function debouncedSave(state: PersistedState): void {
  scheduleDebouncedSave(() => state);
}

export function scheduleDebouncedSave(createState: () => PersistedState): void {
  getDefaultCoordinator().schedule(createState);
}

export function waitForPersistenceIdle(): Promise<void> {
  return getDefaultCoordinator().waitForIdle();
}

export function resetPersistenceCoordinatorForTests(): void {
  defaultCoordinator?.dispose();
  defaultCoordinator = null;
}
