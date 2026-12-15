/** Durable browser storage used by the app-owned autosave coordinator. */
export interface BrowserPersistenceBackend {
  load(): Promise<Uint8Array | null>;
  save(bytes: Uint8Array, workbookName?: string): Promise<void>;
}
