/** Durable browser storage used by the app-owned autosave coordinator. */
export interface BrowserPersistenceBackend {
  load(): Promise<string | null>;
  save(serializedState: string, workbookName?: string): Promise<void>;
}

const DATABASE_NAME = "msheet-persistence";
const DATABASE_VERSION = 1;
const OBJECT_STORE_NAME = "workbooks";
const AUTOSAVE_KEY = "autosave";

export class IndexedDbPersistenceBackend implements BrowserPersistenceBackend {
  private databasePromise: Promise<IDBDatabase> | null = null;

  constructor(private readonly factory: IDBFactory, private readonly key = AUTOSAVE_KEY) {}

  async load(): Promise<string | null> {
    const database = await this.getDatabase();
    return await new Promise<string | null>((resolve, reject) => {
      const transaction = database.transaction(OBJECT_STORE_NAME, "readonly");
      const request = transaction.objectStore(OBJECT_STORE_NAME).get(this.key);
      request.onerror = () => reject(request.error ?? new Error("IndexedDB read failed."));
      request.onsuccess = () => {
        if (request.result === undefined) resolve(null);
        else if (typeof request.result === "string") resolve(request.result);
        else reject(new Error("The saved workbook record is not serialized text."));
      };
    });
  }

  async save(serializedState: string): Promise<void> {
    const database = await this.getDatabase();
    await new Promise<void>((resolve, reject) => {
      const transaction = database.transaction(OBJECT_STORE_NAME, "readwrite");
      transaction.onabort = () => reject(
        transaction.error ?? new Error("IndexedDB write was aborted."),
      );
      transaction.onerror = () => reject(
        transaction.error ?? new Error("IndexedDB write failed."),
      );
      transaction.oncomplete = () => resolve();
      transaction.objectStore(OBJECT_STORE_NAME).put(serializedState, this.key);
    });
  }

  private getDatabase(): Promise<IDBDatabase> {
    if (this.databasePromise) return this.databasePromise;
    const opening = new Promise<IDBDatabase>((resolve, reject) => {
      const request = this.factory.open(DATABASE_NAME, DATABASE_VERSION);
      request.onerror = () => reject(
        request.error ?? new Error("Unable to open the workbook database."),
      );
      request.onupgradeneeded = () => {
        if (!request.result.objectStoreNames.contains(OBJECT_STORE_NAME)) {
          request.result.createObjectStore(OBJECT_STORE_NAME);
        }
      };
      request.onsuccess = () => {
        const database = request.result;
        const forget = () => {
          // A late event from a closed connection must not evict its replacement.
          if (this.databasePromise === opening) this.databasePromise = null;
        };
        database.onversionchange = () => {forget(); database.close();};
        database.onclose = forget;
        resolve(database);
      };
    });
    this.databasePromise = opening;
    // Keep this attempt shared, but allow a later operation to retry an open
    // failure. Do not retry transactions automatically or report them as saved.
    void opening.catch(() => {if (this.databasePromise === opening) this.databasePromise = null;});
    return opening;
  }
}

export class LocalStoragePersistenceBackend implements BrowserPersistenceBackend {
  constructor(
    private readonly storage: Storage,
    private readonly key: string,
  ) {}

  load(): Promise<string | null> {
    return Promise.resolve(this.storage.getItem(this.key));
  }

  save(serializedState: string): Promise<void> {
    this.storage.setItem(this.key, serializedState);
    return Promise.resolve();
  }
}
