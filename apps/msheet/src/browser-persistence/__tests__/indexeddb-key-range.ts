// Vitest setup file. Tests run IndexedDB on fake-indexeddb factories, which have no browser globals; the library
// repository builds key ranges with the global `IDBKeyRange`, as in a browser, so give it fake-indexeddb's.
import {IDBKeyRange} from "fake-indexeddb";
globalThis.IDBKeyRange ??= IDBKeyRange;
