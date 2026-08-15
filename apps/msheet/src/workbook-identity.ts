export interface WorkbookIdentity {
  fileName: string | null;
  name: string | null;
}

const WORKBOOK_NAME_STORAGE_KEY = "msheet-workbook-name";
const WORKBOOK_FILE_NAME_STORAGE_KEY = "msheet-workbook-file-name";

let identity: WorkbookIdentity = {
  fileName: null,
  name: null,
};
const listeners = new Set<() => void>();

function readStoredValue(key: string): string | null {
  if (typeof window === "undefined") return null;
  try {
    return window.localStorage.getItem(key)?.trim() || null;
  } catch {
    return null;
  }
}

function writeStoredValue(key: string, value: string | null): void {
  if (typeof window === "undefined") return;
  try {
    if (value) window.localStorage.setItem(key, value);
    else window.localStorage.removeItem(key);
  } catch {
    // Workbook identity remains available for the current session.
  }
}

function publish(next: WorkbookIdentity): void {
  if (next.name === identity.name && next.fileName === identity.fileName) return;
  identity = next;
  listeners.forEach((listener) => listener());
}

function getNameFromFileName(fileName: string): string {
  return (fileName.split(/[\\/]/).pop() ?? fileName)
    .replace(/\.(msheet|xlsx)$/i, "")
    .trim();
}

export function getWorkbookIdentity(): WorkbookIdentity {
  return identity;
}

export function subscribeWorkbookIdentity(listener: () => void): () => void {
  listeners.add(listener);
  return () => listeners.delete(listener);
}

export function reloadWorkbookIdentity(): void {
  publish({
    fileName: readStoredValue(WORKBOOK_FILE_NAME_STORAGE_KEY),
    name: readStoredValue(WORKBOOK_NAME_STORAGE_KEY),
  });
}

export function setWorkbookDisplayName(name: string | null): void {
  const normalized = name?.trim() || null;
  writeStoredValue(WORKBOOK_NAME_STORAGE_KEY, normalized);
  publish({ ...identity, name: normalized });
}

export function setOpenedWorkbookIdentity(fileName: string): void {
  const normalizedFileName = fileName.trim() || null;
  const name = normalizedFileName ? getNameFromFileName(normalizedFileName) || null : null;
  writeStoredValue(WORKBOOK_FILE_NAME_STORAGE_KEY, normalizedFileName);
  writeStoredValue(WORKBOOK_NAME_STORAGE_KEY, name);
  publish({ fileName: normalizedFileName, name });
}

export function resetWorkbookIdentity(): void {
  writeStoredValue(WORKBOOK_FILE_NAME_STORAGE_KEY, null);
  writeStoredValue(WORKBOOK_NAME_STORAGE_KEY, null);
  publish({ fileName: null, name: null });
}

reloadWorkbookIdentity();
