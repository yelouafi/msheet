import {LIBRARY_STORAGE_KEY, LocalStorageWorkbookLibrary, type StoredWorkbook} from "../browser-persistence/workbook-library";

export function activeStoredWorkbook(): StoredWorkbook {
  const library = JSON.parse(localStorage.getItem(LIBRARY_STORAGE_KEY)!);
  return library.workbooks.find((record: StoredWorkbook) => record.entry.id === library.activeId);
}
export async function seedLibrary(document: string) {
  const repository = new LocalStorageWorkbookLibrary(localStorage), record = await repository.create(document);
  await repository.setActive(record.entry.id);
}
