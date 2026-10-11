import {IndexedDbWorkbookLibrary} from "../browser-persistence/workbook-library";

export async function librarySnapshot() {
  const repository = new IndexedDbWorkbookLibrary(indexedDB);
  const workbooks = await Promise.all((await repository.list()).map(entry => repository.get(entry.id)));
  return {activeId: await repository.active(), workbooks};
}
export async function activeStoredWorkbook() {
  const repository = new IndexedDbWorkbookLibrary(indexedDB);
  return repository.get((await repository.active())!);
}
export async function seedLibrary(document: Uint8Array) {
  const repository = new IndexedDbWorkbookLibrary(indexedDB), record = await repository.create(document);
  await repository.setActive(record.entry.id);
  return record;
}
