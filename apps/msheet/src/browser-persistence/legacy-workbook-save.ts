import type {BrowserPersistenceBackend} from "./backend";

/** Read the last authoritative legacy save without modifying its recovery data. */
export async function loadLegacyWorkbookSave(backend: Pick<BrowserPersistenceBackend, "load">,
  recovery?: Pick<Storage, "getItem">, maxBytes = 64 * 1024 * 1024): Promise<string | null> {
  const authoritativeRecovery = recovery?.getItem("msheet-data-recovery-authoritative") === "1";
  let raw: string | null;
  if (authoritativeRecovery) {
    raw = recovery!.getItem("msheet-data");
    if (raw === null) throw new Error("The authoritative workbook recovery copy is missing.");
  } else {
    raw = await backend.load();
    if (raw === null) raw = recovery?.getItem("msheet-data") ?? null;
  }
  if (raw === null) return null;
  if (new TextEncoder().encode(raw).byteLength > maxBytes) throw new Error("The legacy workbook exceeds the migration byte limit.");
  const document: unknown = JSON.parse(raw);
  if (!document || typeof document !== "object" || Array.isArray(document)) throw new Error("Invalid legacy workbook save.");
  // Older browser saves included session navigation alongside the document.
  // The native adapter validates all remaining durable fields.
  delete (document as Record<string, unknown>).activeSheetId;
  return JSON.stringify({format: "msheet", version: 0, workbook: document});
}
