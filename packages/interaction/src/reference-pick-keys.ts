import type {WorkbookSessionSnapshot} from "@msheet/session/runtime";
import type {KeyInput} from "./input-types";
import {findShortcut, WORKBOOK_REFERENCE_PICK_SHORTCUTS} from "./keyboard-shortcuts";

/** What a key press means while a field picks a reference from the grid; the field's handler carries it out. */
export type WorkbookReferencePickIntent = {readonly kind: "commitReferencePick" | "cancelReferencePick"; readonly targetId: string};

/**
 * The pick intent a key press selects, from the session's picking state. While a pick is active Enter commits it and
 * Escape cancels it wherever focus is: these rank above closing the top surface and above the grid's own Enter and
 * Escape, which `handleGridKey` leaves to the pick.
 */
export function resolveReferencePickKey(snapshot: WorkbookSessionSnapshot, input: KeyInput): WorkbookReferencePickIntent | null {
  const pick = snapshot.referencePick;
  if (!pick) return null;
  const command = findShortcut(WORKBOOK_REFERENCE_PICK_SHORTCUTS, input)?.commandId;
  return command === "reference-pick-commit" ? {kind: "commitReferencePick", targetId: pick.targetId}
    : command === "reference-pick-cancel" ? {kind: "cancelReferencePick", targetId: pick.targetId} : null;
}
