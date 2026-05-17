import { useMemo } from "react";
import {
  copy,
  copySelectionAsTSV,
  cut,
  getClipboardState,
  paste,
  pasteText,
} from "../store/clipboard-model";
import {
  executeCopyCommand,
  executeCutCommand,
  executePasteCommand,
} from "./clipboard-commands";

export function useToolbarClipboardCommandBridge(): {
  copy: () => void;
  cut: () => void;
  paste: () => void;
} {
  return useMemo(
    () => ({
      copy: () => executeCopyCommand({ copy, copySelectionAsTSV, cut }),
      cut: () => executeCutCommand({ copy, copySelectionAsTSV, cut }),
      paste: () => executePasteCommand({
        ...getClipboardState(),
        paste,
        pasteText,
      }),
    }),
    [],
  );
}
