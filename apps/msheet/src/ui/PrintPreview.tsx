import {useUiStrings} from "./ui-i18n";
import { PrintPreviewView } from "./PrintPreviewView";
import { usePrintPreviewModel } from "./use-print-preview-model";

export function PrintPreview({ onClose }: { onClose: () => void }) {
  const {displayLanguage} = useUiStrings();
  return <PrintPreviewView displayLanguage={displayLanguage} {...usePrintPreviewModel()} onClose={onClose}
    returnFocusToGrid={() => document.querySelector<HTMLElement>('[data-testid="grid-root"]')?.focus()} />;
}
