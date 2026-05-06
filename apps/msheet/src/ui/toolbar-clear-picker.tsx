import {
  useId,
  useRef,
  useState,
  type ReactNode,
} from "react";
import {
  ChevronDownIcon,
  ClearAllIcon,
  ClearContentIcon,
  ClearFormattingIcon,
} from "./icons";
import { useUiStrings, type UiMessageKey } from "./ui-i18n";
import { useDismissibleMenu } from "./toolbar-primitives";

const CLEAR_OPTIONS: Array<{
  key: "content" | "formatting" | "all";
  labelKey: UiMessageKey;
  icon: ReactNode;
}> = [
  { key: "content", labelKey: "toolbar.clearContent", icon: <ClearContentIcon /> },
  { key: "formatting", labelKey: "toolbar.clearFormatting", icon: <ClearFormattingIcon /> },
  { key: "all", labelKey: "toolbar.clearAll", icon: <ClearAllIcon /> },
];

interface ClearPickerProps {
  onClearContent: () => void;
  onClearFormatting: () => void;
  onClearAll: () => void;
}

export function ClearPicker({
  onClearContent,
  onClearFormatting,
  onClearAll,
}: ClearPickerProps) {
  const { t } = useUiStrings();
  const [open, setOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);
  const menuId = useId();
  useDismissibleMenu(open, rootRef, setOpen);

  const runAction = (key: (typeof CLEAR_OPTIONS)[number]["key"]) => {
    switch (key) {
      case "content":
        onClearContent();
        break;
      case "formatting":
        onClearFormatting();
        break;
      case "all":
        onClearAll();
        break;
    }
    setOpen(false);
  };

  return (
    <div ref={rootRef} className="relative flex rounded-md border border-gray-300 bg-white">
      <button
        type="button"
        data-testid="toolbar-clear-formatting"
        className="flex h-[26px] min-w-[32px] items-center justify-center px-2 py-1 text-gray-700 hover:bg-gray-100 active:bg-gray-200"
        onClick={onClearFormatting}
        title={t("toolbar.clearFormatting")}
        aria-label={t("toolbar.clearFormatting")}
      >
        <ClearFormattingIcon />
      </button>
      <button
        type="button"
        data-testid="toolbar-clear-options"
        className="flex h-[26px] items-center justify-center border-l border-gray-300 px-2 py-1 text-[13px] text-gray-700 hover:bg-gray-100 active:bg-gray-200"
        onClick={() => setOpen((value) => !value)}
        title={t("toolbar.clearOptions")}
        aria-label={t("toolbar.clearOptions")}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={menuId}
      >
        <ChevronDownIcon />
      </button>
      {open ? (
        <div
          id={menuId}
          role="menu"
          aria-label={t("toolbar.clearOptions")}
          className="absolute left-0 top-full z-40 mt-1 w-[168px] rounded-md border border-gray-300 bg-white p-1 shadow-lg"
        >
          {CLEAR_OPTIONS.map((option) => (
            <button
              key={option.key}
              type="button"
              data-testid={`toolbar-clear-${option.key}`}
              role="menuitem"
              aria-label={t(option.labelKey)}
              className="flex w-full items-center gap-2 rounded px-2 py-1.5 text-left text-[12px] text-gray-700 hover:bg-gray-100"
              onClick={() => runAction(option.key)}
            >
              <span className="flex h-5 w-5 shrink-0 items-center justify-center text-gray-500">
                {option.icon}
              </span>
              <span className="min-w-0 flex-1">{t(option.labelKey)}</span>
            </button>
          ))}
        </div>
      ) : null}
    </div>
  );
}
