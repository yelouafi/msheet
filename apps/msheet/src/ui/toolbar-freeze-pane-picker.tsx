import { useId, useRef, useState } from "react";
import { CheckIcon, ChevronDownIcon, FreezePaneIcon } from "./icons";
import {
  ToolButton,
  useDismissibleMenu,
} from "./toolbar-primitives";
import { useUiStrings, type UiMessageKey } from "./ui-i18n";
import type { ToolbarFreezePaneStoreBridge } from "./use-toolbar-actions-store-bridge";

interface FreezePanePickerProps {
  freeze: ToolbarFreezePaneStoreBridge;
}

const FREEZE_OPTION_LABEL_KEYS: Record<ToolbarFreezePaneStoreBridge["options"][number]["id"], UiMessageKey> = {
  "freeze-first-column": "toolbar.freezeFirstColumn",
  "freeze-panes": "toolbar.freezePanes",
  "freeze-top-row": "toolbar.freezeTopRow",
  unfreeze: "toolbar.unfreezePanes",
};

export function FreezePanePicker({
  freeze,
}: FreezePanePickerProps) {
  const { t } = useUiStrings();
  const [open, setOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);
  const menuId = useId();

  useDismissibleMenu(open, rootRef, setOpen);

  const selectOption = (option: ToolbarFreezePaneStoreBridge["options"][number]) => {
    if (!option.enabled) return;
    freeze.dispatchCommand(option.command);
    setOpen(false);
  };

  return (
    <div ref={rootRef} className="relative inline-flex">
      <ToolButton
        active={freeze.hasFrozenPanes}
        disabled={!freeze.enabled}
        title={t("toolbar.freezePanesOptions")}
        onClick={() => setOpen((value) => !value)}
        className="gap-1"
      >
        <FreezePaneIcon />
        <ChevronDownIcon />
      </ToolButton>
      {open ? (
        <div
          id={menuId}
          role="menu"
          aria-label={t("toolbar.freezePanesOptions")}
          className="absolute right-0 top-[30px] z-50 min-w-[188px] overflow-hidden rounded-md border border-gray-300 bg-white py-1 text-[12px] text-gray-800 shadow-[0_10px_24px_rgba(15,23,42,0.18)]"
          data-testid="toolbar-freeze-pane-menu"
        >
          {freeze.options.map((option) => {
            const label = t(FREEZE_OPTION_LABEL_KEYS[option.id]);
            return (
              <button
                key={option.id}
                type="button"
                role="menuitemradio"
                aria-checked={option.active}
                disabled={!option.enabled}
                data-testid={`toolbar-${option.id}`}
                className={`flex h-8 w-full items-center gap-2 px-2.5 text-left ${
                  option.enabled
                    ? "hover:bg-blue-50 focus:bg-blue-50 focus:outline-none"
                    : "cursor-not-allowed text-gray-400"
                }`}
                onClick={() => selectOption(option)}
              >
                <span className="flex h-4 w-4 items-center justify-center text-blue-700">
                  {option.active ? <CheckIcon /> : null}
                </span>
                <span className="whitespace-nowrap">{label}</span>
              </button>
            );
          })}
        </div>
      ) : null}
    </div>
  );
}
