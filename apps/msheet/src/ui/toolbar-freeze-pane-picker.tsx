import { useId, useRef, useState } from "react";
import { CheckIcon, ChevronDownIcon, FreezePaneIcon } from "./icons";
import {
  ToolButton,
  useDismissibleMenu,
} from "./toolbar-primitives";
import { useUiStrings } from "./ui-i18n";
import type { ToolbarFreezePaneStoreBridge } from "./use-toolbar-freeze-pane-store-bridge";

interface FreezePanePickerProps {
  disabled: boolean;
  freeze: ToolbarFreezePaneStoreBridge;
}

type FreezePaneOptionKey =
  | "freeze-panes"
  | "freeze-top-row"
  | "freeze-first-column"
  | "unfreeze";

export function FreezePanePicker({
  disabled,
  freeze,
}: FreezePanePickerProps) {
  const { t } = useUiStrings();
  const [open, setOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);
  const menuId = useId();
  const hasFrozenPanes = freeze.frozenRows > 0 || freeze.frozenColumns > 0;

  useDismissibleMenu(open, rootRef, setOpen);

  const selectOption = (key: FreezePaneOptionKey) => {
    if (key === "freeze-panes") {
      freeze.freezePanesAtActiveCell();
    } else if (key === "freeze-top-row") {
      freeze.freezeTopRow();
    } else if (key === "freeze-first-column") {
      freeze.freezeFirstColumn();
    } else {
      freeze.unfreezePanes();
    }
    setOpen(false);
  };

  const options: Array<{
    key: FreezePaneOptionKey;
    label: string;
    active: boolean;
    disabled?: boolean;
  }> = [
    {
      key: "freeze-panes",
      label: t("toolbar.freezePanes"),
      active: freeze.frozenRows > 0 && freeze.frozenColumns > 0,
    },
    {
      key: "freeze-top-row",
      label: t("toolbar.freezeTopRow"),
      active: freeze.frozenRows === 1 && freeze.frozenColumns === 0,
    },
    {
      key: "freeze-first-column",
      label: t("toolbar.freezeFirstColumn"),
      active: freeze.frozenRows === 0 && freeze.frozenColumns === 1,
    },
    {
      key: "unfreeze",
      label: t("toolbar.unfreezePanes"),
      active: false,
      disabled: !hasFrozenPanes,
    },
  ];

  return (
    <div ref={rootRef} className="relative inline-flex">
      <ToolButton
        active={hasFrozenPanes}
        disabled={disabled}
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
          {options.map((option) => (
            <button
              key={option.key}
              type="button"
              role="menuitemradio"
              aria-checked={option.active}
              disabled={option.disabled}
              data-testid={`toolbar-${option.key}`}
              className={`flex h-8 w-full items-center gap-2 px-2.5 text-left ${
                option.disabled
                  ? "cursor-not-allowed text-gray-400"
                  : "hover:bg-blue-50 focus:bg-blue-50 focus:outline-none"
              }`}
              onClick={() => selectOption(option.key)}
            >
              <span className="flex h-4 w-4 items-center justify-center text-blue-700">
                {option.active ? <CheckIcon /> : null}
              </span>
              <span className="whitespace-nowrap">{option.label}</span>
            </button>
          ))}
        </div>
      ) : null}
    </div>
  );
}
