import {
  useId,
  useRef,
  useState,
} from "react";
import { ChevronDownIcon } from "./icons";
import {
  type BorderLineStyle,
  type BorderPreset,
} from "./spreadsheet-ui-session";
import { BorderButtonIcon } from "./toolbar-border-icons";
import { BorderPickerMenu } from "./toolbar-border-picker-menu";
import { useDismissibleMenu } from "./toolbar-primitives";
import { useUiStrings } from "./ui-i18n";

export function BorderPicker({
  active,
  color,
  width,
  lineStyle,
  onColorChange,
  onWidthChange,
  onLineStyleChange,
  onApply,
}: {
  active: boolean;
  color: string;
  width: number;
  lineStyle: BorderLineStyle;
  onColorChange: (color: string) => void;
  onWidthChange: (width: number) => void;
  onLineStyleChange: (lineStyle: BorderLineStyle) => void;
  onApply: (preset: BorderPreset) => void;
}) {
  const { t } = useUiStrings();
  const [open, setOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);
  const menuId = useId();

  useDismissibleMenu(open, rootRef, setOpen);

  return (
    <div ref={rootRef} className="relative">
      <button
        className={`px-2 py-1 text-[13px] rounded min-w-[28px] h-[26px] flex items-center justify-center gap-1 hover:bg-gray-200 active:bg-gray-300 ${
          active ? "bg-gray-200" : ""
        }`}
        onClick={() => setOpen((value) => !value)}
        title={t("toolbar.borders.label")}
        aria-label={t("toolbar.borders.label")}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={menuId}
      >
        <BorderButtonIcon color={color} width={width} />
        <ChevronDownIcon />
      </button>
      {open ? (
        <BorderPickerMenu
          id={menuId}
          color={color}
          width={width}
          lineStyle={lineStyle}
          onColorChange={onColorChange}
          onWidthChange={onWidthChange}
          onLineStyleChange={onLineStyleChange}
          onApply={onApply}
          onClose={() => setOpen(false)}
        />
      ) : null}
    </div>
  );
}
