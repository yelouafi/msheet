import {
  useCallback,
  useRef,
  useState,
} from "react";
import { CheckIcon, ChevronDownIcon } from "./icons";
import { MenuItem } from "./kit/Menu";
import { PopoverMenu } from "./kit/PopoverMenu";

export function ConditionalDropdown<T extends string>({
  value,
  options,
  ariaLabel,
  onChange,
  buttonTestId,
  menuTestId,
}: {
  value: T;
  options: Array<{ value: T; label: string }>;
  ariaLabel: string;
  onChange: (value: T) => void;
  buttonTestId?: string;
  menuTestId?: string;
}) {
  const [open, setOpen] = useState(false);
  const buttonRef = useRef<HTMLButtonElement | null>(null);
  const close = useCallback(() => setOpen(false), []);
  const currentOption = options.find((option) => option.value === value) ?? options[0];

  return (
    <div className="relative">
      <button
        type="button"
        ref={buttonRef}
        data-testid={buttonTestId}
        className="flex h-[32px] w-full min-w-0 items-center justify-between rounded-md border border-border-strong bg-surface px-2 text-left text-body text-fg hover:bg-surface-muted focus:outline-none focus:ring-2 focus:ring-focus"
        aria-label={ariaLabel}
        aria-haspopup="menu"
        aria-expanded={open}
        onClick={() => setOpen((current) => !current)}
      >
        <span className="min-w-0 truncate">{currentOption?.label ?? ""}</span>
        <ChevronDownIcon className={`shrink-0 text-fg-muted ${open ? "rotate-180" : ""}`} />
      </button>
      <PopoverMenu open={open} anchorRef={buttonRef} onClose={close} label={ariaLabel} testId={menuTestId} matchAnchorWidth maxHeight={280}>
        {options.map((option) => (
          <MenuItem key={option.value} role="menuitemradio" checked={option.value === value}
            icon={option.value === value ? <CheckIcon /> : null} onClick={() => onChange(option.value)}>
            <span className="min-w-0 truncate">{option.label}</span>
          </MenuItem>
        ))}
      </PopoverMenu>
    </div>
  );
}
