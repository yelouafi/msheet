interface DecimalStepIconProps {
  direction: "down" | "up";
}

export function DecimalStepIcon({ direction }: DecimalStepIconProps) {
  return (
    <span className="flex items-center gap-[1px] text-[14px] leading-none">
      <span className="font-medium tracking-tight">.0</span>
      <span aria-hidden="true" className="text-[11px]">
        {direction === "up" ? "\u2192" : "\u2190"}
      </span>
    </span>
  );
}
