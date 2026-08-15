import {
  DEFAULT_BORDER_COLOR,
  DEFAULT_BORDER_WIDTH,
  type BorderLineStyle,
  type BorderPreset,
} from "./spreadsheet-ui-session";

export function BorderButtonIcon({
  color = DEFAULT_BORDER_COLOR,
  width = DEFAULT_BORDER_WIDTH,
}: {
  color?: string;
  width?: number;
}) {
  return <BorderPresetIcon preset="all" color={color} width={width} size={14} />;
}

export function BorderColorControlIcon({ color }: { color: string }) {
  return (
    <span className="relative flex h-5 w-5 items-center justify-center">
      <svg width="14" height="14" viewBox="0 0 14 14" aria-hidden="true">
        <path
          d="M9.9 2.3 11.7 4.1 5 10.8 3.1 11 3.3 9.1 9.9 2.3Z"
          fill="none"
          stroke="currentColor"
          strokeWidth="1.1"
          strokeLinejoin="round"
        />
        <path d="M8.9 3.3 10.7 5.1" fill="none" stroke="currentColor" strokeWidth="1.1" strokeLinecap="round" />
      </svg>
      <span
        className="absolute bottom-0 h-[2.5px] w-4 rounded-full"
        style={{ backgroundColor: color }}
      />
    </span>
  );
}

export function BorderStrokePreview({
  color,
  width,
  lineStyle,
  className = "",
}: {
  color: string;
  width: number;
  lineStyle: BorderLineStyle;
  className?: string;
}) {
  const stroke = `${width}px ${lineStyle} ${color}`;

  return (
    <span className={`relative block h-4 ${className}`.trim()}>
      <span
        className="absolute left-0 right-0 top-1/2 -translate-y-1/2"
        style={{ borderTop: stroke }}
      />
    </span>
  );
}

export function BorderThicknessIcon({
  width,
  lineStyle,
  color,
}: {
  width: number;
  lineStyle: BorderLineStyle;
  color: string;
}) {
  return (
    <span className="flex h-4 w-4 items-center">
      <BorderStrokePreview color={color} width={width} lineStyle={lineStyle} className="w-4" />
    </span>
  );
}

export function BorderPresetIcon({
  preset,
  color = DEFAULT_BORDER_COLOR,
  width = DEFAULT_BORDER_WIDTH,
  size = 18,
}: {
  preset: BorderPreset;
  color?: string;
  width?: number;
  size?: number;
}) {
  const stroke = color;
  const strokeWidth = Math.min(width * 0.65 + 0.45, 2.4);
  const guideStroke = "#cbd5e1";

  const activeOuter = (
    <rect
      x="2.5"
      y="2.5"
      width="13"
      height="13"
      rx="1"
      fill="none"
      stroke={stroke}
      strokeWidth={strokeWidth}
      strokeLinejoin="round"
    />
  );
  const activeVertical = (
    <path d="M9 3v12" stroke={stroke} strokeWidth={strokeWidth} strokeLinecap="round" />
  );
  const activeHorizontal = (
    <path d="M3 9h12" stroke={stroke} strokeWidth={strokeWidth} strokeLinecap="round" />
  );

  return (
    <svg
      width={size}
      height={size}
      viewBox="0 0 18 18"
      aria-hidden="true"
      className="shrink-0"
    >
      <rect
        x="2.5"
        y="2.5"
        width="13"
        height="13"
        rx="1"
        fill="none"
        stroke={guideStroke}
        strokeWidth="1"
        strokeDasharray="1.3 1.3"
        strokeLinecap="round"
      />
      <path
        d="M9 3v12M3 9h12"
        fill="none"
        stroke={guideStroke}
        strokeWidth="1"
        strokeDasharray="1.3 1.3"
        strokeLinecap="round"
      />
      {preset === "all" ? activeOuter : null}
      {preset === "all" ? activeVertical : null}
      {preset === "all" ? activeHorizontal : null}
      {preset === "inner" ? activeVertical : null}
      {preset === "inner" ? activeHorizontal : null}
      {preset === "horizontal" ? activeHorizontal : null}
      {preset === "vertical" ? activeVertical : null}
      {preset === "outer" ? activeOuter : null}
      {preset === "left" ? (
        <path d="M3 3v12" stroke={stroke} strokeWidth={strokeWidth} strokeLinecap="round" />
      ) : null}
      {preset === "top" ? (
        <path d="M3 3h12" stroke={stroke} strokeWidth={strokeWidth} strokeLinecap="round" />
      ) : null}
      {preset === "bottom" ? (
        <path d="M3 15h12" stroke={stroke} strokeWidth={strokeWidth} strokeLinecap="round" />
      ) : null}
      {preset === "right" ? (
        <path d="M15 3v12" stroke={stroke} strokeWidth={strokeWidth} strokeLinecap="round" />
      ) : null}
    </svg>
  );
}
