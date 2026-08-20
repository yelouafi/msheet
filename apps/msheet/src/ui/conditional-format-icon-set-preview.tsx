import { getConditionalFormatIconPresentation } from "@msheet/renderer";
import type {
  ConditionalFormatIconSetId,
  CellFormatIconSet,
} from "./spreadsheet-ui-session";

interface ConditionalFormatIconGlyphProps {
  iconSet: ConditionalFormatIconSetId;
  iconIndex: 0 | 1 | 2;
  className?: string;
}

export function ConditionalFormatIconGlyph({
  iconSet,
  iconIndex,
  className = "h-4 w-4",
}: ConditionalFormatIconGlyphProps) {
  const presentation = getConditionalFormatIconPresentation({
    iconSet,
    iconIndex,
    showValue: true,
  } satisfies CellFormatIconSet);
  return (
    <svg className={className} viewBox="0 0 16 16" aria-hidden="true">
      {presentation.kind === "trafficLight" ? (
        presentation.variant === "rimmed" ? (
          <>
            <rect x="1" y="1" width="14" height="14" rx="1" fill="#fff" stroke={presentation.outlineColor} strokeWidth="2" />
            <circle cx="8" cy="8" r="4.5" fill={presentation.color} />
          </>
        ) : (
          <circle cx="8" cy="8" r="7" fill={presentation.color} stroke={presentation.outlineColor} strokeWidth="1" />
        )
      ) : (
        <path
          d="M6 15V7H2L8 1l6 6h-4v8z"
          fill={presentation.color}
          transform={presentation.direction === "down"
            ? "rotate(180 8 8)"
            : presentation.direction === "right"
              ? "rotate(90 8 8)"
              : undefined}
        />
      )}
    </svg>
  );
}

export function ConditionalFormatIconSetPreview({
  iconSet,
  reverse = false,
  className = "gap-1",
}: {
  iconSet: ConditionalFormatIconSetId;
  reverse?: boolean;
  className?: string;
}) {
  const indices: Array<0 | 1 | 2> = reverse ? [2, 1, 0] : [0, 1, 2];
  return (
    <span className={`inline-flex items-center ${className}`} aria-hidden="true">
      {indices.map((iconIndex) => (
        <ConditionalFormatIconGlyph
          key={iconIndex}
          iconSet={iconSet}
          iconIndex={iconIndex}
        />
      ))}
    </span>
  );
}
