import {
  getConditionalFormatIconViewModel,
  type ConditionalFormatIconViewModel,
} from "@msheet/renderer";
import type { SVGProps } from "react";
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
  const iconViewModel = getConditionalFormatIconViewModel({
    iconSet,
    iconIndex,
    showValue: true,
  } satisfies CellFormatIconSet);
  return (
    <ConditionalFormatIconSvg
      aria-hidden="true"
      className={className}
      iconViewModel={iconViewModel}
    />
  );
}

export function ConditionalFormatIconSvg({
  iconViewModel,
  ...svgProps
}: SVGProps<SVGSVGElement> & { iconViewModel: ConditionalFormatIconViewModel }) {
  return (
    <svg
      {...svgProps}
      viewBox={`0 0 ${iconViewModel.viewBoxSize} ${iconViewModel.viewBoxSize}`}
    >
      {iconViewModel.primitives.map((primitive, index) => primitive.kind === "polygon" ? (
        <polygon
          key={index}
          fill={primitive.fill}
          points={primitive.points.map(([x, y]) => `${x},${y}`).join(" ")}
          stroke={primitive.stroke}
          strokeWidth={primitive.strokeWidth}
        />
      ) : primitive.kind === "circle" ? (
        <circle
          key={index}
          cx={primitive.centerX}
          cy={primitive.centerY}
          fill={primitive.fill}
          r={primitive.radius}
          stroke={primitive.stroke}
          strokeWidth={primitive.strokeWidth}
        />
      ) : (
        <rect
          key={index}
          fill={primitive.fill}
          height={primitive.height}
          rx={primitive.cornerRadius}
          stroke={primitive.stroke}
          strokeWidth={primitive.strokeWidth}
          width={primitive.width}
          x={primitive.x}
          y={primitive.y}
        />
      ))}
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
