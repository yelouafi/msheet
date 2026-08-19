import { cloneCellFormat } from "@msheet/core/cell-format";
import { isNumericValue, numericEquals } from "@msheet/core/numeric";
import type {
  CellData,
  CellFormat,
  CellHyperlink,
  CellSource,
  CellValue,
  SpillState,
} from "@msheet/core/types";

export function cloneCellData(cell: CellData | undefined): CellData | undefined {
  if (!cell) return undefined;
  return {
    ...cell,
    source: cloneCellSource(cell.source),
    format: cloneCellFormat(cell.format),
    spill: cloneSpillState(cell.spill),
    hyperlink: cloneCellHyperlink(cell.hyperlink),
    note: cell.note ? { ...cell.note } : undefined,
  };
}

export function areCellValuesEqual(left: CellValue, right: CellValue): boolean {
  if (left === right) return true;
  if (isNumericValue(left) && isNumericValue(right)) return numericEquals(left, right);
  return false;
}

export function areCellFormatsEqual(left?: CellFormat, right?: CellFormat): boolean {
  return (
    left?.bold === right?.bold &&
    left?.italic === right?.italic &&
    left?.underline === right?.underline &&
    left?.strikethrough === right?.strikethrough &&
    left?.fontFamily === right?.fontFamily &&
    left?.fontSize === right?.fontSize &&
    left?.textColor === right?.textColor &&
    left?.bgColor === right?.bgColor &&
    left?.align === right?.align &&
    left?.verticalAlign === right?.verticalAlign &&
    left?.wrapStyle === right?.wrapStyle &&
    left?.indent === right?.indent &&
    left?.displayFormat === right?.displayFormat &&
    left?.displayFormatSource === right?.displayFormatSource &&
    areDataBarsEqual(left?.dataBar, right?.dataBar)
  );
}

export function areCellDataEqual(left: CellData | undefined, right: CellData | undefined): boolean {
  if (left === right) return true;
  if (!left || !right) return !left && !right;
  return (
    left.input === right.input &&
    areCellValuesEqual(left.value, right.value) &&
    areCellSourcesEqual(left.source, right.source) &&
    areCellFormatsEqual(left.format, right.format) &&
    areSpillStatesEqual(left.spill, right.spill) &&
    areCellHyperlinksEqual(left.hyperlink, right.hyperlink) &&
    left.note?.author === right.note?.author &&
    left.note?.text === right.note?.text
  );
}

function cloneCellHyperlink(hyperlink: CellHyperlink | undefined): CellHyperlink | undefined {
  if (!hyperlink) return undefined;
  return hyperlink.kind === "range"
    ? {
        ...hyperlink,
        range: {
          start: { ...hyperlink.range.start },
          end: { ...hyperlink.range.end },
        },
      }
    : { ...hyperlink };
}

function areCellHyperlinksEqual(
  left: CellHyperlink | undefined,
  right: CellHyperlink | undefined,
): boolean {
  if (left === right) return true;
  if (!left || !right || left.kind !== right.kind) return false;
  if (
    left.tooltip !== right.tooltip
    || left.display !== right.display
  ) return false;
  if (left.kind === "external" && right.kind === "external") {
    return left.target === right.target && left.location === right.location;
  }
  if (left.kind === "namedRange" && right.kind === "namedRange") {
    return left.name === right.name;
  }
  if (left.kind === "range" && right.kind === "range") {
    return left.sheetId === right.sheetId
      && left.range.start.row === right.range.start.row
      && left.range.start.col === right.range.start.col
      && left.range.end.row === right.range.end.row
      && left.range.end.col === right.range.end.col;
  }
  return false;
}

export function getStableCellData(
  previous: CellData | undefined,
  next: CellData | undefined,
): CellData | undefined {
  return areCellDataEqual(previous, next) ? previous : cloneCellData(next);
}

function cloneCellSource(source: CellSource | undefined): CellSource | undefined {
  return source ? { ...source } : undefined;
}

function cloneSpillState(spill: SpillState | undefined): SpillState | undefined {
  if (!spill) return undefined;
  if (spill.kind === "child") {
    return {
      kind: "child",
      anchor: { ...spill.anchor },
    };
  }
  return {
    kind: "anchor",
    width: spill.width,
    height: spill.height,
  };
}

function areCellSourcesEqual(left?: CellSource, right?: CellSource): boolean {
  if (left === right) return true;
  if (!left || !right) return !left && !right;
  if (left.kind !== right.kind) return false;
  switch (left.kind) {
    case "number":
      return right.kind === "number" &&
        left.fractionDigits === right.fractionDigits &&
        left.isPercent === right.isPercent;
    case "temporal":
      return right.kind === "temporal" &&
        left.temporalKind === right.temporalKind;
    default:
      return true;
  }
}

function areSpillStatesEqual(left?: SpillState, right?: SpillState): boolean {
  if (left === right) return true;
  if (!left || !right) return !left && !right;
  if (left.kind !== right.kind) return false;
  if (left.kind === "child") {
    return right.kind === "child" &&
      left.anchor.row === right.anchor.row &&
      left.anchor.col === right.anchor.col;
  }
  return right.kind === "anchor" &&
    left.width === right.width &&
    left.height === right.height;
}

function areDataBarsEqual(
  left: CellFormat["dataBar"] | undefined,
  right: CellFormat["dataBar"] | undefined,
): boolean {
  if (left === right) return true;
  if (!left || !right) return !left && !right;
  return (
    left.color === right.color &&
    left.ratio === right.ratio &&
    left.axisRatio === right.axisRatio &&
    left.axisColor === right.axisColor &&
    left.direction === right.direction &&
    left.showValue === right.showValue
  );
}
