import {RefreshIcon, CopyIcon, CutIcon, PasteIcon, PasteSpecialIcon, PasteValuesIcon, PasteFormulasIcon, PasteFormatsIcon, PasteValidationIcon,
  PasteColumnWidthsIcon, ClearContentIcon, ClearFormattingIcon, ClearAllIcon, RowInsertAboveIcon, RowInsertBelowIcon, RowDeleteIcon,
  ColumnInsertLeftIcon, ColumnInsertRightIcon, ColumnDeleteIcon, HideIcon, ShowIcon, RangeSelectIcon, FilterIcon, ClearFilterIcon,
  TrimWhitespaceIcon, RemoveDuplicatesIcon, LinkIcon, ExternalLinkIcon, UnlinkIcon, TablePlusIcon, TableMinusIcon, ListCheckIcon} from "./icons";

const icons = {
  copy: CopyIcon, cut: CutIcon, paste: PasteIcon,
  "pasteSpecial.values": PasteValuesIcon, "pasteSpecial.formula": PasteFormulasIcon, "pasteSpecial.formats": PasteFormatsIcon,
  "pasteSpecial.validation": PasteValidationIcon, "pasteSpecial.column-width": PasteColumnWidthsIcon, "pasteSpecial.dialog": PasteSpecialIcon,
  "clear.content": ClearContentIcon, "clear.formatting": ClearFormattingIcon, "clear.all": ClearAllIcon,
  "row.insertBefore": RowInsertAboveIcon, "row.insertAfter": RowInsertBelowIcon, "row.delete": RowDeleteIcon,
  "column.insertBefore": ColumnInsertLeftIcon, "column.insertAfter": ColumnInsertRightIcon, "column.delete": ColumnDeleteIcon,
  "row.hide": HideIcon, "column.hide": HideIcon, "row.show": ShowIcon, "column.show": ShowIcon,
  "row.group": RangeSelectIcon, "column.group": RangeSelectIcon, "row.ungroup": ShowIcon, "column.ungroup": ShowIcon,
  filterByCellValue: FilterIcon, createFilter: FilterIcon, clearFilter: ClearFilterIcon, reapplyFilter: RefreshIcon, trimWhitespace: TrimWhitespaceIcon, removeDuplicates: RemoveDuplicatesIcon, dataValidation: ListCheckIcon,
  "cellShift.insert.row": TablePlusIcon, "cellShift.insert.column": TablePlusIcon, "cellShift.delete.row": TableMinusIcon, "cellShift.delete.column": TableMinusIcon,
  "hyperlink.open": ExternalLinkIcon, "hyperlink.remove": UnlinkIcon,
} as const;

/** Icons are UI metadata, independent of command availability and dispatch. */
export function WorkbookContextMenuIcon({id}: {id: string}) {
  const key = id.startsWith("table.") ? id.slice(6) : id;
  if (key.startsWith("hyperlink.") && !(key in icons)) return <LinkIcon />;
  const Icon = icons[key as keyof typeof icons] ?? (key.startsWith("insertCut.") || key.startsWith("insertCopied.") ? PasteIcon : RangeSelectIcon);
  return <Icon />;
}
