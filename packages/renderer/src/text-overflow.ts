/** Excel 16.114.1 (2026-11-03): fills/borders alone permit overflow (rows 1, 5–9),
 * but ="", literal "", and zero hidden by # or ;;; block (rows 2–4).
 * Number/date formats on empty cells permit overflow; hidden table headers do too. */
export function blocksTextOverflow(cell: {
  isMerged: boolean;
  hasContent: boolean;
  hidden?: boolean;
  hasDataBar?: boolean;
  hasIconSet?: boolean;
  hasCheckbox?: boolean;
  isRunFollower?: boolean;
}): boolean {
  return cell.isMerged || !cell.hidden && (cell.hasContent || cell.isRunFollower || Boolean(cell.hasDataBar || cell.hasIconSet || cell.hasCheckbox));
}
