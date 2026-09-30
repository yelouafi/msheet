import {beforeEach, expect, it, vi} from "vitest";
import {buildGridLayoutMetrics} from "@msheet/grid-layout";
import {createWorkbookSession} from "@msheet/session/runtime";
import {buildGridRenderTransaction} from "../transaction";
import {createWorkbookPivotOutline} from "../workbook-pivot-outline";
import {createWorkbookPivotFieldOverlays} from "../workbook-pivot-field-overlay";
import {createWorkbookPivotMemberOverlays} from "../workbook-pivot-member-overlay";
import {createWorkbookPivotReportFilterOverlays} from "../workbook-pivot-report-filter-overlay";

// Geometry-only fixtures at the session read-model boundary, matching the old
// overlay fixture coordinates. Public session/command integration is covered by
// workbook-pivot-field-overlay and workbook-pivot-member-overlay tests.
const reads = vi.hoisted(() => ({active: vi.fn(), fields: vi.fn(), members: vi.fn(), filters: vi.fn()}));
vi.mock("@msheet/session/runtime", async importOriginal => ({
  ...await importOriginal<typeof import("@msheet/session/runtime")>(),
  getWorkbookActivePivotReport: reads.active,
  getWorkbookPivotFieldHeaderReadModels: reads.fields,
  getWorkbookPivotMemberReadModels: reads.members,
  getWorkbookPivotReportFilterHeaders: reads.filters,
}));
beforeEach(() => {reads.active.mockReturnValue(null); for (const read of [reads.fields, reads.members, reads.filters]) read.mockReturnValue([]);});
const chrome = {columnHeaderHeight: 24, rowHeaderWidth: 50};
const scrollbars = {corner: null, horizontal: null, vertical: null, thickness: 0};
const visibleSides = ({rect, paneRect}: ReturnType<typeof createWorkbookPivotOutline>[number]) => ({
  top: rect.top >= 0 && rect.top < paneRect.height,
  right: rect.left + rect.width > 0 && rect.left + rect.width <= paneRect.width,
  bottom: rect.top + rect.height > 0 && rect.top + rect.height <= paneRect.height,
  left: rect.left >= 0 && rect.left < paneRect.width,
});

it("preserves host-local report/member geometry and passes current field/filter descriptors", () => {
  const session = createWorkbookSession({}, () => {});
  try {
    const snapshot = session.snapshot(), layout = buildGridLayoutMetrics({cols: 10, rows: 20, defaultColumnWidth: 100, defaultRowHeight: 30});
    const range = {start: {row: 2, col: 1}, end: {row: 6, col: 4}};
    reads.active.mockReturnValue({id: "pivot-1", range});
    const field = {pivotId: "pivot-1", axis: "row", row: 2, col: 1, fieldId: "field-region", fieldIds: ["field-region"], label: "Region", filtered: true, sorted: true, enabled: true, fields: []};
    const filter = {pivotId: "pivot-1", fieldId: "field-date", filterId: "filter-date", label: "Date", filtered: true, enabled: true, range};
    const members = [
      {axis: "row", row: 3, col: 1, memberId: "member-north", label: "North", expanded: true},
      {axis: "column", row: 2, col: 2, memberId: "member-fy25", label: "FY25", expanded: false},
    ].map(member => ({...member, pivotId: "pivot-1", enabled: true, command: {
      kind: "session.setPivotMemberExpanded", pivotId: "pivot-1", sheetId: "sheet-1", expectedRevision: 0,
      axis: member.axis, memberId: member.memberId, expanded: !member.expanded,
    }}));
    reads.fields.mockReturnValue([field]); reads.members.mockReturnValue(members); reads.filters.mockReturnValue([filter]);
    const viewport = {height: 240, width: 420, scrollLeft: 100, scrollTop: 30};
    const transaction = buildGridRenderTransaction({chrome, layout, viewport});
    const outline = createWorkbookPivotOutline(snapshot, layout, transaction, scrollbars);
    expect(outline).toHaveLength(1);
    expect(outline[0].rect).toEqual({left: 0, top: 30, width: 400, height: 150});
    expect(Math.min(outline[0].rect.width, outline[0].paneRect.width)).toBe(370);
    expect(visibleSides(outline[0])).toEqual({top: true, right: false, bottom: true, left: true});
    expect(createWorkbookPivotFieldOverlays(snapshot, layout, transaction, scrollbars)).toMatchObject([
      {buttonRect: {left: 75, top: 33, width: 24, height: 24}, readModel: field},
    ]);
    expect(createWorkbookPivotMemberOverlays(snapshot, layout, transaction, scrollbars)).toMatchObject([
      {buttonRect: {left: 8, top: 67, width: 16, height: 16}, readModel: members[0]},
      {buttonRect: {left: 108, top: 37, width: 16, height: 16}, readModel: members[1]},
    ]);
    expect(createWorkbookPivotReportFilterOverlays(snapshot, layout, transaction, scrollbars)).toEqual([]);
    const wide = buildGridRenderTransaction({chrome, layout, viewport: {...viewport, width: 500}});
    expect(createWorkbookPivotReportFilterOverlays(snapshot, layout, wide, scrollbars)).toMatchObject([
      {buttonRect: {left: 375, top: 33, width: 24, height: 24}, readModel: filter},
    ]);
  } finally {session.dispose();}
});

it("preserves the original four-pane outline edges without borders at internal seams", () => {
  const session = createWorkbookSession({}, () => {});
  try {
    const layout = buildGridLayoutMetrics({cols: 8, rows: 10, defaultColumnWidth: 100, defaultRowHeight: 30});
    reads.active.mockReturnValue({id: "pivot-1", range: {start: {row: 0, col: 0}, end: {row: 3, col: 3}}});
    const transaction = buildGridRenderTransaction({chrome, layout, freeze: {frozenRows: 1, frozenColumns: 1}, viewport: {height: 250, width: 450, scrollLeft: 0, scrollTop: 0}});
    const pieces = createWorkbookPivotOutline(session.snapshot(), layout, transaction, scrollbars);
    expect(pieces).toHaveLength(4);
    expect([...pieces].sort((a, b) => a.paneRect.top - b.paneRect.top || a.paneRect.left - b.paneRect.left).map(visibleSides)).toEqual([
      {top: true, right: false, bottom: false, left: true},
      {top: true, right: true, bottom: false, left: false},
      {top: false, right: false, bottom: true, left: true},
      {top: false, right: true, bottom: true, left: false},
    ]);
    for (const piece of pieces) expect(piece.rect).toMatchObject({width: 400, height: 120});
  } finally {session.dispose();}
});

it("returns empty current overlays when no report or controls are present", () => {
  const session = createWorkbookSession({}, () => {});
  try {
    const layout = buildGridLayoutMetrics({cols: 2, rows: 2, defaultColumnWidth: 100, defaultRowHeight: 30});
    const transaction = buildGridRenderTransaction({chrome, layout, viewport: {height: 120, width: 250, scrollLeft: 0, scrollTop: 0}});
    for (const derive of [createWorkbookPivotOutline, createWorkbookPivotFieldOverlays, createWorkbookPivotMemberOverlays, createWorkbookPivotReportFilterOverlays])
      expect(derive(session.snapshot(), layout, transaction, scrollbars)).toEqual([]);
  } finally {session.dispose();}
});
