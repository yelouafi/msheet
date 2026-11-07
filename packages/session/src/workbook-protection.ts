import {toWholeAxisCommandRanges} from "./workbook-selection-axes";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {normalizeBounds} from "@msheet/core/bounds";
import {resolveMergeAnchor} from "@msheet/core/merges";
import {ownData} from "@msheet/core/owned-data";
import type {WorksheetProtectionPermissions} from "@msheet/core/types";
import {CalculationLimitError} from "@msheet/workbook-runtime";
import type {WorkbookSessionSnapshot} from "./workbook-session";

/** Only permissions with enforced, available authoring routes in this slice.
 * Selection/scenario flags are metadata only. */
export const WORKBOOK_PROTECTION_PERMISSIONS = ["formatCells","formatRows","formatColumns","insertRows","insertColumns",
  "deleteRows","deleteColumns","insertHyperlinks","sort","autoFilter","pivotTables","editObjects"] as const;
export type WorkbookProtectionPermissions = Pick<WorksheetProtectionPermissions,typeof WORKBOOK_PROTECTION_PERMISSIONS[number]>;
export type WorkbookProtectionChange = {readonly kind:"protect";readonly permissions:Readonly<WorkbookProtectionPermissions>}
  | {readonly kind:"unprotect"} | {readonly kind:"lockCells";readonly locked:boolean};
export interface WorkbookProtectionCommand {
  readonly kind:"session.editProtection";readonly sheetId:string;readonly expectedRevision:number;
  readonly selection:WorkbookSessionSnapshot["selection"];readonly change:WorkbookProtectionChange;
}
export function createWorkbookProtectionCommand(snapshot:WorkbookSessionSnapshot,change:WorkbookProtectionChange):WorkbookProtectionCommand {
  return ownData({kind:"session.editProtection",sheetId:snapshot.activeSheetId,expectedRevision:snapshot.workbook.revision,selection:snapshot.selection,change});
}
export function getWorkbookProtectionReadModel(snapshot:WorkbookSessionSnapshot) {
  const sheet=snapshot.workbook.sheet(snapshot.activeSheetId),protection=sheet.protection;
  const available=!snapshot.editing&&snapshot.pendingCommandCount===0;
  return ownData({sheetId:sheet.id,sheetName:sheet.name,protection:protection??null,
    protected:!!protection,verificationRequired:!!protection?.verifier,canOpen:!snapshot.editing,
    canProtect:available&&!protection,canUnprotect:available&&!!protection&&!protection.verifier,
    canLock:available&&!protection,permissions:protection?.permissions??DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS,
    editableRangeCount:protection?.editableRanges?.length??0,
    lockOptions:([true,false]as const).map(locked=>({locked,enabled:available&&!protection,
      command:createWorkbookProtectionCommand(snapshot,{kind:"lockCells",locked})}))});
}
/** Match formatRanges' unique merge anchors, including default-locked blanks.
 * Bounded snapshot reads reject large selections; never guess a uniform state. */
export function getWorkbookCellLockReadModel(snapshot:WorkbookSessionSnapshot):"locked"|"unlocked"|"mixed"|"unavailable" {
  const workbook=snapshot.workbook,sheet=workbook.sheet(snapshot.activeSheetId),seen=new Set<string>();
  let locked=false,unlocked=false;
  try {
    for(const range of snapshot.selection.ranges){
      const {topLeft,bottomRight}=normalizeBounds(range);
      workbook.cells(sheet.id,range); // Retain the bounded selection read.
      for(let row=topLeft.row;row<=bottomRight.row;row++)for(let col=topLeft.col;col<=bottomRight.col;col++){
        const anchor=resolveMergeAnchor(sheet,{row,col}),key=`${anchor.row},${anchor.col}`;
        if(seen.has(key))continue;seen.add(key);
        const format=workbook.authoredFormat(sheet.id,anchor);
        if(format?.locked===false)unlocked=true;else locked=true;
        if(locked&&unlocked)return "mixed";
      }
    }
    return unlocked?"unlocked":"locked";
  }catch(error){if(error instanceof CalculationLimitError)return "unavailable";throw error;}
}
export function prepareWorkbookProtection(snapshot:WorkbookSessionSnapshot,command:WorkbookProtectionCommand) {
  const reject=(code:string,message:string)=>({status:"rejected" as const,code,message});
  if(command.expectedRevision!==snapshot.workbook.revision)return reject("staleRevision","The workbook changed. Close and reopen protection settings.");
  if(command.sheetId!==snapshot.activeSheetId||JSON.stringify(command.selection)!==JSON.stringify(snapshot.selection))
    return reject("selectionChanged","The protection selection changed. Close and reopen protection settings.");
  if(snapshot.editing)return reject("editing","Finish editing before changing protection.");
  const current=snapshot.workbook.sheet(command.sheetId).protection,change=command.change;
  if(change.kind==="unprotect"){
    if(current?.verifier)return reject("protectionVerificationRequired","Password verification is not supported. Worksheet protection has been preserved.");
    return {status:"prepared" as const,command:{kind:"sheet.unprotect" as const,sheetId:command.sheetId}};
  }
  if(current)return reject("worksheetProtected","Deliberately unprotect the sheet before changing protection or cell locking.");
  if(change.kind==="lockCells"){
    if(typeof change.locked!=="boolean")return reject("invalidProtection","Choose locked or unlocked cells.");
    return {status:"prepared" as const,command:{kind:"cells.formatRanges" as const,sheetId:command.sheetId,ranges:toWholeAxisCommandRanges(command.selection.ranges,snapshot.workbook.sheet(command.sheetId)),format:{locked:change.locked}}};
  }
  const permissions={...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS};
  for(const key of WORKBOOK_PROTECTION_PERMISSIONS){
    if(typeof change.permissions?.[key]!=="boolean")return reject("invalidProtection","Choose valid protection permissions.");
    permissions[key]=change.permissions[key];
  }
  return {status:"prepared" as const,command:{kind:"sheet.protect" as const,sheetId:command.sheetId,definition:{permissions}}};
}
