import {expect, it} from "vitest";
import {moveReferenceCriticalCoordinates} from "../reference-transform";

it("publishes both source and overwritten-target edges from normalized move geometry", () => {
  expect(moveReferenceCriticalCoordinates({sourceSheetName: "S", targetSheetName: "T", referenceHostSheetName: "S", outputHostSheetName: "T",
    sourceStart: {row: 9, col: 4}, sourceEnd: {row: 2, col: 1}, targetStart: {row: 20, col: 7}}))
    .toEqual({row: [2, 10, 20, 28, 27, -8], col: [1, 5, 7, 11, 10, -1]});
});

it("keeps worksheet geometry for whole-column and whole-row moves", () => {
  const scope = {sourceSheetName: "S", targetSheetName: "S", referenceHostSheetName: "S", outputHostSheetName: "S"};
  expect(moveReferenceCriticalCoordinates({...scope, sourceStart: {row: 0, col: 2}, sourceEnd: {row: 1048575, col: 2}, targetStart: {row: 0, col: 4}}))
    .toEqual({row: [0, 1048576, 0, 1048576], col: [2, 3, 4, 5, 4, 1]});
  expect(moveReferenceCriticalCoordinates({...scope, sourceStart: {row: 4, col: 0}, sourceEnd: {row: 4, col: 16383}, targetStart: {row: 7, col: 0}}))
    .toEqual({row: [4, 5, 7, 8, 7, 2], col: [0, 16384, 0, 16384]});
});


it("includes trailing-strip containment equality for C20:C25 cut to C10", () => {
  expect(moveReferenceCriticalCoordinates({sourceSheetName: "S", targetSheetName: "S", referenceHostSheetName: "S", outputHostSheetName: "S",
    sourceStart: {row: 19, col: 2}, sourceEnd: {row: 24, col: 2}, targetStart: {row: 9, col: 2}}))
    .toEqual({row: [19, 25, 9, 15, 10, 29], col: [2, 3, 2, 3]});
});
