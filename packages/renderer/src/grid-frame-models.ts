import type { RectBounds } from "@msheet/core/bounds";
import {
  createGridFrameSnapshotFromSections,
  type GridFrameSnapshot,
} from "./grid-frame-snapshot";
import {
  createGridInteractionFrameModelFromSections,
  type GridInteractionFrameModel,
} from "./grid-interaction-hit-testing";
import type { GridRendererSnapshot } from "./grid-renderer-snapshot";

export interface GridFrameModels {
  frameModel: GridFrameSnapshot;
  interactionFrameModel: GridInteractionFrameModel;
}

export type CreateGridFrameModelsFromRendererSnapshotInput<TReadModel extends { bounds: RectBounds }> =
  GridRendererSnapshot<TReadModel>;

export type CreateGridFrameModelsFromSectionsInput<TReadModel extends { bounds: RectBounds }> =
  GridRendererSnapshot<TReadModel>;

export function createGridFrameModelsFromRendererSnapshot<TReadModel extends { bounds: RectBounds }>(
  input: CreateGridFrameModelsFromRendererSnapshotInput<TReadModel>,
): GridFrameModels {
  return {
    frameModel: createGridFrameSnapshotFromSections(input),
    interactionFrameModel: createGridInteractionFrameModelFromSections(input),
  };
}

export function createGridFrameModelsFromSections<TReadModel extends { bounds: RectBounds }>(
  input: CreateGridFrameModelsFromSectionsInput<TReadModel>,
): GridFrameModels {
  return createGridFrameModelsFromRendererSnapshot(input);
}
