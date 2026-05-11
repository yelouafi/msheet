import type { RectBounds } from "@msheet/core/bounds";
import {
  createGridFrameSnapshotFromSections,
  type CreateGridFrameSnapshotFromSectionsInput,
  type GridFrameSnapshot,
} from "./grid-frame-snapshot";
import {
  createGridInteractionFrameModelFromSections,
  type GridInteractionFrameModel,
} from "./grid-interaction-hit-testing";

export interface GridFrameModels {
  frameModel: GridFrameSnapshot;
  interactionFrameModel: GridInteractionFrameModel;
}

export type CreateGridFrameModelsFromSectionsInput<TReadModel extends { bounds: RectBounds }> =
  CreateGridFrameSnapshotFromSectionsInput<TReadModel>;

export function createGridFrameModelsFromSections<TReadModel extends { bounds: RectBounds }>(
  input: CreateGridFrameModelsFromSectionsInput<TReadModel>,
): GridFrameModels {
  return {
    frameModel: createGridFrameSnapshotFromSections(input),
    interactionFrameModel: createGridInteractionFrameModelFromSections(input),
  };
}
