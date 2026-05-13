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
import {
  createGridFrameSnapshotSectionsFromRendererSnapshot,
  type GridRendererSnapshot,
} from "./grid-renderer-snapshot";
import type { CanvasCellSourceReadModel } from "./sheet-canvas-cell-model";

export interface GridFrameModels {
  frameModel: GridFrameSnapshot;
  interactionFrameModel: GridInteractionFrameModel;
}

export type CreateGridFrameModelsFromRendererSnapshotInput<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
> = GridRendererSnapshot<TReadModel, TReadContext>;

export type CreateGridFrameModelsFromSectionsInput<TReadModel extends { bounds: RectBounds }> =
  CreateGridFrameSnapshotFromSectionsInput<TReadModel>;

export function createGridFrameModelsFromRendererSnapshot<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
>(
  input: CreateGridFrameModelsFromRendererSnapshotInput<TReadModel, TReadContext>,
): GridFrameModels {
  const sourceSections = createGridFrameSnapshotSectionsFromRendererSnapshot(input);

  return {
    frameModel: createGridFrameSnapshotFromSections({
      ...sourceSections,
      fillPreview: input.fillPreview,
      freeze: input.freeze,
      layout: input.layout,
      renderTransaction: input.renderTransaction,
      tableResizePreview: input.tableResizePreview,
      visibleWindow: input.visibleWindow,
    }),
    interactionFrameModel: createGridInteractionFrameModelFromSections({
      layout: input.layout,
      overlays: sourceSections.overlays,
      renderTransaction: input.renderTransaction,
      tables: sourceSections.tables,
      tableResizePreview: input.tableResizePreview,
    }),
  };
}

export function createGridFrameModelsFromSections<TReadModel extends { bounds: RectBounds }>(
  input: CreateGridFrameModelsFromSectionsInput<TReadModel>,
): GridFrameModels {
  return {
    frameModel: createGridFrameSnapshotFromSections(input),
    interactionFrameModel: createGridInteractionFrameModelFromSections(input),
  };
}
