import type { CellCoord } from "@msheet/core/types";
import type {
  GridDragLifecycleController,
} from "./grid-drag-lifecycle";

export interface AutofillDragModel<TPreview> {
  preview: TPreview | null;
  target: CellCoord | null;
}

export type AutofillPreviewResolver<TPreview> = (target: CellCoord) => TPreview | null;

export interface AutofillDragModelUpdateInput<TPreview> {
  model: AutofillDragModel<TPreview>;
  resolvePreview: AutofillPreviewResolver<TPreview>;
  target: CellCoord | null;
}

export interface AutofillDragStopInput<TPreview> extends AutofillDragModelUpdateInput<TPreview> {
  commit: boolean;
}

export interface AutofillDragCommitIntent {
  kind: "commit-autofill";
  target: CellCoord;
}

export interface AutofillDragStopResult<TPreview> {
  intent: AutofillDragCommitIntent | null;
  model: AutofillDragModel<TPreview>;
}

export interface AutofillDragControllerInput<TPreview> {
  resolvePreview: AutofillPreviewResolver<TPreview>;
}

export type AutofillDragController<TPreview> = GridDragLifecycleController<
  AutofillDragModel<TPreview>,
  CellCoord,
  TPreview,
  AutofillDragCommitIntent
>;

export function createAutofillDragController<TPreview>({
  resolvePreview,
}: AutofillDragControllerInput<TPreview>): AutofillDragController<TPreview> {
  return {
    getPreview: (model) => model?.preview ?? null,
    start: () => createAutofillDragModel<TPreview>(),
    stop: ({ commit, model, target }) => {
      const result = resolveAutofillDragStop({
        commit,
        model,
        resolvePreview,
        target,
      });
      return {
        intent: result.intent,
        model: null,
      };
    },
    update: ({ model, target }) => updateAutofillDragModel({
      model,
      resolvePreview,
      target,
    }),
  };
}

export function createAutofillDragModel<TPreview = unknown>(): AutofillDragModel<TPreview> {
  return {
    preview: null,
    target: null,
  };
}

export function updateAutofillDragModel<TPreview>({
  model,
  resolvePreview,
  target,
}: AutofillDragModelUpdateInput<TPreview>): AutofillDragModel<TPreview> {
  if (!target) return model;

  return {
    preview: resolvePreview(target),
    target: copyCellCoord(target),
  };
}

export function resolveAutofillDragStop<TPreview>({
  commit,
  model,
  resolvePreview,
  target,
}: AutofillDragStopInput<TPreview>): AutofillDragStopResult<TPreview> {
  if (!commit || !target) {
    return {
      intent: null,
      model: createAutofillDragModel<TPreview>(),
    };
  }

  const nextModel = updateAutofillDragModel({
    model,
    resolvePreview,
    target,
  });

  return {
    intent: nextModel.preview
      ? {
          kind: "commit-autofill",
          target: copyCellCoord(target),
        }
      : null,
    model: createAutofillDragModel<TPreview>(),
  };
}

function copyCellCoord(coord: CellCoord): CellCoord {
  return {
    col: coord.col,
    row: coord.row,
  };
}
