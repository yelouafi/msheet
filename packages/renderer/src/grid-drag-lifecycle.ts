export interface GridDragLifecycleUpdateInput<TModel, TTarget> {
  model: TModel;
  target: TTarget | null;
}

export interface GridDragLifecycleStopInput<TModel, TTarget>
  extends GridDragLifecycleUpdateInput<TModel, TTarget> {
  commit: boolean;
}

export interface GridDragLifecycleStopResult<TModel, TCommitIntent> {
  intent: TCommitIntent | null;
  model: TModel | null;
}

export interface GridDragLifecycleController<
  TModel,
  TTarget,
  TPreview,
  TCommitIntent,
> {
  getPreview: (model: TModel | null) => TPreview | null;
  start: () => TModel;
  stop: (
    input: GridDragLifecycleStopInput<TModel, TTarget>,
  ) => GridDragLifecycleStopResult<TModel, TCommitIntent>;
  update: (input: GridDragLifecycleUpdateInput<TModel, TTarget>) => TModel;
}

export interface GridDragLifecycleSessionSnapshot<TModel, TPreview> {
  active: boolean;
  model: TModel | null;
  preview: TPreview | null;
}

export interface GridDragLifecycleSessionStopInput<TTarget> {
  commit: boolean;
  target: TTarget | null;
}

export interface GridDragLifecycleSessionStopResult<TModel, TPreview, TCommitIntent>
  extends GridDragLifecycleSessionSnapshot<TModel, TPreview> {
  intent: TCommitIntent | null;
}

export interface GridDragLifecycleSession<
  TModel,
  TTarget,
  TPreview,
  TCommitIntent,
> {
  clear: () => GridDragLifecycleSessionSnapshot<TModel, TPreview>;
  getSnapshot: () => GridDragLifecycleSessionSnapshot<TModel, TPreview>;
  start: (
    controller: GridDragLifecycleController<TModel, TTarget, TPreview, TCommitIntent>,
  ) => GridDragLifecycleSessionSnapshot<TModel, TPreview>;
  stop: (
    input: GridDragLifecycleSessionStopInput<TTarget>,
  ) => GridDragLifecycleSessionStopResult<TModel, TPreview, TCommitIntent> | null;
  update: (target: TTarget | null) => GridDragLifecycleSessionSnapshot<TModel, TPreview> | null;
}

export function createGridDragLifecycleSession<
  TModel,
  TTarget,
  TPreview,
  TCommitIntent,
>(): GridDragLifecycleSession<TModel, TTarget, TPreview, TCommitIntent> {
  let controller: GridDragLifecycleController<TModel, TTarget, TPreview, TCommitIntent> | null = null;
  let model: TModel | null = null;

  const getSnapshot = (): GridDragLifecycleSessionSnapshot<TModel, TPreview> => ({
    active: Boolean(controller && model),
    model,
    preview: controller?.getPreview(model) ?? null,
  });

  return {
    clear: () => {
      controller = null;
      model = null;
      return getSnapshot();
    },
    getSnapshot,
    start: (nextController) => {
      controller = nextController;
      model = nextController.start();
      return getSnapshot();
    },
    stop: ({ commit, target }) => {
      if (!controller || !model) return null;

      const activeController = controller;
      const result = activeController.stop({
        commit,
        model,
        target,
      });
      model = result.model;
      if (!model) {
        controller = null;
      }

      return {
        active: Boolean(controller && model),
        intent: result.intent,
        model,
        preview: activeController.getPreview(model),
      };
    },
    update: (target) => {
      if (!controller || !model) return null;

      model = controller.update({
        model,
        target,
      });
      return getSnapshot();
    },
  };
}
