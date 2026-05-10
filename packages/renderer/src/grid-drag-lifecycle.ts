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
