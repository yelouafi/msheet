import {
  createGridCellReadContext,
  getGridCellReadModel,
  getGridCellReadModels,
} from "./grid-read-model";
import { engine, interaction, session } from "./spreadsheet-runtime";
import {
  createGridRendererCellSource,
  type GridRendererCellReader,
} from "../ui/grid-renderer-cell-source";
import type { GridLayoutMetrics } from "../ui/spreadsheet-ui-layout";
import type {
  CellReadContext,
  CellReadModel,
} from "../ui/spreadsheet-ui-session";
import {
  createGridRendererCellsSourceFromSession,
  type GridRendererSessionInvalidationListener,
  type GridRendererSessionWithCells,
} from "../ui/spreadsheet-ui-renderer";
import { useSpreadsheetStore } from "./spreadsheet-store";

const GRID_RENDERER_CELL_READER: GridRendererCellReader = {
  createReadContext: createGridCellReadContext,
  getCellReadModel: getGridCellReadModel,
  getCellReadModels: getGridCellReadModels,
};

type AppGridRendererSession = typeof session & GridRendererSessionWithCells<
  CellReadModel,
  CellReadContext
>;

function getFormulaAssistInvalidationKey(): string {
  const {
    formulaAutocompleteIndex,
    formulaReady,
    formulaSignatureOptionIndex,
  } = useSpreadsheetStore.getState();

  return [
    formulaReady ? "1" : "0",
    formulaAutocompleteIndex,
    formulaSignatureOptionIndex,
  ].join(":");
}

function subscribeFormulaAssistInvalidation(
  listener: GridRendererSessionInvalidationListener,
): () => void {
  let previousKey = getFormulaAssistInvalidationKey();

  return useSpreadsheetStore.subscribe(() => {
    const nextKey = getFormulaAssistInvalidationKey();
    if (nextKey === previousKey) return;

    previousKey = nextKey;
    listener();
  });
}

function subscribeGridRendererSessionInvalidation(
  listener: GridRendererSessionInvalidationListener,
): () => void {
  const unsubscribers = [
    engine.subscribe(listener),
    session.subscribe(listener),
    interaction.subscribe(listener),
    subscribeFormulaAssistInvalidation(listener),
  ];

  return () => {
    for (const unsubscribe of unsubscribers) {
      unsubscribe();
    }
  };
}

// Tests and persistence can replace the runtime session; delegate through the
// live binding so renderer calls always hit the current session instance.
export const gridRendererSession = new Proxy({} as AppGridRendererSession, {
  get(_target, property) {
    if (property === "getGridRendererCellSource") {
      return (layout: GridLayoutMetrics) =>
        createGridRendererCellSource(
          layout,
          createGridRendererCellsSourceFromSession(
            gridRendererSession,
            GRID_RENDERER_CELL_READER,
          ),
        );
    }

    if (property === "pointerDownOnCell") {
      return interaction.pointerDownOnCell.bind(interaction);
    }

    if (property === "pointerMoveToCell") {
      return interaction.pointerMoveToCell.bind(interaction);
    }

    if (property === "pointerUp") {
      return interaction.pointerUp.bind(interaction);
    }

    if (property === "handleGridKey") {
      return useSpreadsheetStore.getState().handleGridKey;
    }

    if (property === "focusEditor") {
      return interaction.focusEditor.bind(interaction);
    }

    if (property === "focusGrid") {
      return interaction.focusGrid.bind(interaction);
    }

    if (property === "getGridSize") {
      return () => {
        const { cols, rows } = engine.getState().config;
        return { cols, rows };
      };
    }

    if (property === "getFormulaAssistState") {
      return () => {
        const {
          formulaAutocompleteIndex,
          formulaReady,
          formulaSignatureOptionIndex,
        } = useSpreadsheetStore.getState();
        return {
          autocompleteIndex: formulaAutocompleteIndex,
          formulaReady,
          signatureOptionIndex: formulaSignatureOptionIndex,
        };
      };
    }

    if (property === "subscribeRendererInvalidation") {
      return subscribeGridRendererSessionInvalidation;
    }

    const value = Reflect.get(session, property);
    return typeof value === "function" ? value.bind(session) : value;
  },
  set(_target, property, value) {
    return Reflect.set(session, property, value);
  },
}) as AppGridRendererSession;
