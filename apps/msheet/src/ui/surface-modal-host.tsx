import {createContext, useContext, useLayoutEffect, useMemo, useReducer} from "react";
import {initialSurfaceState, surfaceReducer, type SurfaceModal, type SurfaceModalId} from "./surface-state";

/** The surface-state modal slot as seen by a component that opens (and renders) its own modal. */
export interface SurfaceModalHost {
  modal: SurfaceModal | undefined;
  /** The open modal is collapsed to its picking strip (`SurfaceState.modalCollapsed`). */
  collapsed: boolean;
  /**
   * True for a component's own slot (no workspace). Modals the workspace renders for a hosted slot (`pasteSpecial`,
   * `createTable`) are then rendered by the component that opened them.
   */
  standalone: boolean;
  /** Rejected (no change) while another modal is open. */
  open(modal: SurfaceModal): void;
  /** Closes the modal only while `id` is the open one. */
  close(id: SurfaceModalId): void;
  /** Collapses or expands the modal only while `id` is the open one. */
  setCollapsed(id: SurfaceModalId, collapsed: boolean): void;
}

const SurfaceModalHostContext = createContext<SurfaceModalHost | null>(null);

/** Provided once by the workspace with its surface state. */
export const SurfaceModalHostProvider = SurfaceModalHostContext.Provider;

/**
 * The workspace's modal slot. A component rendered outside a workspace (a standalone view and its tests) gets a slot
 * of its own, run by the same surface reducer.
 */
export function useSurfaceModalHost(): SurfaceModalHost {
  const host = useContext(SurfaceModalHostContext);
  const [own, dispatch] = useReducer(surfaceReducer, initialSurfaceState);
  const local = useMemo<SurfaceModalHost>(() => ({
    modal: own.modal,
    collapsed: own.modalCollapsed === true,
    standalone: true,
    open: modal => dispatch({type: "openModal", modal}),
    close: id => dispatch({type: "closeModal", id}),
    setCollapsed: (id, collapsed) => dispatch({type: "setModalCollapsed", id, collapsed}),
  }), [own.modal, own.modalCollapsed]);
  return host ?? local;
}

/** Modals with range fields that pick from the grid. */
export type CollapsibleModalId = Extract<SurfaceModalId, "validation" | "namedRanges" | "createTable" | "textToColumns" | "pivotCreation">;

/**
 * The one collapse mechanism for creation modals with range fields (docs/ui-shell.md, "Which surface a task gets"):
 * while one of the modal's fields picks (`picking`), the surface state holds the modal collapsed, and the modal renders
 * as a strip showing only that field (`ModalDialog collapsed`). Returns whether the modal is collapsed. A modal rendered
 * outside a workspace (a standalone view and its tests) runs the same reducer on a slot of its own holding it open.
 */
export function useModalPickCollapse(id: CollapsibleModalId, picking: boolean): boolean {
  const host = useContext(SurfaceModalHostContext);
  const [own, dispatch] = useReducer(surfaceReducer, id, modalId => ({...initialSurfaceState, modal: {id: modalId}}));
  const setCollapsed = host?.setCollapsed;
  // Before paint, so the full dialog never flashes between the pick starting and the strip.
  useLayoutEffect(() => {
    if (setCollapsed) setCollapsed(id, picking);
    else dispatch({type: "setModalCollapsed", id, collapsed: picking});
  }, [setCollapsed, id, picking]);
  const slot = host ? {modal: host.modal, collapsed: host.collapsed} : {modal: own.modal, collapsed: own.modalCollapsed === true};
  return slot.modal?.id === id && slot.collapsed;
}
