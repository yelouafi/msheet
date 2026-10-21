import {createContext, useContext, useMemo, useReducer} from "react";
import {initialSurfaceState, surfaceReducer, type SurfaceModal, type SurfaceModalId} from "./surface-state";

/** The surface-state modal slot as seen by a component that opens (and renders) its own modal. */
export interface SurfaceModalHost {
  modal: SurfaceModal | undefined;
  /**
   * True for a component's own slot (no workspace). Modals the workspace renders for a hosted slot (`pasteSpecial`,
   * `createTable`) are then rendered by the component that opened them.
   */
  standalone: boolean;
  /** Rejected (no change) while another modal is open. */
  open(modal: SurfaceModal): void;
  /** Closes the modal only while `id` is the open one. */
  close(id: SurfaceModalId): void;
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
    standalone: true,
    open: modal => dispatch({type: "openModal", modal}),
    close: id => dispatch({type: "closeModal", id}),
  }), [own.modal]);
  return host ?? local;
}
