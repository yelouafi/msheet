import {useEffect, useMemo, useRef, type Dispatch} from "react";
import {createCommitFieldScope, type CommitFieldScope} from "./kit/use-commit-field";
import type {SurfaceAction, SurfacePanel} from "./surface-state";

/**
 * The commit-field scope of the open inspector panel (one per panel target). It reports the panel's draft state to
 * the surface reducer, and when the reducer holds a switch or close back for a dirty panel it commits the drafts
 * (each field's own command and its editor's rebase); when one cannot commit, the panel shows that with Revert, and
 * the exit proceeds once the drafts are committed or reverted.
 */
export function useInspectorPanelScope(panel: SurfacePanel | undefined, dispatch: Dispatch<SurfaceAction>): CommitFieldScope | null {
  const kind = panel?.kind, targetId = panel?.targetId, thenPivotId = panel?.thenPivotId;
  const dispatchRef = useRef(dispatch);
  dispatchRef.current = dispatch;
  const scope = useMemo(() => kind ? createCommitFieldScope(dirty => dispatchRef.current({type: "setPanelDirty", kind, targetId, dirty})) : null,
    [kind, targetId, thenPivotId]);
  const pendingExit = panel?.pendingExit;
  useEffect(() => {
    if (!scope || !kind) return;
    if (!pendingExit) {scope.setBlocked(false); return;}
    let current = true;
    void scope.flush().then(clean => {
      if (!current) return;
      if (clean) dispatchRef.current({type: "setPanelDirty", kind, targetId, dirty: false});
      else scope.setBlocked(true);
    });
    return () => {current = false;};
  }, [scope, pendingExit]);
  return scope;
}
