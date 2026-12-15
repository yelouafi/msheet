import {useEffect, useMemo, useState} from "react";
import {chartEditorCommandNames, type ChartEditorPanelCommands} from "./chart-editor-panel-model";

const commandNames = new Set<PropertyKey>([...chartEditorCommandNames, "patchSeriesStyle"]);
/**
 * Observe command failures and ignore settlements from an obsolete panel owner. `commands` report a failure in the
 * panel's alert and resolve false; `fieldCommands` (for commit fields, which show their own inline error and keep the
 * draft) rethrow it instead.
 */
export function useChartEditorCommands(source: ChartEditorPanelCommands, objectId: string | undefined) {
  const [state, setState] = useState({pending: 0, failed: false});
  const owner = useMemo(() => ({alive: true, pending: 0, structuralPending: false}), [source, objectId]);
  useEffect(() => {
    owner.alive = true;
    setState({pending: 0, failed: false});
    return () => { owner.alive = false; };
  }, [owner]);
  const [commands, fieldCommands] = useMemo(() => [false, true].map(strict => {
    const wrappers = new Map<PropertyKey, unknown>();
    return new Proxy(source, {get(target, key, receiver) {
      if (!commandNames.has(key) || typeof Reflect.get(target, key, receiver) !== "function") return Reflect.get(target, key, receiver);
      if (!wrappers.has(key)) wrappers.set(key, (...args: unknown[]) => {
        if (!owner.alive) return false;
        const structural = key === "moveSeries" || key === "removeSeries";
        if (structural && owner.structuralPending) return false;
        const fail = (error: unknown) => {
          if (strict) throw error;
          if (owner.alive) setState((current) => ({...current, failed: true}));
          return false;
        };
        setState((current) => current.failed ? {...current, failed: false} : current);
        let result: boolean | Promise<boolean>;
        try { result = Reflect.apply(Reflect.get(target, key), target, args); }
        catch (error) { return fail(error); }
        if (typeof result === "boolean") return result;
        if (structural) owner.structuralPending = true;
        owner.pending++;
        setState({pending: owner.pending, failed: false});
        return Promise.resolve(result).then((updated) => owner.alive && updated, fail).finally(() => {
          owner.pending--;
          if (structural) owner.structuralPending = false;
          if (owner.alive) setState((current) => ({...current, pending: owner.pending}));
        });
      });
      return wrappers.get(key);
    }});
  }), [source, owner]);
  return {commands, fieldCommands, ...state};
}
