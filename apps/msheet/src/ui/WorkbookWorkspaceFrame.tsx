import {useEffect, useLayoutEffect, useRef, useState, type ReactNode} from "react";
import type {WorkbookOpenProgress} from "../browser-persistence/workbook-library-host";
import type {DisplayLanguageSetting} from "./display-language";
import {getUiStrings} from "./ui-messages";
import {MessageBanner} from "./WorkbookMessageBanner";
import {Button} from "./kit/Button";
import {Scrim} from "./kit/Scrim";
import {Spinner} from "./kit/Spinner";

const NAME_MARK = "\u0001";

/** Middle truncation: the stem shrinks with an ellipsis and the extension always stays visible. */
function FileName({name}: {name: string}) {
  const dot = name.lastIndexOf("."), split = dot > 0 ? dot : name.length;
  return <span title={name} className="inline-flex min-w-0 font-medium text-fg">
    <span className="truncate">{name.slice(0, split)}</span><span className="shrink-0">{name.slice(split)}</span>
  </span>;
}

/** Where the message area sits: over the grid's top edge. The frame lives outside the inert workspace, so it measures it. */
function useGridRegionBox(active: boolean) {
  const [box, setBox] = useState<{top: number; left: number; width: number} | null>(null);
  useLayoutEffect(() => {
    if (!active) return;
    const measure = () => {
      const region = document.querySelector('[data-testid="workbook-grid-region"]');
      if (!region) {setBox(null); return;}
      const rect = region.getBoundingClientRect();
      setBox(previous => previous && previous.top === rect.top && previous.left === rect.left && previous.width === rect.width
        ? previous : {top: rect.top, left: rect.left, width: rect.width});
    };
    measure();
    window.addEventListener("resize", measure);
    return () => window.removeEventListener("resize", measure);
  }, [active]);
  return active ? box : null;
}

/**
 * The workspace root is inert while a library operation runs. A file open also dims it and shows a compact notice
 * with Cancel; the notice, the dimming layer and the live status stay outside the inert root.
 */
export function WorkbookWorkspaceFrame({busy, progress, onCancel, displayLanguage, children}: {
  busy: boolean; progress: WorkbookOpenProgress | null; onCancel?: () => void;
  displayLanguage: DisplayLanguageSetting; children: ReactNode;
}) {
  const {t} = getUiStrings(displayLanguage);
  const root = useRef<HTMLDivElement>(null), cancel = useRef<HTMLButtonElement>(null), hadProgress = useRef(false);
  const showing = progress !== null, box = useGridRegionBox(showing);
  // Cancel takes focus when the notice appears. Escape cancels from anywhere while the open runs.
  useEffect(() => {
    if (showing) {hadProgress.current = true; cancel.current?.focus({preventScroll: true});}
  }, [showing]);
  useEffect(() => {
    if (!showing || !onCancel) return;
    const handle = (event: KeyboardEvent) => {
      if (event.key !== "Escape" || event.defaultPrevented) return;
      event.preventDefault(); event.stopPropagation(); onCancel();
    };
    document.addEventListener("keydown", handle, true);
    return () => document.removeEventListener("keydown", handle, true);
  }, [showing, onCancel]);
  // Once the open ended and the root is interactive again, focus returns to the grid like after a dismissed notice.
  useEffect(() => {
    if (showing || busy || !hadProgress.current) return;
    hadProgress.current = false;
    root.current?.querySelector<HTMLElement>('[data-testid="workbook-grid"]')?.focus();
  }, [showing, busy]);
  const stage = progress ? t(`fileOpen.${progress.stage}`) : "";
  const [before, after = ""] = progress ? t("fileOpen.opening", {name: NAME_MARK}).split(NAME_MARK) : [];
  return <>
    <div ref={root} className="h-screen overflow-hidden print:h-auto print:overflow-visible" data-testid="workbook-workspace-root" inert={busy}>
      {children}
    </div>
    {/* Changes only when the stage changes, so assistive technology is not interrupted by every phase. */}
    <div role="status" className="sr-only" data-testid="workbook-open-status">{progress ? t("fileOpen.progress", {name: progress.fileName, phase: stage}) : ""}</div>
    {progress ? <>
      <Scrim testId="workbook-open-lock" />
      <div className="pointer-events-none fixed z-(--layer-toast) flex justify-center px-4 pt-1 print:hidden" data-testid="workbook-open-notice-layer"
        style={box ? {top: box.top, left: box.left, width: box.width} : {top: 0, left: 0, right: 0}}>
        <div className="pointer-events-auto w-full max-w-[640px] overflow-hidden rounded-popover border border-border shadow-popover">
          <MessageBanner tone="info" role="note" testId="workbook-open-progress"
            actions={onCancel ? <>
              <Button ref={cancel} size="sm" variant="primary" aria-keyshortcuts="Escape" onClick={onCancel}>{t("fileOpen.cancel")}</Button>
              <kbd aria-hidden="true" className="text-caption text-fg-muted">Esc</kbd>
            </> : undefined}>
            <span aria-hidden="true" className="flex min-w-0 items-center gap-2">
              <Spinner />
              <span className="flex min-w-0 items-center gap-1">{before}<FileName name={progress.fileName} />{after}</span>
              <span className="shrink-0 text-fg-muted">{stage}</span>
            </span>
          </MessageBanner>
        </div>
      </div>
    </> : null}
  </>;
}
