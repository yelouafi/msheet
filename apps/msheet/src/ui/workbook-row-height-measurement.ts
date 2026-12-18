import {createWorkbookRowHeightResolver, createWorkbookHeaderAutoFitResolver, type WorkbookTextMeasurementViewModel} from "@msheet/renderer";

/** Browser measurement effect. Styling and sizing decisions come from renderer. */
export function createWorkbookBrowserRowHeightResolver(document: Document) {
  return createWorkbookRowHeightResolver(createWorkbookBrowserTextMeasurementHost(document));
}

export function createWorkbookBrowserHeaderAutoFitResolver(document: Document) {
  return createWorkbookHeaderAutoFitResolver(createWorkbookBrowserTextMeasurementHost(document));
}

function createWorkbookBrowserTextMeasurementHost(document: Document) {
  return {
    yieldExecution: () => new Promise<void>(resolve => setTimeout(resolve, 0)),
    now: () => performance.now(),
    measureText(model: WorkbookTextMeasurementViewModel) {
      const element = document.createElement("div"), content = document.createElement("div");
      element.dataset.autofitMeasure = "true";
      element.dataset.availableWidth = String(model.availableTextWidth);
      element.dataset.wrapStyle = model.wrapStyle;
      Object.assign(element.style, model.style); Object.assign(content.style, model.contentStyle);
      if (model.segments) for (const segment of model.segments) {
        const span = document.createElement("span");
        span.textContent = segment.text; Object.assign(span.style, segment.style); content.appendChild(span);
      } else content.textContent = model.text;
      element.appendChild(content);
      try {document.body.appendChild(element); const rect = element.getBoundingClientRect(); return {width: rect.width, height: rect.height};}
      finally {element.remove();}
    },
  };
}
