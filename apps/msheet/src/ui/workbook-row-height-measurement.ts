import {createWorkbookRowHeightResolver} from "@msheet/renderer";

/** Browser measurement effect. Styling and sizing decisions come from renderer. */
export function createWorkbookBrowserRowHeightResolver(document: Document) {
  return createWorkbookRowHeightResolver({
    yieldExecution: () => new Promise(resolve => setTimeout(resolve, 0)),
    measureText(model) {
      const element = document.createElement("div"), content = document.createElement("div");
      element.dataset.autofitMeasure = "true";
      element.dataset.availableWidth = String(model.availableTextWidth);
      element.dataset.wrapStyle = model.wrapStyle;
      Object.assign(element.style, model.style); Object.assign(content.style, model.contentStyle);
      content.textContent = model.text; element.appendChild(content);
      try {document.body.appendChild(element); return {height: element.getBoundingClientRect().height};}
      finally {element.remove();}
    },
  });
}
