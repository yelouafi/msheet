import {useLayoutEffect, useState, type RefObject} from "react";

/** DOM overflow and scroll mechanics for app-chrome tabs, independent of grid layout. */
export function useWorkbookSheetTabScroll(tabs: RefObject<HTMLDivElement | null>, activeSheetId: string, contentVersion: string) {
  const [availability, setAvailability] = useState({left: false, right: false});
  useLayoutEffect(() => {
    const element = tabs.current;
    if (!element) return;
    const update = () => {
      const left = element.scrollLeft > 1, right = element.scrollLeft + element.clientWidth < element.scrollWidth - 1;
      setAvailability(previous => previous.left === left && previous.right === right ? previous : {left, right});
    };
    const observer = typeof ResizeObserver === "undefined" ? null : new ResizeObserver(update);
    observer?.observe(element);
    for (const tab of element.children) observer?.observe(tab);
    element.addEventListener("scroll", update, {passive: true}); window.addEventListener("resize", update); update();
    return () => {observer?.disconnect(); element.removeEventListener("scroll", update); window.removeEventListener("resize", update);};
  }, [tabs, contentVersion]);
  useLayoutEffect(() => {
    const element = Array.from(tabs.current?.querySelectorAll<HTMLElement>('[role="tab"]') ?? []).find(tab => tab.dataset.sheetId === activeSheetId);
    element?.scrollIntoView?.({block: "nearest", inline: "nearest"});
  }, [tabs, activeSheetId, contentVersion]);
  return {...availability, scroll: (direction: "left" | "right") => {
    tabs.current?.scrollBy({left: direction === "left" ? -220 : 220, behavior: "smooth"});
  }};
}
