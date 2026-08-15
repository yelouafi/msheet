const MENU_FOCUSABLE_SELECTOR = [
  'button:not([disabled]):not([tabindex="-1"])',
  'input:not([disabled]):not([tabindex="-1"])',
  'select:not([disabled]):not([tabindex="-1"])',
  'textarea:not([disabled]):not([tabindex="-1"])',
  'a[href]:not([tabindex="-1"])',
  '[tabindex]:not([tabindex="-1"])',
].join(",");

function isFocusableElement(element: Element): element is HTMLElement {
  if (!(element instanceof HTMLElement)) return false;
  if (element.closest("[hidden]")) return false;
  if (element.getAttribute("aria-hidden") === "true") return false;
  if (element instanceof HTMLInputElement && element.type === "hidden") return false;
  return true;
}

export function getFocusableMenuElements(container: ParentNode): HTMLElement[] {
  return Array.from(container.querySelectorAll(MENU_FOCUSABLE_SELECTOR))
    .filter(isFocusableElement);
}

export function getOwnedMenuFocusableElements(ownerId: string): HTMLElement[] {
  if (typeof document === "undefined") return [];

  const surfaces = Array.from(
    document.querySelectorAll<HTMLElement>(`[data-menu-owned-by="${ownerId}"]`),
  );
  const seen = new Set<HTMLElement>();
  const focusable: HTMLElement[] = [];

  for (const surface of surfaces) {
    for (const element of getFocusableMenuElements(surface)) {
      if (seen.has(element)) continue;
      seen.add(element);
      focusable.push(element);
    }
  }

  return focusable;
}

export function focusMenuElement(element: HTMLElement | undefined): boolean {
  if (!element) return false;

  element.focus();
  if (typeof element.scrollIntoView === "function") {
    element.scrollIntoView({ block: "nearest" });
  }
  return true;
}

export function containOwnedMenuTabFocus(
  event: KeyboardEvent,
  ownerId: string,
): boolean {
  return containTabFocus(event, getOwnedMenuFocusableElements(ownerId));
}

export function containTabFocus(
  event: KeyboardEvent,
  focusable: readonly HTMLElement[],
): boolean {
  if (event.key !== "Tab") return false;
  if (focusable.length === 0) return false;

  const activeElement = document.activeElement instanceof HTMLElement
    ? document.activeElement
    : null;
  const activeIndex = activeElement ? focusable.indexOf(activeElement) : -1;
  const shouldWrapBackward = event.shiftKey && activeIndex <= 0;
  const shouldWrapForward =
    !event.shiftKey && activeIndex === focusable.length - 1;
  if (!shouldWrapBackward && !shouldWrapForward && activeIndex !== -1) {
    return false;
  }

  event.preventDefault();
  return focusMenuElement(
    event.shiftKey ? focusable[focusable.length - 1] : focusable[0],
  );
}

export function focusRelativeMenuElement(
  elements: HTMLElement[],
  current: HTMLElement | null,
  direction: -1 | 1,
): boolean {
  if (elements.length === 0) return false;

  const currentIndex = current ? elements.indexOf(current) : -1;
  const nextIndex = currentIndex === -1
    ? direction === 1 ? 0 : elements.length - 1
    : (currentIndex + direction + elements.length) % elements.length;

  return focusMenuElement(elements[nextIndex]);
}
