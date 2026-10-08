import {useEffect, useRef, useState, type KeyboardEvent} from "react";

/** Shared positioning and Escape handling for toolbar details popups. */
export function useDetailsPopup(panelWidth: number) {
  const root = useRef<HTMLDetailsElement>(null);
  const [position, setPosition] = useState<{left: number; maxHeight?: number}>({left: 0});
  const measure = () => {
    if (!root.current?.open) return;
    const rect = root.current.getBoundingClientRect(), width = Math.min(panelWidth, window.innerWidth * .85);
    setPosition({left: Math.max(-rect.left, Math.min(0, window.innerWidth - rect.left - width - 8)),
      maxHeight: Math.max(120, window.innerHeight - rect.bottom - 16)});
  };
  useEffect(() => {window.addEventListener("resize", measure); return () => window.removeEventListener("resize", measure);}, [panelWidth]);
  const onKeyDown = (event: KeyboardEvent<HTMLDetailsElement>) => {
    if (event.key === "Escape") {event.preventDefault(); if (root.current) {root.current.open = false; root.current.querySelector("summary")?.focus();}}
  };
  return {root, ...position, measure, onKeyDown};
}
