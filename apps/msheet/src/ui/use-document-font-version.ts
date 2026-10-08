import { useEffect, useState } from "react";

function subscribeToDocumentFonts(onChange: () => void): () => void {
  if (typeof document === "undefined" || !("fonts" in document)) {
    return () => {};
  }

  const fontFaceSet = document.fonts;
  let active = true;

  const notify = () => {
    if (!active) return;
    onChange();
  };

  // Some browser hosts resolve readiness without a loadingdone event. Capture
  // the new readiness promise for every loading cycle, not just initial mount.
  const awaitReady = () => {void fontFaceSet.ready.then(notify).catch(() => {});};
  awaitReady();
  fontFaceSet.addEventListener?.("loading", awaitReady);
  fontFaceSet.addEventListener?.("loadingdone", notify);
  fontFaceSet.addEventListener?.("loadingerror", notify);

  return () => {
    active = false;
    fontFaceSet.removeEventListener?.("loading", awaitReady);
    fontFaceSet.removeEventListener?.("loadingdone", notify);
    fontFaceSet.removeEventListener?.("loadingerror", notify);
  };
}

export function useDocumentFontVersion(): number {
  const [fontVersion, setFontVersion] = useState(0);

  useEffect(() => {
    return subscribeToDocumentFonts(() => {
      setFontVersion((current) => current + 1);
    });
  }, []);

  return fontVersion;
}
