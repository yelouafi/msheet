export function isSafeHyperlinkUrl(value: string): boolean {
  if (/\p{Cc}|\s/u.test(value)) return false;
  try {
    const parsed = new URL(value);
    const protocol = parsed.protocol.toLowerCase();
    if (protocol === "http:" || protocol === "https:") {
      return Boolean(parsed.hostname);
    }
    return protocol === "mailto:" && /^[^@\s]+@[^@\s]+$/.test(parsed.pathname);
  } catch {
    return false;
  }
}

export function openSafeHyperlinkUrl(
  value: string,
  openWindow: typeof window.open = window.open.bind(window),
): boolean {
  if (!isSafeHyperlinkUrl(value)) return false;
  const opened = openWindow(value, "_blank", "noopener,noreferrer");
  if (opened) opened.opener = null;
  return true;
}

