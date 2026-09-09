interface ParsedExternalUrl {
  readonly href: string;
  readonly hostname: string;
  readonly pathname: string;
  readonly protocol: string;
}

type ExternalUrlConstructor = new (input: string) => ParsedExternalUrl;

function parseExternalUrl(value: string): ParsedExternalUrl | null {
  const UrlConstructor = (globalThis as unknown as {
    URL?: ExternalUrlConstructor;
  }).URL;
  if (!UrlConstructor) return null;
  try {
    return new UrlConstructor(value);
  } catch {
    return null;
  }
}

export function isSupportedExternalHyperlinkUrl(value: string): boolean {
  if (/\p{Cc}|\s/u.test(value)) return false;
  const parsed = parseExternalUrl(value);
  if (!parsed) return false;
  const protocol = parsed.protocol.toLowerCase();
  if (protocol === "http:" || protocol === "https:") {
    return parsed.hostname.length > 0;
  }
  return protocol === "mailto:" && /^[^@\s]+@[^@\s]+$/.test(parsed.pathname);
}

export function normalizeAuthoredHttpUrl(value: string):
  | { ok: true; value: string }
  | { ok: false; code: "invalidUrl" | "unsafeProtocol" } {
  const bareHostWithPort = /^(?:\[[^\]]+\]|[^:/?#\s]+):\d+(?:[/?#]|$)/.test(value);
  const explicitScheme = bareHostWithPort
    ? null
    : /^([a-z][a-z0-9+.-]*):/i.exec(value)?.[1]?.toLowerCase() ?? null;
  if (explicitScheme && explicitScheme !== "http" && explicitScheme !== "https") {
    return { ok: false, code: "unsafeProtocol" };
  }
  const normalized = explicitScheme ? value : `https://${value}`;
  const parsed = parseExternalUrl(normalized);
  if (
    !parsed
    || (parsed.protocol !== "http:" && parsed.protocol !== "https:")
    || !parsed.hostname
  ) {
    return { ok: false, code: "invalidUrl" };
  }
  return { ok: true, value: parsed.href };
}

