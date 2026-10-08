/** Length-prefixed identities preserve arbitrary field IDs and member keys,
 * including separators and UTF-16 surrogate pairs. */
export function createPivotMemberId(parts: readonly {readonly fieldId: string; readonly itemKey: string}[]): string {
  return `pivot-member:${parts.map(({fieldId, itemKey}) => `${fieldId.length}:${fieldId}${itemKey.length}:${itemKey}`).join("|")}`;
}

/** Retired or host-provided opaque collapse IDs remain unchanged. Parse the
 * complete canonical identity before applying replacements; never partially
 * rewrite malformed data or interpret member values as field identities. */
export function remapPivotMemberFieldIds(memberId: string, fields: Readonly<Record<string, string>>): string {
  const prefix = "pivot-member:";
  if (!memberId.startsWith(prefix)) return memberId;
  let offset = prefix.length;
  const parts: {fieldId: string; itemKey: string}[] = [];
  const text = (): string | null => {
    const start = offset;
    while (offset < memberId.length && memberId.charCodeAt(offset) >= 48 && memberId.charCodeAt(offset) <= 57) offset++;
    if (offset === start || memberId[offset] !== ":") return null;
    const digits = memberId.slice(start, offset), length = Number(digits);
    if (!Number.isSafeInteger(length) || String(length) !== digits) return null;
    offset++;
    if (length > memberId.length - offset) return null;
    const value = memberId.slice(offset, offset + length);
    offset += length;
    return value;
  };
  while (offset < memberId.length) {
    const fieldId = text(), itemKey = fieldId === null ? null : text();
    if (fieldId === null || itemKey === null) return memberId;
    parts.push({fieldId, itemKey});
    if (offset === memberId.length) break;
    if (memberId[offset++] !== "|" || offset === memberId.length) return memberId;
  }
  let changed = false;
  for (const part of parts) if (Object.prototype.hasOwnProperty.call(fields, part.fieldId)) {
    const replacement = fields[part.fieldId]!;
    if (typeof replacement !== "string" || !replacement) throw new TypeError("Invalid Pivot member field replacement.");
    changed ||= replacement !== part.fieldId;
    part.fieldId = replacement;
  }
  return changed ? createPivotMemberId(parts) : memberId;
}
