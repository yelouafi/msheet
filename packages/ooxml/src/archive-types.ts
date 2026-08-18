export const DEFAULT_OOXML_LIMITS = Object.freeze({
  maxCompressedBytes: 50 * 1024 * 1024,
  maxUncompressedBytes: 250 * 1024 * 1024,
  maxEntries: 10_000,
  maxPartBytes: 64 * 1024 * 1024,
});

export interface OoxmlLimits {
  maxCompressedBytes?: number;
  maxUncompressedBytes?: number;
  maxEntries?: number;
  maxPartBytes?: number;
}

export interface ResolvedOoxmlLimits {
  maxCompressedBytes: number;
  maxUncompressedBytes: number;
  maxEntries: number;
  maxPartBytes: number;
}

export interface OoxmlPackage {
  readonly parts: ReadonlyMap<string, Uint8Array>;
}

export type OoxmlArchiveErrorCode =
  | "invalid-archive"
  | "file-too-large"
  | "too-many-entries"
  | "unsafe-part-name"
  | "duplicate-part"
  | "encrypted-entry"
  | "unsupported-archive";

export class OoxmlArchiveError extends Error {
  public readonly cause: unknown;

  constructor(
    public readonly code: OoxmlArchiveErrorCode,
    message: string,
    public readonly partName?: string,
    options?: { cause?: unknown },
  ) {
    super(message);
    this.name = "OoxmlArchiveError";
    this.cause = options?.cause;
  }
}

export function resolveOoxmlLimits(
  limits: OoxmlLimits = {},
): ResolvedOoxmlLimits {
  const resolved = {
    ...DEFAULT_OOXML_LIMITS,
    ...limits,
  };

  for (const [name, value] of Object.entries(resolved)) {
    if (!Number.isSafeInteger(value) || value <= 0) {
      throw new RangeError(`${name} must be a positive safe integer.`);
    }
  }

  return resolved;
}
