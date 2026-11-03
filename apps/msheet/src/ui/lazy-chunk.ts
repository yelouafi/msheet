let retries = 0;

/**
 * The URL to import a lazily loaded chunk again after its load failed: WebKit never fetches a module URL whose load
 * failed again, even after a reload (kit/lazy-surface.tsx), so each retry adds a new query string. `builtChunk` is the
 * placeholder `__msheet_lazy_chunk__<source path>__`, which the production build replaces with that module's chunk,
 * relative to the chunk holding the call (vite.config.ts, `lazyChunkUrls`); pass the caller's `import.meta.url` as
 * `base`. Development servers serve a failed module again, so callers import normally there.
 */
export function retryChunkUrl(builtChunk: string, base: string): string {
  return new URL(`${builtChunk}?retry=${++retries}`, base).href;
}
