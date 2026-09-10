import {resolve} from "node:path";

/** Serve the normal production entry and assets without development imports. */
export async function startCompiledWorkbookServer() {
  const dist = resolve(import.meta.dir, "../../dist");
  const index = Bun.file(resolve(dist, "index.html"));
  if (!await index.exists()) throw Error("Run npm --workspace @msheet/app run build first.");
  const server = Bun.serve({hostname: "127.0.0.1", port: 0, async fetch(request) {
    const path = new URL(request.url).pathname;
    if (path === "/") return new Response(index, {headers: {"content-type": "text/html"}});
    if (!/^\/assets\/[^/]+$/.test(path)) return new Response("Not found", {status: 404});
    const asset = Bun.file(resolve(dist, path.slice(1)));
    return await asset.exists() ? new Response(asset) : new Response("Not found", {status: 404});
  }});
  return {server, origin: `http://127.0.0.1:${server.port}`};
}
