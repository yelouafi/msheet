// Vitest setup file. DOM test files see the lazily loaded workspace surfaces already loaded, so they mount in the same
// render as an eager import would, like the app after its idle preload. Node-environment files never render the
// workspace and do not load them. First-open tests reset modules and mock the barrel to see the loading path
// (WorkbookWorkspace.lazy-surfaces.dom.test.tsx).
if (typeof document !== "undefined") {
  const {preloadWorkspaceSurfaces} = await import("../ui/workspace-surfaces");
  await preloadWorkspaceSurfaces();
}
export {};
