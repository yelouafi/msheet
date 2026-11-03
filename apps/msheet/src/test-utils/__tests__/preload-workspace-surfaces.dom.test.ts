// @vitest-environment jsdom
import {expect, it} from "vitest";
import "../preload-workspace-surfaces";
import {workspaceSurfaces} from "../../ui/workspace-surfaces";

it("starts DOM test files with every lazy workspace surface loaded", async () => {
  const entries = Object.values(workspaceSurfaces);
  expect(entries).toHaveLength(11);
  // A loaded surface settles at once; one still loading would lose the race to an already resolved promise.
  const states = await Promise.all(entries.map(entry => Promise.race([entry.preload().then(() => "loaded"), Promise.resolve().then(() => "loading")])));
  expect(states).toEqual(Array(11).fill("loaded"));
});
