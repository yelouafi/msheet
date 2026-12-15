import {readFile, writeFile} from "node:fs/promises";
const fixture = new URL("../fixtures/axis-formats.msheet.json", import.meta.url);
export const regeneratingAxisFixture = process.env.MSHEET_CORPUS_REGENERATE === "1";
export const readAxisFixture = () => readFile(fixture, "utf8");
export const writeAxisFixture = text => writeFile(fixture, text);
