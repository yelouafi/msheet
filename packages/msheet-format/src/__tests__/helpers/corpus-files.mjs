import {readFile, writeFile} from "node:fs/promises";

export const regeneratingCorpus = process.env.MSHEET_CORPUS_REGENERATE === "1";
const fixtureUrl = (name, suffix) => new URL(`../golden-corpus/${name}.${suffix}.json`, import.meta.url);
export const readCorpusFile = (name, suffix) => readFile(fixtureUrl(name, suffix), "utf8");
export const writeCorpusFile = (name, suffix, text) => writeFile(fixtureUrl(name, suffix), text);
export async function existingCorpusFile(name, suffix) {
  try {return await readCorpusFile(name, suffix);}
  catch (error) {if (error.code === "ENOENT") return undefined; throw error;}
}
