/** Node-only fixture IO, kept separate from the package's browser TypeScript environment. */
export const regeneratingCorpus: boolean;
export function readCorpusFile(name: string, suffix: "msheet" | "results"): Promise<string>;
export function writeCorpusFile(name: string, suffix: "msheet" | "results", text: string): Promise<void>;
export function existingCorpusFile(name: string, suffix: "msheet" | "results"): Promise<string | undefined>;
