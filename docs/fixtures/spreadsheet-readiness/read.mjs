import {readFileSync} from "node:fs";
import {URL as FileURL} from "node:url";

// Node-only fixture IO; declarations keep Node types out of browser packages.
export const contactsCsv = readFileSync(new FileURL("./contacts.csv", import.meta.url), "utf8");
export const typesXlsx = new Uint8Array(readFileSync(new FileURL("./types.xlsx", import.meta.url)));
export const functionsXlsx = new Uint8Array(readFileSync(new FileURL("./functions.xlsx", import.meta.url)));
