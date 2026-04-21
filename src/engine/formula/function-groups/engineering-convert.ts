import type { CellValue } from "../../core/types";
import type {
  FormulaFunctionDefinition,
  FormulaFunctionParameter,
} from "../function-definition";
import { SpreadsheetError, ErrorType } from "../../core/errors";
import {
  createVectorizedFunctionImplementation,
  type VectorizedFormulaFunctionArgument,
} from "../function-runner";

type ConvertEvalContext = Parameters<FormulaFunctionDefinition["impl"]>[1];
type ConvertFunctionBase = Omit<FormulaFunctionDefinition, "impl" | "parameters">;

function defineVectorizedConvertFunction(
  definition: ConvertFunctionBase & {
    parameters?: readonly FormulaFunctionParameter[];
    propagateErrors?: boolean;
  },
  implementation: (
    args: readonly VectorizedFormulaFunctionArgument[],
    ctx: ConvertEvalContext,
  ) => CellValue,
): FormulaFunctionDefinition {
  const { parameters = [], propagateErrors, ...baseDefinition } = definition;
  return {
    ...baseDefinition,
    parameters,
    impl: createVectorizedFunctionImplementation({
      parameters,
      propagateErrors,
      implementation: (args, ctx) => implementation(args, ctx as ConvertEvalContext),
    }),
  };
}

// ---------------------------------------------------------------------------
// Unit catalog
// ---------------------------------------------------------------------------

type Category =
  | "mass"
  | "length"
  | "time"
  | "pressure"
  | "force"
  | "energy"
  | "power"
  | "magnetism"
  | "temperature"
  | "volume"
  | "area"
  | "information"
  | "speed";

interface UnitEntry {
  category: Category;
  /** Factor to convert a value in this unit to its category base unit. */
  factor: number;
  /** If true, unit is affine temperature — use temperature converters, not factor. */
  isTemperature?: boolean;
  /** If true, this unit does not accept metric prefixes (e.g. temperature, compound volume). */
  disallowPrefix?: boolean;
}

const LY = 9.4607304725808e15;
const MI = 1609.344;
const NMI = 1852;
const YD = 0.9144;
const FT = 0.3048;
const IN_M = 0.0254;

const UNIT_TABLE: Record<string, UnitEntry> = {
  // Mass (kg)
  g: { category: "mass", factor: 0.001 },
  kg: { category: "mass", factor: 1 },
  mg: { category: "mass", factor: 1e-6 },
  sg: { category: "mass", factor: 14.59390294 },
  lbm: { category: "mass", factor: 0.45359237 },
  u: { category: "mass", factor: 1.66053886e-27 },
  ozm: { category: "mass", factor: 0.028349523125 },
  grain: { category: "mass", factor: 6.479891e-5, disallowPrefix: true },
  stone: { category: "mass", factor: 6.35029318, disallowPrefix: true },
  cwt: { category: "mass", factor: 45.359237, disallowPrefix: true },
  shweight: { category: "mass", factor: 45.359237, disallowPrefix: true },
  uk_cwt: { category: "mass", factor: 50.80234544, disallowPrefix: true },
  lcwt: { category: "mass", factor: 50.80234544, disallowPrefix: true },
  hweight: { category: "mass", factor: 50.80234544, disallowPrefix: true },
  ton: { category: "mass", factor: 907.18474, disallowPrefix: true },
  uk_ton: { category: "mass", factor: 1016.0469088, disallowPrefix: true },
  LTON: { category: "mass", factor: 1016.0469088, disallowPrefix: true },
  brton: { category: "mass", factor: 1016.0469088, disallowPrefix: true },

  // Length (m)
  m: { category: "length", factor: 1 },
  mi: { category: "length", factor: MI },
  Nmi: { category: "length", factor: NMI },
  in: { category: "length", factor: IN_M },
  ft: { category: "length", factor: FT },
  yd: { category: "length", factor: YD },
  ang: { category: "length", factor: 1e-10 },
  ell: { category: "length", factor: 1.143 },
  ly: { category: "length", factor: LY },
  parsec: { category: "length", factor: 3.0856775814913673e16 },
  pc: { category: "length", factor: 3.0856775814913673e16 },
  Pica: { category: "length", factor: 0.00035277777777777776 },
  Picapt: { category: "length", factor: 0.00035277777777777776 },
  pica: { category: "length", factor: IN_M / 6, disallowPrefix: true },
  survey_mi: { category: "length", factor: 1609.347218694438 },

  // Time (s)
  yr: { category: "time", factor: 31557600 },
  day: { category: "time", factor: 86400 },
  d: { category: "time", factor: 86400 },
  hr: { category: "time", factor: 3600 },
  mn: { category: "time", factor: 60 },
  min: { category: "time", factor: 60 },
  sec: { category: "time", factor: 1 },
  s: { category: "time", factor: 1 },

  // Pressure (Pa)
  Pa: { category: "pressure", factor: 1 },
  p: { category: "pressure", factor: 1 },
  atm: { category: "pressure", factor: 101325 },
  at: { category: "pressure", factor: 101325 },
  mmHg: { category: "pressure", factor: 133.322387415 },
  psi: { category: "pressure", factor: 6894.75729316836 },
  Torr: { category: "pressure", factor: 133.32236842105263 },

  // Force (N)
  N: { category: "force", factor: 1 },
  dyn: { category: "force", factor: 1e-5 },
  dy: { category: "force", factor: 1e-5 },
  lbf: { category: "force", factor: 4.4482216152605 },
  pond: { category: "force", factor: 0.00980665 },

  // Energy (J)
  J: { category: "energy", factor: 1 },
  e: { category: "energy", factor: 1e-7 },
  c: { category: "energy", factor: 4.184 },
  cal: { category: "energy", factor: 4.1868 },
  eV: { category: "energy", factor: 1.60217653e-19 },
  ev: { category: "energy", factor: 1.60217653e-19 },
  HPh: { category: "energy", factor: 2684519.537696172 },
  hh: { category: "energy", factor: 2684519.537696172 },
  Wh: { category: "energy", factor: 3600 },
  wh: { category: "energy", factor: 3600 },
  flb: { category: "energy", factor: 1.3558179483314004 },
  BTU: { category: "energy", factor: 1055.05585262 },
  btu: { category: "energy", factor: 1055.05585262 },

  // Power (W)
  W: { category: "power", factor: 1 },
  w: { category: "power", factor: 1 },
  HP: { category: "power", factor: 745.69987158227022 },
  h: { category: "power", factor: 745.69987158227022 },
  PS: { category: "power", factor: 735.49875 },

  // Magnetism (T)
  T: { category: "magnetism", factor: 1 },
  ga: { category: "magnetism", factor: 1e-4 },

  // Temperature — affine, disallow prefixes
  C: { category: "temperature", factor: 1, isTemperature: true, disallowPrefix: true },
  cel: { category: "temperature", factor: 1, isTemperature: true, disallowPrefix: true },
  F: { category: "temperature", factor: 1, isTemperature: true, disallowPrefix: true },
  fah: { category: "temperature", factor: 1, isTemperature: true, disallowPrefix: true },
  K: { category: "temperature", factor: 1, isTemperature: true, disallowPrefix: true },
  kel: { category: "temperature", factor: 1, isTemperature: true, disallowPrefix: true },
  Rank: { category: "temperature", factor: 1, isTemperature: true, disallowPrefix: true },
  Reau: { category: "temperature", factor: 1, isTemperature: true, disallowPrefix: true },

  // Volume (m^3)
  tsp: { category: "volume", factor: 4.92892159375e-6 },
  tspm: { category: "volume", factor: 5e-6 },
  tbs: { category: "volume", factor: 1.47867647813e-5 },
  oz: { category: "volume", factor: 2.95735295625e-5 },
  cup: { category: "volume", factor: 2.365882365e-4 },
  pt: { category: "volume", factor: 4.73176473e-4 },
  us_pt: { category: "volume", factor: 4.73176473e-4 },
  uk_pt: { category: "volume", factor: 5.6826125e-4 },
  qt: { category: "volume", factor: 9.46352946e-4 },
  uk_qt: { category: "volume", factor: 1.1365225e-3 },
  gal: { category: "volume", factor: 3.785411784e-3 },
  uk_gal: { category: "volume", factor: 4.54609e-3 },
  l: { category: "volume", factor: 0.001 },
  L: { category: "volume", factor: 0.001 },
  lt: { category: "volume", factor: 0.001 },
  ang3: { category: "volume", factor: 1e-30, disallowPrefix: true },
  "ang^3": { category: "volume", factor: 1e-30, disallowPrefix: true },
  barrel: { category: "volume", factor: 0.158987294928 },
  bushel: { category: "volume", factor: 0.03523907016688 },
  ft3: { category: "volume", factor: Math.pow(FT, 3), disallowPrefix: true },
  "ft^3": { category: "volume", factor: Math.pow(FT, 3), disallowPrefix: true },
  in3: { category: "volume", factor: Math.pow(IN_M, 3), disallowPrefix: true },
  "in^3": { category: "volume", factor: Math.pow(IN_M, 3), disallowPrefix: true },
  ly3: { category: "volume", factor: Math.pow(LY, 3), disallowPrefix: true },
  "ly^3": { category: "volume", factor: Math.pow(LY, 3), disallowPrefix: true },
  m3: { category: "volume", factor: 1, disallowPrefix: true },
  "m^3": { category: "volume", factor: 1, disallowPrefix: true },
  mi3: { category: "volume", factor: Math.pow(MI, 3), disallowPrefix: true },
  "mi^3": { category: "volume", factor: Math.pow(MI, 3), disallowPrefix: true },
  yd3: { category: "volume", factor: Math.pow(YD, 3), disallowPrefix: true },
  "yd^3": { category: "volume", factor: Math.pow(YD, 3), disallowPrefix: true },
  Nmi3: { category: "volume", factor: Math.pow(NMI, 3), disallowPrefix: true },
  "Nmi^3": { category: "volume", factor: Math.pow(NMI, 3), disallowPrefix: true },

  // Area (m^2)
  ar: { category: "area", factor: 100 },
  uk_acre: { category: "area", factor: 4046.8564224 },
  us_acre: { category: "area", factor: 4046.87260987 },
  ha: { category: "area", factor: 10000 },
  Morgen: { category: "area", factor: 2500 },
  m2: { category: "area", factor: 1, disallowPrefix: true },
  "m^2": { category: "area", factor: 1, disallowPrefix: true },
  mi2: { category: "area", factor: Math.pow(MI, 2), disallowPrefix: true },
  "mi^2": { category: "area", factor: Math.pow(MI, 2), disallowPrefix: true },
  Nmi2: { category: "area", factor: Math.pow(NMI, 2), disallowPrefix: true },
  "Nmi^2": { category: "area", factor: Math.pow(NMI, 2), disallowPrefix: true },
  in2: { category: "area", factor: Math.pow(IN_M, 2), disallowPrefix: true },
  "in^2": { category: "area", factor: Math.pow(IN_M, 2), disallowPrefix: true },
  ft2: { category: "area", factor: Math.pow(FT, 2), disallowPrefix: true },
  "ft^2": { category: "area", factor: Math.pow(FT, 2), disallowPrefix: true },
  yd2: { category: "area", factor: Math.pow(YD, 2), disallowPrefix: true },
  "yd^2": { category: "area", factor: Math.pow(YD, 2), disallowPrefix: true },
  ly2: { category: "area", factor: Math.pow(LY, 2), disallowPrefix: true },
  "ly^2": { category: "area", factor: Math.pow(LY, 2), disallowPrefix: true },

  // Information (bit)
  bit: { category: "information", factor: 1 },
  byte: { category: "information", factor: 8 },

  // Speed (m/s)
  admkn: { category: "speed", factor: 0.514773333 },
  kn: { category: "speed", factor: 0.5144444444 },
  "m/h": { category: "speed", factor: 1 / 3600 },
  "m/hr": { category: "speed", factor: 1 / 3600 },
  mph: { category: "speed", factor: 0.44704 },
  "m/s": { category: "speed", factor: 1 },
  "m/sec": { category: "speed", factor: 1 },
};

// ---------------------------------------------------------------------------
// Prefixes
// ---------------------------------------------------------------------------

const DECIMAL_PREFIXES: Record<string, number> = {
  Y: 1e24,
  Z: 1e21,
  E: 1e18,
  P: 1e15,
  T: 1e12,
  G: 1e9,
  M: 1e6,
  k: 1e3,
  h: 1e2,
  e: 1e1,
  da: 1e1,
  d: 1e-1,
  c: 1e-2,
  m: 1e-3,
  u: 1e-6,
  n: 1e-9,
  p: 1e-12,
  f: 1e-15,
  a: 1e-18,
  z: 1e-21,
  y: 1e-24,
};

const BINARY_PREFIXES: Record<string, number> = {
  Yi: Math.pow(2, 80),
  Zi: Math.pow(2, 70),
  Ei: Math.pow(2, 60),
  Pi: Math.pow(2, 50),
  Ti: Math.pow(2, 40),
  Gi: Math.pow(2, 30),
  Mi: Math.pow(2, 20),
  ki: Math.pow(2, 10),
};

// ---------------------------------------------------------------------------
// Unit resolution
// ---------------------------------------------------------------------------

interface ResolvedUnit {
  entry: UnitEntry;
  /** Prefix multiplier applied (1 when no prefix). */
  prefixMultiplier: number;
  /** The original unit code (excluding prefix) that was matched. */
  baseCode: string;
}

/**
 * Resolve a unit code to its catalog entry plus an optional prefix multiplier.
 * Returns null when the code is not recognized.
 *
 * Resolution order:
 *   1. Direct lookup against the unit table (wins over prefix splitting).
 *   2. Try stripping a 2-char then 1-char prefix, checking binary prefixes for
 *      information units.
 *
 * Units marked with `disallowPrefix` (temperature, compound area/volume) reject
 * prefix-stripped matches.
 */
function resolveUnit(code: string): ResolvedUnit | null {
  // Direct lookup first.
  const direct = UNIT_TABLE[code];
  if (direct) {
    return { entry: direct, prefixMultiplier: 1, baseCode: code };
  }

  // Try binary prefix (2-char, e.g. "ki") — primarily for information units
  // but Excel accepts them broadly. Also handles decimal 2-char "da".
  if (code.length > 2) {
    const head2 = code.slice(0, 2);
    const rest2 = code.slice(2);
    const binary = BINARY_PREFIXES[head2];
    if (binary !== undefined) {
      const entry = UNIT_TABLE[rest2];
      if (entry && !entry.disallowPrefix) {
        return { entry, prefixMultiplier: binary, baseCode: rest2 };
      }
    }
    if (head2 === "da") {
      const entry = UNIT_TABLE[rest2];
      if (entry && !entry.disallowPrefix) {
        return { entry, prefixMultiplier: 10, baseCode: rest2 };
      }
    }
  }

  // Try single-character decimal prefix.
  if (code.length > 1) {
    const head1 = code.slice(0, 1);
    const rest1 = code.slice(1);
    const decimal = DECIMAL_PREFIXES[head1];
    if (decimal !== undefined && head1 !== "da") {
      const entry = UNIT_TABLE[rest1];
      if (entry && !entry.disallowPrefix) {
        return { entry, prefixMultiplier: decimal, baseCode: rest1 };
      }
    }
  }

  return null;
}

// ---------------------------------------------------------------------------
// Temperature conversions
// ---------------------------------------------------------------------------

function toCelsius(code: string, value: number): number | null {
  switch (code) {
    case "C":
    case "cel":
      return value;
    case "F":
    case "fah":
      return ((value - 32) * 5) / 9;
    case "K":
    case "kel":
      return value - 273.15;
    case "Rank":
      return ((value - 491.67) * 5) / 9;
    case "Reau":
      return (value * 5) / 4;
    default:
      return null;
  }
}

function fromCelsius(code: string, celsius: number): number | null {
  switch (code) {
    case "C":
    case "cel":
      return celsius;
    case "F":
    case "fah":
      return (celsius * 9) / 5 + 32;
    case "K":
    case "kel":
      return celsius + 273.15;
    case "Rank":
      return (celsius * 9) / 5 + 491.67;
    case "Reau":
      return (celsius * 4) / 5;
    default:
      return null;
  }
}

// ---------------------------------------------------------------------------
// CONVERT implementation
// ---------------------------------------------------------------------------

function convertScalar(
  value: number,
  fromUnitCell: CellValue,
  toUnitCell: CellValue,
  ctx: ConvertEvalContext,
): CellValue {
  if (typeof fromUnitCell !== "string" || typeof toUnitCell !== "string") {
    return new SpreadsheetError(ErrorType.VALUE);
  }

  const fromUnit = fromUnitCell;
  const toUnit = toUnitCell;

  const fromResolved = resolveUnit(fromUnit);
  const toResolved = resolveUnit(toUnit);
  if (!fromResolved || !toResolved) {
    return new SpreadsheetError(ErrorType.NA);
  }

  if (fromResolved.entry.category !== toResolved.entry.category) {
    return new SpreadsheetError(ErrorType.NA);
  }

  // Temperature: affine, no prefixes allowed (enforced by disallowPrefix).
  if (fromResolved.entry.isTemperature) {
    // Temperature units never accept prefix matches (disallowPrefix), so
    // prefixMultiplier here is always 1 via direct lookup.
    const celsius = toCelsius(fromResolved.baseCode, value);
    if (celsius === null) return new SpreadsheetError(ErrorType.NA);
    const result = fromCelsius(toResolved.baseCode, celsius);
    if (result === null) return new SpreadsheetError(ErrorType.NA);
    if (!Number.isFinite(result)) return new SpreadsheetError(ErrorType.NUM);
    return ctx.numeric.fromNumber(result);
  }

  const fromFactor = fromResolved.entry.factor * fromResolved.prefixMultiplier;
  const toFactor = toResolved.entry.factor * toResolved.prefixMultiplier;

  if (toFactor === 0) return new SpreadsheetError(ErrorType.NA);

  const result = (value * fromFactor) / toFactor;
  if (!Number.isFinite(result)) return new SpreadsheetError(ErrorType.NUM);
  return ctx.numeric.fromNumber(result);
}

export const ENGINEERING_CONVERT_FUNCTIONS: FormulaFunctionDefinition[] = [
  defineVectorizedConvertFunction(
    {
      id: "convert",
      canonicalName: "CONVERT",
      category: "engineering",
      localizedNames: {
        en: ["CONVERT"],
        fr: ["CONVERT"],
      },
      parameters: [
        { kind: "approx-number" },
        { kind: "scalar" },
        { kind: "scalar" },
      ],
    },
    ([value, fromUnit, toUnit], ctx) => convertScalar(
      value as number,
      fromUnit as CellValue,
      toUnit as CellValue,
      ctx,
    ),
  ),
];
