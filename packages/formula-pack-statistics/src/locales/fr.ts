import type {
  FormulaFunctionLocaleBundle,
  FormulaFunctionLocaleEntry,
} from "@msheet/formula/function-locale-bundle";
import { FR_FORMULA_FUNCTION_LOCALE_BUNDLE } from "@msheet/formula/function-locales/fr";
import { STATISTICS_FORMULA_FUNCTION_SIGNATURES } from "../signatures";

const FR_DISPLAY_NAMES: Readonly<Record<string, string>> = {
  "PERCENTILE.EXC": "CENTILE.EXCLURE",
  "PERCENTILE.INC": "CENTILE.INCLURE",
  "PERCENTRANK.EXC": "RANG.POURCENTAGE.EXCLURE",
  "PERCENTRANK.INC": "RANG.POURCENTAGE.INCLURE",
  "QUARTILE.EXC": "QUARTILE.EXCLURE",
  "QUARTILE.INC": "QUARTILE.INCLURE",
  avedev: "ECART.MOYEN",
  "beta.dist": "LOI.BETA.N",
  "beta.inv": "BETA.INVERSE.N",
  betadist: "LOI.BETA",
  "binom.dist": "LOI.BINOMIALE.N",
  "binom.dist.range": "LOI.BINOMIALE.N.PLAGE",
  "binom.inv": "LOI.BINOMIALE.INVERSE",
  "chisq.dist": "LOI.KHIDEUX.N",
  "chisq.dist.rt": "LOI.KHIDEUX.DROITE",
  "chisq.inv": "LOI.KHIDEUX.INVERSE.N",
  "chisq.inv.rt": "LOI.KHIDEUX.INVERSE.DROITE",
  "chisq.test": "TEST.KHIDEUX",
  "confidence.norm": "INTERVALLE.CONFIANCE.NORMAL",
  "confidence.t": "INTERVALLE.CONFIANCE.STUDENT",
  correl: "COEFFICIENT.CORRELATION",
  covariance_p: "COVARIANCE.P",
  covariance_s: "COVARIANCE.S",
  devsq: "SOMME.CARRES.ECARTS",
  "expon.dist": "LOI.EXPONENTIELLE.N",
  "f.dist": "LOI.F.N",
  "f.dist.rt": "LOI.F.DROITE",
  "f.inv": "INVERSE.LOI.F.N",
  "f.inv.rt": "INVERSE.LOI.F.DROITE",
  "f.test": "TEST.F",
  fisher: "FISHER",
  fisherinv: "FISHER.INVERSE",
  forecast: "PREVISION.LINEAIRE",
  "forecast.ets": "PREVISION.ETS",
  "forecast.ets.confint": "PREVISION.ETS.INTERVALLE.CONFIANCE",
  "forecast.ets.seasonality": "PREVISION.ETS.SAISONNIERE",
  "forecast.ets.stat": "PREVISION.ETS.STAT",
  gamma: "GAMMA",
  "gamma.dist": "LOI.GAMMA.N",
  "gamma.inv": "LOI.GAMMA.INVERSE.N",
  gauss: "GAUSS",
  geomean: "MOYENNE.GEOMETRIQUE",
  growth: "CROISSANCE",
  harmean: "MOYENNE.HARMONIQUE",
  "hypgeom.dist": "LOI.HYPERGEOMETRIQUE.N",
  hypgeomdist: "LOI.HYPERGEOMETRIQUE",
  intercept: "ORDONNEE.ORIGINE",
  kurt: "KURTOSIS",
  linest: "DROITEREG",
  logest: "LOGREG",
  "lognorm.dist": "LOI.LOGNORMALE.N",
  "lognorm.inv": "LOI.LOGNORMALE.INVERSE.N",
  lognormdist: "LOI.LOGNORMALE",
  "mode.mult": "MODE.MULTIPLE",
  "negbinom.dist": "LOI.BINOMIALE.NEG.N",
  negbinomdist: "LOI.BINOMIALE.NEG",
  "norm.dist": "LOI.NORMALE.N",
  "norm.inv": "LOI.NORMALE.INVERSE.N",
  "norm.s.dist": "LOI.NORMALE.STANDARD.N",
  "norm.s.inv": "LOI.NORMALE.STANDARD.INVERSE.N",
  normsdist: "LOI.NORMALE.STANDARD",
  phi: "PHI",
  "poisson.dist": "LOI.POISSON.N",
  prob: "PROBABILITE",
  rsq: "COEFFICIENT.DETERMINATION",
  skew: "COEFFICIENT.ASYMETRIE",
  "skew.p": "COEFFICIENT.ASYMETRIE.P",
  slope: "PENTE",
  standardize: "CENTREE.REDUITE",
  stdev_p: "ECARTYPE.PEARSON",
  stdev_s: "ECARTYPE.STANDARD",
  stdeva: "STDEVA",
  stdevpa: "STDEVPA",
  steyx: "ERREUR.TYPE.XY",
  "t.dist": "LOI.STUDENT.N",
  "t.dist.2t": "LOI.STUDENT.BILATERALE",
  "t.dist.rt": "LOI.STUDENT.DROITE",
  "t.inv": "LOI.STUDENT.INVERSE.N",
  "t.inv.2t": "LOI.STUDENT.INVERSE.BILATERALE",
  "t.test": "TEST.STUDENT",
  tdist: "LOI.STUDENT",
  trend: "TENDANCE",
  trimmean: "MOYENNE.REDUITE",
  var_p: "VAR.P",
  var_s: "VAR.S",
  vara: "VARA",
  varpa: "VARPA",
  "weibull.dist": "LOI.WEIBULL.N",
  "z.test": "TEST.Z",
};

const FR_PARSE_NAMES: Readonly<Record<string, readonly string[]>> = {
  "forecast.ets.confint": ["PREVISION.ETS.CONFINT"],
  "forecast.ets.seasonality": ["PREVISION.ETS.CARACTERESAISONNIER"],
  stdev_p: ["ECARTYPEP"],
  stdev_s: ["ECARTYPE"],
  "z.test": ["Z.TEST"],
};

const FR_PARAMETER_LABELS: Readonly<Record<string, string>> = {
  aggregation: "agrégation",
  array: "matrice",
  array1: "matrice1",
  array2: "matrice2",
  confidence_level: "seuil_probabilité",
  const: "constante",
  data_completion: "saisie_semiautomatique_données",
  k: "k",
  known_x: "x_connus",
  known_y: "y_connus",
  mean: "moyenne",
  new_x: "x_nouveaux",
  number: "nombre",
  percent: "pourcentage",
  quart: "quartile",
  seasonality: "caractère_saisonnier",
  significance: "précision",
  standard_dev: "écart_type",
  statistic_type: "type_statistique",
  stats: "statistiques",
  target_date: "date_cible",
  timeline: "chronologie",
  value: "valeur",
  values: "valeurs",
  x: "x",
};

function uniqueStrings(values: readonly (string | undefined)[]): string[] {
  return Array.from(new Set(values.filter((value): value is string => Boolean(value))));
}

function localizeParameterId(parameterId: string): string {
  const directLabel = FR_PARAMETER_LABELS[parameterId];
  if (directLabel) return directLabel;

  const match = parameterId.match(/^(.*?)(\d+)$/);
  if (!match) return parameterId;

  const [, baseId, suffix] = match;
  const baseLabel = FR_PARAMETER_LABELS[baseId ?? ""];
  return baseLabel ? `${baseLabel}${suffix}` : parameterId;
}

function buildStatisticsLocaleFunctions(): Readonly<Record<string, FormulaFunctionLocaleEntry>> {
  return Object.fromEntries(
    Object.entries(STATISTICS_FORMULA_FUNCTION_SIGNATURES).map(([functionId, signature]) => {
      const baseEntry = FR_FORMULA_FUNCTION_LOCALE_BUNDLE.functions[functionId];
      const displayName = FR_DISPLAY_NAMES[functionId] ?? baseEntry?.displayName;
      const parseNames = uniqueStrings([
        ...(baseEntry?.parseNames ?? []),
        baseEntry?.displayName === displayName ? undefined : baseEntry?.displayName,
        ...(FR_PARSE_NAMES[functionId] ?? []),
      ]);

      return [
        functionId,
        {
          ...baseEntry,
          ...(displayName ? { displayName } : {}),
          ...(parseNames.length > 0 ? { parseNames } : {}),
          parameters: {
            ...Object.fromEntries(
              signature.parameters.map((parameter) => [
                parameter.id,
                localizeParameterId(parameter.id),
              ]),
            ),
            ...baseEntry?.parameters,
          },
        },
      ];
    }),
  );
}

export const FR_STATISTICS_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "fr",
  functions: buildStatisticsLocaleFunctions(),
};
