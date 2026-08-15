import type {
  FormulaFunctionLocaleBundle,
  FormulaFunctionLocaleEntry,
} from "@msheet/formula/function-locale-bundle";
import { FINANCIAL_FORMULA_FUNCTION_SIGNATURES } from "../signatures";

const FR_DISPLAY_NAMES: Readonly<Record<string, string>> = {
  accrint: "INTERET.ACC",
  accrintm: "INTERET.ACC.MAT",
  amordegrc: "AMORDEGRC",
  amorlinc: "AMORLINC",
  coupdaybs: "NB.JOURS.COUPON.PREC",
  coupdays: "NB.JOURS.COUPONS",
  coupdaysnc: "NB.JOURS.COUPON.SUIV",
  coupncd: "DATE.COUPON.SUIV",
  coupnum: "NB.COUPONS",
  couppcd: "DATE.COUPON.PREC",
  cumipmt: "CUMUL.INTER",
  cumprinc: "CUMUL.PRINCPER",
  db: "DB",
  ddb: "DDB",
  disc: "TAUX.ESCOMPTE",
  dollarde: "CTRAV",
  dollarfr: "FRACLIGNE",
  duration: "DUREE",
  effect: "TAUX.EFFECTIF",
  fv: "VC",
  fvschedule: "VC.PAIEMENTS",
  intrate: "TAUX.INTERET",
  ipmt: "INTPER",
  irr: "TRI",
  ispmt: "ISPMT",
  mduration: "DUREE.MODIFIEE",
  mirr: "TRIM",
  nominal: "TAUX.NOMINAL",
  nper: "NPM",
  npv: "VAN",
  oddfprice: "PRIX.PCOUPON.IRREG",
  oddfyield: "REND.PCOUPON.IRREG",
  oddlprice: "PRIX.DCOUPON.IRREG",
  oddlyield: "REND.DCOUPON.IRREG",
  pduration: "PDUREE",
  pmt: "VPM",
  ppmt: "PRINCPER",
  price: "PRIX.TITRE",
  pricedisc: "VALEUR.ENCAISSEMENT",
  pricemat: "PRIX.TITRE.ECHEANCE",
  pv: "VA",
  rate: "TAUX",
  received: "VALEUR.ENCAISSEMENT",
  rri: "TAUX.INT.EQUIV",
  sln: "AMORLIN",
  syd: "SYD",
  tbilleq: "TAUX.ESCOMPTE.R",
  tbillprice: "PRIX.BON.TRESOR",
  tbillyield: "RENDEMENT.BON.TRESOR",
  vdb: "VDB",
  xirr: "TRI.PAIEMENTS",
  xnpv: "VAN.PAIEMENTS",
  "yield": "RENDEMENT.TITRE",
  yielddisc: "RENDEMENT.SIMPLE",
  yieldmat: "RENDEMENT.TITRE.ECHEANCE",
};

const FR_PARAMETER_LABELS: Readonly<Record<string, string>> = {
  basis: "base",
  calc_method: "methode_calcul",
  cost: "cout",
  coupon: "coupon",
  date_purchased: "date_achat",
  dates: "dates",
  decimal_dollar: "prix_decimal",
  discount: "escompte",
  effect_rate: "taux_effectif",
  end_period: "periode_fin",
  factor: "facteur",
  finance_rate: "taux_financement",
  first_coupon: "premier_coupon",
  first_interest: "premier_interet",
  first_period: "premiere_periode",
  fraction: "fraction",
  fractional_dollar: "prix_fraction",
  frequency: "frequence",
  fv: "vc",
  guess: "estimation",
  investment: "investissement",
  issue: "emission",
  last_interest: "dernier_interet",
  life: "duree",
  maturity: "echeance",
  month: "mois",
  nominal_rate: "taux_nominal",
  no_switch: "sans_basculement",
  nper: "npm",
  npery: "nb_periodes",
  par: "nominal",
  per: "periode",
  period: "periode",
  pmt: "vpm",
  pr: "prix",
  principal: "capital",
  pv: "va",
  rate: "taux",
  redemption: "remboursement",
  reinvest_rate: "taux_reinvestissement",
  salvage: "valeur_residuelle",
  schedule: "echeancier",
  settlement: "liquidation",
  start_period: "periode_debut",
  type: "type",
  value1: "valeur1",
  value2: "valeur2",
  values: "valeurs",
  yld: "rendement",
};

function localizeParameterId(parameterId: string): string {
  return FR_PARAMETER_LABELS[parameterId] ?? parameterId;
}

function buildFinancialLocaleFunctions(): Readonly<Record<string, FormulaFunctionLocaleEntry>> {
  return Object.fromEntries(
    Object.entries(FINANCIAL_FORMULA_FUNCTION_SIGNATURES).map(([functionId, signature]) => {
      const displayName = FR_DISPLAY_NAMES[functionId];
      return [
        functionId,
        {
          ...(displayName ? { displayName } : {}),
          parameters: Object.fromEntries(
            signature.parameters.map((parameter) => [
              parameter.id,
              localizeParameterId(parameter.id),
            ]),
          ),
        },
      ];
    }),
  );
}

export const FR_FINANCIAL_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "fr",
  functions: buildFinancialLocaleFunctions(),
};
