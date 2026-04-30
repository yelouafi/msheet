/**
 * Pure coupon-schedule primitives shared by COUPDAYBS, COUPDAYS, COUPDAYSNC,
 * COUPNCD, COUPNUM, COUPPCD, DURATION, MDURATION (batch 36) and reused by
 * pricing / yield / accrual functions (batch 39).
 *
 * Self-contained: only uses the platform Date type. No spreadsheet-engine
 * types, no numeric backend. Everything works in UTC so callers building
 * Dates with `Date.UTC(...)` stay consistent.
 *
 * Coupon schedule model (MS): we roll backward from maturity at the requested
 * frequency (1, 2, or 4 coupons/yr), preserving the maturity's day-of-month
 * under end-of-month clamping. The previous coupon is the last roll on or
 * before settlement; the next coupon is one period forward from it.
 */

const MILLISECONDS_PER_DAY = 24 * 60 * 60 * 1000;

function daysInUtcMonth(year: number, month0: number): number {
  // Day 0 of next month = last day of current month under UTC arithmetic.
  return new Date(Date.UTC(year, month0 + 1, 0)).getUTCDate();
}

/**
 * Subtract `months` from `date` preserving end-of-month semantics: if the
 * target month is shorter than `date`'s day-of-month, clamp to the target
 * month's last day. Positive `months` subtracts; negative adds.
 */
export function rollMonthBackward(date: Date, months: number): Date {
  const year = date.getUTCFullYear();
  const month0 = date.getUTCMonth();
  const day = date.getUTCDate();
  const targetMonth0 = month0 - months;
  const targetYear = year + Math.floor(targetMonth0 / 12);
  const normalizedMonth0 = ((targetMonth0 % 12) + 12) % 12;
  const maxDay = daysInUtcMonth(targetYear, normalizedMonth0);
  return new Date(Date.UTC(targetYear, normalizedMonth0, Math.min(day, maxDay)));
}

function monthsPerPeriod(frequency: number): number {
  return 12 / frequency;
}

/**
 * Most recent coupon date on or before `settlement`, rolled backward from
 * `maturity`. We always compute from the original maturity (not iteratively
 * from the previous roll) so the original day-of-month is preserved and only
 * clamped once per period, matching Excel.
 */
export function getPreviousCouponDate(
  settlement: Date,
  maturity: Date,
  frequency: number,
): Date {
  const step = monthsPerPeriod(frequency);
  let k = 0;
  // Increase k until rolling maturity back k periods lands on or before settlement.
  // maturity > settlement (caller validated), so start at k=0 which is > settlement
  // and step until we cross.
  let candidate = maturity;
  while (candidate.getTime() > settlement.getTime()) {
    k += 1;
    candidate = rollMonthBackward(maturity, step * k);
  }
  return candidate;
}

/**
 * Next coupon date strictly after `settlement`. Equals one period after
 * `getPreviousCouponDate`.
 */
export function getNextCouponDate(
  settlement: Date,
  maturity: Date,
  frequency: number,
): Date {
  const step = monthsPerPeriod(frequency);
  const prev = getPreviousCouponDate(settlement, maturity, frequency);
  // Walk forward from the previous coupon by one period, using maturity's DOM
  // as the pivot so EOM is preserved consistently. We find the k such that
  // rollMonthBackward(maturity, step*(k-1)) = prev, then next = step*(k-1).
  // Equivalently: number of total periods we rolled back minus 1.
  const totalMonths = (
    (maturity.getUTCFullYear() - prev.getUTCFullYear()) * 12
    + (maturity.getUTCMonth() - prev.getUTCMonth())
  );
  // totalMonths is the periods-back count * step, but EOM clamp may shift it
  // by up to a few days. Use periodsBack = round(totalMonths/step) for safety.
  const periodsBack = Math.round(totalMonths / step);
  return rollMonthBackward(maturity, step * (periodsBack - 1));
}

/**
 * Count of coupons between settlement (exclusive) and maturity (inclusive).
 * Rolls maturity backward and counts each roll until the rolled date is on
 * or before settlement. Matches MS COUPNUM: includes the coupon at maturity.
 */
export function getCouponsRemaining(
  settlement: Date,
  maturity: Date,
  frequency: number,
): number {
  const step = monthsPerPeriod(frequency);
  let count = 0;
  let candidate = maturity;
  while (candidate.getTime() > settlement.getTime()) {
    count += 1;
    candidate = rollMonthBackward(maturity, step * count);
  }
  return count;
}

function differenceInDays(start: Date, end: Date): number {
  return Math.round((end.getTime() - start.getTime()) / MILLISECONDS_PER_DAY);
}

function isLeapYear(year: number): boolean {
  return (year % 4 === 0 && year % 100 !== 0) || year % 400 === 0;
}

function isLastDayOfFebruary(date: Date): boolean {
  const month = date.getUTCMonth();
  if (month !== 1) return false;
  const day = date.getUTCDate();
  return day === (isLeapYear(date.getUTCFullYear()) ? 29 : 28);
}

function getUsThirty360Days(start: Date, end: Date): number {
  let startDay = start.getUTCDate();
  const startMonth = start.getUTCMonth() + 1;
  const startYear = start.getUTCFullYear();
  let endDay = end.getUTCDate();
  let endMonth = end.getUTCMonth() + 1;
  let endYear = end.getUTCFullYear();

  if (isLastDayOfFebruary(start)) startDay = 30;
  if (startDay === 31) startDay = 30;
  if (isLastDayOfFebruary(end) && isLastDayOfFebruary(start)) endDay = 30;

  if (endDay === 31) {
    if (startDay < 30) {
      endDay = 1;
      endMonth += 1;
      if (endMonth === 13) {
        endMonth = 1;
        endYear += 1;
      }
    } else {
      endDay = 30;
    }
  }

  return (
    ((endYear - startYear) * 360)
    + ((endMonth - startMonth) * 30)
    + (endDay - startDay)
  );
}

/**
 * Days in the coupon period containing `settlement`, under the selected basis.
 * MS conventions:
 *   0, 2, 4 → canonical 360/frequency
 *   1       → actual/actual: real day count of (prev, next) coupon dates
 *   3       → 365/frequency
 * `start` and `end` are the surrounding coupon dates; ignored for non-actual
 * bases but accepted for a uniform API.
 */
export function getDayCountInPeriod(
  basis: number,
  frequency: number,
  start: Date,
  end: Date,
): number {
  switch (basis) {
    case 1:
      return differenceInDays(start, end);
    case 3:
      return 365 / frequency;
    default:
      // 0, 2, 4 → 30/360-family canonical period length.
      return 360 / frequency;
  }
}

/**
 * Days from `start` (previous coupon) to `period` (a date within the period),
 * under the selected basis. Basis 0 uses NASD US 30/360 with the end-of-Feb
 * special case, so when the previous coupon is EOM-clamped (e.g. Feb 28 from
 * a maturity-on-31 schedule) the period-length invariant COUPDAYBS + COUPDAYSNC
 * = 360/frequency still holds. Basis 4 uses European 30E/360. Bases 1-3 use
 * actual calendar days.
 */
export function getDayCountFromStart(
  basis: number,
  _frequency: number,
  start: Date,
  period: Date,
): number {
  switch (basis) {
    case 0:
      return getUsThirty360Days(start, period);
    case 4: {
      const startDay = Math.min(start.getUTCDate(), 30);
      const periodDay = Math.min(period.getUTCDate(), 30);
      const startMonth = start.getUTCMonth() + 1;
      const periodMonth = period.getUTCMonth() + 1;
      const startYear = start.getUTCFullYear();
      const periodYear = period.getUTCFullYear();
      return (
        ((periodYear - startYear) * 360)
        + ((periodMonth - startMonth) * 30)
        + (periodDay - startDay)
      );
    }
    default:
      return differenceInDays(start, period);
  }
}
