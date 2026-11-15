/**
 * Pure coupon-schedule primitives shared by COUPDAYBS, COUPDAYS, COUPDAYSNC,
 * COUPNCD, COUPNUM, COUPPCD, DURATION, MDURATION (batch 36) and reused by
 * pricing / yield / accrual functions (batch 39).
 *
 * Uses the shared immutable Excel calendar record and serial day counts.
 *
 * Coupon schedule model: we roll backward from maturity at the requested
 * frequency (1, 2, or 4 coupons/yr), preserving the maturity's day-of-month
 * under end-of-month clamping. The previous coupon is the last roll on or
 * before settlement; the next coupon is one period forward from it.
 */

import {
  addCalendarMonths,
  differenceInSerialDays,
  getEuropeanThirty360DayCount,
  getUsThirty360DayCount,
  type CalendarDate,
} from "@msheet/formula/date-runtime";

/** Positive months roll backward, clamping on the real Gregorian calendar. */
export function rollMonthBackward(date: CalendarDate, months: number): CalendarDate {
  return addCalendarMonths(date, -months);
}

function monthsPerPeriod(frequency: number): number {
  return 12 / frequency;
}

/**
 * Most recent coupon date on or before `settlement`, rolled backward from
 * `maturity`. We always compute from the original maturity (not iteratively
 * from the previous roll) so the original day-of-month is preserved and only
 * clamped once per period. Excel instead preserves month ends when maturity
 * is a month end; that separate end-of-month rule is deferred (see roadmap).
 */
export function getPreviousCouponDate(
  settlement: CalendarDate,
  maturity: CalendarDate,
  frequency: number,
): CalendarDate {
  const step = monthsPerPeriod(frequency);
  let k = 0;
  // Increase k until rolling maturity back k periods lands on or before settlement.
  // maturity > settlement (caller validated), so start at k=0 which is > settlement
  // and step until we cross.
  let candidate = maturity;
  while (candidate.serial > settlement.serial) {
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
  settlement: CalendarDate,
  maturity: CalendarDate,
  frequency: number,
): CalendarDate {
  const step = monthsPerPeriod(frequency);
  const prev = getPreviousCouponDate(settlement, maturity, frequency);
  // Walk forward from the previous coupon by one period, using maturity's DOM
  // as the pivot so EOM is preserved consistently. We find the k such that
  // rollMonthBackward(maturity, step*(k-1)) = prev, then next = step*(k-1).
  // Equivalently: number of total periods we rolled back minus 1.
  const totalMonths = (
    (maturity.year - prev.year) * 12
    + (maturity.month - prev.month)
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
  settlement: CalendarDate,
  maturity: CalendarDate,
  frequency: number,
): number {
  const step = monthsPerPeriod(frequency);
  let count = 0;
  let candidate = maturity;
  while (candidate.serial > settlement.serial) {
    count += 1;
    candidate = rollMonthBackward(maturity, step * count);
  }
  return count;
}

/**
 * Days in the coupon period containing `settlement`, under the selected basis.
 * MS conventions:
 *   0, 2, 4 → canonical 360/frequency
 *   1       → actual/actual: serial day count of (prev, next) coupon dates
 *   3       → 365/frequency
 * `start` and `end` are the surrounding coupon dates; ignored for non-actual
 * bases but accepted for a uniform API.
 */
export function getDayCountInPeriod(
  basis: number,
  frequency: number,
  start: CalendarDate,
  end: CalendarDate,
): number {
  switch (basis) {
    case 1:
      return differenceInSerialDays(start, end);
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
  start: CalendarDate,
  period: CalendarDate,
): number {
  switch (basis) {
    case 0:
      return getUsThirty360DayCount(start, period, "real");
    case 4:
      return getEuropeanThirty360DayCount(start, period);
    default:
      return differenceInSerialDays(start, period);
  }
}
