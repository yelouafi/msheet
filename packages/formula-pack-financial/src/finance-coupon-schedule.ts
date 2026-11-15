/**
 * Pure coupon-schedule primitives shared by COUPDAYBS, COUPDAYS, COUPDAYSNC,
 * COUPNCD, COUPNUM, COUPPCD, DURATION, MDURATION (batch 36) and reused by
 * pricing / yield / accrual functions (batch 39).
 *
 * Uses the shared immutable Excel calendar record and serial day counts.
 *
 * Coupon schedule model: we roll backward from maturity at the requested
 * frequency (1, 2, or 4 coupons/yr). Real Gregorian month-end maturities
 * preserve month ends; other maturities preserve their day, clamped once.
 * The previous coupon is the last roll on or before settlement.
 * COUPDAYS basis 1 has its own forward overflow/clamp rule in financial.ts;
 * getDayCountInPeriod and pricing retain the actual next-minus-previous interval.
 * Odd coupons retain plain clamping for rolls, counts and quasi-coupons;
 * their day counts still use the single shared 30/360 helper.
 * ACCRINT owns an iterative schedule and old-piece day counts in financial.ts.
 */

import {daysInMonth} from "@msheet/core/temporal";
import {
  addCalendarMonths,
  endOfCalendarMonth,
  differenceInSerialDays,
  getEuropeanThirty360DayCount,
  getUsThirty360DayCount,
  type CalendarDate,
} from "@msheet/formula/date-runtime";

/** Positive months roll backward, clamping on the real Gregorian calendar. */
export function rollMonthBackward(date: CalendarDate, months: number): CalendarDate {
  return addCalendarMonths(date, -months);
}

/** Count coupons after settlement through maturity on HEAD's clamped schedule. */
export function getClampedCouponsRemaining(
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

/** COUP-EOM rule 1: serial 60 is not a real Gregorian month end. */
export function isCouponEndOfMonth(maturity: CalendarDate): boolean {
  return maturity.day === daysInMonth(maturity.year, maturity.month);
}

function rollCouponBackward(maturity: CalendarDate, months: number): CalendarDate {
  if (months === 0) return maturity;
  return isCouponEndOfMonth(maturity)
    ? endOfCalendarMonth(maturity, -months)
    : rollMonthBackward(maturity, months);
}

function monthsPerPeriod(frequency: number): number {
  return 12 / frequency;
}

/**
 * Most recent coupon date on or before `settlement`, rolled backward from
 * `maturity`. We always compute from the original maturity (not iteratively
 * from the previous roll) so the original day-of-month is preserved and only
 * clamped once per period, or month ends are preserved for EOM maturity.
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
    candidate = rollCouponBackward(maturity, step * k);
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
  // Count the months from the previous coupon to maturity, then roll maturity
  // back one fewer period to get the next coupon on the same schedule.
  const totalMonths = (
    (maturity.year - prev.year) * 12
    + (maturity.month - prev.month)
  );
  // Clamping changes the day, not the month: totalMonths / step is integral.
  const periodsBack = Math.round(totalMonths / step);
  return rollCouponBackward(maturity, step * (periodsBack - 1));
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
    candidate = rollCouponBackward(maturity, step * count);
  }
  return count;
}

/**
 * Days in the coupon period containing `settlement`, under the selected basis.
 * MS conventions:
 *   0, 2, 4 → canonical 360/frequency
 *   1       → actual/actual: serial day count of (prev, next) coupon dates
 *   3       → 365/frequency
 * COUPDAYS basis 1 alone uses a separate forward overflow/clamp rule; do not
 * move that rule here: PRICE and all other callers need next minus previous.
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
 * = 360/frequency holds for basis 0 only. Basis 4 uses European 30E/360;
 * COUPDAYSNC basis 4 counts directly from settlement to the next coupon.
 * Bases 1-3 use actual calendar days.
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
