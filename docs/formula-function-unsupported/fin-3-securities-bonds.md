# FIN-3 — Financial: Securities, Bonds, Coupon & Treasury (Unsupported)

Historical note: this batch is now fully superseded. Current implementation evidence lives in [batch-32-financial-discount-treasury.md](../formula-function-conformity-audit/batch-32-financial-discount-treasury.md), [batch-36-financial-coupon-schedule-duration.md](../formula-function-conformity-audit/batch-36-financial-coupon-schedule-duration.md), and [batch-39-financial-pricing-accrual-odd-coupon.md](../formula-function-conformity-audit/batch-39-financial-pricing-accrual-odd-coupon.md). All 26 functions from this research batch are now implemented; this file is preserved as archived vendor-contract research from the pre-implementation snapshot.

The `[basis]` day-count parameter appears across almost every function in this batch. Unless noted otherwise, it is optional, defaults to `0`, and takes these values:

| basis | Convention |
| --- | --- |
| 0 (default) | US (NASD) 30/360 |
| 1 | Actual/actual |
| 2 | Actual/360 |
| 3 | Actual/365 |
| 4 | European 30/360 |

All dates accepted by these functions must be valid Excel date serials; MS documentation states arguments are truncated to integers. `frequency` must be `1` (annual), `2` (semiannual), or `4` (quarterly) for every function that takes it. Every function in this batch requires `settlement < maturity` (and additional date orderings for odd-period and issue-bearing variants).

## Summary table

| Function | Vendor Baseline | One-line Summary | Primary Source |
| --- | --- | --- | --- |
| ACCRINT | Excel | Accrued interest on a security that pays periodic interest. | [MS ACCRINT](https://support.microsoft.com/en-us/office/accrint-function-fe45d089-6722-4fb3-9379-e1f911d8dc74) |
| ACCRINTM | Excel | Accrued interest on a security that pays interest at maturity. | [MS ACCRINTM](https://support.microsoft.com/en-us/office/accrintm-function-f62f01f9-5754-4cc4-805b-0e70199328a7) |
| COUPDAYBS | Excel | Days from start of coupon period to settlement. | [MS COUPDAYBS](https://support.microsoft.com/en-us/office/coupdaybs-function-eb9a8dfb-2fb2-4c61-8e5d-690b320cf872) |
| COUPDAYS | Excel | Days in coupon period containing settlement. | [MS COUPDAYS](https://support.microsoft.com/en-us/office/coupdays-function-cc64380b-315b-4e7b-950c-b30b0a76f671) |
| COUPDAYSNC | Excel | Days from settlement to next coupon date. | [MS COUPDAYSNC](https://support.microsoft.com/en-us/office/coupdaysnc-function-5ab3f0b2-029f-4a8b-bb65-47d525eea547) |
| COUPNCD | Excel | Next coupon date after settlement (returns date serial). | [MS COUPNCD](https://support.microsoft.com/en-us/office/coupncd-function-fd962fef-506b-4d9d-8590-16df5393691f) |
| COUPNUM | Excel | Number of coupons payable between settlement and maturity. | [MS COUPNUM](https://support.microsoft.com/en-us/office/coupnum-function-a90af57b-de53-4969-9c99-dd6139db2522) |
| COUPPCD | Excel | Previous coupon date before settlement (returns date serial). | [MS COUPPCD](https://support.microsoft.com/en-us/office/couppcd-function-2eb50473-6ee9-4052-a206-77a9a385d5b3) |
| DISC | Excel | Discount rate for a security. | [MS DISC](https://support.microsoft.com/en-us/office/disc-function-71fce9f3-3f05-4acf-a5a3-eac6ef4daa53) |
| DURATION | Excel | Macaulay duration of a security paying periodic interest (par assumed $100). | [MS DURATION](https://support.microsoft.com/en-us/office/duration-function-b254ea57-eadc-4602-a86a-c8e369334038) |
| MDURATION | Excel | Modified Macaulay duration; `DURATION / (1 + yld/frequency)`. | [MS MDURATION](https://support.microsoft.com/en-us/office/mduration-function-b3786a69-4f20-469a-94ad-33e5b90a763c) |
| INTRATE | Excel | Interest rate for a fully invested security. | [MS INTRATE](https://support.microsoft.com/en-us/office/intrate-function-5cb34dde-a221-4cb6-b3eb-0b9e55e1316f) |
| ODDFPRICE | Excel | Price per $100 face for a security with an odd (short or long) first coupon. | [MS ODDFPRICE](https://support.microsoft.com/en-us/office/oddfprice-function-d7d664a8-34df-4233-8d2b-922bcf6a69e1) |
| ODDFYIELD | Excel | Yield for a security with an odd (short or long) first coupon. | [MS ODDFYIELD](https://support.microsoft.com/en-us/office/oddfyield-function-66bc8b7b-6501-4c93-9ce3-2fd16220fe37) |
| ODDLPRICE | Excel | Price per $100 face for a security with an odd (short or long) last coupon. | [MS ODDLPRICE](https://support.microsoft.com/en-us/office/oddlprice-function-fb657749-d200-4902-afaf-ed5445027fc4) |
| ODDLYIELD | Excel | Yield for a security with an odd (short or long) last coupon. | [MS ODDLYIELD](https://support.microsoft.com/en-us/office/oddlyield-function-c873d088-cf40-435f-8d41-c8232fee9238) |
| PRICE | Excel | Price per $100 face for a security paying periodic interest. | [MS PRICE](https://support.microsoft.com/en-us/office/price-function-3ea9deac-8dfa-436f-a7c8-17ea02c21b0a) |
| PRICEDISC | Excel | Price per $100 face for a discounted (zero-coupon) security. | [MS PRICEDISC](https://support.microsoft.com/en-us/office/pricedisc-function-d06ad7c1-380e-4be7-9fd9-75e3079acfd3) |
| PRICEMAT | Excel | Price per $100 face for a security that pays interest at maturity. | [MS PRICEMAT](https://support.microsoft.com/en-us/office/pricemat-function-52c3b4da-bc7e-476a-989f-a95f675cae77) |
| RECEIVED | Excel | Amount received at maturity for a fully invested security. | [MS RECEIVED](https://support.microsoft.com/en-us/office/received-function-7a3f8b93-6611-4f81-8576-828312c9b5e5) |
| TBILLEQ | Excel | Bond-equivalent yield for a Treasury bill. | [MS TBILLEQ](https://support.microsoft.com/en-us/office/tbilleq-function-2ab72d90-9b4d-4efe-9fc2-0f81f2c19c8c) |
| TBILLPRICE | Excel | Price per $100 face for a Treasury bill. | [MS TBILLPRICE](https://support.microsoft.com/en-us/office/tbillprice-function-eacca992-c29d-425a-9eb8-0513fe6035a2) |
| TBILLYIELD | Excel | Yield for a Treasury bill. | [MS TBILLYIELD](https://support.microsoft.com/en-us/office/tbillyield-function-6d381232-f4b0-4cd5-8e97-45b9c03468ba) |
| YIELD | Excel | Yield on a security paying periodic interest. | [MS YIELD](https://support.microsoft.com/en-us/office/yield-function-f5f5ca43-c4bd-434f-8bd2-ed3c9727a4fe) |
| YIELDDISC | Excel | Annual yield for a discounted (zero-coupon) security. | [MS YIELDDISC](https://support.microsoft.com/en-us/office/yielddisc-function-a9dbdbae-7dae-46de-b995-615faffaaed7) |
| YIELDMAT | Excel | Annual yield for a security that pays interest at maturity. | [MS YIELDMAT](https://support.microsoft.com/en-us/office/yieldmat-function-ba7d1809-0d33-4bcb-96c7-6c56ec62ef6f) |

---

## ACCRINT

### Vendor baseline
Excel.

### Signature
`ACCRINT(issue, first_interest, settlement, rate, par, frequency, [basis], [calc_method])`

Required: `issue`, `first_interest`, `settlement`, `rate`, `par`, `frequency`. Optional: `basis` (default `0`), `calc_method` (default `TRUE`).

### Semantics
Returns the accrued interest for a security that pays periodic interest. Conceptually, `ACCRINT = par × rate × Σ(Ai/NLi)` summed over the quasi-coupon periods accumulated between the starting accrual date and settlement.

`calc_method` controls the starting accrual date when `settlement > first_interest`:
- `TRUE` (default): accrue from `issue` to `settlement` (total accrued interest from issue).
- `FALSE`: accrue from `first_interest` to `settlement` (interest accrued only since the most recent interest date).

When `settlement <= first_interest`, the two methods coincide and accrual runs from `issue`.

### Edge cases & errors
- `#VALUE!` if `issue`, `first_interest`, or `settlement` is not a valid date.
- `#NUM!` if `rate <= 0`, `par <= 0`, `frequency ∉ {1,2,4}`, `basis < 0`, `basis > 4`, or `issue >= settlement`.
- Omitting `calc_method` must default to `TRUE`; a wrong default materially changes the result when `settlement > first_interest`.

### Array / spill behavior
MS documentation is silent on array semantics; treat as scalar-in, scalar-out until confirmed.

### Sources
- https://support.microsoft.com/en-us/office/accrint-function-fe45d089-6722-4fb3-9379-e1f911d8dc74

### Candidate harness cases
- `=ACCRINT(DATE(2008,3,1), DATE(2008,8,31), DATE(2008,5,1), 0.1, 1000, 2, 0, TRUE)` → `16.666667` (MS example; basis 0, semiannual, from-issue).
- `=ACCRINT(DATE(2008,3,5), DATE(2008,8,31), DATE(2008,5,1), 0.1, 1000, 2, 0, FALSE)` → `15.555556` (MS example; from-first-interest variant).
- `=ACCRINT(DATE(2008,5,1), DATE(2008,8,31), DATE(2008,3,1), 0.1, 1000, 2)` → `#NUM!` (`issue >= settlement`).

---

## ACCRINTM

### Vendor baseline
Excel.

### Signature
`ACCRINTM(issue, settlement, rate, par, [basis])`

Required: `issue`, `settlement`, `rate`, `par`. Optional: `basis` (default `0`).

### Semantics
Returns accrued interest for a security that pays interest at maturity. Formula: `ACCRINTM = par × rate × (A / D)`, where `A` is the number of accrued days from `issue` to `settlement` under `basis` and `D` is the annual day basis.

### Edge cases & errors
- `#VALUE!` if any date argument is invalid.
- `#NUM!` if `rate <= 0`, `par <= 0`, `basis < 0`, `basis > 4`, or `issue >= settlement`.

### Array / spill behavior
Not documented.

### Sources
- https://support.microsoft.com/en-us/office/accrintm-function-f62f01f9-5754-4cc4-805b-0e70199328a7

### Candidate harness cases
- `=ACCRINTM(DATE(2008,4,1), DATE(2008,6,15), 0.1, 1000, 3)` → `20.54794521` (MS example; basis 3 actual/365).
- `=ACCRINTM(DATE(2008,4,1), DATE(2008,6,15), 0.1, 1000)` → positive 30/360 accrual (happy path, default basis).
- `=ACCRINTM(DATE(2008,6,15), DATE(2008,4,1), 0.1, 1000)` → `#NUM!` (`issue >= settlement`).

---

## COUPDAYBS

### Vendor baseline
Excel.

### Signature
`COUPDAYBS(settlement, maturity, frequency, [basis])`

### Semantics
Returns the number of days from the beginning of the coupon period containing `settlement` up to `settlement` itself. The "coupon period" for a regular bond is the interval from the most recent coupon date (inclusive) to the next coupon date (exclusive), inferred from `maturity` rolled backwards at `frequency`. "Coupon date" here means a scheduled interest-payment date, not an issue date.

### Edge cases & errors
- `#VALUE!` if `settlement` or `maturity` is invalid.
- `#NUM!` if `frequency ∉ {1,2,4}`, `basis < 0`, `basis > 4`, or `settlement >= maturity`.

### Array / spill behavior
Not documented.

### Sources
- https://support.microsoft.com/en-us/office/coupdaybs-function-eb9a8dfb-2fb2-4c61-8e5d-690b320cf872

### Candidate harness cases
- `=COUPDAYBS(DATE(2011,1,25), DATE(2011,11,15), 2, 1)` → `71` (MS example).
- `=COUPDAYBS(DATE(2011,1,25), DATE(2011,11,15), 3, 1)` → `#NUM!` (invalid frequency).

---

## COUPDAYS

### Vendor baseline
Excel.

### Signature
`COUPDAYS(settlement, maturity, frequency, [basis])`

### Semantics
Returns the number of days in the coupon period that contains `settlement`. Value depends on `basis`: under actual/actual this is the real day count of the enclosing period; under 30/360 variants it is a canonical `360/frequency`.

### Edge cases & errors
- `#VALUE!` on invalid dates.
- `#NUM!` on `frequency ∉ {1,2,4}`, `basis` outside `[0,4]`, or `settlement >= maturity`.

### Array / spill behavior
Not documented.

### Sources
- https://support.microsoft.com/en-us/office/coupdays-function-cc64380b-315b-4e7b-950c-b30b0a76f671

### Candidate harness cases
- `=COUPDAYS(DATE(2011,1,25), DATE(2011,11,15), 2, 1)` → `181` (MS example).
- `=COUPDAYS(DATE(2011,1,25), DATE(2011,11,15), 2, 0)` → `180` (30/360 canonical `360/frequency`).
- `=COUPDAYS(DATE(2011,11,15), DATE(2011,1,25), 2, 1)` → `#NUM!` (date ordering).

---

## COUPDAYSNC

### Vendor baseline
Excel.

### Signature
`COUPDAYSNC(settlement, maturity, frequency, [basis])`

### Semantics
Returns the number of days from `settlement` to the next coupon date after `settlement` (i.e. `COUPDAYS - COUPDAYBS` under the same basis).

### Edge cases & errors
- `#VALUE!` on invalid dates; `#NUM!` on invalid `frequency`, out-of-range `basis`, or `settlement >= maturity`.

### Array / spill behavior
Not documented.

### Sources
- https://support.microsoft.com/en-us/office/coupdaysnc-function-5ab3f0b2-029f-4a8b-bb65-47d525eea547

### Candidate harness cases
- `=COUPDAYSNC(DATE(2011,1,25), DATE(2011,11,15), 2, 1)` → `110` (MS example).
- `=COUPDAYSNC(DATE(2011,1,25), DATE(2011,11,15), 2, 5)` → `#NUM!` (basis out of range).

---

## COUPNCD

### Vendor baseline
Excel.

### Signature
`COUPNCD(settlement, maturity, frequency, [basis])`

### Semantics
Returns the Excel date serial of the next coupon date strictly after `settlement`. Excel formats the result cell as a date by default, but the underlying value is a serial number.

### Edge cases & errors
- `#VALUE!` if dates invalid.
- `#NUM!` if `frequency ∉ {1,2,4}`, `basis` out of `[0,4]`, or `settlement >= maturity`.

### Array / spill behavior
Not documented.

### Sources
- https://support.microsoft.com/en-us/office/coupncd-function-fd962fef-506b-4d9d-8590-16df5393691f

### Candidate harness cases
- `=COUPNCD(DATE(2011,1,25), DATE(2011,11,15), 2, 1)` → `DATE(2011,5,15)` (MS example).
- `=COUPNCD(DATE(2011,1,25), DATE(2011,11,15), 0, 1)` → `#NUM!` (frequency invalid).

---

## COUPNUM

### Vendor baseline
Excel.

### Signature
`COUPNUM(settlement, maturity, frequency, [basis])`

### Semantics
Returns the number of coupons payable between `settlement` and `maturity`, rounded up to the nearest whole coupon. Includes the final coupon at `maturity` itself.

### Edge cases & errors
- `#VALUE!` on invalid dates; `#NUM!` on invalid `frequency`, out-of-range `basis`, or `settlement >= maturity`.

### Array / spill behavior
Not documented.

### Sources
- https://support.microsoft.com/en-us/office/coupnum-function-a90af57b-de53-4969-9c99-dd6139db2522

### Candidate harness cases
- `=COUPNUM(DATE(2007,1,25), DATE(2008,11,15), 2, 1)` → `4` (MS example).
- `=COUPNUM(DATE(2007,1,25), DATE(2008,11,15), 1, 1)` → `2` (annual frequency reduces count).
- `=COUPNUM(DATE(2008,11,15), DATE(2007,1,25), 2, 1)` → `#NUM!` (ordering).

---

## COUPPCD

### Vendor baseline
Excel.

### Signature
`COUPPCD(settlement, maturity, frequency, [basis])`

### Semantics
Returns the Excel date serial of the most recent coupon date on or before `settlement` (the "previous coupon date"). Cell typically formatted as a date.

### Edge cases & errors
- `#VALUE!` on invalid dates; `#NUM!` on invalid `frequency`, out-of-range `basis`, or `settlement >= maturity`.

### Array / spill behavior
Not documented.

### Sources
- https://support.microsoft.com/en-us/office/couppcd-function-2eb50473-6ee9-4052-a206-77a9a385d5b3

### Candidate harness cases
- `=COUPPCD(DATE(2011,1,25), DATE(2011,11,15), 2, 1)` → `DATE(2010,11,15)` (MS example).
- `=COUPPCD(DATE(2011,1,25), DATE(2011,11,15), 2, -1)` → `#NUM!` (basis).

---

## DISC

### Vendor baseline
Excel.

### Signature
`DISC(settlement, maturity, pr, redemption, [basis])`

### Semantics
Returns the discount rate for a security. Formula: `DISC = ((redemption - pr) / redemption) × (B / DSM)` where `B` is the annual day count under `basis` and `DSM` is days from settlement to maturity.

### Edge cases & errors
- `#VALUE!` on invalid dates.
- `#NUM!` if `pr <= 0`, `redemption <= 0`, `basis` out of `[0,4]`, or `settlement >= maturity`.

### Array / spill behavior
Not documented.

### Sources
- https://support.microsoft.com/en-us/office/disc-function-71fce9f3-3f05-4acf-a5a3-eac6ef4daa53

### Candidate harness cases
- `=DISC(DATE(2018,7,1), DATE(2048,1,1), 97.975, 100, 1)` → `0.001038` approx (MS example; tolerance ~1e-5).
- `=DISC(DATE(2018,7,1), DATE(2048,1,1), 0, 100, 1)` → `#NUM!` (`pr <= 0`).

---

## DURATION

### Vendor baseline
Excel.

### Signature
`DURATION(settlement, maturity, coupon, yld, frequency, [basis])`

### Semantics
Returns the Macaulay duration for an assumed par value of $100. Macaulay duration is the weighted average time (in years) to receipt of cash flows, where weights are the present values of those cash flows divided by the bond price:

`D = Σ (t_i × PV(CF_i)) / Σ PV(CF_i)`

with cash flows discounted at `yld/frequency` per period and `t_i` measured in years under the selected `basis`.

### Edge cases & errors
- `#VALUE!` on invalid dates.
- `#NUM!` if `coupon < 0`, `yld < 0`, `frequency ∉ {1,2,4}`, `basis` out of `[0,4]`, or `settlement >= maturity`.

### Array / spill behavior
Not documented.

### Sources
- https://support.microsoft.com/en-us/office/duration-function-b254ea57-eadc-4602-a86a-c8e369334038

### Candidate harness cases
- `=DURATION(DATE(2018,7,1), DATE(2048,1,1), 0.08, 0.09, 2, 1)` → `10.9191453` approx (MS example; tolerance ~1e-6).
- `=DURATION(DATE(2018,7,1), DATE(2048,1,1), 0.08, -0.01, 2, 1)` → `#NUM!` (negative yield).

---

## MDURATION

### Vendor baseline
Excel.

### Signature
`MDURATION(settlement, maturity, coupon, yld, frequency, [basis])`

### Semantics
Returns the modified Macaulay duration for an assumed par of $100. Relationship to `DURATION`:

`MDURATION = DURATION(settlement, maturity, coupon, yld, frequency, basis) / (1 + yld / frequency)`

Modified duration approximates the percentage change in price per unit change in yield.

### Edge cases & errors
- `#VALUE!` on invalid dates.
- `#NUM!` on `coupon < 0`, `yld < 0`, `frequency ∉ {1,2,4}`, `basis` out of `[0,4]`, or `settlement >= maturity`.

### Array / spill behavior
Not documented.

### Sources
- https://support.microsoft.com/en-us/office/mduration-function-b3786a69-4f20-469a-94ad-33e5b90a763c

### Candidate harness cases
- `=MDURATION(DATE(2008,1,1), DATE(2016,1,1), 0.08, 0.09, 2, 1)` → `5.736` approx (MS example; tolerance ~1e-3).
- Cross-check: `=MDURATION(A,B,c,y,f,ba) * (1 + y/f)` should equal `=DURATION(A,B,c,y,f,ba)` within rounding.
- `=MDURATION(DATE(2016,1,1), DATE(2008,1,1), 0.08, 0.09, 2, 1)` → `#NUM!` (ordering).

---

## INTRATE

### Vendor baseline
Excel.

### Signature
`INTRATE(settlement, maturity, investment, redemption, [basis])`

### Semantics
Returns the interest rate for a fully invested security: `INTRATE = ((redemption - investment) / investment) × (B / DIM)` where `DIM` is the days from settlement to maturity under `basis` and `B` is the annual day basis.

### Edge cases & errors
- `#VALUE!` on invalid dates.
- `#NUM!` if `investment <= 0`, `redemption <= 0`, `basis` out of `[0,4]`, or `settlement >= maturity`.

### Array / spill behavior
Not documented.

### Sources
- https://support.microsoft.com/en-us/office/intrate-function-5cb34dde-a221-4cb6-b3eb-0b9e55e1316f

### Candidate harness cases
- `=INTRATE(DATE(2008,2,15), DATE(2008,5,15), 1000000, 1014420, 2)` → `0.05768` approx (MS example, ~5.77%; tolerance ~1e-4).
- `=INTRATE(DATE(2008,2,15), DATE(2008,5,15), 0, 1014420, 2)` → `#NUM!` (`investment <= 0`).

---

## ODDFPRICE

### Vendor baseline
Excel.

### Signature
`ODDFPRICE(settlement, maturity, issue, first_coupon, rate, yld, redemption, frequency, [basis])`

All leading arguments required; `basis` optional (default `0`).

### Semantics
Returns the price per $100 face value for a security whose first coupon period is "odd" — either shorter or longer than a regular period. The calculation splits into two regimes:

- **Short odd first period** (`first_coupon - issue < normal period length`): the odd period is priced as a single fractional period; total price is `(Σ coupon/(1+yld/frequency)^k) + redemption/(1+yld/frequency)^N − A/E × rate × 100/frequency`, with the odd-period fraction replacing the first `k=1` exponent.
- **Long odd first period** (`first_coupon - issue > normal period length`): the odd period is subdivided into quasi-coupon periods of the regular length; each quasi-period accrues its own discounted fractional coupon, and the accrued-interest deduction aggregates those quasi-period accruals.

Required date ordering (per MS): `maturity > first_coupon > settlement > issue`.

### Edge cases & errors
- `#VALUE!` on invalid dates.
- `#NUM!` if `rate < 0`, `yld < 0`, `basis` out of `[0,4]`, `frequency ∉ {1,2,4}`, or the date ordering rule is violated.

### Array / spill behavior
Not documented.

### Sources
- https://support.microsoft.com/en-us/office/oddfprice-function-d7d664a8-34df-4233-8d2b-922bcf6a69e1

### Candidate harness cases
- `=ODDFPRICE(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, 0.0625, 100, 2, 1)` → `113.597717` approx (MS example ~$113.60; tolerance ~1e-2).
- `=ODDFPRICE(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,11,12), DATE(2009,3,1), 0.0785, 0.0625, 100, 2, 1)` → `#NUM!` (`issue >= settlement`).

---

## ODDFYIELD

### Vendor baseline
Excel.

### Signature
`ODDFYIELD(settlement, maturity, issue, first_coupon, rate, pr, redemption, frequency, [basis])`

### Semantics
Returns the yield for a security with an odd (short or long) first coupon period. MS documents this as solved iteratively (Newton-style, up to 100 iterations) from the analogous ODDFPRICE relation. Short vs. long odd first period is handled with the same regime distinction as ODDFPRICE.

Required date ordering: `maturity > first_coupon > settlement > issue`.

### Edge cases & errors
- `#VALUE!` on invalid dates.
- `#NUM!` if `rate < 0`, `pr <= 0`, `basis` out of `[0,4]`, `frequency ∉ {1,2,4}`, or date ordering violated.

### Array / spill behavior
Not documented.

### Sources
- https://support.microsoft.com/en-us/office/oddfyield-function-66bc8b7b-6501-4c93-9ce3-2fd16220fe37

### Candidate harness cases
- MS example yields ~`0.0772` (7.72%) for a bond with 5.75% coupon, price 84.50, redemption 100, semiannual, basis 0; exact inputs per MS page. Use ~1e-4 tolerance.
- `=ODDFYIELD(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0575, 0, 100, 2, 0)` → `#NUM!` (`pr <= 0`).

---

## ODDLPRICE

### Vendor baseline
Excel.

### Signature
`ODDLPRICE(settlement, maturity, last_interest, rate, yld, redemption, frequency, [basis])`

### Semantics
Returns the price per $100 face for a security with an odd (short or long) last coupon period. The last period from `last_interest` to `maturity` may be shorter or longer than a regular period; the computation uses quasi-coupon subdivisions of the last period (analogous to ODDFPRICE's first-period handling) and discounts the final cash flow including accrued interest on the odd last segment.

Required date ordering: `maturity > settlement > last_interest`.

### Edge cases & errors
- `#VALUE!` on invalid dates.
- `#NUM!` if `rate < 0`, `yld < 0`, `basis` out of `[0,4]`, `frequency ∉ {1,2,4}`, or date ordering violated (including `settlement <= last_interest`).

### Array / spill behavior
Not documented.

### Sources
- https://support.microsoft.com/en-us/office/oddlprice-function-fb657749-d200-4902-afaf-ed5445027fc4

### Candidate harness cases
- MS example (settlement 2/7/2008, maturity 6/15/2008) → ~`99.88` per $100 face (tolerance ~1e-2).
- `=ODDLPRICE(DATE(2008,2,7), DATE(2008,6,15), DATE(2008,2,8), 0.0375, 0.0405, 100, 2, 0)` → `#NUM!` (`last_interest >= settlement`).

---

## ODDLYIELD

### Vendor baseline
Excel.

### Signature
`ODDLYIELD(settlement, maturity, last_interest, rate, pr, redemption, frequency, [basis])`

### Semantics
Returns the yield for a security with an odd (short or long) last coupon period. Inverts the ODDLPRICE relation for yield.

Required date ordering: `maturity > settlement > last_interest`.

### Edge cases & errors
- `#VALUE!` on invalid dates.
- `#NUM!` if `rate < 0`, `pr <= 0`, `basis` out of `[0,4]`, `frequency ∉ {1,2,4}`, or date ordering violated.

### Array / spill behavior
Not documented.

### Sources
- https://support.microsoft.com/en-us/office/oddlyield-function-c873d088-cf40-435f-8d41-c8232fee9238

### Candidate harness cases
- `=ODDLYIELD(DATE(2008,4,20), DATE(2008,6,15), DATE(2007,12,24), 0.0375, 99.875, 100, 2, 0)` → `0.0452` approx (MS example ~4.52%; tolerance ~1e-4).
- `=ODDLYIELD(DATE(2008,4,20), DATE(2008,6,15), DATE(2007,12,24), 0.0375, 0, 100, 2, 0)` → `#NUM!` (`pr <= 0`).

---

## PRICE

### Vendor baseline
Excel.

### Signature
`PRICE(settlement, maturity, rate, yld, redemption, frequency, [basis])`

### Semantics
Returns the price per $100 face value for a security paying periodic interest. For `N > 1` remaining coupons:

`PRICE = Σ_{k=1..N} (100 × rate/frequency) / (1 + yld/frequency)^(k - 1 + DSC/E) + redemption / (1 + yld/frequency)^(N - 1 + DSC/E) − 100 × rate/frequency × A/E`

where `DSC` is days from settlement to next coupon, `E` is days in the coupon period, `A` is accrued days in the period, and `N` is the number of coupons payable between settlement and maturity.

For `N = 1`, Excel uses a simplified single-period closed form (no summation).

### Edge cases & errors
- `#VALUE!` on invalid dates.
- `#NUM!` if `rate < 0`, `yld < 0`, `redemption <= 0`, `frequency ∉ {1,2,4}`, `basis` out of `[0,4]`, or `settlement >= maturity`.

### Array / spill behavior
Not documented.

### Sources
- https://support.microsoft.com/en-us/office/price-function-3ea9deac-8dfa-436f-a7c8-17ea02c21b0a

### Candidate harness cases
- `=PRICE(DATE(2008,2,15), DATE(2017,11,15), 0.0575, 0.065, 100, 2, 0)` → `94.63436` approx (MS example ~$94.63; tolerance ~1e-4).
- `=PRICE(DATE(2008,2,15), DATE(2017,11,15), 0.0575, 0.065, 100, 3, 0)` → `#NUM!` (frequency 3 invalid).
- Round-trip sanity: `=YIELD(..., PRICE(settings), ...)` should return the original yield to solver tolerance.

---

## PRICEDISC

### Vendor baseline
Excel.

### Signature
`PRICEDISC(settlement, maturity, discount, redemption, [basis])`

### Semantics
Price per $100 face for a discounted (zero-coupon) security: `PRICEDISC = redemption − discount × redemption × (DSM / B)` where `DSM` is days from settlement to maturity and `B` is the annual day count under `basis`.

### Edge cases & errors
- `#VALUE!` on invalid dates.
- `#NUM!` if `discount <= 0`, `redemption <= 0`, `basis` out of `[0,4]`, or `settlement >= maturity`.

### Array / spill behavior
Not documented.

### Sources
- https://support.microsoft.com/en-us/office/pricedisc-function-d06ad7c1-380e-4be7-9fd9-75e3079acfd3

### Candidate harness cases
- `=PRICEDISC(DATE(2008,2,16), DATE(2008,3,1), 0.0525, 100, 2)` → `99.79375` approx (MS example ~$99.80; tolerance ~1e-3).
- `=PRICEDISC(DATE(2008,2,16), DATE(2008,3,1), 0, 100, 2)` → `#NUM!` (`discount <= 0`).

---

## PRICEMAT

### Vendor baseline
Excel.

### Signature
`PRICEMAT(settlement, maturity, issue, rate, yld, [basis])`

### Semantics
Price per $100 face value for a security paying interest at maturity. Conceptually: present value at `settlement` of `(100 + 100 × rate × DIM/B)`, discounted by `(1 + yld × DSM/B)`, minus accrued interest `100 × rate × A/B`, where `DIM` is days issue→maturity, `DSM` is days settlement→maturity, `A` is days issue→settlement.

### Edge cases & errors
- `#VALUE!` on invalid dates.
- `#NUM!` if `rate < 0`, `yld < 0`, `basis` out of `[0,4]`, or `settlement >= maturity`. (MS also requires `issue < settlement`.)

### Array / spill behavior
Not documented.

### Sources
- https://support.microsoft.com/en-us/office/pricemat-function-52c3b4da-bc7e-476a-989f-a95f675cae77

### Candidate harness cases
- `=PRICEMAT(DATE(2008,2,15), DATE(2008,4,13), DATE(2007,11,11), 0.061, 0.061, 0)` → `99.98` approx (MS example; tolerance ~1e-2).
- `=PRICEMAT(DATE(2008,2,15), DATE(2008,4,13), DATE(2007,11,11), -0.01, 0.061, 0)` → `#NUM!` (`rate < 0`).

---

## RECEIVED

### Vendor baseline
Excel.

### Signature
`RECEIVED(settlement, maturity, investment, discount, [basis])`

### Semantics
Amount received at maturity for a fully invested security: `RECEIVED = investment / (1 − discount × DIM/B)`, where `DIM` is days settlement→maturity under `basis` and `B` is the annual day count. Inverse of PRICEDISC-style discounting.

### Edge cases & errors
- `#VALUE!` on invalid dates.
- `#NUM!` if `investment <= 0`, `discount <= 0`, `basis` out of `[0,4]`, or `settlement >= maturity`.

### Array / spill behavior
Not documented.

### Sources
- https://support.microsoft.com/en-us/office/received-function-7a3f8b93-6611-4f81-8576-828312c9b5e5

### Candidate harness cases
- `=RECEIVED(DATE(2008,2,15), DATE(2008,5,15), 1000000, 0.0575, 2)` → `1014584.6544` approx (MS example ~$1,014,584.65; tolerance ~1e-2).
- `=RECEIVED(DATE(2008,2,15), DATE(2008,5,15), 1000000, 0.0575, 7)` → `#NUM!` (basis).

---

## TBILLEQ

### Vendor baseline
Excel.

### Signature
`TBILLEQ(settlement, maturity, discount)`

No `basis` argument.

### Semantics
Bond-equivalent yield for a Treasury bill: `TBILLEQ = (365 × discount) / (360 − discount × DSM)`, where `DSM` is the calendar days between settlement and maturity.

Treasury-specific maturity constraint: `maturity` must be no more than one year after `settlement` (inclusive); otherwise `#NUM!`.

### Edge cases & errors
- `#VALUE!` on invalid dates.
- `#NUM!` if `discount <= 0`, `settlement > maturity`, or `maturity − settlement > 365` days.

### Array / spill behavior
Not documented.

### Sources
- https://support.microsoft.com/en-us/office/tbilleq-function-2ab72d90-9b4d-4efe-9fc2-0f81f2c19c8c

### Candidate harness cases
- `=TBILLEQ(DATE(2008,3,31), DATE(2008,6,1), 0.0914)` → `0.09415` approx (MS example ~9.42%; tolerance ~1e-4).
- `=TBILLEQ(DATE(2008,3,31), DATE(2009,6,1), 0.0914)` → `#NUM!` (maturity > 1 year after settlement).

---

## TBILLPRICE

### Vendor baseline
Excel.

### Signature
`TBILLPRICE(settlement, maturity, discount)`

### Semantics
Price per $100 face value for a T-bill: `TBILLPRICE = 100 × (1 − discount × DSM/360)`, with `DSM` as calendar days from settlement to maturity. Same 1-year cap between settlement and maturity.

### Edge cases & errors
- `#VALUE!` on invalid dates.
- `#NUM!` if `discount <= 0`, `settlement > maturity`, or `maturity − settlement > 365` days.

### Array / spill behavior
Not documented.

### Sources
- https://support.microsoft.com/en-us/office/tbillprice-function-eacca992-c29d-425a-9eb8-0513fe6035a2

### Candidate harness cases
- `=TBILLPRICE(DATE(2008,3,31), DATE(2008,6,1), 0.09)` → `98.45` approx (MS example; tolerance ~1e-3).
- `=TBILLPRICE(DATE(2008,3,31), DATE(2008,6,1), 0)` → `#NUM!` (`discount <= 0`).

---

## TBILLYIELD

### Vendor baseline
Excel.

### Signature
`TBILLYIELD(settlement, maturity, pr)`

### Semantics
Yield for a T-bill: `TBILLYIELD = ((100 − pr) / pr) × (360 / DSM)`, with `DSM` as calendar days from settlement to maturity. Same 1-year cap applies.

### Edge cases & errors
- `#VALUE!` on invalid dates.
- `#NUM!` if `pr <= 0`, `settlement >= maturity`, or `maturity − settlement > 365` days.

### Array / spill behavior
Not documented.

### Sources
- https://support.microsoft.com/en-us/office/tbillyield-function-6d381232-f4b0-4cd5-8e97-45b9c03468ba

### Candidate harness cases
- `=TBILLYIELD(DATE(2008,3,31), DATE(2008,6,1), 98.45)` → `0.0914` approx (MS example ~9.14%; tolerance ~1e-4).
- Round-trip sanity: `TBILLYIELD(a, b, TBILLPRICE(a, b, d))` ≈ equivalent simple yield; not the same as `d`.
- `=TBILLYIELD(DATE(2008,6,1), DATE(2008,3,31), 98.45)` → `#NUM!` (ordering).

---

## YIELD

### Vendor baseline
Excel.

### Signature
`YIELD(settlement, maturity, rate, pr, redemption, frequency, [basis])`

### Semantics
Yield on a security paying periodic interest. When more than one coupon remains, Excel solves the PRICE equation for `yld` iteratively (Newton method). For a single remaining coupon period, a closed-form relation is used.

### Edge cases & errors
- `#VALUE!` on invalid dates.
- `#NUM!` if `rate < 0`, `pr <= 0`, `redemption <= 0`, `frequency ∉ {1,2,4}`, `basis` out of `[0,4]`, or `settlement >= maturity`.

### Array / spill behavior
Not documented.

### Sources
- https://support.microsoft.com/en-us/office/yield-function-f5f5ca43-c4bd-434f-8bd2-ed3c9727a4fe

### Candidate harness cases
- `=YIELD(DATE(2008,2,15), DATE(2016,11,15), 0.0575, 95.04287, 100, 2, 0)` → `0.065` approx (MS example ~6.5%; tolerance ~1e-4).
- Round-trip: `=YIELD(a,b,r,PRICE(a,b,r,y,R,f,ba),R,f,ba)` → `y` (solver tolerance).
- `=YIELD(DATE(2008,2,15), DATE(2016,11,15), 0.0575, 0, 100, 2, 0)` → `#NUM!` (`pr <= 0`).

---

## YIELDDISC

### Vendor baseline
Excel.

### Signature
`YIELDDISC(settlement, maturity, pr, redemption, [basis])`

### Semantics
Annual yield for a discounted (zero-coupon) security: `YIELDDISC = ((redemption − pr) / pr) × (B / DSM)` where `B` is the annual day count under `basis` and `DSM` is days settlement→maturity. Matches the T-bill-style simple yield formulation but with user-selectable `basis`.

### Edge cases & errors
- `#VALUE!` on invalid dates.
- `#NUM!` if `pr <= 0`, `redemption <= 0`, `basis` out of `[0,4]`, or `settlement >= maturity`.

### Array / spill behavior
Not documented.

### Sources
- https://support.microsoft.com/en-us/office/yielddisc-function-a9dbdbae-7dae-46de-b995-615faffaaed7

### Candidate harness cases
- `=YIELDDISC(DATE(2008,2,16), DATE(2008,3,1), 99.795, 100, 2)` → `0.052823` approx (MS example ~5.28%; tolerance ~1e-5).
- `=YIELDDISC(DATE(2008,2,16), DATE(2008,3,1), 99.795, 0, 2)` → `#NUM!` (`redemption <= 0`).

---

## YIELDMAT

### Vendor baseline
Excel.

### Signature
`YIELDMAT(settlement, maturity, issue, rate, pr, [basis])`

### Semantics
Annual yield for a security paying interest at maturity. Conceptually inverts PRICEMAT: given accrued interest `100 × rate × A/B` at settlement where `A` = days issue→settlement, and total payout `100 + 100 × rate × DIM/B` at maturity, solve for `yld` in `pr = (100 + 100·rate·DIM/B)/(1 + yld·DSM/B) − 100·rate·A/B`.

### Edge cases & errors
- `#VALUE!` on invalid dates.
- `#NUM!` if `rate < 0`, `pr <= 0`, `basis` out of `[0,4]`, or `settlement >= maturity`. (Also requires `issue < settlement`.)

### Array / spill behavior
Not documented.

### Sources
- https://support.microsoft.com/en-us/office/yieldmat-function-ba7d1809-0d33-4bcb-96c7-6c56ec62ef6f

### Candidate harness cases
- `=YIELDMAT(DATE(2008,3,15), DATE(2008,11,3), DATE(2007,11,8), 0.0625, 100.0123, 0)` → `0.0610` approx (MS example ~6.10%; tolerance ~1e-4).
- Round-trip: `=YIELDMAT(a,b,i,r,PRICEMAT(a,b,i,r,y,ba),ba)` → `y` to solver tolerance.
- `=YIELDMAT(DATE(2008,3,15), DATE(2008,11,3), DATE(2008,3,16), 0.0625, 100.0123, 0)` → `#NUM!` (`issue >= settlement`).
