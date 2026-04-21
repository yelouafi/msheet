# STAT-2 — Statistical Distributions A (Beta, Binom, Chi-square, Confidence, Exponential, F, Fisher, Gamma, Gauss) (Unsupported)

Historical note: almost all of this batch has now shipped. Current implementation evidence lives in [batch-31-statistics-distributions-core.md](../formula-function-conformity-audit/batch-31-statistics-distributions-core.md) for the `BINOM*`, `EXPON*`, and `GAUSS` subset, in [batch-33-statistics-easy.md](../formula-function-conformity-audit/batch-33-statistics-easy.md) for `FISHER` / `FISHERINV` / `CONFIDENCE` / `CONFIDENCE.NORM`, in [batch-35-statistics-beta-gamma.md](../formula-function-conformity-audit/batch-35-statistics-beta-gamma.md) for `BETA*` / `GAMMA*`, and in [batch-37-statistics-chi-f.md](../formula-function-conformity-audit/batch-37-statistics-chi-f.md) for the chi-square / F families. The main remaining open item from this research batch is `CONFIDENCE.T`.

This batch captures forward-looking vendor-baseline evidence for 40 Excel
statistical distribution helpers from the pre-implementation research set:
the Beta, Binomial, Chi-square, Confidence-interval,
Exponential, F, Fisher, Gamma, and Gauss families. Nothing here describes
engine behavior; every entry is sourced from Microsoft Excel's official
function references (Google Sheets / other sources are used only where
explicitly labeled). These specs will later seed concrete
conformity-harness cases for whatever portion of the family is still open.

Many entries in this batch have both a legacy name (e.g. `BETADIST`,
`CHIDIST`, `FDIST`, `GAMMADIST`, `CRITBINOM`, `CONFIDENCE`, `EXPONDIST`,
`CHITEST`, `FTEST`) and a dotted modern replacement (e.g. `BETA.DIST`,
`CHISQ.DIST.RT`, `F.DIST.RT`, `GAMMA.DIST`, `BINOM.INV`,
`CONFIDENCE.NORM`, `EXPON.DIST`, `CHISQ.TEST`, `F.TEST`). Microsoft's
policy is that the legacy name must continue to produce the **same
numeric answer** as its dotted replacement for identical inputs, subject
to any accuracy-oriented tweaks; the documented signatures, argument
orders, and error surfaces also match. This doc treats each pair as two
distinct entries, cross-referenced under the *Deprecated alias
relationship* heading.

## Summary

| Function | Vendor Baseline | One-line Summary | Primary Source |
| --- | --- | --- | --- |
| BETA.DIST | Excel | Beta PDF or CDF on `[A, B]` (defaults `0..1`) with shape `alpha`, `beta`. | [MS BETA.DIST](https://support.microsoft.com/en-us/office/beta-dist-function-11188c9c-780a-42c7-ba43-9ecb5a878d31) |
| BETA.INV | Excel | Inverse of cumulative Beta: x such that `BETA.DIST(x,…,TRUE,A,B) = probability`. | [MS BETA.INV](https://support.microsoft.com/en-us/office/beta-inv-function-e84cb8aa-8df0-4cf6-9892-83a341d252eb) |
| BETADIST | Excel | Legacy Beta CDF (cumulative only) on `[A, B]`. | [MS BETADIST](https://support.microsoft.com/en-us/office/betadist-function-49f1b9a9-a5da-470f-8077-5f1730b5fd47) |
| BETAINV | Excel | Legacy inverse Beta CDF. | [MS BETAINV](https://support.microsoft.com/en-us/office/betainv-function-8b914ade-b902-43c1-ac9c-c05c54f10d6c) |
| BINOM.DIST | Excel | Binomial PMF or CDF for `number_s` successes in `trials` at probability `probability_s`. | [MS BINOM.DIST](https://support.microsoft.com/en-us/office/binom-dist-function-c5ae37b6-f39c-4be2-94c2-509a1480770c) |
| BINOM.DIST.RANGE | Excel | Probability of between `number_s` and `[number_s2]` binomial successes. | [MS BINOM.DIST.RANGE](https://support.microsoft.com/en-us/office/binom-dist-range-function-17331329-74c7-4053-bb4c-6653a7421595) |
| BINOM.INV | Excel | Smallest `k` with `BINOMCDF(k; trials, p) >= alpha`. | [MS BINOM.INV](https://support.microsoft.com/en-us/office/binom-inv-function-80a0370c-ada6-49b4-83e7-05a91ba77ac9) |
| BINOMDIST | Excel | Legacy binomial PMF / CDF. | [MS BINOMDIST](https://support.microsoft.com/en-us/office/binomdist-function-506a663e-c4ca-428d-b9a8-05583d68789c) |
| CHIDIST | Excel | Legacy **right-tailed** chi-square CDF. | [MS CHIDIST](https://support.microsoft.com/en-us/office/chidist-function-c90d0fbc-5b56-4f5f-ab57-34af1bf6897e) |
| CHIINV | Excel | Legacy inverse right-tailed chi-square CDF. | [MS CHIINV](https://support.microsoft.com/en-us/office/chiinv-function-cfbea3f6-6e4f-40c9-a87f-20472e0512af) |
| CHISQ.DIST | Excel | Chi-square PDF or **left-tailed** CDF. | [MS CHISQ.DIST](https://support.microsoft.com/en-us/office/chisq-dist-function-8486b05e-5c05-4942-a9ea-f6b341518732) |
| CHISQ.DIST.RT | Excel | **Right-tailed** chi-square CDF (dotted replacement for CHIDIST). | [MS CHISQ.DIST.RT](https://support.microsoft.com/en-us/office/chisq-dist-rt-function-dc4832e8-ed2b-49ae-8d7c-b28d5804c0f2) |
| CHISQ.INV | Excel | Inverse left-tailed chi-square CDF. | [MS CHISQ.INV](https://support.microsoft.com/en-us/office/chisq-inv-function-400db556-62b3-472d-80b3-254723e7092f) |
| CHISQ.INV.RT | Excel | Inverse right-tailed chi-square CDF. | [MS CHISQ.INV.RT](https://support.microsoft.com/en-us/office/chisq-inv-rt-function-435b5ed8-98d5-4da6-823f-293e2cbc94fe) |
| CHISQ.TEST | Excel | Two-tailed chi-square independence test p-value from observed / expected ranges. | [MS CHISQ.TEST](https://support.microsoft.com/en-us/office/chisq-test-function-2e8a7861-b14a-4985-aa93-fb88de3f260f) |
| CHITEST | Excel | Legacy chi-square test. | [MS CHITEST](https://support.microsoft.com/en-us/office/chitest-function-981ff871-b694-4134-848e-38ec704577ac) |
| CONFIDENCE | Excel | Legacy normal-based confidence half-width for a sample mean. | [MS CONFIDENCE](https://support.microsoft.com/en-us/office/confidence-function-75ccc007-f77c-4343-bc14-673642091ad6) |
| CONFIDENCE.NORM | Excel | Normal-based confidence half-width (dotted replacement for CONFIDENCE). | [MS CONFIDENCE.NORM](https://support.microsoft.com/en-us/office/confidence-norm-function-7cec58a6-85bb-488d-91c3-63828d4fbfd4) |
| CONFIDENCE.T | Excel | Student-t based confidence half-width. | [MS CONFIDENCE.T](https://support.microsoft.com/en-us/office/confidence-t-function-e8eca395-6c3a-4ba9-9003-79ccc61d3c53) |
| CRITBINOM | Excel | Legacy name for BINOM.INV. | [MS CRITBINOM](https://support.microsoft.com/en-us/office/critbinom-function-eb6b871d-796b-4d21-b69b-e4350d5f407b) |
| EXPON.DIST | Excel | Exponential PDF or CDF at `x` with rate `lambda`. | [MS EXPON.DIST](https://support.microsoft.com/en-us/office/expon-dist-function-4c12ae24-e563-4155-bf3e-8b78b6ae140e) |
| EXPONDIST | Excel | Legacy exponential PDF / CDF. | [MS EXPONDIST](https://support.microsoft.com/en-us/office/expondist-function-68ab45fd-cd6d-4887-9770-9357eb8ee06a) |
| F.DIST | Excel | F-distribution PDF or left-tailed CDF. | [MS F.DIST](https://support.microsoft.com/en-us/office/f-dist-function-a887efdc-7c8e-46cb-a74a-f884cd29b25d) |
| F.DIST.RT | Excel | Right-tailed F CDF (dotted replacement for FDIST). | [MS F.DIST.RT](https://support.microsoft.com/en-us/office/f-dist-rt-function-d74cbb00-6017-4ac9-b7d7-6049badc0520) |
| F.INV | Excel | Inverse left-tailed F CDF. | [MS F.INV](https://support.microsoft.com/en-us/office/f-inv-function-0dda0cf9-4ea0-42fd-8c3c-417a1ff30dbe) |
| F.INV.RT | Excel | Inverse right-tailed F CDF. | [MS F.INV.RT](https://support.microsoft.com/en-us/office/f-inv-rt-function-d371aa8f-b0b1-40ef-9cc2-496f0693ac00) |
| F.TEST | Excel | Two-tailed F-test p-value for equal variances of two arrays. | [MS F.TEST](https://support.microsoft.com/en-us/office/f-test-function-100a59e7-4108-46f8-8443-78ffacb6c0a7) |
| FDIST | Excel | Legacy right-tailed F CDF. | [MS FDIST](https://support.microsoft.com/en-us/office/fdist-function-ecf76fba-b3f1-4e7d-a57e-6a5b7460b786) |
| FINV | Excel | Legacy inverse right-tailed F CDF. | [MS FINV](https://support.microsoft.com/en-us/office/finv-function-4d46c97c-c368-4852-bc15-41e8e31140b1) |
| FISHER | Excel | Fisher transform `0.5 * ln((1+x)/(1-x))` on `(-1, 1)`. | [MS FISHER](https://support.microsoft.com/en-us/office/fisher-function-d656523c-5076-4f95-b87b-7741bf236c69) |
| FISHERINV | Excel | Inverse Fisher: `(e^(2y) - 1)/(e^(2y) + 1)`. | [MS FISHERINV](https://support.microsoft.com/en-us/office/fisherinv-function-62504b39-415a-4284-a285-19c8e82f86bb) |
| FTEST | Excel | Legacy F-test. | [MS FTEST](https://support.microsoft.com/en-us/office/ftest-function-4c9e1202-53fe-428c-a737-976f6fc3f9fd) |
| GAMMA | Excel | Gamma function `Γ(x)` value (single real argument). | [MS GAMMA](https://support.microsoft.com/en-us/office/gamma-function-ce1702b1-cf55-471d-8307-f83be0fc5297) |
| GAMMA.DIST | Excel | Gamma PDF or CDF with shape `alpha`, scale `beta`. | [MS GAMMA.DIST](https://support.microsoft.com/en-us/office/gamma-dist-function-9b6f1538-d11c-4d5f-8966-21f6a2201def) |
| GAMMA.INV | Excel | Inverse cumulative Gamma. | [MS GAMMA.INV](https://support.microsoft.com/en-us/office/gamma-inv-function-74991443-c2b0-4be5-aaab-1aa4d71fbb18) |
| GAMMADIST | Excel | Legacy Gamma PDF / CDF. | [MS GAMMADIST](https://support.microsoft.com/en-us/office/gammadist-function-7327c94d-0f05-4511-83df-1dd7ed23e19e) |
| GAMMAINV | Excel | Legacy inverse Gamma. | [MS GAMMAINV](https://support.microsoft.com/en-us/office/gammainv-function-06393558-37ab-47d0-aa63-432f99e7916d) |
| GAMMALN | Excel | `ln(Γ(x))` for `x > 0`. | [MS GAMMALN](https://support.microsoft.com/en-us/office/gammaln-function-b838c48b-c65f-484f-9e1d-141c55470eb9) |
| GAMMALN.PRECISE | Excel | Expanded-precision `ln(Γ(x))` (Excel 2010+). | [MS GAMMALN.PRECISE](https://support.microsoft.com/en-us/office/gammaln-precise-function-5cdfe601-4e1e-4189-9d74-241ef1caa599) |
| GAUSS | Excel | `P(0 <= Z <= x) = NORM.S.DIST(x, TRUE) - 0.5` for standard normal `Z`. | [MS GAUSS](https://support.microsoft.com/en-us/office/gauss-function-069f1b4e-7dee-4d6a-a71f-4b69044a6b33) |

## BETA.DIST

### Vendor baseline
Excel.

### Signature
`BETA.DIST(x, alpha, beta, cumulative, [A], [B])` — `A` and `B` optional
with defaults `A = 0`, `B = 1`.

### Semantics
The Beta distribution studies variation in a percentage across samples
(e.g. the fraction of a day spent on an activity). `cumulative = TRUE`
returns the cumulative distribution function `P(X <= x)` on `[A, B]`;
`cumulative = FALSE` returns the probability density function value at
`x`. Omitting `A` and `B` yields the standard Beta on `[0, 1]`.

### Edge cases & errors
- Any argument non-numeric → `#VALUE!`.
- `alpha <= 0` or `beta <= 0` → `#NUM!`.
- `x < A` or `x > B` → `#NUM!`.
- `A = B` (degenerate interval) → `#NUM!`.

### Deprecated alias relationship
Replacement for `BETADIST` (legacy). `BETA.DIST` adds the explicit
`cumulative` flag; when `cumulative = TRUE` with the same other args it
must return the same value `BETADIST` returns. `BETADIST` has **no**
PDF mode.

### Array / spill behavior
MS docs are silent — forward conformity should pin behavior against live
Excel.

### Sources
- <https://support.microsoft.com/en-us/office/beta-dist-function-11188c9c-780a-42c7-ba43-9ecb5a878d31>

### Candidate harness cases
- `BETA.DIST(2, 8, 10, TRUE, 1, 3)` → `0.6854706` (MS example, CDF).
- `BETA.DIST(2, 8, 10, FALSE, 1, 3)` → `1.4837646` (MS example, PDF).
- `BETA.DIST(0.5, 0, 2, TRUE)` → `#NUM!` (alpha = 0).

## BETA.INV

### Vendor baseline
Excel.

### Signature
`BETA.INV(probability, alpha, beta, [A], [B])` — defaults `A = 0`,
`B = 1`.

### Semantics
Inverse of the cumulative Beta distribution: returns the value `x` in
`[A, B]` such that `BETA.DIST(x, alpha, beta, TRUE, A, B) = probability`.
Used e.g. in PERT-style project duration modeling.

### Edge cases & errors
- Non-numeric argument → `#VALUE!`.
- `alpha <= 0` or `beta <= 0` → `#NUM!`.
- `probability <= 0` or `probability > 1` → `#NUM!`. Note the half-open
  constraint: the value exactly `0` is **not** accepted (MS doc states
  `0 < probability <= 1`); `probability = 1` is accepted and should map
  to `x = B`.

### Deprecated alias relationship
Modern replacement for `BETAINV`; same argument order and same numeric
result for identical inputs.

### Array / spill behavior
MS docs silent.

### Sources
- <https://support.microsoft.com/en-us/office/beta-inv-function-e84cb8aa-8df0-4cf6-9892-83a341d252eb>

### Candidate harness cases
- `BETA.INV(0.6854706, 8, 10, 1, 3)` → `≈ 2` (round-trip of the MS
  BETA.DIST example).
- `BETA.INV(0.5, 1, 1)` → `0.5` (uniform → median at 0.5).
- `BETA.INV(0, 2, 3)` → `#NUM!` (probability must be strictly > 0).

## BETADIST

### Vendor baseline
Excel (legacy / compatibility).

### Signature
`BETADIST(x, alpha, beta, [A], [B])` — defaults `A = 0`, `B = 1`. No
`cumulative` flag; always returns the CDF.

### Semantics
Cumulative Beta distribution (no PDF mode). Same math as
`BETA.DIST(x, alpha, beta, TRUE, A, B)`.

### Edge cases & errors
- Non-numeric argument → `#VALUE!`.
- `alpha <= 0`, `beta <= 0`, `x < A`, `x > B`, or `A = B` → `#NUM!`.

### Deprecated alias relationship
Legacy name for `BETA.DIST` in cumulative mode. Microsoft states
`BETADIST` "has been replaced with one or more new functions that may
provide improved accuracy." The legacy entry has **no** cumulative flag
and **no** PDF mode; to match `BETA.DIST`, always set `cumulative = TRUE`.

### Array / spill behavior
MS docs silent.

### Sources
- <https://support.microsoft.com/en-us/office/betadist-function-49f1b9a9-a5da-470f-8077-5f1730b5fd47>

### Candidate harness cases
- `BETADIST(2, 8, 10, 1, 3)` → `0.6854706` (MS example; must equal
  `BETA.DIST(2, 8, 10, TRUE, 1, 3)`).
- `BETADIST(0.5, -1, 2)` → `#NUM!` (alpha < 0).

## BETAINV

### Vendor baseline
Excel (legacy / compatibility).

### Signature
`BETAINV(probability, alpha, beta, [A], [B])` — defaults `A = 0`,
`B = 1`.

### Semantics
Inverse cumulative Beta. Same math as `BETA.INV` with identical argument
order.

### Edge cases & errors
- Non-numeric argument → `#VALUE!`.
- `alpha <= 0` or `beta <= 0` → `#NUM!`.
- `probability <= 0` or `probability > 1` → `#NUM!`.

### Deprecated alias relationship
Legacy name for `BETA.INV`. Microsoft recommends the dotted form going
forward; numeric outputs must match for identical inputs.

### Array / spill behavior
MS docs silent.

### Sources
- <https://support.microsoft.com/en-us/office/betainv-function-8b914ade-b902-43c1-ac9c-c05c54f10d6c>

### Candidate harness cases
- `BETAINV(0.6854706, 8, 10, 1, 3)` → `≈ 2` (round-trip of BETADIST
  example).
- `BETAINV(1.5, 2, 3)` → `#NUM!` (probability > 1).

## BINOM.DIST

### Vendor baseline
Excel.

### Signature
`BINOM.DIST(number_s, trials, probability_s, cumulative)`.

### Semantics
If `cumulative = TRUE`, returns the probability of **at most** `number_s`
successes in `trials` independent Bernoulli trials at success probability
`probability_s` (i.e. `P(X <= number_s)`). If `FALSE`, returns the
probability mass `P(X = number_s)`.

### Edge cases & errors
- `number_s`, `trials` non-integer → truncated (not an error).
- `number_s < 0` or `number_s > trials` → `#NUM!`.
- `probability_s < 0` or `probability_s > 1` → `#NUM!`.
- Non-numeric `number_s`, `trials`, or `probability_s` → `#VALUE!`.

### Deprecated alias relationship
Modern replacement for `BINOMDIST`; same argument order, same result.

### Array / spill behavior
MS docs silent.

### Sources
- <https://support.microsoft.com/en-us/office/binom-dist-function-c5ae37b6-f39c-4be2-94c2-509a1480770c>

### Candidate harness cases
- `BINOM.DIST(6, 10, 0.5, FALSE)` → `≈ 0.205078125` (PMF, 6 heads in 10
  fair coin flips).
- `BINOM.DIST(6, 10, 0.5, TRUE)` → `≈ 0.828125` (CDF).
- `BINOM.DIST(11, 10, 0.5, TRUE)` → `#NUM!` (number_s > trials).

## BINOM.DIST.RANGE

### Vendor baseline
Excel.

### Signature
`BINOM.DIST.RANGE(trials, probability_s, number_s, [number_s2])`.

### Semantics
Returns the probability of a binomial result in the range
`[number_s, number_s2]` (inclusive). If `number_s2` is omitted, returns
`P(X = number_s)` exactly.

### Edge cases & errors
- Non-numeric argument → `#VALUE!`.
- Any argument outside its constraints → `#NUM!`:
  - `trials < 0`
  - `probability_s < 0` or `> 1`
  - `number_s < 0` or `> trials`
  - `number_s2 < number_s` or `> trials` (when supplied).
- Numeric arguments truncated to integers.

### Deprecated alias relationship
No legacy predecessor; introduced with the dotted family.

### Array / spill behavior
MS docs silent.

### Sources
- <https://support.microsoft.com/en-us/office/binom-dist-range-function-17331329-74c7-4053-bb4c-6653a7421595>

### Candidate harness cases
- `BINOM.DIST.RANGE(60, 0.75, 45, 50)` → `≈ 0.52363` (MS example range).
- `BINOM.DIST.RANGE(10, 0.5, 6)` → `≈ 0.205078125` (range with
  `number_s2` omitted collapses to `BINOM.DIST(…, FALSE)`).
- `BINOM.DIST.RANGE(10, 0.5, 4, 3)` → `#NUM!` (number_s2 < number_s).

## BINOM.INV

### Vendor baseline
Excel.

### Signature
`BINOM.INV(trials, probability_s, alpha)`.

### Semantics
Returns the smallest integer `k` such that the cumulative binomial
`P(X <= k; trials, probability_s) >= alpha`. Inverse of the binomial
cumulative in the criterion-value sense used for acceptance sampling.

### Edge cases & errors
- Non-numeric argument → `#VALUE!`.
- `trials < 0` → `#NUM!`.
- `probability_s <= 0` or `>= 1` → `#NUM!`.
- `alpha <= 0` or `>= 1` → `#NUM!`.
- Non-integer `trials` truncated.

### Deprecated alias relationship
Modern replacement for `CRITBINOM`; same argument order (`trials,
probability_s, alpha`) and same integer result.

### Array / spill behavior
MS docs silent.

### Sources
- <https://support.microsoft.com/en-us/office/binom-inv-function-80a0370c-ada6-49b4-83e7-05a91ba77ac9>

### Candidate harness cases
- `BINOM.INV(6, 0.5, 0.75)` → `4` (MS example).
- `BINOM.INV(10, 0.5, 0)` → `#NUM!` (alpha must be strictly > 0).
- `BINOM.INV(-1, 0.5, 0.5)` → `#NUM!` (trials < 0).

## BINOMDIST

### Vendor baseline
Excel (legacy / compatibility).

### Signature
`BINOMDIST(number_s, trials, probability_s, cumulative)`.

### Semantics
Identical semantics to `BINOM.DIST`. Returns PMF when `cumulative =
FALSE`, cumulative `P(X <= number_s)` when `TRUE`.

### Edge cases & errors
Same error surface as `BINOM.DIST`:
- `#VALUE!` if any argument non-numeric.
- `#NUM!` if `number_s < 0`, `number_s > trials`, `probability_s < 0`,
  or `probability_s > 1`.
- Non-integer `number_s` / `trials` truncated.

### Deprecated alias relationship
Legacy name for `BINOM.DIST`; same arg order, same numeric result.

### Array / spill behavior
MS docs silent.

### Sources
- <https://support.microsoft.com/en-us/office/binomdist-function-506a663e-c4ca-428d-b9a8-05583d68789c>

### Candidate harness cases
- `BINOMDIST(6, 10, 0.5, FALSE)` → `≈ 0.205078125` (must equal
  `BINOM.DIST`).
- `BINOMDIST(-1, 10, 0.5, FALSE)` → `#NUM!` (number_s < 0).

## CHIDIST

### Vendor baseline
Excel (legacy / compatibility).

### Signature
`CHIDIST(x, deg_freedom)`.

### Semantics
Right-tailed probability of the chi-squared distribution:
`CHIDIST = P(X > x)` where `X ~ chi²(deg_freedom)`. No `cumulative` flag
— always the right-tail CDF.

### Edge cases & errors
- Non-numeric argument → `#VALUE!`.
- `x < 0` → `#NUM!`.
- `deg_freedom < 1` or `deg_freedom > 10^10` → `#NUM!`.
- Non-integer `deg_freedom` truncated.

### Deprecated alias relationship
Legacy form of `CHISQ.DIST.RT` (**right-tail**). Beware: the newer
**left-tailed** CHISQ.DIST is *not* the direct replacement — `CHIDIST`
corresponds to `CHISQ.DIST.RT`. Numeric outputs must match for
identical inputs.

### Array / spill behavior
MS docs silent.

### Sources
- <https://support.microsoft.com/en-us/office/chidist-function-c90d0fbc-5b56-4f5f-ab57-34af1bf6897e>

### Candidate harness cases
- `CHIDIST(18.307, 10)` → `≈ 0.0500006` (≈ 5% right-tail probability).
- `CHIDIST(-1, 5)` → `#NUM!` (x < 0).
- `CHIDIST(1, 0)` → `#NUM!` (deg_freedom < 1).

## CHIINV

### Vendor baseline
Excel (legacy / compatibility).

### Signature
`CHIINV(probability, deg_freedom)`.

### Semantics
Inverse of the right-tailed chi-squared CDF. Returns `x` such that
`CHIDIST(x, deg_freedom) = probability`.

### Edge cases & errors
- Non-numeric argument → `#VALUE!`.
- `probability < 0` or `> 1` → `#NUM!`.
- `deg_freedom < 1` → `#NUM!`.
- Non-integer `deg_freedom` truncated.
- Iterative solver failing to converge after 100 iterations → `#N/A`.

### Deprecated alias relationship
Legacy form of `CHISQ.INV.RT`. Same argument order, same numeric output
for identical inputs.

### Array / spill behavior
MS docs silent.

### Sources
- <https://support.microsoft.com/en-us/office/chiinv-function-cfbea3f6-6e4f-40c9-a87f-20472e0512af>

### Candidate harness cases
- `CHIINV(0.05, 10)` → `≈ 18.307` (round-trip of the CHIDIST example).
- `CHIINV(2, 10)` → `#NUM!` (probability > 1).

## CHISQ.DIST

### Vendor baseline
Excel.

### Signature
`CHISQ.DIST(x, deg_freedom, cumulative)`.

### Semantics
Left-tailed chi-squared distribution. `cumulative = TRUE` returns
`P(X <= x)`; `cumulative = FALSE` returns the PDF value at `x`.

### Edge cases & errors
- Non-numeric argument → `#VALUE!`.
- `x < 0` → `#NUM!`.
- `deg_freedom < 1` or `deg_freedom > 10^10` → `#NUM!`.
- Non-integer `deg_freedom` truncated.

### Deprecated alias relationship
Not a direct replacement for any legacy function (the legacy `CHIDIST`
is right-tailed; `CHISQ.DIST` is left-tailed and adds a PDF mode).
`CHISQ.DIST(x, df, TRUE) = 1 - CHISQ.DIST.RT(x, df) = 1 - CHIDIST(x, df)`.

### Array / spill behavior
MS docs silent.

### Sources
- <https://support.microsoft.com/en-us/office/chisq-dist-function-8486b05e-5c05-4942-a9ea-f6b341518732>

### Candidate harness cases
- `CHISQ.DIST(0.5, 1, TRUE)` → `≈ 0.52049988` (MS example).
- `CHISQ.DIST(2, 3, FALSE)` → `≈ 0.20755375` (MS example, PDF).
- `CHISQ.DIST(-0.1, 3, TRUE)` → `#NUM!` (x < 0).

## CHISQ.DIST.RT

### Vendor baseline
Excel.

### Signature
`CHISQ.DIST.RT(x, deg_freedom)`.

### Semantics
Right-tailed chi-squared CDF: `P(X > x)`. No `cumulative` flag.

### Edge cases & errors
- Non-numeric argument → `#VALUE!`.
- `x < 0` → `#NUM!`.
- `deg_freedom < 1` or `deg_freedom > 10^10` → `#NUM!`.
- Non-integer `deg_freedom` truncated.

### Deprecated alias relationship
Modern replacement for the legacy `CHIDIST`; same argument order, same
numeric result.

### Array / spill behavior
MS docs silent.

### Sources
- <https://support.microsoft.com/en-us/office/chisq-dist-rt-function-dc4832e8-ed2b-49ae-8d7c-b28d5804c0f2>

### Candidate harness cases
- `CHISQ.DIST.RT(18.307, 10)` → `≈ 0.0500006` (MS example).
- `CHISQ.DIST.RT(3, 0)` → `#NUM!` (deg_freedom < 1).

## CHISQ.INV

### Vendor baseline
Excel.

### Signature
`CHISQ.INV(probability, deg_freedom)`.

### Semantics
Inverse of the **left-tailed** chi-squared CDF. Returns `x` such that
`CHISQ.DIST(x, df, TRUE) = probability`.

### Edge cases & errors
- Non-numeric argument → `#VALUE!`.
- `probability < 0` or `> 1` → `#NUM!`.
- `deg_freedom < 1` or `deg_freedom > 10^10` → `#NUM!`.
- Non-integer `deg_freedom` truncated.

### Deprecated alias relationship
No legacy predecessor; `CHIINV` was right-tailed. `CHISQ.INV(p, df)`
is the **left-tailed** inverse and relates to `CHISQ.INV.RT` via
`CHISQ.INV(p, df) = CHISQ.INV.RT(1 - p, df)`.

### Array / spill behavior
MS docs silent.

### Sources
- <https://support.microsoft.com/en-us/office/chisq-inv-function-400db556-62b3-472d-80b3-254723e7092f>

### Candidate harness cases
- `CHISQ.INV(0.93, 1)` → `≈ 3.283020286` (MS example).
- `CHISQ.INV(0.6, 2)` → `≈ 1.832581464` (MS example).
- `CHISQ.INV(-0.1, 2)` → `#NUM!` (probability < 0).

## CHISQ.INV.RT

### Vendor baseline
Excel.

### Signature
`CHISQ.INV.RT(probability, deg_freedom)`.

### Semantics
Inverse of the **right-tailed** chi-squared CDF. If
`probability = CHISQ.DIST.RT(x, df)`, then `CHISQ.INV.RT(probability,
df) = x`. Used for critical values in chi-squared tests.

### Edge cases & errors
- Non-numeric argument → `#VALUE!`.
- `probability < 0` or `> 1` → `#NUM!`.
- `deg_freedom < 1` → `#NUM!`.
- Non-integer `deg_freedom` truncated.
- Iterative search failure after 64 iterations → `#N/A`.

### Deprecated alias relationship
Modern replacement for the legacy `CHIINV`; same argument order, same
numeric result.

### Array / spill behavior
MS docs silent.

### Sources
- <https://support.microsoft.com/en-us/office/chisq-inv-rt-function-435b5ed8-98d5-4da6-823f-293e2cbc94fe>

### Candidate harness cases
- `CHISQ.INV.RT(0.05, 10)` → `≈ 18.307038` (round-trip).
- `CHISQ.INV.RT(0, 10)` → typically `+Infinity` region; MS docs do not
  pin exact behavior at `probability = 0`. Harness should record live
  Excel.
- `CHISQ.INV.RT(0.5, 0)` → `#NUM!` (deg_freedom < 1).

## CHISQ.TEST

### Vendor baseline
Excel.

### Signature
`CHISQ.TEST(actual_range, expected_range)`.

### Semantics
Two-tailed (here: upper-tail) chi-squared test p-value under the null
hypothesis of independence:
`P(χ² statistic >= computed value | H0)` where the statistic is
`Σ (actual - expected)² / expected` over all cells of the two ranges.

### Edge cases & errors
- Both ranges must contain the same number of data points; mismatch →
  `#N/A`.
- Degrees of freedom rule:
  - `df = (r - 1) * (c - 1)` when `r > 1` and `c > 1`,
  - `df = c - 1` when `r = 1`,
  - `df = r - 1` when `c = 1`,
  - `r = c = 1` is not permitted → `#N/A`.
- Expected values should be > 0; `expected = 0` makes the statistic
  undefined (`#DIV/0!` by implication of the formula).

### Deprecated alias relationship
Modern replacement for `CHITEST`. Same argument order, same numeric
result.

### Array / spill behavior
Aggregates two ranges to a scalar; no spill.

### Sources
- <https://support.microsoft.com/en-us/office/chisq-test-function-2e8a7861-b14a-4985-aa93-fb88de3f260f>

### Candidate harness cases
- `CHISQ.TEST({58,35;11,25;10,23}, {45.35,47.65;17.56,18.44,…})` →
  per-MS-example ≈ `0.0003082` (2-row × 2-col MS worksheet).
- `CHISQ.TEST({1,2,3}, {1,2,3,4})` → `#N/A` (size mismatch).
- `CHISQ.TEST({5}, {5})` → `#N/A` (r = c = 1 disallowed).

## CHITEST

### Vendor baseline
Excel (legacy / compatibility).

### Signature
`CHITEST(actual_range, expected_range)`.

### Semantics
Identical to `CHISQ.TEST`.

### Edge cases & errors
- Size mismatch between ranges → `#N/A`.
- `r = c = 1` → `#N/A`.
- Expected cell = 0 → `#DIV/0!` (implicit from formula).

### Deprecated alias relationship
Legacy form of `CHISQ.TEST`. Microsoft notes the new function "may
provide improved accuracy"; same signature and same numeric result.

### Array / spill behavior
Same as `CHISQ.TEST` — scalar result.

### Sources
- <https://support.microsoft.com/en-us/office/chitest-function-981ff871-b694-4134-848e-38ec704577ac>

### Candidate harness cases
- `CHITEST` must equal `CHISQ.TEST` on any pair of ranges of equal
  dimensions; a harness equivalence case is sufficient.
- `CHITEST({1,2,3}, {1,2})` → `#N/A` (size mismatch).

## CONFIDENCE

### Vendor baseline
Excel (legacy / compatibility).

### Signature
`CONFIDENCE(alpha, standard_dev, size)`.

### Semantics
Half-width of the `(1 - alpha)` confidence interval for the population
mean using the **normal** distribution (known population standard
deviation). The interval is `sample_mean ± CONFIDENCE(...)`.
Computationally equal to `NORM.S.INV(1 - alpha/2) * standard_dev /
SQRT(size)`.

### Edge cases & errors
- Non-numeric argument → `#VALUE!`.
- `alpha <= 0` or `>= 1` → `#NUM!`.
- `standard_dev <= 0` → `#NUM!`.
- `size < 1` → `#NUM!`.
- Non-integer `size` truncated.

### Deprecated alias relationship
Legacy form of `CONFIDENCE.NORM`; same arg order, same numeric result.

### Array / spill behavior
MS docs silent.

### Sources
- <https://support.microsoft.com/en-us/office/confidence-function-75ccc007-f77c-4343-bc14-673642091ad6>

### Candidate harness cases
- `CONFIDENCE(0.05, 2.5, 50)` → `≈ 0.692952` (MS example).
- `CONFIDENCE(0, 2.5, 50)` → `#NUM!` (alpha <= 0).
- `CONFIDENCE(0.05, 2.5, 0)` → `#NUM!` (size < 1).

## CONFIDENCE.NORM

### Vendor baseline
Excel.

### Signature
`CONFIDENCE.NORM(alpha, standard_dev, size)`.

### Semantics
Identical to `CONFIDENCE`. Half-width of the normal-based
`(1 - alpha)` confidence interval for the population mean.

### Edge cases & errors
- Non-numeric argument → `#VALUE!`.
- `alpha <= 0` or `>= 1` → `#NUM!`.
- `standard_dev <= 0` → `#NUM!`.
- `size < 1` → `#NUM!`.
- Non-integer `size` truncated.

### Deprecated alias relationship
Modern replacement for `CONFIDENCE`; same argument order, same numeric
result for identical inputs.

### Array / spill behavior
MS docs silent.

### Sources
- <https://support.microsoft.com/en-us/office/confidence-norm-function-7cec58a6-85bb-488d-91c3-63828d4fbfd4>

### Candidate harness cases
- `CONFIDENCE.NORM(0.05, 2.5, 50)` → `≈ 0.692952` (must equal
  `CONFIDENCE`).
- `CONFIDENCE.NORM(0.05, -1, 50)` → `#NUM!` (standard_dev <= 0).

## CONFIDENCE.T

### Vendor baseline
Excel.

### Signature
`CONFIDENCE.T(alpha, standard_dev, size)`.

### Semantics
Half-width of the `(1 - alpha)` confidence interval for the population
mean using a **Student's t** distribution with `size - 1` degrees of
freedom. Computationally equal to `T.INV.2T(alpha, size - 1) *
standard_dev / SQRT(size)`. Appropriate when the population standard
deviation is unknown and sample size is small.

### Edge cases & errors
- Non-numeric argument → `#VALUE!`.
- `alpha <= 0` or `>= 1` → `#NUM!`.
- `standard_dev <= 0` → `#NUM!`.
- `size = 1` → `#DIV/0!` (t with 0 df).
- Non-integer `size` truncated.

### Deprecated alias relationship
No legacy predecessor; introduced alongside the dotted family.

### Array / spill behavior
MS docs silent.

### Sources
- <https://support.microsoft.com/en-us/office/confidence-t-function-e8eca395-6c3a-4ba9-9003-79ccc61d3c53>

### Candidate harness cases
- `CONFIDENCE.T(0.05, 1, 50)` → `≈ 0.284196855` (MS example).
- `CONFIDENCE.T(0.05, 1, 1)` → `#DIV/0!` (size = 1).

## CRITBINOM

### Vendor baseline
Excel (legacy / compatibility).

### Signature
`CRITBINOM(trials, probability_s, alpha)`.

### Semantics
Smallest integer `k` such that the binomial cumulative
`P(X <= k; trials, probability_s) >= alpha`. Identical to `BINOM.INV`.

### Edge cases & errors
- Non-numeric argument → `#VALUE!`.
- `trials < 0` → `#NUM!`.
- `probability_s <= 0` or `>= 1` → `#NUM!`.
- `alpha <= 0` or `>= 1` → `#NUM!`.
- Non-integer `trials` truncated.

### Deprecated alias relationship
Legacy name for `BINOM.INV`. Same argument order (`trials,
probability_s, alpha`), same integer result.

### Array / spill behavior
MS docs silent.

### Sources
- <https://support.microsoft.com/en-us/office/critbinom-function-eb6b871d-796b-4d21-b69b-e4350d5f407b>

### Candidate harness cases
- `CRITBINOM(6, 0.5, 0.75)` → `4` (must equal `BINOM.INV(6, 0.5, 0.75)`).
- `CRITBINOM(6, 0, 0.5)` → `#NUM!` (probability_s <= 0).

## EXPON.DIST

### Vendor baseline
Excel.

### Signature
`EXPON.DIST(x, lambda, cumulative)`.

### Semantics
Exponential distribution at `x` with rate `lambda`. `cumulative = TRUE`
returns `P(X <= x) = 1 - e^(-lambda * x)` for `x >= 0`;
`cumulative = FALSE` returns the PDF `lambda * e^(-lambda * x)`. Used
to model inter-event times (e.g. time to next arrival).

### Edge cases & errors
- Non-numeric argument → `#VALUE!`.
- `x < 0` → `#NUM!`.
- `lambda <= 0` → `#NUM!`.

### Deprecated alias relationship
Modern replacement for `EXPONDIST`; same argument order, same result.

### Array / spill behavior
MS docs silent.

### Sources
- <https://support.microsoft.com/en-us/office/expon-dist-function-4c12ae24-e563-4155-bf3e-8b78b6ae140e>

### Candidate harness cases
- `EXPON.DIST(0.2, 10, TRUE)` → `≈ 0.86466472` (CDF; MS example).
- `EXPON.DIST(0.2, 10, FALSE)` → `≈ 1.35335283` (PDF; MS example).
- `EXPON.DIST(-1, 10, TRUE)` → `#NUM!` (x < 0).

## EXPONDIST

### Vendor baseline
Excel (legacy / compatibility).

### Signature
`EXPONDIST(x, lambda, cumulative)`.

### Semantics
Identical to `EXPON.DIST`.

### Edge cases & errors
- Non-numeric `x` / `lambda` → `#VALUE!`.
- `x < 0` → `#NUM!`.
- `lambda <= 0` → `#NUM!`.

### Deprecated alias relationship
Legacy name for `EXPON.DIST`; same arg order, same numeric result.

### Array / spill behavior
MS docs silent.

### Sources
- <https://support.microsoft.com/en-us/office/expondist-function-68ab45fd-cd6d-4887-9770-9357eb8ee06a>

### Candidate harness cases
- `EXPONDIST(0.2, 10, TRUE)` → `≈ 0.86466472` (must equal
  `EXPON.DIST`).
- `EXPONDIST(1, 0, FALSE)` → `#NUM!` (lambda <= 0).

## F.DIST

### Vendor baseline
Excel.

### Signature
`F.DIST(x, deg_freedom1, deg_freedom2, cumulative)`.

### Semantics
F-distribution PDF or **left-tailed** CDF at `x`. `cumulative = TRUE`
returns `P(X <= x)`; `cumulative = FALSE` returns the PDF value at `x`.
Used to assess whether two datasets have different variance levels.

### Edge cases & errors
- Non-numeric argument → `#VALUE!`.
- `x < 0` → `#NUM!`.
- `deg_freedom1 < 1` or `deg_freedom2 < 1` → `#NUM!`.
- Non-integer degrees-of-freedom truncated.

### Deprecated alias relationship
Not a direct replacement for the legacy `FDIST` (`FDIST` is right-tailed).
`F.DIST(x, d1, d2, TRUE) = 1 - F.DIST.RT(x, d1, d2) = 1 - FDIST(x, d1, d2)`.

### Array / spill behavior
MS docs silent.

### Sources
- <https://support.microsoft.com/en-us/office/f-dist-function-a887efdc-7c8e-46cb-a74a-f884cd29b25d>

### Candidate harness cases
- `F.DIST(15.2069, 6, 4, TRUE)` → `≈ 0.99` (MS example).
- `F.DIST(15.2069, 6, 4, FALSE)` → `≈ 0.0012238` (MS example).
- `F.DIST(-1, 6, 4, TRUE)` → `#NUM!` (x < 0).

## F.DIST.RT

### Vendor baseline
Excel.

### Signature
`F.DIST.RT(x, deg_freedom1, deg_freedom2)`.

### Semantics
Right-tailed F CDF: `P(X > x)`. No `cumulative` flag.

### Edge cases & errors
- Non-numeric argument → `#VALUE!`.
- `x < 0` → `#NUM!`.
- `deg_freedom1 < 1` or `deg_freedom2 < 1` → `#NUM!`.
- Non-integer degrees-of-freedom truncated.

### Deprecated alias relationship
Modern replacement for `FDIST`; same argument order, same numeric
result.

### Array / spill behavior
MS docs silent.

### Sources
- <https://support.microsoft.com/en-us/office/f-dist-rt-function-d74cbb00-6017-4ac9-b7d7-6049badc0520>

### Candidate harness cases
- `F.DIST.RT(15.2069, 6, 4)` → `≈ 0.01` (MS example).
- `F.DIST.RT(1, 0, 4)` → `#NUM!` (deg_freedom1 < 1).

## F.INV

### Vendor baseline
Excel.

### Signature
`F.INV(probability, deg_freedom1, deg_freedom2)`.

### Semantics
Inverse of the **left-tailed** F CDF. Returns `x` such that
`F.DIST(x, d1, d2, TRUE) = probability`.

### Edge cases & errors
- Non-numeric argument → `#VALUE!`.
- `probability < 0` or `> 1` → `#NUM!`.
- `deg_freedom1 < 1` or `deg_freedom2 < 1` → `#NUM!`.
- Non-integer degrees-of-freedom truncated.

### Deprecated alias relationship
No direct legacy predecessor. `FINV` is the **right-tailed** inverse.
`F.INV(p, d1, d2) = F.INV.RT(1 - p, d1, d2) = FINV(1 - p, d1, d2)`.

### Array / spill behavior
MS docs silent.

### Sources
- <https://support.microsoft.com/en-us/office/f-inv-function-0dda0cf9-4ea0-42fd-8c3c-417a1ff30dbe>

### Candidate harness cases
- `F.INV(0.01, 6, 4)` → `≈ 0.10930991` (MS example).
- `F.INV(1.5, 6, 4)` → `#NUM!` (probability > 1).

## F.INV.RT

### Vendor baseline
Excel.

### Signature
`F.INV.RT(probability, deg_freedom1, deg_freedom2)`.

### Semantics
Inverse of the right-tailed F CDF. If `probability = F.DIST.RT(x, d1,
d2)`, then `F.INV.RT(probability, d1, d2) = x`.

### Edge cases & errors
- Non-numeric argument → `#VALUE!`.
- `probability` outside `[0, 1]` → `#NUM!`.
- `deg_freedom1 < 1` or `deg_freedom2 < 1` → `#NUM!`.
- `deg_freedom2 >= 10^10` → `#NUM!`.
- Non-convergence after 64 iterations → `#N/A`.

### Deprecated alias relationship
Modern replacement for `FINV`; same argument order, same numeric result.

### Array / spill behavior
MS docs silent.

### Sources
- <https://support.microsoft.com/en-us/office/f-inv-rt-function-d371aa8f-b0b1-40ef-9cc2-496f0693ac00>

### Candidate harness cases
- `F.INV.RT(0.01, 6, 4)` → `≈ 15.20686` (MS example).
- `F.INV.RT(0.5, 0, 4)` → `#NUM!` (deg_freedom1 < 1).

## F.TEST

### Vendor baseline
Excel.

### Signature
`F.TEST(array1, array2)`.

### Semantics
Returns the **two-tailed** probability from an F-test that the
variances of `array1` and `array2` are not significantly different.
Formally: `2 * min(P(F <= F_obs), P(F >= F_obs))` with `F_obs =
VAR(array1) / VAR(array2)` and degrees of freedom `(n1 - 1, n2 - 1)`.
Text, logicals, and empty cells in the arrays are ignored; zeros are
included.

### Edge cases & errors
- Either array has fewer than 2 data points → `#DIV/0!`.
- Either array has zero variance → `#DIV/0!`.

### Deprecated alias relationship
Modern replacement for `FTEST`; same argument order, same numeric
result.

### Array / spill behavior
Aggregates two ranges to a scalar; no spill.

### Sources
- <https://support.microsoft.com/en-us/office/f-test-function-100a59e7-4108-46f8-8443-78ffacb6c0a7>

### Candidate harness cases
- `F.TEST({6,7,9,15,21}, {20,28,31,38,40})` → `≈ 0.64831785` (MS
  example).
- `F.TEST({5,5,5}, {1,2,3})` → `#DIV/0!` (first array variance = 0).
- `F.TEST({1}, {1,2,3})` → `#DIV/0!` (first array has < 2 points).

## FDIST

### Vendor baseline
Excel (legacy / compatibility).

### Signature
`FDIST(x, deg_freedom1, deg_freedom2)`.

### Semantics
Right-tailed F CDF: `P(F > x)`. No `cumulative` flag; no PDF mode.

### Edge cases & errors
- Non-numeric argument → `#VALUE!`.
- `x < 0` → `#NUM!`.
- `deg_freedom1 < 1` / `>= 10^10` or `deg_freedom2 < 1` / `>= 10^10` →
  `#NUM!`.
- Non-integer degrees-of-freedom truncated.

### Deprecated alias relationship
Legacy form of `F.DIST.RT`. Microsoft notes two newer alternatives:
`F.DIST` (left-tailed with PDF mode) and `F.DIST.RT` (direct
replacement). `FDIST` must match `F.DIST.RT` numerically.

### Array / spill behavior
MS docs silent.

### Sources
- <https://support.microsoft.com/en-us/office/fdist-function-ecf76fba-b3f1-4e7d-a57e-6a5b7460b786>

### Candidate harness cases
- `FDIST(15.2069, 6, 4)` → `≈ 0.01` (must equal `F.DIST.RT`).
- `FDIST(-1, 6, 4)` → `#NUM!` (x < 0).

## FINV

### Vendor baseline
Excel (legacy / compatibility).

### Signature
`FINV(probability, deg_freedom1, deg_freedom2)`.

### Semantics
Inverse of the right-tailed F CDF. If `p = FDIST(x, d1, d2)`, then
`FINV(p, d1, d2) = x`.

### Edge cases & errors
- Non-numeric argument → `#VALUE!`.
- `probability` outside `[0, 1]` → `#NUM!`.
- `deg_freedom1 < 1` / `>= 10^10`, or `deg_freedom2 < 1` / `>= 10^10` →
  `#NUM!`.
- Non-convergence after 100 iterations → `#N/A`.

### Deprecated alias relationship
Legacy form of `F.INV.RT`. Same argument order; same numeric result.

### Array / spill behavior
MS docs silent.

### Sources
- <https://support.microsoft.com/en-us/office/finv-function-4d46c97c-c368-4852-bc15-41e8e31140b1>

### Candidate harness cases
- `FINV(0.01, 6, 4)` → `≈ 15.20686` (must equal `F.INV.RT`).
- `FINV(-0.1, 6, 4)` → `#NUM!` (probability < 0).

## FISHER

### Vendor baseline
Excel.

### Signature
`FISHER(x)`.

### Semantics
Fisher transformation: `FISHER(x) = 0.5 * ln((1 + x) / (1 - x))` for
`x` in the open interval `(-1, 1)`. The output is unitless and ranges
over `(-∞, +∞)`. (MS docs do not describe the output as radians; prior
notes that mentioned radians were mistaken — the transform is
dimensionless.) Used to make sample correlation coefficients
approximately normal for hypothesis testing.

### Edge cases & errors
- `x` non-numeric → `#VALUE!`.
- `x <= -1` or `x >= 1` → `#NUM!`.

### Deprecated alias relationship
No legacy predecessor.

### Array / spill behavior
MS docs silent.

### Sources
- <https://support.microsoft.com/en-us/office/fisher-function-d656523c-5076-4f95-b87b-7741bf236c69>

### Candidate harness cases
- `FISHER(0.75)` → `≈ 0.9729551` (MS example).
- `FISHER(0)` → `0`.
- `FISHER(1)` → `#NUM!` (boundary excluded).

## FISHERINV

### Vendor baseline
Excel.

### Signature
`FISHERINV(y)`.

### Semantics
Inverse Fisher transformation:
`FISHERINV(y) = (e^(2y) - 1) / (e^(2y) + 1)`. Maps the whole real
line into `(-1, 1)`. Round-trip: if `y = FISHER(x)`, then
`FISHERINV(y) = x`.

### Edge cases & errors
- `y` non-numeric → `#VALUE!`.
- No `#NUM!` cases documented — `y` can be any real (including large
  magnitudes; output saturates near ±1).

### Deprecated alias relationship
No legacy predecessor.

### Array / spill behavior
MS docs silent.

### Sources
- <https://support.microsoft.com/en-us/office/fisherinv-function-62504b39-415a-4284-a285-19c8e82f86bb>

### Candidate harness cases
- `FISHERINV(0.972955)` → `≈ 0.75` (MS example, round-trip of FISHER).
- `FISHERINV(0)` → `0`.
- `FISHERINV("abc")` → `#VALUE!`.

## FTEST

### Vendor baseline
Excel (legacy / compatibility).

### Signature
`FTEST(array1, array2)`.

### Semantics
Identical to `F.TEST`: two-tailed p-value that variances of the two
arrays are not significantly different.

### Edge cases & errors
- Either array has fewer than 2 data points → `#DIV/0!`.
- Either array has zero variance → `#DIV/0!`.

### Deprecated alias relationship
Legacy name for `F.TEST`. Same argument order, same numeric result.

### Array / spill behavior
Scalar result.

### Sources
- <https://support.microsoft.com/en-us/office/ftest-function-4c9e1202-53fe-428c-a737-976f6fc3f9fd>

### Candidate harness cases
- `FTEST({6,7,9,15,21}, {20,28,31,38,40})` → `≈ 0.64831785` (must equal
  `F.TEST`).
- `FTEST({1,1,1}, {2,3,4})` → `#DIV/0!` (first array variance = 0).

## GAMMA

### Vendor baseline
Excel (Excel 2013+).

### Signature
`GAMMA(number)` — one required numeric argument.

### Semantics
Returns the Gamma function value `Γ(number)`. For positive integers `n`,
`GAMMA(n) = (n - 1)!`. Unlike `GAMMALN`, this returns `Γ(x)` directly,
not its natural log.

### Edge cases & errors
- `number` is a negative integer or `0` → `#NUM!` (poles of `Γ`).
- `number` non-numeric / invalid → `#VALUE!`.
- Non-integer negatives are allowed (`Γ(-0.5)` etc.).

### Deprecated alias relationship
No legacy predecessor. Orthogonal to `GAMMALN` (which returns
`ln(Γ(x))`) and to `GAMMA.DIST` (which evaluates the distribution
PDF/CDF).

### Array / spill behavior
MS docs silent.

### Sources
- <https://support.microsoft.com/en-us/office/gamma-function-ce1702b1-cf55-471d-8307-f83be0fc5297>

### Candidate harness cases
- `GAMMA(5)` → `24` (i.e. `4! = 24`).
- `GAMMA(0.5)` → `≈ 1.7724539` (`sqrt(pi)`).
- `GAMMA(0)` → `#NUM!`.
- `GAMMA(-3)` → `#NUM!` (negative integer).

## GAMMA.DIST

### Vendor baseline
Excel.

### Signature
`GAMMA.DIST(x, alpha, beta, cumulative)`.

### Semantics
Gamma distribution with shape `alpha` and scale `beta` (note:
parameter-by-scale convention, not rate). `cumulative = TRUE` returns
the CDF `P(X <= x)`; `cumulative = FALSE` returns the PDF at `x`. When
`beta = 1` the result is the standard Gamma distribution; when
`alpha = 1` the Gamma reduces to an exponential; when `alpha = n/2` and
`beta = 2` it corresponds to chi-squared with `n` degrees of freedom.

### Edge cases & errors
- `x`, `alpha`, or `beta` non-numeric → `#VALUE!`.
- `x < 0` → `#NUM!`.
- `alpha <= 0` or `beta <= 0` → `#NUM!`.

### Deprecated alias relationship
Modern replacement for `GAMMADIST`; same argument order, same numeric
result.

### Array / spill behavior
MS docs silent.

### Sources
- <https://support.microsoft.com/en-us/office/gamma-dist-function-9b6f1538-d11c-4d5f-8966-21f6a2201def>

### Candidate harness cases
- `GAMMA.DIST(10.00001131, 9, 2, FALSE)` → `≈ 0.03263913` (MS example,
  PDF).
- `GAMMA.DIST(10.00001131, 9, 2, TRUE)` → `≈ 0.068094` (MS example,
  CDF).
- `GAMMA.DIST(-0.1, 2, 1, TRUE)` → `#NUM!` (x < 0).

## GAMMA.INV

### Vendor baseline
Excel.

### Signature
`GAMMA.INV(probability, alpha, beta)`.

### Semantics
Inverse of the cumulative Gamma distribution: if `p = GAMMA.DIST(x,
alpha, beta, TRUE)`, then `GAMMA.INV(p, alpha, beta) = x`. Valid
probability range is `0 <= probability < 1`.

### Edge cases & errors
- Non-numeric argument → `#VALUE!`.
- `probability < 0` or `probability >= 1` → `#NUM!`.
- `alpha <= 0` or `beta <= 0` → `#NUM!`.
- Iterative search failing to converge → `#N/A`.

### Deprecated alias relationship
Modern replacement for `GAMMAINV`; same argument order, same numeric
result.

### Array / spill behavior
MS docs silent.

### Sources
- <https://support.microsoft.com/en-us/office/gamma-inv-function-74991443-c2b0-4be5-aaab-1aa4d71fbb18>

### Candidate harness cases
- `GAMMA.INV(0.068094, 9, 2)` → `≈ 10.00001131` (round-trip of the
  GAMMA.DIST example).
- `GAMMA.INV(1, 2, 3)` → `#NUM!` (probability >= 1).
- `GAMMA.INV(0.5, 0, 1)` → `#NUM!` (alpha <= 0).

## GAMMADIST

### Vendor baseline
Excel (legacy / compatibility).

### Signature
`GAMMADIST(x, alpha, beta, cumulative)`.

### Semantics
Identical to `GAMMA.DIST`. PDF when `cumulative = FALSE`, CDF when
`TRUE`.

### Edge cases & errors
- `x`, `alpha`, or `beta` non-numeric → `#VALUE!`.
- `x < 0` → `#NUM!`.
- `alpha <= 0` or `beta <= 0` → `#NUM!`.

### Deprecated alias relationship
Legacy name for `GAMMA.DIST`; same arg order, same numeric result.

### Array / spill behavior
MS docs silent.

### Sources
- <https://support.microsoft.com/en-us/office/gammadist-function-7327c94d-0f05-4511-83df-1dd7ed23e19e>

### Candidate harness cases
- `GAMMADIST(10.00001131, 9, 2, FALSE)` → `≈ 0.03263913` (must equal
  `GAMMA.DIST`).
- `GAMMADIST(-1, 2, 1, FALSE)` → `#NUM!` (x < 0).

## GAMMAINV

### Vendor baseline
Excel (legacy / compatibility).

### Signature
`GAMMAINV(probability, alpha, beta)`.

### Semantics
Identical to `GAMMA.INV`.

### Edge cases & errors
- Non-numeric argument → `#VALUE!`.
- `probability < 0` or `probability > 1` → `#NUM!`.
- `alpha <= 0` or `beta <= 0` → `#NUM!`.
- Non-convergence after 100 iterations → `#N/A`.

### Deprecated alias relationship
Legacy name for `GAMMA.INV`. Same argument order, same numeric result.

### Array / spill behavior
MS docs silent.

### Sources
- <https://support.microsoft.com/en-us/office/gammainv-function-06393558-37ab-47d0-aa63-432f99e7916d>

### Candidate harness cases
- `GAMMAINV(0.068094, 9, 2)` → `≈ 10.00001131` (must equal
  `GAMMA.INV`).
- `GAMMAINV(2, 9, 2)` → `#NUM!` (probability > 1).

## GAMMALN

### Vendor baseline
Excel.

### Signature
`GAMMALN(x)`.

### Semantics
Returns the natural logarithm `ln(Γ(x))`. For integer `i` this satisfies
`EXP(GAMMALN(i)) = (i - 1)!`. Used for numerically stable factorial /
Beta-function computations where `Γ(x)` would overflow.

Note: MS docs define the function only for `x > 0`, so the
absolute-value refinement `ln(|Γ(x)|)` mentioned for some reference
implementations is not required by Excel — MS explicitly treats
`x <= 0` as an error.

### Edge cases & errors
- `x` non-numeric → `#VALUE!`.
- `x <= 0` → `#NUM!`.

### Deprecated alias relationship
Distinct from — but conceptually adjacent to — `GAMMALN.PRECISE`, which
offers improved precision but is documented with the same signature
and the same domain.

### Array / spill behavior
MS docs silent.

### Sources
- <https://support.microsoft.com/en-us/office/gammaln-function-b838c48b-c65f-484f-9e1d-141c55470eb9>

### Candidate harness cases
- `GAMMALN(4)` → `≈ 1.7917595` (MS example; `ln(3!) = ln(6)`).
- `GAMMALN(1)` → `0` (`ln(0!) = 0`).
- `GAMMALN(0)` → `#NUM!`.

## GAMMALN.PRECISE

### Vendor baseline
Excel (introduced Excel 2010; MS docs show the function in current
versions without highlighting the introduction date).

### Signature
`GAMMALN.PRECISE(x)`.

### Semantics
Natural logarithm of the gamma function, `ln(Γ(x))`, computed with
expanded precision relative to `GAMMALN`. For integer `i`,
`EXP(GAMMALN.PRECISE(i)) = (i - 1)!`.

### Edge cases & errors
- `x` non-numeric → `#VALUE!`.
- `x <= 0` → `#NUM!`.

### Deprecated alias relationship
Not a deprecation. `GAMMALN.PRECISE` was added in Excel 2010 as a
more-accurate sibling of `GAMMALN`; both functions remain supported and
are intended to produce numerically-close results for the same input,
but may differ in the last few ULP for large `x`.

### Array / spill behavior
MS docs silent.

### Sources
- <https://support.microsoft.com/en-us/office/gammaln-precise-function-5cdfe601-4e1e-4189-9d74-241ef1caa599>

### Candidate harness cases
- `GAMMALN.PRECISE(4)` → `≈ 1.791759469` (compare to `GAMMALN(4)`).
- `GAMMALN.PRECISE(0)` → `#NUM!`.
- `GAMMALN.PRECISE("x")` → `#VALUE!`.

## GAUSS

### Vendor baseline
Excel (Excel 2013+).

### Signature
`GAUSS(z)`.

### Semantics
Returns `P(0 <= Z <= z)` where `Z ~ N(0, 1)`. Equivalent to
`NORM.S.DIST(z, TRUE) - 0.5`. Used to avoid manually subtracting 0.5
from the standard normal CDF.

### Edge cases & errors
- `z` is not a valid number → `#NUM!`.
- `z` is not a valid data type → `#VALUE!`.

### Deprecated alias relationship
No legacy predecessor. Orthogonal to `NORM.S.DIST`, `NORM.DIST`, etc.

### Array / spill behavior
MS docs silent.

### Sources
- <https://support.microsoft.com/en-us/office/gauss-function-069f1b4e-7dee-4d6a-a71f-4b69044a6b33>

### Candidate harness cases
- `GAUSS(2)` → `≈ 0.47725` (MS example).
- `GAUSS(0)` → `0`.
- `GAUSS(-1)` → `≈ -0.3413` (symmetric: `NORM.S.DIST(-1, TRUE) - 0.5`).
- `GAUSS("x")` → `#VALUE!`.
