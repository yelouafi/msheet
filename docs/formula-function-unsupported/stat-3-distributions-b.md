# STAT-3 — Statistical Distributions B (Hypergeom, Log-normal, Neg-Binom, Normal, Phi, Poisson, T, Weibull, Z) (Unsupported)

Historical note: this batch is now fully superseded. Current implementation evidence lives in [batch-31-statistics-distributions-core.md](../formula-function-conformity-audit/batch-31-statistics-distributions-core.md) for the `NORM*` / `PHI` / `POISSON*` subset, in [batch-33-statistics-easy.md](../formula-function-conformity-audit/batch-33-statistics-easy.md) for `Z.TEST` / `ZTEST`, and in [batch-38-statistics-t-lognorm-discrete.md](../formula-function-conformity-audit/batch-38-statistics-t-lognorm-discrete.md) for the remaining `HYPGEOM*` / `LOGNORM*` / `NEGBINOM*` / `T*` / `WEIBULL*` / `PROB` surface. This file is preserved as archived vendor research from the pre-implementation snapshot.

Forward-looking specification for the STAT-3 batch of Excel statistical distribution functions, preserved from the pre-implementation research set. The batch is dominated by legacy-vs-dotted alias pairs (NORMDIST/NORM.DIST, POISSON/POISSON.DIST, TTEST/T.TEST, etc.) where Microsoft introduced the dotted form in Excel 2010 either to add a `cumulative` flag, to split multi-behavior functions into single-purpose variants (TDIST → T.DIST / T.DIST.RT / T.DIST.2T), or simply for naming hygiene. Legacy functions remain callable for backward compatibility, and conformity should reproduce their behavior (including any documented quirks) rather than redirect silently to the modern form. Vendor references are almost exclusively Microsoft Support / Microsoft Learn; Google Sheets docs were not needed for this batch.

## Summary

| Function | Vendor Baseline | One-line Summary | Primary Source |
|---|---|---|---|
| HYPGEOM.DIST | Excel | Hypergeometric distribution (PMF or CDF via `cumulative`) for sampling without replacement. | MS Support |
| HYPGEOMDIST | Excel (legacy) | Hypergeometric probability mass only (no `cumulative` flag). | MS Support |
| LOGINV | Excel (legacy) | Inverse of lognormal CDF. | MS Support |
| LOGNORM.DIST | Excel | Lognormal distribution (PDF or CDF via `cumulative`). | MS Support |
| LOGNORM.INV | Excel | Inverse of lognormal CDF (modern form). | MS Support |
| LOGNORMDIST | Excel (legacy) | Cumulative lognormal distribution only. | MS Support |
| NEGBINOM.DIST | Excel | Negative binomial distribution (PMF or CDF via `cumulative`). | MS Support |
| NEGBINOMDIST | Excel (legacy) | Negative binomial probability mass only. | MS Support |
| NORM.DIST | Excel | Normal distribution (PDF or CDF). | MS Support |
| NORM.INV | Excel | Inverse of normal CDF. | MS Support |
| NORM.S.DIST | Excel | Standard normal (PDF or CDF via added `cumulative` flag). | MS Support |
| NORM.S.INV | Excel | Inverse of standard normal CDF. | MS Support |
| NORMDIST | Excel (legacy) | Normal distribution; same signature as NORM.DIST. | MS Support |
| NORMINV | Excel (legacy) | Inverse of normal CDF. | MS Support |
| NORMSDIST | Excel (legacy) | Cumulative standard normal only (no `cumulative` flag). | MS Support |
| NORMSINV | Excel (legacy) | Inverse of standard normal CDF. | MS Support |
| PHI | Excel | Density of standard normal at z (φ(z) = (1/√(2π)) e^(-z²/2)). | MS Support |
| POISSON | Excel (legacy) | Poisson distribution (PMF/CDF via `cumulative`). | MS Support |
| POISSON.DIST | Excel | Poisson distribution (modern form). | MS Support |
| PROB | Excel | Probability that values in a range fall within two limits. | MS Support |
| T.DIST | Excel | Left-tailed Student's t (PDF or CDF via `cumulative`). | MS Support |
| T.DIST.2T | Excel | Two-tailed Student's t probability. | MS Support |
| T.DIST.RT | Excel | Right-tailed Student's t probability. | MS Support |
| T.INV | Excel | Left-tailed inverse of Student's t. | MS Support |
| T.INV.2T | Excel | Two-tailed inverse of Student's t. | MS Support |
| T.TEST | Excel | Student's t-test p-value (tails × type matrix). | MS Support |
| TDIST | Excel (legacy) | Right-tailed or two-tailed t (x ≥ 0 only). | MS Support |
| TINV | Excel (legacy) | Two-tailed inverse of Student's t (equivalent to T.INV.2T). | MS Support |
| TTEST | Excel (legacy) | Student's t-test p-value. | MS Support |
| WEIBULL | Excel (legacy) | Weibull distribution (PDF or CDF). | MS Support |
| WEIBULL.DIST | Excel | Weibull distribution (modern form). | MS Support |
| Z.TEST | Excel | One-tailed z-test p-value with optional known σ. | MS Support |
| ZTEST | Excel (legacy) | One-tailed z-test p-value (same signature as Z.TEST). | MS Support |

---

## HYPGEOM.DIST

### Vendor baseline
Excel.

### Signature
`HYPGEOM.DIST(sample_s, number_sample, population_s, number_pop, cumulative)`

### Semantics
Hypergeometric distribution for finite populations with sampling without replacement. `sample_s` = observed successes in the sample; `number_sample` = sample size; `population_s` = successes in the population; `number_pop` = population size. When `cumulative` is TRUE, returns the CDF P(X ≤ sample_s); when FALSE, returns the PMF P(X = sample_s). All arguments are truncated to integers.

### Edge cases & errors
- `#VALUE!` if any argument is nonnumeric.
- `#NUM!` if:
  - `sample_s < 0` or `sample_s > MIN(number_sample, population_s)`.
  - `sample_s < MAX(0, number_sample − number_pop + population_s)` (lower feasibility bound).
  - `number_sample ≤ 0` or `number_sample > number_pop`.
  - `population_s ≤ 0` or `population_s > number_pop`.
  - `number_pop ≤ 0`.

### Deprecated alias relationship
Modern form of legacy `HYPGEOMDIST`. HYPGEOMDIST has the same first four arguments but **lacks** the `cumulative` flag (PMF only). When implementing, HYPGEOM.DIST with `cumulative=FALSE` must equal HYPGEOMDIST for identical inputs.

### Array / spill behavior
MS docs are silent on array spill semantics. Treat as scalar per modern single-value convention; no documented spill contract.

### Sources
- https://support.microsoft.com/en-us/office/hypgeom-dist-function-6dbd547f-1d12-4b1f-8ae5-b0d9e3d22fbf

### Candidate harness cases
- `=HYPGEOM.DIST(1, 4, 8, 20, FALSE)` → ≈ 0.363261 (PMF; baseline MS example).
- `=HYPGEOM.DIST(1, 4, 8, 20, TRUE)` → ≈ 0.466897 (CDF at same point).
- `=HYPGEOM.DIST(5, 4, 8, 20, FALSE)` → `#NUM!` (sample_s exceeds number_sample).

---

## HYPGEOMDIST

### Vendor baseline
Excel (legacy; retained for backward compatibility).

### Signature
`HYPGEOMDIST(sample_s, number_sample, population_s, number_pop)`

### Semantics
Returns only the probability mass (P(X = sample_s)) for a hypergeometric variable. Arguments are truncated to integers.

### Edge cases & errors
- `#VALUE!` if any argument is nonnumeric.
- `#NUM!` if `sample_s` is outside the feasible range [MAX(0, n − N + K), MIN(n, K)], where n=number_sample, K=population_s, N=number_pop, or if `number_sample ≤ 0`, `population_s ≤ 0`, or `number_pop ≤ 0`, or if `number_sample > number_pop` or `population_s > number_pop`.

### Deprecated alias relationship
Legacy. Replaced by `HYPGEOM.DIST`, which adds the `cumulative` flag. No behavioral difference for the mass-function case.

### Array / spill behavior
MS docs silent.

### Sources
- https://support.microsoft.com/en-us/office/hypgeomdist-function-23e37961-2871-4195-9629-d0b2c108a12e

### Candidate harness cases
- `=HYPGEOMDIST(1, 4, 8, 20)` → ≈ 0.363261 (must equal HYPGEOM.DIST(..., FALSE)).
- `=HYPGEOMDIST(-1, 4, 8, 20)` → `#NUM!`.

---

## LOGINV

### Vendor baseline
Excel (legacy).

### Signature
`LOGINV(probability, mean, standard_dev)`

### Semantics
Returns the inverse of the lognormal cumulative distribution at `probability`, where ln(x) ~ Normal(mean, standard_dev). Identity: if `p = LOGNORMDIST(x, mean, standard_dev)` then `LOGINV(p, mean, standard_dev) = x`.

### Edge cases & errors
- `#VALUE!` if any argument is nonnumeric.
- `#NUM!` if `probability ≤ 0` or `probability ≥ 1`.
- `#NUM!` if `standard_dev ≤ 0`.

### Deprecated alias relationship
Replaced by `LOGNORM.INV`. Same signature and semantics; Microsoft recommends LOGNORM.INV for new work.

### Array / spill behavior
MS docs silent.

### Sources
- https://support.microsoft.com/en-us/office/loginv-function-0bd7631a-2725-482b-afb4-de23df77acfe

### Candidate harness cases
- `=LOGINV(0.039084, 3.5, 1.2)` → ≈ 4.0000252 (round-trip with LOGNORMDIST).
- `=LOGINV(0, 3.5, 1.2)` → `#NUM!`.

---

## LOGNORM.DIST

### Vendor baseline
Excel.

### Signature
`LOGNORM.DIST(x, mean, standard_dev, cumulative)`

### Semantics
Returns the lognormal distribution of `x`, where ln(x) ~ Normal(mean, standard_dev). `cumulative=TRUE` → CDF; `cumulative=FALSE` → PDF. Identity when cumulative is TRUE: `LOGNORM.DIST(x, µ, σ, TRUE) = NORM.S.DIST((ln(x)−µ)/σ, TRUE)`.

### Edge cases & errors
- `#VALUE!` if any argument is nonnumeric.
- `#NUM!` if `x ≤ 0` or `standard_dev ≤ 0`.

### Deprecated alias relationship
Modern form of legacy `LOGNORMDIST`. LOGNORMDIST returns only the cumulative value; LOGNORM.DIST adds the `cumulative` flag so both PDF and CDF are available through one function.

### Array / spill behavior
MS docs silent.

### Sources
- https://support.microsoft.com/en-us/office/lognorm-dist-function-eb60d00b-48a9-4217-be2b-6074aee6b070

### Candidate harness cases
- `=LOGNORM.DIST(4, 3.5, 1.2, TRUE)` → ≈ 0.039084 (matches MS example, round-trip with LOGNORM.INV).
- `=LOGNORM.DIST(4, 3.5, 1.2, FALSE)` → ≈ 0.017550 (PDF form).
- `=LOGNORM.DIST(0, 3.5, 1.2, TRUE)` → `#NUM!`.

---

## LOGNORM.INV

### Vendor baseline
Excel.

### Signature
`LOGNORM.INV(probability, mean, standard_dev)`

### Semantics
Inverse of the lognormal CDF: finds `x` such that `LOGNORM.DIST(x, mean, standard_dev, TRUE) = probability`. Round-trip with LOGNORM.DIST.

### Edge cases & errors
- `#VALUE!` if any argument is nonnumeric.
- `#NUM!` if `probability ≤ 0` or `probability ≥ 1`.
- `#NUM!` if `standard_dev ≤ 0`.

### Deprecated alias relationship
Modern form of legacy `LOGINV`. Same semantics; preferred name.

### Array / spill behavior
MS docs silent.

### Sources
- https://support.microsoft.com/en-us/office/lognorm-inv-function-fe79751a-f1f2-4af8-a0a1-e151b2d4f600

### Candidate harness cases
- `=LOGNORM.INV(0.039084, 3.5, 1.2)` → ≈ 4.0000252 (MS example).
- `=LOGNORM.INV(1, 3.5, 1.2)` → `#NUM!`.

---

## LOGNORMDIST

### Vendor baseline
Excel (legacy).

### Signature
`LOGNORMDIST(x, mean, standard_dev)`

### Semantics
Returns the cumulative lognormal distribution (CDF only). Equivalent to `LOGNORM.DIST(x, mean, standard_dev, TRUE)`.

### Edge cases & errors
- `#VALUE!` if any argument is nonnumeric.
- `#NUM!` if `x ≤ 0` or `standard_dev ≤ 0`.

### Deprecated alias relationship
Replaced by `LOGNORM.DIST`, which adds the `cumulative` flag (LOGNORMDIST = LOGNORM.DIST with cumulative forced to TRUE).

### Array / spill behavior
MS docs silent.

### Sources
- https://support.microsoft.com/en-us/office/lognormdist-function-f8d194cb-9ee3-4034-8c75-1bdb3884100b

### Candidate harness cases
- `=LOGNORMDIST(4, 3.5, 1.2)` → ≈ 0.039084.
- `=LOGNORMDIST(-1, 3.5, 1.2)` → `#NUM!`.

---

## NEGBINOM.DIST

### Vendor baseline
Excel.

### Signature
`NEGBINOM.DIST(number_f, number_s, probability_s, cumulative)`

### Semantics
Negative binomial distribution: probability of observing `number_f` failures before the `number_s`-th success, with per-trial success probability `probability_s`. `cumulative=TRUE` → CDF (P(F ≤ number_f)); FALSE → PMF. `number_f` and `number_s` are truncated to integers.

### Edge cases & errors
- `#VALUE!` if any argument is nonnumeric.
- `#NUM!` if `probability_s < 0` or `probability_s > 1`.
- `#NUM!` if `number_f < 0` or `number_s < 1`.

### Deprecated alias relationship
Modern form of legacy `NEGBINOMDIST`. NEGBINOMDIST has no `cumulative` flag (PMF only); NEGBINOM.DIST = NEGBINOMDIST when `cumulative=FALSE`.

### Array / spill behavior
MS docs silent.

### Sources
- https://support.microsoft.com/en-us/office/negbinom-dist-function-c8239f89-c2d0-45bd-b6af-172e570f8599

### Candidate harness cases
- `=NEGBINOM.DIST(10, 5, 0.25, FALSE)` → ≈ 0.055050 (MS example; PMF form).
- `=NEGBINOM.DIST(10, 5, 0.25, TRUE)` → cumulative variant.
- `=NEGBINOM.DIST(10, 0, 0.25, FALSE)` → `#NUM!` (number_s < 1).

---

## NEGBINOMDIST

### Vendor baseline
Excel (legacy).

### Signature
`NEGBINOMDIST(number_f, number_s, probability_s)`

### Semantics
Returns the PMF of the negative binomial distribution only. `number_f` and `number_s` truncated to integers.

### Edge cases & errors
- `#VALUE!` if any argument is nonnumeric.
- `#NUM!` if `probability_s < 0` or `> 1`, or if `number_f < 0` or `number_s < 1`.

### Deprecated alias relationship
Replaced by `NEGBINOM.DIST`. NEGBINOMDIST = NEGBINOM.DIST(..., FALSE).

### Array / spill behavior
MS docs silent.

### Sources
- https://support.microsoft.com/en-us/office/negbinomdist-function-f59b0a37-bae2-408d-b115-a315609ba714

### Candidate harness cases
- `=NEGBINOMDIST(10, 5, 0.25)` → ≈ 0.055050.
- `=NEGBINOMDIST(-1, 5, 0.25)` → `#NUM!`.

---

## NORM.DIST

### Vendor baseline
Excel.

### Signature
`NORM.DIST(x, mean, standard_dev, cumulative)`

### Semantics
Returns the normal distribution for the given mean and standard deviation. `cumulative=TRUE` → CDF; FALSE → PDF. Special case: when mean=0, standard_dev=1, cumulative=TRUE, result equals `NORM.S.DIST(x, TRUE)`.

### Edge cases & errors
- `#VALUE!` if any argument is nonnumeric.
- `#NUM!` if `standard_dev ≤ 0`.

### Deprecated alias relationship
Modern form of legacy `NORMDIST`. Same signature; NORMDIST retained for compatibility.

### Array / spill behavior
MS docs silent.

### Sources
- https://support.microsoft.com/en-us/office/norm-dist-function-edb1cc14-a21c-4e53-839d-8082074c9f8d

### Candidate harness cases
- `=NORM.DIST(42, 40, 1.5, TRUE)` → ≈ 0.908789.
- `=NORM.DIST(42, 40, 1.5, FALSE)` → ≈ 0.109340 (PDF).
- `=NORM.DIST(42, 40, 0, TRUE)` → `#NUM!`.

---

## NORM.INV

### Vendor baseline
Excel.

### Signature
`NORM.INV(probability, mean, standard_dev)`

### Semantics
Inverse of the normal CDF: returns `x` such that `NORM.DIST(x, mean, standard_dev, TRUE) = probability`.

### Edge cases & errors
- `#VALUE!` if any argument is nonnumeric.
- `#NUM!` if `probability ≤ 0` or `probability ≥ 1`.
- `#NUM!` if `standard_dev ≤ 0`.

### Deprecated alias relationship
Modern form of legacy `NORMINV`. Legacy doc additionally notes `#N/A` after 100 non-converging iterations (implementation detail carried over from iterative solver).

### Array / spill behavior
MS docs silent.

### Sources
- https://support.microsoft.com/en-us/office/norm-inv-function-54b30935-fee7-493c-bedb-2278a9db7e13

### Candidate harness cases
- `=NORM.INV(0.908789, 40, 1.5)` → ≈ 42 (MS example).
- `=NORM.INV(0, 40, 1.5)` → `#NUM!`.

---

## NORM.S.DIST

### Vendor baseline
Excel.

### Signature
`NORM.S.DIST(z, cumulative)`

### Semantics
Standard normal distribution (mean 0, std dev 1). `cumulative=TRUE` → CDF Φ(z); FALSE → PDF φ(z). Note: the mandatory `cumulative` flag is the key behavioral addition over legacy `NORMSDIST`, which only ever returned the CDF. When `cumulative=FALSE`, the result equals `PHI(z)`.

### Edge cases & errors
- `#VALUE!` if `z` is nonnumeric.

### Deprecated alias relationship
Modern form of legacy `NORMSDIST`. NORMSDIST has a single argument and returns the CDF only; NORM.S.DIST(z, TRUE) must equal NORMSDIST(z).

### Array / spill behavior
MS docs silent.

### Sources
- https://support.microsoft.com/en-us/office/norm-s-dist-function-1e787282-3832-4520-a9ae-bd2a8d99ba88

### Candidate harness cases
- `=NORM.S.DIST(1.333333, TRUE)` → ≈ 0.908789.
- `=NORM.S.DIST(1.333333, FALSE)` → ≈ 0.164010 (PDF, must equal PHI(1.333333)).
- `=NORM.S.DIST("x", TRUE)` → `#VALUE!`.

---

## NORM.S.INV

### Vendor baseline
Excel.

### Signature
`NORM.S.INV(probability)`

### Semantics
Inverse of the standard normal CDF: returns z such that Φ(z) = probability. No `cumulative` flag — always the inverse of the CDF.

### Edge cases & errors
- `#VALUE!` if `probability` is nonnumeric.
- `#NUM!` if `probability ≤ 0` or `probability ≥ 1`.

### Deprecated alias relationship
Modern form of legacy `NORMSINV`. Same semantics; legacy uses an iterative search and may return `#N/A` after 100 iterations if non-convergent.

### Array / spill behavior
MS docs silent.

### Sources
- https://support.microsoft.com/en-us/office/norm-s-inv-function-d6d556b4-ab7f-49cd-b526-5a20918452b1

### Candidate harness cases
- `=NORM.S.INV(0.908789)` → ≈ 1.333335 (MS example).
- `=NORM.S.INV(0.5)` → 0.
- `=NORM.S.INV(1)` → `#NUM!`.

---

## NORMDIST

### Vendor baseline
Excel (legacy).

### Signature
`NORMDIST(x, mean, standard_dev, cumulative)`

### Semantics
Returns the normal distribution. Identical signature and semantics to NORM.DIST; retained for backward compatibility. `cumulative=TRUE` → CDF; FALSE → PDF. When mean=0, standard_dev=1, cumulative=TRUE, equals NORMSDIST(x).

### Edge cases & errors
- `#VALUE!` if any argument is nonnumeric.
- `#NUM!` if `standard_dev ≤ 0`.

### Deprecated alias relationship
Replaced by `NORM.DIST`. No documented behavioral difference beyond (possibly) underlying accuracy.

### Array / spill behavior
MS docs silent.

### Sources
- https://support.microsoft.com/en-us/office/normdist-function-126db625-c53e-4591-9a22-c9ff422d6d58

### Candidate harness cases
- `=NORMDIST(42, 40, 1.5, TRUE)` → ≈ 0.908789 (must equal NORM.DIST with same args).
- `=NORMDIST(42, 40, -1, TRUE)` → `#NUM!`.

---

## NORMINV

### Vendor baseline
Excel (legacy).

### Signature
`NORMINV(probability, mean, standard_dev)`

### Semantics
Inverse of the normal CDF; same as NORM.INV. MS docs note it uses an iterative search (precision tied to NORMDIST) and that when mean=0, standard_dev=1 it reduces to NORMSINV.

### Edge cases & errors
- `#VALUE!` if any argument is nonnumeric.
- `#NUM!` if `probability ≤ 0` or `probability ≥ 1`, or if `standard_dev ≤ 0`.
- `#N/A` if iterative search fails to converge after 100 iterations.

### Deprecated alias relationship
Replaced by `NORM.INV`. `#N/A` non-convergence return is a legacy quirk documented for NORMINV.

### Array / spill behavior
MS docs silent.

### Sources
- https://support.microsoft.com/en-us/office/norminv-function-87981ab8-2de0-4cb0-b1aa-e21d4cb879b8

### Candidate harness cases
- `=NORMINV(0.908789, 40, 1.5)` → ≈ 42.
- `=NORMINV(0, 40, 1.5)` → `#NUM!`.

---

## NORMSDIST

### Vendor baseline
Excel (legacy).

### Signature
`NORMSDIST(z)`

### Semantics
Returns the cumulative standard normal distribution Φ(z). Single-argument function — **no** `cumulative` flag (this is the key difference from the modern NORM.S.DIST).

### Edge cases & errors
- `#VALUE!` if `z` is nonnumeric.

### Deprecated alias relationship
Replaced by `NORM.S.DIST`. NORMSDIST(z) = NORM.S.DIST(z, TRUE). The legacy function cannot produce the PDF; users must call PHI or NORM.S.DIST(z, FALSE) for density.

### Array / spill behavior
MS docs silent.

### Sources
- https://support.microsoft.com/en-us/office/normsdist-function-463369ea-0345-445d-802a-4ff0d6ce7cac

### Candidate harness cases
- `=NORMSDIST(1.333333)` → ≈ 0.908789 (MS example).
- `=NORMSDIST("x")` → `#VALUE!`.

---

## NORMSINV

### Vendor baseline
Excel (legacy).

### Signature
`NORMSINV(probability)`

### Semantics
Inverse of the standard normal CDF — returns z such that Φ(z) = probability. Uses an iterative search technique; precision ties back to NORMSDIST.

### Edge cases & errors
- `#VALUE!` if probability is nonnumeric.
- `#NUM!` if `probability ≤ 0` or `probability ≥ 1`.
- `#N/A` if iterative search fails to converge after 100 iterations (legacy quirk).

### Deprecated alias relationship
Replaced by `NORM.S.INV`. Same signature and semantics; legacy iterative convergence quirk (#N/A) is documented for NORMSINV only.

### Array / spill behavior
MS docs silent.

### Sources
- https://support.microsoft.com/en-us/office/normsinv-function-8d1bce66-8e4d-4f3b-967c-30eed61f019d

### Candidate harness cases
- `=NORMSINV(0.9088)` → ≈ 1.3334 (MS example).
- `=NORMSINV(0)` → `#NUM!`.

---

## PHI

### Vendor baseline
Excel.

### Signature
`PHI(x)`

### Semantics
Returns the density of the standard normal distribution at `x`: φ(x) = (1/√(2π)) · e^(−x²/2). Equivalent to `NORM.S.DIST(x, FALSE)` and to `NORM.DIST(x, 0, 1, FALSE)`.

### Edge cases & errors
- `#VALUE!` if `x` is nonnumeric.
- `#NUM!` if `x` is a numeric value that is invalid (per MS docs; no specific threshold documented beyond the general catch).

### Deprecated alias relationship
None — PHI is a modern addition (no legacy alias). Effectively a convenience synonym for `NORM.S.DIST(x, FALSE)`.

### Array / spill behavior
MS docs silent.

### Sources
- https://support.microsoft.com/en-us/office/phi-function-23e49bc6-a8e8-402d-98d3-9ded87f6295c

### Candidate harness cases
- `=PHI(0.75)` → ≈ 0.301137 (MS example).
- `=PHI(0)` → ≈ 0.398942 (= 1/√(2π)).
- `=PHI("x")` → `#VALUE!`.

---

## POISSON

### Vendor baseline
Excel (legacy).

### Signature
`POISSON(x, mean, cumulative)`

### Semantics
Poisson distribution with rate `mean`. `cumulative=TRUE` → P(X ≤ x); FALSE → P(X = x). `x` is truncated to an integer.

### Edge cases & errors
- `#VALUE!` if `x` or `mean` is nonnumeric.
- `#NUM!` if `x < 0`.
- `#NUM!` if `mean < 0`.

### Deprecated alias relationship
Replaced by `POISSON.DIST`. Same signature, same semantics; legacy function has the `cumulative` flag too (unlike other legacy/dotted pairs where the flag was newly added). The rename is naming-hygiene only.

### Array / spill behavior
MS docs silent.

### Sources
- https://support.microsoft.com/en-us/office/poisson-function-d81f7294-9d7c-4f75-bc23-80aa8624173a

### Candidate harness cases
- `=POISSON(2, 5, TRUE)` → ≈ 0.124652 (MS example).
- `=POISSON(2, 5, FALSE)` → ≈ 0.084224 (MS example).
- `=POISSON(-1, 5, FALSE)` → `#NUM!`.

---

## POISSON.DIST

### Vendor baseline
Excel.

### Signature
`POISSON.DIST(x, mean, cumulative)`

### Semantics
Modern form of POISSON; identical semantics. `x` truncated to integer; `cumulative=TRUE` → CDF; FALSE → PMF.

### Edge cases & errors
- `#VALUE!` if `x` or `mean` is nonnumeric.
- `#NUM!` if `x < 0`.
- `#NUM!` if `mean < 0`.

### Deprecated alias relationship
Replaces `POISSON`. Unlike most of this batch, the legacy form already had a `cumulative` flag, so there is no documented behavioral difference.

### Array / spill behavior
MS docs silent.

### Sources
- https://support.microsoft.com/en-us/office/poisson-dist-function-8fe148ff-39a2-46cb-abf3-7772695d9636

### Candidate harness cases
- `=POISSON.DIST(2, 5, TRUE)` → ≈ 0.124652.
- `=POISSON.DIST(2, 5, FALSE)` → ≈ 0.084224.

---

## PROB

### Vendor baseline
Excel.

### Signature
`PROB(x_range, prob_range, lower_limit, [upper_limit])`

### Semantics
Returns the probability that values in `x_range` (each associated with a probability in `prob_range`) lie between `lower_limit` and `upper_limit`. If `upper_limit` is omitted, returns P(X = lower_limit). Functions as a discrete-distribution lookup: `x_range` is the support, `prob_range` is the PMF.

### Edge cases & errors
- `#NUM!` if any value in `prob_range` ≤ 0 or > 1.
- `#NUM!` if SUM(prob_range) ≠ 1.
- `#N/A` if `x_range` and `prob_range` have different numbers of data points (array-size mismatch).

### Deprecated alias relationship
None. No legacy variant.

### Array / spill behavior
MS docs silent on spill; the function expects equal-length `x_range` and `prob_range` (size mismatch → `#N/A`). Treat as a scalar-returning aggregate over the given ranges.

### Sources
- https://support.microsoft.com/en-us/office/prob-function-9ac30561-c81c-4259-8253-34f0a238fc49

### Candidate harness cases
- `=PROB({0,1,2,3}, {0.2,0.3,0.1,0.4}, 1, 3)` → 0.8 (sum of P(1), P(2), P(3)).
- `=PROB({0,1,2,3}, {0.2,0.3,0.1,0.4}, 2)` → 0.1 (point mass).
- `=PROB({0,1,2}, {0.2,0.3,0.1,0.4}, 1, 3)` → `#N/A` (length mismatch).
- `=PROB({0,1,2,3}, {0.2,0.3,0.1,0.3}, 1, 3)` → `#NUM!` (probabilities sum to 0.9).

---

## T.DIST

### Vendor baseline
Excel.

### Signature
`T.DIST(x, deg_freedom, cumulative)`

### Semantics
Left-tailed Student's t-distribution. `cumulative=TRUE` → left-tail CDF P(T ≤ x); FALSE → PDF at x. Note this is **left-tailed** — for right-tail probabilities, use T.DIST.RT; for two-tailed use T.DIST.2T. Unlike the legacy TDIST, T.DIST allows negative `x`.

### Edge cases & errors
- `#VALUE!` if any argument is nonnumeric.
- `#NUM!` if `deg_freedom < 1`.

### Deprecated alias relationship
Part of the modern T-distribution split: legacy `TDIST(x, df, tails)` is replaced by the triplet T.DIST / T.DIST.RT / T.DIST.2T. T.DIST expands coverage (left-tail + PDF) that TDIST did not offer. T.DIST is NOT a drop-in for TDIST: conversion requires sign and tails handling.

### Array / spill behavior
MS docs silent.

### Sources
- https://support.microsoft.com/en-us/office/t-dist-function-4329459f-ae91-48c2-bba8-1ead1c6c21b2

### Candidate harness cases
- `=T.DIST(60, 1, TRUE)` → ≈ 0.994695 (MS example; left-tail CDF).
- `=T.DIST(8, 3, FALSE)` → ≈ 0.000737 (MS example; PDF).
- `=T.DIST(1, 0, TRUE)` → `#NUM!` (df < 1).

---

## T.DIST.2T

### Vendor baseline
Excel.

### Signature
`T.DIST.2T(x, deg_freedom)`

### Semantics
Two-tailed Student's t-distribution probability: returns P(|T| > x). Requires `x ≥ 0`.

### Edge cases & errors
- `#VALUE!` if any argument is nonnumeric.
- `#NUM!` if `deg_freedom < 1`.
- `#NUM!` if `x < 0`.

### Deprecated alias relationship
Replaces the two-tailed behavior of legacy `TDIST(x, df, 2)`. Semantics identical to TDIST with tails=2.

### Array / spill behavior
MS docs silent.

### Sources
- https://support.microsoft.com/en-us/office/t-dist-2t-function-198e9340-e360-4230-bd21-f52f22ff5c28

### Candidate harness cases
- `=T.DIST.2T(1.96, 60)` → ≈ 0.054645 (MS example).
- `=T.DIST.2T(-1, 60)` → `#NUM!`.

---

## T.DIST.RT

### Vendor baseline
Excel.

### Signature
`T.DIST.RT(x, deg_freedom)`

### Semantics
Right-tailed Student's t-distribution: returns P(T > x). Unlike T.DIST.2T, this does accept negative x (docs do not restrict x≥0 for RT).

### Edge cases & errors
- `#VALUE!` if any argument is nonnumeric.
- `#NUM!` if `deg_freedom < 1`.

### Deprecated alias relationship
Replaces the one-tailed behavior of legacy `TDIST(x, df, 1)`. TDIST required `x ≥ 0`; T.DIST.RT has no such restriction per the modern docs (the legacy constraint was dropped).

### Array / spill behavior
MS docs silent.

### Sources
- https://support.microsoft.com/en-us/office/t-dist-rt-function-20a30020-86f9-4b35-af1f-7ef6ae683eda

### Candidate harness cases
- `=T.DIST.RT(1.96, 60)` → ≈ 0.027322 (MS example).
- `=T.DIST.RT(1, 0)` → `#NUM!`.

---

## T.INV

### Vendor baseline
Excel.

### Signature
`T.INV(probability, deg_freedom)`

### Semantics
Left-tailed inverse of Student's t-distribution: returns `t` such that P(T ≤ t) = probability. `deg_freedom` truncated to integer.

### Edge cases & errors
- `#VALUE!` if any argument is nonnumeric.
- `#NUM!` if `probability ≤ 0` or `probability > 1`.
- `#NUM!` if `deg_freedom < 1`.

### Deprecated alias relationship
No direct legacy form — legacy TINV is two-tailed (see T.INV.2T). T.INV is a new left-tailed inverse introduced alongside T.DIST.

### Array / spill behavior
MS docs silent.

### Sources
- https://support.microsoft.com/en-us/office/t-inv-function-2908272b-4e61-4942-9df9-a25fec9b0e2e

### Candidate harness cases
- `=T.INV(0.75, 2)` → ≈ 0.816497 (MS example).
- `=T.INV(0, 2)` → `#NUM!`.

---

## T.INV.2T

### Vendor baseline
Excel.

### Signature
`T.INV.2T(probability, deg_freedom)`

### Semantics
Two-tailed inverse of Student's t: returns a **positive** `t` such that P(|T| > t) = probability. One-tailed t-value can be derived via `T.INV.2T(2*probability, df)`. `deg_freedom` truncated to integer.

### Edge cases & errors
- `#VALUE!` if any argument is nonnumeric.
- `#NUM!` if `probability ≤ 0` or `probability > 1`.
- `#NUM!` if `deg_freedom < 1`.

### Deprecated alias relationship
Modern form of legacy `TINV`. Same signature and semantics; TINV additionally has the `#N/A` non-convergence quirk documented from its iterative solver.

### Array / spill behavior
MS docs silent.

### Sources
- https://support.microsoft.com/en-us/office/t-inv-2t-function-ce72ea19-ec6c-4be7-bed2-b9baf2264f17

### Candidate harness cases
- `=T.INV.2T(0.05464, 60)` → ≈ 1.96 (round-trip with T.DIST.2T).
- `=T.INV.2T(0.05, 10)` → ≈ 2.228139.
- `=T.INV.2T(0, 10)` → `#NUM!`.

---

## T.TEST

### Vendor baseline
Excel.

### Signature
`T.TEST(array1, array2, tails, type)`

### Semantics
Returns the p-value of a Student's t-test comparing two samples.
- `tails`: 1 = one-tailed, 2 = two-tailed.
- `type`:
  - 1 = paired (matched samples; requires equal-length arrays).
  - 2 = two-sample equal variance (homoscedastic).
  - 3 = two-sample unequal variance (heteroscedastic / Welch's t-test).
Arguments are truncated to integers where applicable.

### Edge cases & errors
- `#N/A` if `type=1` (paired) and `array1`/`array2` have mismatched lengths.
- `#VALUE!` if `tails` or `type` is nonnumeric.
- `#NUM!` if `tails` is any value other than 1 or 2.
- (Implicit) `#NUM!` if `type` is not 1, 2, or 3, per MS docs convention (not explicit).

### Deprecated alias relationship
Modern form of legacy `TTEST`. Same signature and semantics; preferred name.

### Array / spill behavior
Scalar result; two input ranges must be equal-length for paired (type 1). For types 2 and 3, unequal lengths are allowed.

### Sources
- https://support.microsoft.com/en-us/office/t-test-function-d4e08ec3-c545-485f-962e-276f7cbed055

### Candidate harness cases
- `=T.TEST({3,4,5,8,9,1,2,4,5}, {6,19,3,2,14,4,5,17,1}, 2, 1)` → ≈ 0.19602 (MS-style paired two-tailed example).
- `=T.TEST(A:A, B:B, 3, 1)` (paired, mismatched lengths) → `#N/A`.
- `=T.TEST(A:A, B:B, 3, 1)` where tails=3 → `#NUM!`.

---

## TDIST

### Vendor baseline
Excel (legacy).

### Signature
`TDIST(x, deg_freedom, tails)`

### Semantics
Returns Student's t-distribution probability. `tails=1` → P(T > x) (right-tail); `tails=2` → P(|T| > x) (two-tailed). `x` must be ≥ 0 (this is the key legacy constraint — modern T.DIST.RT accepts negative x). Arguments truncated to integers.

### Edge cases & errors
- `#VALUE!` if any argument is nonnumeric.
- `#NUM!` if `deg_freedom < 1`.
- `#NUM!` if `tails` is anything other than 1 or 2.
- `#NUM!` if `x < 0` (legacy restriction).

### Deprecated alias relationship
Replaced by the triplet `T.DIST` / `T.DIST.RT` / `T.DIST.2T`. TDIST(x, df, 1) = T.DIST.RT(x, df); TDIST(x, df, 2) = T.DIST.2T(x, df). Note sign handling differs: TDIST rejects negative x outright, whereas T.DIST / T.DIST.RT accept the full real line.

### Array / spill behavior
MS docs silent.

### Sources
- https://support.microsoft.com/en-au/office/tdist-function-be019ad1-2c73-4e76-bdae-fae6813eb70f

### Candidate harness cases
- `=TDIST(1.96, 60, 2)` → ≈ 0.054645 (matches T.DIST.2T(1.96, 60)).
- `=TDIST(1.96, 60, 1)` → ≈ 0.027322 (matches T.DIST.RT(1.96, 60)).
- `=TDIST(-1, 60, 1)` → `#NUM!` (legacy x ≥ 0 enforcement).

---

## TINV

### Vendor baseline
Excel (legacy).

### Signature
`TINV(probability, deg_freedom)`

### Semantics
Two-tailed inverse of Student's t-distribution — equivalent to `T.INV.2T`. Returns positive t such that P(|T| > t) = probability. One-tailed inverse: `TINV(2*probability, df)`. Uses iterative search. `deg_freedom` truncated to integer.

### Edge cases & errors
- `#VALUE!` if any argument is nonnumeric.
- `#NUM!` if `probability ≤ 0` or `> 1`.
- `#NUM!` if `deg_freedom < 1`.
- `#N/A` if iterative search fails to converge after 100 iterations (legacy quirk).

### Deprecated alias relationship
Replaced by `T.INV.2T`. Crucially, TINV is two-tailed (NOT equivalent to the modern `T.INV`, which is left-tailed). This naming asymmetry is a known source of migration bugs.

### Array / spill behavior
MS docs silent.

### Sources
- https://support.microsoft.com/en-us/office/tinv-function-a7c85b9d-90f5-41fe-9ca5-1cd2f3e1ed7c

### Candidate harness cases
- `=TINV(0.05464, 60)` → ≈ 1.96 (round-trip with TDIST(…, 2)).
- `=TINV(0.054645, 60)` should equal `T.INV.2T(0.054645, 60)`.
- `=TINV(0, 10)` → `#NUM!`.

---

## TTEST

### Vendor baseline
Excel (legacy).

### Signature
`TTEST(array1, array2, tails, type)`

### Semantics
Legacy Student's t-test p-value. Type values and semantics identical to T.TEST (1 = paired, 2 = equal variance, 3 = unequal variance; tails 1 or 2).

### Edge cases & errors
- `#N/A` if paired (`type=1`) and arrays have different lengths.
- `#VALUE!` on nonnumeric arguments.
- `#NUM!` if `tails` is not 1 or 2.
- `#NUM!` if `type` is not 1, 2, or 3 (implicit from legacy convention).

### Deprecated alias relationship
Replaced by `T.TEST`. Same signature and semantics; rename only.

### Array / spill behavior
Same as T.TEST.

### Sources
- https://support.microsoft.com/en-us/office/ttest-function-1696ffc1-4811-40fd-9d13-a0eaad83c7ae

### Candidate harness cases
- `=TTEST({3,4,5,8,9,1,2,4,5}, {6,19,3,2,14,4,5,17,1}, 2, 1)` → ≈ 0.19602 (must equal T.TEST with same args).
- `=TTEST(A1:A5, B1:B4, 2, 1)` → `#N/A` (paired length mismatch).

---

## WEIBULL

### Vendor baseline
Excel (legacy).

### Signature
`WEIBULL(x, alpha, beta, cumulative)`

### Semantics
Weibull distribution with shape `alpha` and scale `beta`. `cumulative=TRUE` → CDF; FALSE → PDF. When `alpha=1`, reduces to the exponential distribution.

### Edge cases & errors
- `#VALUE!` if `x`, `alpha`, or `beta` is nonnumeric.
- `#NUM!` if `x < 0`.
- `#NUM!` if `alpha ≤ 0` or `beta ≤ 0`.

### Deprecated alias relationship
Replaced by `WEIBULL.DIST`. Same signature and semantics; rename only.

### Array / spill behavior
MS docs silent.

### Sources
- https://support.microsoft.com/en-us/office/weibull-function-b83dc2c6-260b-4754-bef2-633196f6fdcc

### Candidate harness cases
- `=WEIBULL(105, 20, 100, TRUE)` → ≈ 0.929581 (MS-style example).
- `=WEIBULL(105, 20, 100, FALSE)` → ≈ 0.035589.
- `=WEIBULL(-1, 20, 100, TRUE)` → `#NUM!`.

---

## WEIBULL.DIST

### Vendor baseline
Excel.

### Signature
`WEIBULL.DIST(x, alpha, beta, cumulative)`

### Semantics
Modern form of WEIBULL; identical semantics. `cumulative=TRUE` → CDF; FALSE → PDF. `alpha=1` → exponential.

### Edge cases & errors
- `#VALUE!` if any argument is nonnumeric.
- `#NUM!` if `x < 0`.
- `#NUM!` if `alpha ≤ 0` or `beta ≤ 0`.

### Deprecated alias relationship
Replaces `WEIBULL`. No behavioral difference per MS docs.

### Array / spill behavior
MS docs silent.

### Sources
- https://support.microsoft.com/en-us/office/weibull-dist-function-4e783c39-9325-49be-bbc9-a83ef82b45db

### Candidate harness cases
- `=WEIBULL.DIST(105, 20, 100, TRUE)` → ≈ 0.929581 (must equal WEIBULL with same args).
- `=WEIBULL.DIST(1, 0, 100, TRUE)` → `#NUM!`.

---

## Z.TEST

### Vendor baseline
Excel.

### Signature
`Z.TEST(array, x, [sigma])`

### Semantics
Returns the one-tailed probability-value of a z-test against the hypothesized population mean `x`. Formula:
- With sigma: `1 − NORM.S.DIST((AVERAGE(array) − x) / (sigma / √n), TRUE)`.
- Without sigma: same formula substituting `STDEV(array)` for sigma (sample std dev used when sigma omitted).
Result > 0.5 when the sample mean is below the hypothesized value (directional). Two-tailed p-value: `=2 * MIN(Z.TEST(array, x, sigma), 1 − Z.TEST(array, x, sigma))`.

### Edge cases & errors
- `#N/A` if `array` is empty.
- (Implicit) `#DIV/0!` if `STDEV(array)` is zero when sigma is omitted, or if sigma is 0 when provided.

### Deprecated alias relationship
Modern form of legacy `ZTEST`. Same signature and semantics.

### Array / spill behavior
MS docs silent on spill. Accepts a single `array` range; `x` and `sigma` are scalars.

### Sources
- https://support.microsoft.com/en-us/office/z-test-function-d633d5a3-2031-4614-a016-92180ad82bee

### Candidate harness cases
- `=Z.TEST({3,6,7,8,6,5,4,2,1,9}, 4)` → ≈ 0.090574 (MS-style example; sigma omitted).
- `=Z.TEST({3,6,7,8,6,5,4,2,1,9}, 6)` → ≈ 0.863043.
- `=Z.TEST({}, 4)` → `#N/A`.

---

## ZTEST

### Vendor baseline
Excel (legacy).

### Signature
`ZTEST(array, x, [sigma])`

### Semantics
Legacy one-tailed z-test p-value. Identical formula to Z.TEST (both with and without sigma). Sample std dev used when sigma omitted.

### Edge cases & errors
- `#N/A` if `array` is empty.

### Deprecated alias relationship
Replaced by `Z.TEST`. Same signature and semantics; rename only.

### Array / spill behavior
Same as Z.TEST.

### Sources
- https://support.microsoft.com/en-us/office/ztest-function-8f33be8a-6bd6-4ecc-8e3a-d9a4420c4a6a

### Candidate harness cases
- `=ZTEST({3,6,7,8,6,5,4,2,1,9}, 4)` → ≈ 0.090574 (must match Z.TEST).
- `=ZTEST({}, 4)` → `#N/A`.
