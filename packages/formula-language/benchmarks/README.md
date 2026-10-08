# Defined-name rewriting

Run `bun packages/formula-language/benchmarks/name-rewrites.ts` from the repository
root. Each workload rewrites a wide SUM argument list, verifies the complete
output, warms up once and reports the median of five timed rewrites. Assertions
are outside the measured interval. Parsing and output construction are included.

Local development measurements on 2026-09-08, using Bun:

| References | Formula characters | Name, before | Name, after | Qualifier, before | Qualifier, after |
| ---: | ---: | ---: | ---: | ---: | ---: |
| 1,000 | 10,005 | 22.96 ms | 9.38 ms | 4.12 ms | 0.89 ms |
| 5,000 | 50,005 | 447.85 ms | 44.79 ms | 115.06 ms | 3.45 ms |
| 10,000 | 100,005 | 1,668.45 ms | 90.89 ms | 345.39 ms | 7.05 ms |

The previous implementation copied/reversed or searched the whole token array
for each matching name. The replacement uses binary search over ordered token
positions and examines only the name's span. It preserves source spelling,
qualification, strings and lexical bindings.

These are microbenchmarks, not whole-workbook rename measurements or a completed
runtime performance gate. They do not establish latency limits, memory usage,
deep-expression behavior or structural-edit/export performance.
