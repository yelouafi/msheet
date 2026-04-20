# Batch 19: Lookup and Formula Text

| Function | Impl | Excel Source | Status |
| --- | --- | --- | --- |
| `LOOKUP` | `lookup-extras.ts` | [MS](https://support.microsoft.com/en-us/office/lookup-function-446d94af-663b-451d-8251-369d5e3864cb) | Aligned |
| `FORMULATEXT` | `lookup-extras.ts` | [MS](https://support.microsoft.com/en-us/office/formulatext-function-0a786771-54fd-4ae2-96ee-09cda35439c8) | Aligned |

## Notes

- LOOKUP: ascending last-<= search with #N/A for below-smallest; result_vector size must equal lookup_vector size.
- FORMULATEXT: uses ctx.getCellInput; returns #N/A for cells without formulas and #VALUE! for non-reference args.
