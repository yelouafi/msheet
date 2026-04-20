# Batch 22: Engineering Unit Conversion

| Function | Impl | Excel Source | Status |
| --- | --- | --- | --- |
| `CONVERT` | `engineering-convert.ts` | [MS](https://support.microsoft.com/en-us/office/convert-function-d785bef1-808e-4aac-bdcd-666c810f9af2) | Aligned |

## Notes
- Table-driven unit catalog across mass, length, time, pressure, force, energy, power, magnetism, temperature, volume, area, information, speed.
- Case-sensitive unit codes.
- Cross-category returns #N/A; unknown units return #N/A.
- Temperature affine conversion rules.
- Metric decimal and binary prefixes honored where applicable.
