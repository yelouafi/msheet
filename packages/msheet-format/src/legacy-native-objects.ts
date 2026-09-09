/** Legacy PivotCharts use only their Pivot result as data ownership. Historically
 * stored ordinary-chart overrides are discarded; presentation is still validated. */
export function mapLegacyNativeObjects(input: Record<string, unknown>) {
  const objects: Record<string, unknown> = Object.create(null);
  for (const [id, object] of Object.entries(input)) {
    objects[id] = object;
    if (!object || typeof object !== "object" || Array.isArray(object) || !("kind" in object) || object.kind !== "chart"
      || !("chart" in object) || !object.chart || typeof object.chart !== "object" || Array.isArray(object.chart)) continue;
    const chart = object.chart as Record<string, unknown>;
    if (chart.pivotChart !== true) continue;
    const {categorySource: _categorySource, ...mapped} = chart;
    if (Array.isArray(mapped.series)) mapped.series = mapped.series.map(candidate => {
      if (!candidate || typeof candidate !== "object" || Array.isArray(candidate)) return candidate;
      const {bubbleSizeSource: _bubble, nameSource: _name, valuesSource: _values, xValuesSource: _x, ...presentation} = candidate;
      return presentation;
    });
    objects[id] = {...object, chart: mapped};
  }
  return objects;
}
