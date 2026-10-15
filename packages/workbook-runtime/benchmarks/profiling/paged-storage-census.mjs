/** Diagnostic-only census after memory sampling/collection. Never expand a
 * logical trace just to inspect its physical storage. Registry access is injected
 * into the census bundle; production modules expose no mutable views. */
export function censusPagedStorage(index, blocks, traceMaps, pages) {
  if (!traceMaps && !pages) return undefined;
  const descriptors = new Set(), forwardSegments = new Set(), indexedSegments = new Set(), metadata = new Set(), pageIds = new Set();
  let blockCount = 0, traceReferences = 0, spanCount = 0, logicalReads = 0;
  for (const reference of blocks) {
    const tokens = reference.deref(); if (!tokens) continue;
    blockCount++;
    for (const token of tokens) {
      traceReferences++;
      if (descriptors.has(token)) continue;
      descriptors.add(token);
      const trace = traceMaps?.traces.get(token);
      if (!trace) throw Error('Missing trace census payload');
      metadata.add(trace.metadata);
      const spans = Array.isArray(trace.spans) ? trace.spans : [trace.spans];
      for (const span of spans) {forwardSegments.add(span.segment); spanCount++; logicalReads += span.length;}
    }
  }
  let leaves = 0, branches = 0, entries = 0, indexBytes = 0, segmentReferences = 0, childReferences = 0, maximumDepth = 0;
  const leafOccupancy = [], branchOccupancy = [];
  const pending = Object.values(index).filter(Boolean).map(root => ({root, depth: 0}));
  while (pending.length) {
    const {root, depth} = pending.pop();
    if (pageIds.has(root)) continue;
    pageIds.add(root); maximumDepth = Math.max(maximumDepth, depth);
    const page = pages?.get(root);
    if (!page) throw Error('Missing paged-index census payload');
    if (page.leaf === true) {
      leaves++; entries += page.slots.length; leafOccupancy.push(page.slots.length);
      segmentReferences += page.segments.length;
      indexBytes += page.selectors.byteLength + page.slots.byteLength + page.prefixBottom.byteLength;
      for (const segment of page.segments) indexedSegments.add(segment);
    } else if (page.leaf === false) {
      branches++; branchOccupancy.push(page.children.length); childReferences += page.children.length;
      for (const child of page.children) pending.push({root: child, depth: depth + 1});
    } else throw Error('Unknown paged-index census shape');
  }
  const allSegments = new Set([...forwardSegments, ...indexedSegments]);
  let records = 0, traceBytes = 0, dictionaries = 0, wrappers = 0;
  const segmentOccupancy = [];
  for (const segment of allSegments) {
    const value = traceMaps?.segments.get(segment);
    if (!value) throw Error('Missing trace-segment census payload');
    const channels = [value.coordinates, value.owners, value.selectors, value.ownerSelectors, value.kinds, value.aliases];
    if (channels.some(channel => !ArrayBuffer.isView(channel))) throw Error('Unknown trace-channel census shape');
    records += value.kinds.length; segmentOccupancy.push(value.kinds.length);
    traceBytes += channels.reduce((sum, channel) => sum + channel.byteLength, 0); wrappers += channels.length;
    dictionaries += value.sheets.length + value.ownerSheets.length;
  }
  const occupancy = values => {
    let min = Infinity, max = 0;
    for (const value of values) {min = Math.min(min, value); max = Math.max(max, value);}
    return {min: values.length ? min : 0, max, count: values.length};
  };
  return {
    dependencies: {blocks: blockCount, traceReferences, descriptors: descriptors.size, spans: spanCount, logicalReads, metadataRecords: metadata.size},
    segments: {count: allSegments.size, records, unusedRecords: records - logicalReads, channelBytes: traceBytes, channelWrappers: wrappers,
      dictionaryEntries: dictionaries, forwardOnly: [...forwardSegments].filter(token => !indexedSegments.has(token)).length,
      indexOnly: [...indexedSegments].filter(token => !forwardSegments.has(token)).length, occupancy: occupancy(segmentOccupancy)},
    index: {pages: pageIds.size, leaves, branches, entries, channelBytes: indexBytes, segmentReferences, childReferences,
      maximumDepth, leafOccupancy: occupancy(leafOccupancy), branchOccupancy: occupancy(branchOccupancy)},
  };
}
