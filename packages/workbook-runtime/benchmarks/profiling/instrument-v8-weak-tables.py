#!/usr/bin/env python3
"""Generate a diagnostic objects.cc (not an application change or captured profile).

Accept only the two source fingerprints verified in this investigation. Build the
corresponding Node/Chromium checkout separately; this script does not fetch/build
an engine. Emission occurs after all timed phases, and retains no object handles.
"""
import argparse
import hashlib
from pathlib import Path

PINNED = {
    '81e1d4edfce90bc1409ddf1b16966f2931e8dc947bf7429dfed6959708211bfc': 'Node v24.13.1 / V8 13.6.233.17-node.40',
    'fc9c4884fc06e0e4353591dd0dc3c8bf547635a7c9f7aed57c2090f28e1bc807': 'Chrome V8 15.4.80.20',
}

HELPERS = r'''
// msheet diagnostic only: monotonic wall and, when available, thread CPU clocks.
// Do not use this instrumented engine for production acceptance measurements.
namespace {
struct MsheetWeakClock {
  double wall = 0, cpu = -1;
  static MsheetWeakClock Now() {
    auto wall = base::TimeTicks::Now();
    double cpu = -1;
    if (base::ThreadTicks::IsSupported()) {
      auto ticks = base::ThreadTicks::Now();
      if (!ticks.IsNull()) cpu = static_cast<double>(ticks.ToInternalValue());
    }
    return {static_cast<double>(wall.ToInternalValue()), cpu};
  }
};
struct MsheetWeakDuration {
  double wall = 0, cpu = -1;
  double start = -1, end = -1;
  void Add(MsheetWeakClock before, MsheetWeakClock after) {
    if (start < 0) start = before.wall;
    end = after.wall;
    wall += after.wall - before.wall;
    if (before.cpu >= 0 && after.cpu >= 0) {
      if (cpu < 0) cpu = 0;
      cpu += after.cpu - before.cpu;
    }
  }
};
struct MsheetWeakProbe {
  MsheetWeakDuration allocate, populate, cleanup, put, clear, total;
};
thread_local MsheetWeakProbe* msheet_weak_probe = nullptr;
}  // namespace
'''

def once(source, old, new):
    if source.count(old) != 1:
        raise ValueError(f'Expected one source anchor: {old[:90]!r}')
    return source.replace(old, new, 1)


def instrument(source):
    source = once(source, '#include <algorithm>', '#include <algorithm>\n#include <cstdio>\n#include <type_traits>\n#include "src/base/platform/time.h"')
    source = once(source, 'namespace v8::internal {', 'namespace v8::internal {\n' + HELPERS)
    # Narrow to the allocation-capable EnsureCapacity overload, excluding TryEnsureCapacity.
    start = source.index('HandleType<Derived> HashTable<Derived, Shape>::EnsureCapacity(')
    end = source.index('\ntemplate <typename Derived, typename Shape>', start)
    block = source[start:end]
    block = once(block, '  HandleType<Derived> new_table = HashTable::New(', '''  MsheetWeakClock msheet_allocate_start;
  if constexpr (std::is_same_v<Derived, EphemeronHashTable>) {
    if (msheet_weak_probe) msheet_allocate_start = MsheetWeakClock::Now();
  }
  HandleType<Derived> new_table = HashTable::New(''')
    rehash = '  table->Rehash(isolate, *new_table);' if 'table->Rehash(isolate, *new_table)' in block else '  table->Rehash(*new_table);'
    block = once(block, rehash, '''  MsheetWeakClock msheet_populate_start;
  if constexpr (std::is_same_v<Derived, EphemeronHashTable>) {
    if (msheet_weak_probe) {
      msheet_populate_start = MsheetWeakClock::Now();
      msheet_weak_probe->allocate.Add(msheet_allocate_start, msheet_populate_start);
    }
  }
''' + rehash + '''
  if constexpr (std::is_same_v<Derived, EphemeronHashTable>) {
    if (msheet_weak_probe) msheet_weak_probe->populate.Add(msheet_populate_start, MsheetWeakClock::Now());
  }''')
    source = source[:start] + block + source[end:]
    # This includes in-place tombstone rehash and any explicit full-table GC.
    put_start = source.index('Handle<Derived> ObjectHashTableBase<Derived, Shape>::Put(\n    Isolate* isolate, Handle<Derived> table, DirectHandle<Object> key,\n    DirectHandle<Object> value, int32_t hash)')
    put_end = source.index('\ntemplate <typename Derived, typename Shape>', put_start)
    put_block = source[put_start:put_end]
    put_block = once(put_block, '  RehashObjectHashTableAndGCIfNeeded(isolate, table);', '''  MsheetWeakClock msheet_cleanup_start;
  if constexpr (std::is_same_v<Derived, EphemeronHashTable>) {
    if (msheet_weak_probe) msheet_cleanup_start = MsheetWeakClock::Now();
  }
  RehashObjectHashTableAndGCIfNeeded(isolate, table);
  if constexpr (std::is_same_v<Derived, EphemeronHashTable>) {
    if (msheet_weak_probe) msheet_weak_probe->cleanup.Add(msheet_cleanup_start, MsheetWeakClock::Now());
  }''')
    source = source[:put_start] + put_block + source[put_end:]
    start = source.index('void JSWeakCollection::Set(')
    end = source.index('\nbool JSWeakCollection::Delete(', start)
    block = source[start:end]
    block = once(block, '  DirectHandle<EphemeronHashTable> new_table =', '''  const auto msheet_begin = MsheetWeakClock::Now();
  MsheetWeakProbe msheet_probe;
  auto* msheet_previous = msheet_weak_probe;
  msheet_weak_probe = &msheet_probe;
  const int msheet_old_capacity = table->Capacity();
  const int msheet_old_live = table->NumberOfElements();
  const int msheet_old_deleted = table->NumberOfDeletedElements();
  const auto msheet_old_pointer = static_cast<unsigned long long>((*table).ptr());
  DirectHandle<EphemeronHashTable> new_table =''')
    block = once(block, '  weak_collection->set_table(*new_table);', '''  const auto msheet_after_put = MsheetWeakClock::Now();
  msheet_probe.put.Add(msheet_begin, msheet_after_put);
  const int msheet_new_capacity = new_table->Capacity();
  const int msheet_new_live = new_table->NumberOfElements();
  const int msheet_new_deleted = new_table->NumberOfDeletedElements();
  const int msheet_old_live_after_put = table->NumberOfElements();
  const int msheet_old_deleted_after_put = table->NumberOfDeletedElements();
  const auto msheet_new_pointer = static_cast<unsigned long long>((*new_table).ptr());
  const auto msheet_old_after_pointer = static_cast<unsigned long long>((*table).ptr());
  const bool msheet_replaced = *table != *new_table;
  weak_collection->set_table(*new_table);''')
    block = once(block, '    EphemeronHashTable::FillEntriesWithHoles(table);', '''    const auto msheet_clear_start = MsheetWeakClock::Now();
    EphemeronHashTable::FillEntriesWithHoles(table);
    msheet_probe.clear.Add(msheet_clear_start, MsheetWeakClock::Now());''')
    block = block.rstrip()[:-1] + r'''
  msheet_probe.total.Add(msheet_begin, MsheetWeakClock::Now());
  msheet_weak_probe = msheet_previous;
  // Addresses permit correlation with the application's adjacent DebugPrints.
  // CPU=-1 means unavailable; wall minus CPU is an estimate, not a wait cause.
  // Avoid flooding the log with unrelated tiny non-replacing native Sets.
  if (msheet_replaced || msheet_probe.total.wall >= 1000) std::fprintf(stderr,
    "MSHEET_WEAK_TABLE {\"startUs\":%.3f,\"old\":\"%llx\",\"new\":\"%llx\","
    "\"oldAfter\":\"%llx\",\"replaced\":%s,"
    "\"oldCapacity\":%d,\"oldLive\":%d,\"oldDeleted\":%d,"
    "\"oldLiveAfterPut\":%d,\"oldDeletedAfterPut\":%d,"
    "\"newCapacity\":%d,\"newLive\":%d,\"newDeleted\":%d,"
    "\"totalUs\":%.3f,\"totalCpuUs\":%.3f,\"putUs\":%.3f,\"putCpuUs\":%.3f,"
    "\"allocateUs\":%.3f,\"allocateCpuUs\":%.3f,\"populateUs\":%.3f,\"populateCpuUs\":%.3f,"
    "\"cleanupUs\":%.3f,\"cleanupCpuUs\":%.3f,\"clearUs\":%.3f,\"clearCpuUs\":%.3f,"
    "\"putEndUs\":%.3f,\"totalEndUs\":%.3f,"
    "\"allocateStartUs\":%.3f,\"allocateEndUs\":%.3f,\"populateStartUs\":%.3f,\"populateEndUs\":%.3f,"
    "\"cleanupStartUs\":%.3f,\"cleanupEndUs\":%.3f,\"clearStartUs\":%.3f,\"clearEndUs\":%.3f}\n",
    msheet_begin.wall, msheet_old_pointer, msheet_new_pointer, msheet_old_after_pointer, msheet_replaced ? "true" : "false",
    msheet_old_capacity, msheet_old_live, msheet_old_deleted,
    msheet_old_live_after_put, msheet_old_deleted_after_put,
    msheet_new_capacity, msheet_new_live, msheet_new_deleted,
    msheet_probe.total.wall, msheet_probe.total.cpu, msheet_probe.put.wall, msheet_probe.put.cpu,
    msheet_probe.allocate.wall, msheet_probe.allocate.cpu, msheet_probe.populate.wall, msheet_probe.populate.cpu,
    msheet_probe.cleanup.wall, msheet_probe.cleanup.cpu, msheet_probe.clear.wall, msheet_probe.clear.cpu,
    msheet_probe.put.end, msheet_probe.total.end,
    msheet_probe.allocate.start, msheet_probe.allocate.end, msheet_probe.populate.start, msheet_probe.populate.end,
    msheet_probe.cleanup.start, msheet_probe.cleanup.end, msheet_probe.clear.start, msheet_probe.clear.end);
}
'''
    return source[:start] + block + source[end:]

if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('source', type=Path)
    parser.add_argument('output', type=Path)
    args = parser.parse_args()
    raw = args.source.read_bytes()
    digest = hashlib.sha256(raw).hexdigest()
    if digest not in PINNED:
        raise SystemExit(f'Unverified objects.cc fingerprint: {digest}')
    args.output.write_text(instrument(raw.decode()))
    print(f'Generated diagnostic source for {PINNED[digest]}; engine build and capture still required.')
