#!/usr/bin/env python3
"""Serial Chrome decisions: quiet-load checks, pinned source, all attempts retained.

Run from the msheet root with the two archives named in the profiling README.
Uses macOS ps; it observes jobs and never stops them. PROBE_CASES selects scopes.
Rejection is based on external load, never latency or outlier size.
"""
import os,json,subprocess,datetime,time,re
from pathlib import Path
root=Path.cwd();tmp=root/'.tmp'
BUILD={'node','bun','forge','solc','rustc','cargo','clang','clang++','cc1','make','ninja'}
def snapshot(label,owned=None):
 rows=[]
 for line in subprocess.check_output(['ps','-axo','pid,ppid,%cpu,comm','-r'],text=True).splitlines()[1:]:
  parts=line.split(None,3)
  if len(parts)==4:rows.append({'pid':int(parts[0]),'parent':int(parts[1]),'cpu':float(parts[2]),'executable':parts[3]})
 ours={owned} if owned else set()
 for _ in range(8): ours.update(r['pid'] for r in rows if r['parent'] in ours)
 busy=[r for r in rows if r['pid'] not in ours and ((Path(r['executable']).name in BUILD and r['cpu']>=5) or r['cpu']>=50)]
 d={'at':datetime.datetime.now().isoformat(),'stage':label,'ownedRoot':owned,'busy':busy,'topProcesses':rows[:15]}
 with (tmp/'sequence-clean-load.jsonl').open('a') as f:f.write(json.dumps(d)+'\n')
 return busy
order=[('baseline',1),('candidate',2),('candidate',3),('baseline',4),('baseline',5),('candidate',6)]
cases=[('alone','range-disjoint',None),('current','chain-equivalent,branch-switch,range-disjoint',None),('before','chain-equivalent,range-disjoint,branch-switch',None)]+[(f'churn{n}','chain-equivalent,branch-switch,range-disjoint',n) for n in [0,5,10]]
selected=os.environ.get('PROBE_CASES')
if selected:
 requested=set(selected.split(','))
 if requested-set(c[0] for c in cases):raise ValueError('Unknown PROBE_CASES')
 cases=[c for c in cases if c[0] in requested]
decisions=tmp/'sequence-clean-decisions.jsonl'
completed={re.sub(r'-attempt\d+$','',item['label']) for item in [json.loads(line) for line in decisions.read_text().splitlines()] if item['accepted']} if decisions.exists() else set()
for name,shapes,steps in cases:
 for variant,run in order:
  stem=f'{name}-{variant}-{run}'
  if stem in completed:
   print('SKIP completed '+stem,flush=True);continue
  attempt=max([int(re.search(r'-attempt(\d+)\.log$',p.name)[1]) for p in tmp.glob(f'sequence-clean-{stem}-attempt*.log')],default=0)
  while True:
   attempt+=1;label=f'{name}-{variant}-{run}-attempt{attempt}'
   quiet=0
   while quiet<3:
    busy=snapshot(label+'-preflight');quiet=0 if busy else quiet+1
    if busy: print('Waiting for quiet load: '+label,flush=True)
    time.sleep(5 if busy else 1)
   env=os.environ.copy();env.update(PROBE_BROWSER='chrome',PROBE_SEQUENCE='1',PROBE_SHAPES=shapes,PROBE_COMMIT='5370c701' if variant=='baseline' else 'dccbd8ea',MSHEET_SOURCE_ROOT=str(tmp/('allocation-baseline-source' if variant=='baseline' else 'sequence-v2-source')),PROBE_OUTPUT=str(tmp/f'sequence-clean-{label}.json'))
   for key in ['PROBE_OWNERSHIP','PROBE_TRACE','PROBE_PROFILE','PROBE_BRANCH_STEPS','FORMULA_COUNT','FORMULA_WARMUPS','FORMULA_ITERATIONS']:env.pop(key,None)
   if steps is not None:env['PROBE_BRANCH_STEPS']=str(steps)
   contaminated=False
   with (tmp/f'sequence-clean-{label}.log').open('w') as log:
    proc=subprocess.Popen(['bun','packages/workbook-runtime/benchmarks/profiling/profile-formula-matrix-webview.ts'],env=env,stdout=log,stderr=subprocess.STDOUT)
    while proc.poll() is None:
     contaminated=bool(snapshot(label+'-during',proc.pid)) or contaminated;time.sleep(1)
    if proc.returncode:raise RuntimeError('Failed '+label)
   contaminated=bool(snapshot(label+'-after')) or contaminated
   with (tmp/'sequence-clean-decisions.jsonl').open('a') as f:f.write(json.dumps({'label':label,'accepted':not contaminated,'path':f'sequence-clean-{label}.json'})+'\n')
   print(('RETRY ' if contaminated else 'ACCEPT ')+label,flush=True)
   if not contaminated:break
