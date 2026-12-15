import {readFile, mkdir} from 'node:fs/promises';
import {fileURLToPath} from 'node:url';
import path from 'node:path';
import {instrumentPhysical} from './instrument-physical.mjs';

// Bun only builds the probes. The measured runtime is the explicitly selected Node.
const root = fileURLToPath(new URL('../../../../', import.meta.url));
const output = path.resolve(process.argv[2] ?? '.tmp/physical-profile');
await mkdir(output, {recursive: true});
for (const variant of ['plain', 'phases', 'census', 'copies']) {
  const result = await Bun.build({
    entrypoints: [path.join(root, 'packages/workbook-runtime/benchmarks/profiling/profile-physical.mjs')],
    outdir: output, naming: variant + '.mjs', target: 'node', sourcemap: 'external',
    plugins: variant === 'plain' ? [] : [{name: 'physical-diagnostics', setup(build) {
      build.onLoad({filter: /\/packages\/.*\.ts$/}, async ({path: filename}) => ({
        contents: instrumentPhysical(await readFile(filename, 'utf8'), filename, variant === 'census', variant === 'copies'), loader: 'ts',
      }));
    }}],
  });
  if (!result.success) throw new AggregateError(result.logs, `Physical ${variant} build failed`);
  console.log(path.join(output, variant + '.mjs'));
}
