import { options, productionPath, ratchet, read, sourcePaths } from './source-files.mjs';

const limit = 500;
const { ref, update } = options({ updates: true });
const oversize = {};

for (const file of sourcePaths(ref).filter(productionPath)) {
  const source = read(file, ref);
  const lines = source.split(/\r\n|\r|\n/).length - Number(source === '' || /[\r\n]$/.test(source));
  if (lines > limit) oversize[file] = lines;
}

ratchet({
  file: 'quality/file-size.json',
  measured: oversize,
  ref,
  update,
  label: 'source lines (500-line file limit)',
  command: 'node quality/check-file-size.mjs',
});
