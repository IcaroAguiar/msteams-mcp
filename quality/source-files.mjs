import { execFileSync } from 'node:child_process';
import { existsSync, readFileSync, writeFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

export const root = fileURLToPath(new URL('../', import.meta.url));
const sourceExtension = /\.[cm]?[jt]sx?$/;
export const excludedSource = /(^|\/)(__fixtures__|fixtures|__snapshots__|generated|vendor|vendored|migrations|dist|node_modules)(\/|$)|\.generated\.|^src\/utils\/html-entities\.ts$/;

export function git(args) {
  return execFileSync('git', args, { cwd: root, encoding: 'utf8', maxBuffer: 16 * 1024 * 1024 });
}

export function options({ updates = false } = {}) {
  const args = process.argv.slice(2);
  if (args.length === 0) return {};
  if (updates && args.length === 1 && args[0] === '--update') return { update: true };
  if (args.length === 2 && args[0] === '--ref' && args[1]) {
    return { ref: git(['rev-parse', '--verify', '--end-of-options', `${args[1]}^{commit}`]).trim() };
  }
  throw new Error(`Usage: node ${process.argv[1]} [--ref <sha>${updates ? ' | --update' : ''}]`);
}

export function sourcePaths(ref) {
  const output = ref ? git(['ls-tree', '-rz', '--name-only', ref])
    : git(['ls-files', '-z', '--cached', '--others', '--exclude-standard']);
  return [...new Set(output.split('\0'))].filter(file =>
    sourceExtension.test(file) && !excludedSource.test(file) && (ref || existsSync(root + file))
  ).sort();
}

export function productionPath(file) {
  return file.startsWith('src/') && !/\.(test|spec|d)\.[cm]?[jt]sx?$/.test(file);
}

export function read(file, ref) {
  return ref ? git(['show', `${ref}:${file}`]) : readFileSync(root + file, 'utf8');
}

export function ratchet({ file, measured, update, label, command }) {
  const filename = root + file;
  const baseline = JSON.parse(readFileSync(filename, 'utf8'));
  for (const path of new Set([...Object.keys(measured), ...Object.keys(baseline)])) {
    const previous = baseline[path] ?? 0;
    const actual = measured[path] ?? 0;
    if (actual === previous || (update && actual < previous)) continue;
    const action = actual > previous ? `remove the extra ${label}` : `run ${command} --update`;
    console.error(`${path}: ${label} ${previous} -> ${actual}; ${action}.`);
    process.exitCode = 1;
  }
  if (update && !process.exitCode) {
    writeFileSync(filename, `${JSON.stringify(measured, null, 2)}\n`);
    console.log(`Updated ${file} (${Object.keys(measured).length} files).`);
  }
}
