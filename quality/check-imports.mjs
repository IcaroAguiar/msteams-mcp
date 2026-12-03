import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import { cruise } from 'dependency-cruiser';
import ts from 'typescript';
import { excludedSource, options, productionPath, read, readMainBaseline, root, sourcePaths } from './source-files.mjs';

function canonicalJson(value) {
  return JSON.stringify(value, (_key, item) => {
    if (!item || typeof item !== 'object' || Array.isArray(item)) return item;
    return Object.fromEntries(Object.keys(item).sort().map(key => [key, item[key]]));
  });
}

const { ref } = options();
const files = sourcePaths(ref).filter(productionPath);
const entry = '^src/(?:cli/|(?:index|cli|server|http)\\.[cm]?[jt]sx?$)';
const shared = '^src/(?:utils/|types/|constants\\.[cm]?[jt]sx?$)';
const adapters = '^src/(?:auth|browser)/';
const forbidden = [
  {
    name: 'no-cycles', severity: 'error',
    comment: 'Break the cycle by passing the dependency in or moving a shared primitive down.',
    from: { path: '^src/' }, to: { circular: true },
  },
  {
    name: 'shared-does-not-import-features', severity: 'error',
    comment: 'Keep shared code independent by moving the feature call to its consumer.',
    from: { path: shared }, to: { path: '^src/(?:api|auth|browser|tools|cli)/' },
  },
  {
    name: 'no-imports-up-to-entry-points', severity: 'error',
    comment: 'Move the dependency out of the entry point into the consuming layer or shared code.',
    from: { path: '^src/', pathNot: entry }, to: { path: entry },
  },
  {
    name: 'no-imports-up-to-tools', severity: 'error',
    comment: 'Have the tool call the API or adapter and keep tool orchestration in src/tools.',
    from: { path: [adapters, '^src/api/'] }, to: { path: '^src/tools/' },
  },
  {
    name: 'auth-and-browser-do-not-import-api', severity: 'error',
    comment: 'Have the API use the auth or browser adapter and pass data down as needed.',
    from: { path: adapters }, to: { path: '^src/api/' },
  },
];

const baselineFile = 'quality/import-violations.json';
const knownViolations = JSON.parse(read(baselineFile));
const mainBaseline = readMainBaseline(baselineFile, ref);
if (mainBaseline) {
  const mainEntries = new Set(mainBaseline.map(canonicalJson));
  for (const violation of knownViolations) {
    if (mainEntries.has(canonicalJson(violation))) continue;
    console.error(`violação de import nova na linha de base: ${violation.rule.name} ${violation.from} -> ${violation.to}; corrija o import em vez de acrescentar em ${baselineFile}.`);
    process.exitCode = 1;
  }
}
const tsConfig = ts.parseConfigFileTextToJson('tsconfig.json', read('tsconfig.json', ref));
if (tsConfig.error) throw new Error(ts.flattenDiagnosticMessageText(tsConfig.error.messageText, '\n'));

const snapshot = ref && mkdtempSync(join(tmpdir(), 'msteams-imports-'));
try {
  if (snapshot) {
    for (const file of ['package.json', ...files]) {
      const destination = join(snapshot, file);
      mkdirSync(dirname(destination), { recursive: true });
      writeFileSync(destination, read(file, ref));
    }
  }
  process.chdir(snapshot || root);
  const { output, exitCode } = await cruise(files, {
    validate: true,
    ruleSet: { forbidden },
    knownViolations,
    tsPreCompilationDeps: true,
    includeOnly: '^src/',
    exclude: `${excludedSource.source}|\\.(?:test|spec)\\.[cm]?[jt]sx?$`,
    outputType: 'err-long',
  }, { extensionAlias: { '.js': ['.ts', '.tsx', '.js'], '.mjs': ['.mts', '.mjs'], '.cjs': ['.cts', '.cjs'] } }, { tsConfig: tsConfig.config });
  process.stdout.write(output);
  process.exitCode ||= exitCode;
} finally {
  process.chdir(root);
  if (snapshot) rmSync(snapshot, { recursive: true, force: true });
}
