import { commentTokens, isToolDirective } from './comment-tokens.mjs';
import { options, read, sourcePaths } from './source-files.mjs';

const allowlistPath = 'quality/comment-allowlist.json';
const inventory = process.argv[2] === '--inventory';
if (inventory) process.argv.splice(2, 1);
const { ref } = options();
const comments = [];

for (const file of sourcePaths(ref, { includeFixtures: true })) {
  for (const comment of commentTokens(file, read(file, ref))) {
    comments.push({ file, ...comment, directive: isToolDirective(comment.text) });
  }
}

if (inventory) {
  console.log(JSON.stringify(comments, null, 2));
} else {
  const allowed = new Map(Object.entries(JSON.parse(read(allowlistPath, ref))));
  for (const { file, line, text, directive } of comments) {
    if (directive) continue;
    const entries = allowed.get(file);
    const index = entries?.findIndex(entry => entry.text === text) ?? -1;
    if (index >= 0) {
      entries.splice(index, 1);
    } else {
      console.error(`${file}:${line}: comentário fora de ${allowlistPath}.`);
      process.exitCode = 1;
    }
  }

  for (const [file, entries] of allowed) {
    for (const { text } of entries) {
      console.error(`${allowlistPath}: exceção sem comentário em ${file}: ${JSON.stringify(text)}.`);
      process.exitCode = 1;
    }
  }
}
