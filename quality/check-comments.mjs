import { createHash } from 'node:crypto';
import { commentLines, commentTokens } from './comment-tokens.mjs';
import { options, ratchet, read, sourcePaths } from './source-files.mjs';

const { ref, update } = options({ updates: true });
const exceptions = JSON.parse(read('quality/comment-exceptions.json'));
const measured = {};

for (const file of sourcePaths(ref)) {
  const text = read(file, ref);
  const remainingExceptions = new Set(Object.keys(exceptions[file] ?? {}));
  const count = commentLines(commentTokens(file, text).filter(comment => {
    const fingerprint = createHash('sha256').update(comment.text.replace(/\r\n/g, '\n')).digest('hex');
    return !remainingExceptions.delete(fingerprint);
  }));
  if (count > 0) measured[file] = count;
}

ratchet({
  file: 'quality/comments.json',
  measured,
  ref,
  update,
  label: 'non-exempt comment lines',
  command: 'node quality/check-comments.mjs',
});
