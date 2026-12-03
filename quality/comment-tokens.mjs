import ts from 'typescript';

export function commentTokens(file, text) {
  const source = ts.createSourceFile(file, text, ts.ScriptTarget.Latest, true);
  const scanner = ts.createScanner(ts.ScriptTarget.Latest, false, source.languageVariant, text);
  const comments = [];
  let previousEnd = 0;

  function scanTrivia(end) {
    scanner.setTextPos(previousEnd);
    while (scanner.getTextPos() < end) {
      const kind = scanner.scan();
      if (kind !== ts.SyntaxKind.SingleLineCommentTrivia && kind !== ts.SyntaxKind.MultiLineCommentTrivia) continue;
      const start = scanner.getTokenPos();
      const end = scanner.getTextPos();
      const line = source.getLineAndCharacterOfPosition(start).line + 1;
      const lastLine = source.getLineAndCharacterOfPosition(end - 1).line + 1;
      comments.push({ start, end, line, lastLine, text: text.slice(start, end) });
    }
  }

  function visit(node) {
    if (ts.isJSDoc(node)) return;
    if (node.kind < ts.SyntaxKind.FirstNode) {
      scanTrivia(node.getStart(source));
      previousEnd = node.end;
      return;
    }
    for (const child of node.getChildren(source)) visit(child);
  }

  visit(source);
  return comments;
}

export function isToolDirective(text) {
  return /^(?:\/\/\s*|\/\*+\s*)(?:biome-ignore(?:-all|-start|-end)?\b|eslint-(?:disable(?:-next-line|-line)?|enable)\b|@ts-(?:expect-error|ignore|check|nocheck)\b|[@#]__PURE__\b|(?:istanbul|c8)\s+ignore\b|prettier-ignore\b|gitleaks:allow\b)/.test(text) ||
    /^\/\/\/\s*<reference\b/.test(text);
}
