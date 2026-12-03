import ts from 'typescript';
import { options, read } from './source-files.mjs';

const { ref } = options();
const file = 'src/browser/auth.ts';
const source = ts.createSourceFile(file, read(file, ref), ts.ScriptTarget.Latest, true);
const functions = source.statements.filter(ts.isFunctionDeclaration);
const status = functions.find(node => node.name?.text === 'getAuthStatus');
const ensure = functions.find(node => node.name?.text === 'ensureAuthenticated');

function report(node, fix) {
  const { line, character } = source.getLineAndCharacterOfPosition(node.getStart(source));
  console.error(`${file}:${line + 1}:${character + 1}: ${fix}`);
  process.exitCode = 1;
}

function awaitsCall(node, name) {
  return ts.isAwaitExpression(node) && ts.isCallExpression(node.expression) &&
    ts.isIdentifier(node.expression.expression) && node.expression.expression.text === name;
}

function checksLiveToken(value) {
  if (!ts.isBinaryExpression(value) || value.operatorToken.kind !== ts.SyntaxKind.GreaterThanToken ||
      !awaitsCall(value.left, 'checkBrowserTokenExpiry') || !ts.isNumericLiteral(value.right) ||
      value.right.text !== '0') {
    return false;
  }

  const [page] = value.left.expression.arguments;
  return value.left.expression.arguments.length === 1 && ts.isIdentifier(page) && page.text === 'page';
}

function returnsAuthStatus(value) {
  if (!value || !ts.isObjectLiteralExpression(value)) return false;

  let authenticatedFields = 0;
  for (const property of value.properties) {
    if ((!ts.isPropertyAssignment(property) && !ts.isShorthandPropertyAssignment(property)) ||
        (!ts.isIdentifier(property.name) && !ts.isStringLiteral(property.name) &&
         !ts.isNumericLiteral(property.name))) {
      return false;
    }
    if (property.name.text !== 'isAuthenticated') continue;

    authenticatedFields++;
    if (!ts.isPropertyAssignment(property) ||
        (property.initializer.kind !== ts.SyntaxKind.FalseKeyword && !checksLiveToken(property.initializer))) {
      return false;
    }
  }
  return authenticatedFields === 1;
}

function checkStatus(node) {
  if (ts.isFunctionLike(node) || ts.isClassLike(node)) return;
  if (ts.isReturnStatement(node) && !returnsAuthStatus(node.expression)) {
    report(node, 'Return an object literal with isAuthenticated set to false or await checkBrowserTokenExpiry(page) > 0 because only a live MSAL token proves Teams sign-in and the DOM cannot.');
  }
  ts.forEachChild(node, checkStatus);
}

if (!status?.body || !ensure?.body) throw new Error(`${file}: update the login check for the current sign-in entry points.`);
checkStatus(status.body);

const provisional = ensure.body.statements.find(node => ts.isIfStatement(node) &&
  ts.isPropertyAccessExpression(node.expression) && node.expression.expression.getText(source) === 'status' &&
  node.expression.name.text === 'isAuthenticated');
if (!provisional || !ts.isBlock(provisional.thenStatement)) {
  report(ensure, 'Update the login check to cover the branch that handles navigation to Teams.');
} else {
  const { statements } = provisional.thenStatement;
  const terminal = statements.at(-1);
  const preceding = terminal && ts.isReturnStatement(terminal) ? statements.at(-2) : terminal;
  if (!preceding || !ts.isExpressionStatement(preceding) || !awaitsCall(preceding.expression, 'waitForManualLogin')) {
    report(terminal ?? provisional, 'Use await waitForManualLogin(...) after a visible Teams redirect with expired tokens.');
  }
}
