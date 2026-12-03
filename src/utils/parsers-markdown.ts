
import { Marked, type Tokens } from 'marked';
import { escapeHtmlChars, sanitizeLinkUrl } from './parsers-html.js';

const md = new Marked({ gfm: true, breaks: true });

function renderInline(tokens: Tokens.Generic[] | undefined): string {
  if (!tokens) return '';
  let out = '';
  for (const tok of tokens) {
    switch (tok.type) {
      case 'strong':
        out += `<b>${renderInline(tok.tokens)}</b>`;
        break;
      case 'em':
        out += `<i>${renderInline(tok.tokens)}</i>`;
        break;
      case 'del':
        out += `<s>${renderInline(tok.tokens)}</s>`;
        break;
      case 'codespan':
        out += `<code>${escapeHtmlChars(tok.text)}</code>`;
        break;
      case 'link': {
        const safeUrl = sanitizeLinkUrl(tok.href).replace(/"/g, '&quot;');
        out += `<a href="${safeUrl}">${renderInline(tok.tokens)}</a>`;
        break;
      }
      case 'image':
        out += escapeHtmlChars(tok.text ?? '');
        break;
      case 'br':
        out += '<br>';
        break;
      case 'escape':
        out += escapeHtmlChars(tok.text);
        break;
      default:
        out += escapeHtmlChars(tok.raw ?? '');
    }
  }
  return out;
}

function renderBlocks(tokens: Tokens.Generic[]): string {
  let out = '';
  for (const tok of tokens) {
    switch (tok.type) {
      case 'paragraph':
        out += `<p>${renderInline(tok.tokens)}</p>`;
        break;
      case 'heading':
        out += `<p><b>${renderInline(tok.tokens)}</b></p>`;
        break;
      case 'code':
        out += `<pre><code>${escapeHtmlChars(tok.text.replace(/\n$/, ''))}</code></pre>`;
        break;
      case 'blockquote':
        out += renderBlocks(tok.tokens ?? []);
        break;
      case 'hr':
        out += '<hr>';
        break;
      case 'space':
        break;
      case 'list':
        out += renderList(tok as Tokens.List);
        break;
      case 'table':
        out += renderTable(tok as Tokens.Table);
        break;
      case 'html':
        break;
      default:
        if ('tokens' in tok && Array.isArray((tok as { tokens?: Tokens.Generic[] }).tokens)) {
          out += renderBlocks((tok as { tokens: Tokens.Generic[] }).tokens);
        }
        break;
    }
  }
  return out;
}

function renderList(tok: Tokens.List): string {
  const tag = tok.ordered ? 'ol' : 'ul';
  let items = '';
  for (const item of tok.items) {
    let inner = '';
    for (const child of item.tokens) {
      if (child.type === 'text') {
        const t = child as Tokens.Text;
        inner += renderInline(t.tokens ?? [{ type: 'text', raw: t.text }]);
      } else if (child.type === 'list') {
        inner += renderList(child as Tokens.List);
      } else {
        inner += renderBlocks([child]);
      }
    }
    items += `<li>${inner}</li>`;
  }
  return `<${tag}>${items}</${tag}>`;
}

function renderTable(tok: Tokens.Table): string {
  const rows = [tok.header, ...tok.rows];
  const trs = rows
    .map(
      cells =>
        `<tr>${cells
          .map(c => `<td><p>${renderInline(c.tokens)}</p></td>`)
          .join('')}</tr>`
    )
    .join('');
  return `<table><tbody>${trs}</tbody></table>`;
}

export function markdownToTeamsHtml(text: string): string {
  const tokens = md.lexer(text);
  const html = renderBlocks(tokens as Tokens.Generic[]);
  return html || '<p></p>';
}

export function hasMarkdownFormatting(text: string): boolean {
  if (/```[\s\S]*```/.test(text)) return true;
  if (/`[^`]+`/.test(text)) return true;
  if (/\*\*.+?\*\*/.test(text) || /__.+?__/.test(text)) return true;
  if (/(?<!\*)\*(?!\*)(.+?)(?<!\*)\*(?!\*)/.test(text)) return true;
  if (/~~.+?~~/.test(text)) return true;
  if (/^\s*[-*]\s+/m.test(text)) return true;
  if (/^\s*\d+[.)]\s+/m.test(text)) return true;
  if (/^\s*>|^\s*#{1,6}\s|!\[[^\]]*\]\(/m.test(text)) return true;
  if (hasMarkdownTable(text)) return true;
  if (/\n/.test(text)) return true;

  return false;
}

function hasMarkdownTable(text: string): boolean {
  const lines = text.split('\n').map(l => l.trim());
  for (let i = 0; i < lines.length - 1; i++) {
    const isRow = /^\|.*\|$/.test(lines[i]) && lines[i].includes('|', 1);
    const isSep = /^\|[\s:|-]+\|$/.test(lines[i + 1]) && lines[i + 1].includes('-', 1);
    if (isRow && isSep) return true;
  }
  return false;
}
