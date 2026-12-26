// A small, forgiving HTML parser. It produces a lightweight element tree that
// the table extractor can walk, so WebToXL reads HTML in Node.js, Deno and Bun
// without a DOM. In the browser the real DOM is used instead (see domAdapter.js).
//
// It is not a full HTML5 parser: it handles the markup found in tables and
// ordinary content (tags, attributes, text, comments, void and raw-text
// elements, entity decoding) and recovers from common mistakes, but it does not
// implement every adoption-agency or foster-parenting rule.

import { decodeEntities } from './entities.js';

const VOID_ELEMENTS = new Set(['area', 'base', 'br', 'col', 'embed', 'hr', 'img',
  'input', 'link', 'meta', 'param', 'source', 'track', 'wbr']);
const RAW_TEXT_ELEMENTS = new Set(['script', 'style', 'textarea', 'title']);
// Tags that implicitly close an open sibling of the same kind (simplified).
const IMPLICIT_CLOSE = {
  li: ['li'],
  option: ['option'],
  tr: ['tr', 'td', 'th'],
  td: ['td', 'th'],
  th: ['td', 'th'],
  thead: ['tbody', 'tfoot', 'thead'],
  tbody: ['tbody', 'tfoot', 'thead'],
  tfoot: ['tbody', 'tfoot', 'thead'],
  p: ['p'],
};

/** A parsed element. `text` nodes are plain strings in `children`. */
export class HtmlNode {
  constructor(tag, attrs = {}) {
    this.tag = tag; // lowercase tag name
    this.attrs = attrs; // { name: value } with lowercased names
    this.children = []; // (HtmlNode | string)[]
  }
}

function parseAttributes(source) {
  const attrs = {};
  const re = /([^\s/=]+)(?:\s*=\s*("[^"]*"|'[^']*'|[^\s/>]+))?/g;
  let m;
  while ((m = re.exec(source))) {
    const name = m[1].toLowerCase();
    if (name === '/') continue;
    let value = m[2] ?? '';
    if (value && (value[0] === '"' || value[0] === "'")) value = value.slice(1, -1);
    attrs[name] = decodeEntities(value);
  }
  return attrs;
}

/**
 * Parses an HTML string into a root HtmlNode whose children are the top-level
 * nodes. @returns {HtmlNode}
 */
export function parseHtml(html) {
  if (typeof html !== 'string') throw new TypeError('parseHtml expects a string');
  const root = new HtmlNode('#root');
  const stack = [root];
  const top = () => stack[stack.length - 1];
  let i = 0;
  const n = html.length;

  while (i < n) {
    const lt = html.indexOf('<', i);
    if (lt === -1) {
      appendText(top(), html.slice(i));
      break;
    }
    if (lt > i) appendText(top(), html.slice(i, lt));

    // Comment / CDATA / doctype
    if (html.startsWith('<!--', lt)) {
      const end = html.indexOf('-->', lt + 4);
      i = end === -1 ? n : end + 3;
      continue;
    }
    if (html[lt + 1] === '!' || html[lt + 1] === '?') {
      const end = html.indexOf('>', lt);
      i = end === -1 ? n : end + 1;
      continue;
    }

    // Closing tag
    if (html[lt + 1] === '/') {
      const end = html.indexOf('>', lt);
      const tag = html.slice(lt + 2, end === -1 ? n : end).trim().toLowerCase();
      closeTag(stack, tag);
      i = end === -1 ? n : end + 1;
      continue;
    }

    // Opening tag
    const end = findTagEnd(html, lt);
    if (end === -1) { appendText(top(), html.slice(lt)); break; }
    const inner = html.slice(lt + 1, end);
    const match = /^([a-zA-Z][a-zA-Z0-9:-]*)/.exec(inner);
    if (!match) { appendText(top(), '<'); i = lt + 1; continue; }

    const tag = match[1].toLowerCase();
    const selfClosing = inner.endsWith('/');
    const attrs = parseAttributes(inner.slice(match[1].length));

    for (const openTag of IMPLICIT_CLOSE[tag] ?? []) {
      if (stackHas(stack, openTag)) { closeTag(stack, openTag); break; }
    }

    const node = new HtmlNode(tag, attrs);
    top().children.push(node);
    i = end + 1;

    if (VOID_ELEMENTS.has(tag) || selfClosing) continue;

    if (RAW_TEXT_ELEMENTS.has(tag)) {
      const closeRe = new RegExp(`</${tag}\\s*>`, 'i');
      const rest = html.slice(i);
      const cm = closeRe.exec(rest);
      const raw = cm ? rest.slice(0, cm.index) : rest;
      if (tag === 'textarea' || tag === 'title') node.children.push(decodeEntities(raw));
      else node.children.push(raw); // script/style kept raw, usually ignored
      i += cm ? cm.index + cm[0].length : rest.length;
      continue;
    }

    stack.push(node);
  }

  return root;
}

function findTagEnd(html, lt) {
  // Find the matching '>' while skipping quoted attribute values.
  let quote = null;
  for (let j = lt + 1; j < html.length; j++) {
    const ch = html[j];
    if (quote) { if (ch === quote) quote = null; }
    else if (ch === '"' || ch === "'") quote = ch;
    else if (ch === '>') return j;
  }
  return -1;
}

function appendText(parent, text) {
  if (text) parent.children.push(decodeEntities(text));
}

function stackHas(stack, tag) {
  for (let k = stack.length - 1; k >= 1; k--) if (stack[k].tag === tag) return true;
  return false;
}

function closeTag(stack, tag) {
  for (let k = stack.length - 1; k >= 1; k--) {
    if (stack[k].tag === tag) {
      stack.length = k; // pop this element and anything still open inside it
      return;
    }
  }
  // No matching open tag: ignore the stray close.
}
