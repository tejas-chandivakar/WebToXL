// Bridges three kinds of input to the one node shape the extractors use:
// an HTML string, a parsed HtmlNode tree, or a real browser DOM element/document.
//
// A converted DOM element keeps a reference to the original on `node._dom`, so
// later phases can call getComputedStyle on it.

import { parseHtml, HtmlNode } from './parse.js';

const isDomNode = (x) => x && typeof x === 'object' && typeof x.nodeType === 'number';

/** Converts a real DOM node into an HtmlNode, dropping comments and empty text. */
function fromDom(domNode) {
  // Element
  if (domNode.nodeType === 1) {
    const attrs = {};
    for (const a of domNode.attributes ?? []) attrs[a.name.toLowerCase()] = a.value;
    const node = new HtmlNode(domNode.tagName.toLowerCase(), attrs);
    node._dom = domNode;
    for (const child of domNode.childNodes ?? []) {
      if (child.nodeType === 1) node.children.push(fromDom(child));
      else if (child.nodeType === 3) node.children.push(child.nodeValue); // text, raw
    }
    return node;
  }
  // Document or fragment: wrap its children in a root.
  if (domNode.nodeType === 9 || domNode.nodeType === 11) {
    const root = new HtmlNode('#root');
    const container = domNode.body ?? domNode;
    for (const child of container.childNodes ?? []) {
      if (child.nodeType === 1) root.children.push(fromDom(child));
      else if (child.nodeType === 3) root.children.push(child.nodeValue);
    }
    return root;
  }
  return new HtmlNode('#root');
}

/**
 * Normalizes any supported input into an HtmlNode.
 * A CSS selector string is resolved against `document` when one exists;
 * otherwise a string is treated as HTML markup.
 * @returns {HtmlNode}
 */
export function toNode(input) {
  if (input instanceof HtmlNode) return input;
  if (isDomNode(input)) return fromDom(input);
  if (typeof input === 'string') {
    const trimmed = input.trim();
    const looksLikeMarkup = trimmed.startsWith('<');
    if (!looksLikeMarkup && typeof document !== 'undefined') {
      const found = document.querySelector(input);
      if (!found) throw new Error(`No element matches selector: ${input}`);
      return fromDom(found);
    }
    return parseHtml(input);
  }
  throw new TypeError('Expected a CSS selector, HTML string, HtmlNode or DOM element');
}

/** Depth-first search for the first descendant (or self) with one of the tags. */
export function findFirst(node, tags) {
  const want = new Set(Array.isArray(tags) ? tags : [tags]);
  const stack = [node];
  while (stack.length) {
    const current = stack.shift();
    if (current instanceof HtmlNode) {
      if (want.has(current.tag)) return current;
      stack.unshift(...current.children);
    }
  }
  return null;
}

/** All descendants (not self) with one of the given tags, in document order. */
export function findAll(node, tags) {
  const want = new Set(Array.isArray(tags) ? tags : [tags]);
  const out = [];
  const walk = (n) => {
    for (const child of n.children) {
      if (child instanceof HtmlNode) {
        if (want.has(child.tag)) out.push(child);
        walk(child);
      }
    }
  };
  if (node instanceof HtmlNode) walk(node);
  return out;
}

/** Direct element children with one of the given tags. */
export function childrenByTag(node, tags) {
  const want = new Set(Array.isArray(tags) ? tags : [tags]);
  return node.children.filter((c) => c instanceof HtmlNode && want.has(c.tag));
}

/**
 * Visible text of a node, like textContent but with <br> → "\n" and block
 * elements separated by newlines. `script`/`style` content is dropped.
 */
export function textContent(node, { preserveBreaks = true } = {}) {
  if (typeof node === 'string') return node;
  if (!(node instanceof HtmlNode)) return '';
  if (node.tag === 'script' || node.tag === 'style') return '';
  if (node.tag === 'br') return preserveBreaks ? '\n' : ' ';
  let out = '';
  for (const child of node.children) out += textContent(child, { preserveBreaks });
  return out;
}

/** Collapses runs of whitespace the way HTML rendering does, but keeps "\n". */
export function normalizeWhitespace(text) {
  return text
    .replace(/[^\S\n]*\n[^\S\n]*/g, '\n') // trim around hard breaks
    .replace(/[ \t\r\f\v\u00A0]+/g, ' ')
    .replace(/\n{2,}/g, '\n')
    .trim();
}
