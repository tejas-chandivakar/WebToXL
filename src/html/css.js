// A compact CSS reader for Phase 4. It parses:
//   - inline  style="prop:value; ..."  declarations
//   - a document's <style> blocks, as a flat list of rules whose selectors are
//     either a tag, .class, #id, or a space-separated combination of those
// and offers `matchedDeclarations(node, stylesheet)` to flatten into one map.
//
// In a real browser we prefer window.getComputedStyle (see styleForDom), which
// already resolves inheritance, specificity and the user agent's defaults.
// This reader is for Node.js and anywhere no DOM exists.

import { findAll } from './domAdapter.js';
import { HtmlNode } from './parse.js';

/** Parses a `style="..."` declaration list. Returns { prop → value }. */
export function parseInlineStyle(text) {
  const out = {};
  if (!text) return out;
  for (const raw of String(text).split(';')) {
    const colon = raw.indexOf(':');
    if (colon < 0) continue;
    const prop = raw.slice(0, colon).trim().toLowerCase();
    let value = raw.slice(colon + 1).trim();
    if (!prop || !value) continue;
    value = value.replace(/\s*!important\s*$/i, '');
    out[prop] = value;
  }
  return out;
}

/** Walks every `<style>` block in a tree and returns a flat list of rules. */
export function collectStylesheet(root) {
  const rules = [];
  const styleNodes = findAll(root, 'style');
  let order = 0;
  for (const style of styleNodes) {
    const css = textOfChildren(style);
    for (const rule of parseRules(css, order)) rules.push(rule);
    order = rules.length;
  }
  return rules;
}

function textOfChildren(node) {
  let out = '';
  for (const child of node.children) if (typeof child === 'string') out += child;
  return out;
}

// Strip CSS comments and @-rules at the top level (@media bodies are kept
// flat — their declarations may win, but we don't gate by viewport).
function stripComments(css) {
  return css.replace(/\/\*[\s\S]*?\*\//g, '');
}

function parseRules(cssText, startOrder) {
  const css = stripComments(cssText);
  const rules = [];
  const re = /([^{}]+)\{([^{}]*)\}/g;
  let m;
  let order = startOrder;
  while ((m = re.exec(css))) {
    const selectorList = m[1].trim();
    const body = m[2];
    const decls = parseInlineStyle(body);
    for (const sel of selectorList.split(',')) {
      const trimmed = sel.trim();
      if (!trimmed || trimmed.startsWith('@')) continue;
      rules.push({ selector: trimmed, specificity: specificity(trimmed), order: order++, declarations: decls });
    }
  }
  return rules;
}

function specificity(selector) {
  // a = id count, b = class/attr/pseudo-class, c = type/pseudo-element
  let a = 0, b = 0, c = 0;
  const parts = selector.split(/\s+|>|~|\+/).filter(Boolean);
  for (const part of parts) {
    const ids = part.match(/#[A-Za-z_][\w-]*/g);
    const classes = part.match(/\.[A-Za-z_][\w-]*/g);
    const attrs = part.match(/\[[^\]]+\]/g);
    const pseudo = part.match(/:[A-Za-z_-]+/g);
    if (ids) a += ids.length;
    if (classes) b += classes.length;
    if (attrs) b += attrs.length;
    if (pseudo) b += pseudo.length;
    const typePart = part.replace(/#[A-Za-z_][\w-]*|\.[A-Za-z_][\w-]*|\[[^\]]+\]|:[A-Za-z_-]+/g, '');
    if (typePart && typePart !== '*') c += 1;
  }
  return a * 10000 + b * 100 + c;
}

/** Simple selector matcher: tag, .class, #id, or a chain of those on one element. */
function selectorMatchesSelf(part, node) {
  let m;
  const tag = (m = part.match(/^([*A-Za-z][\w-]*)/)) ? m[1].toLowerCase() : null;
  if (tag && tag !== '*' && tag !== node.tag) return false;
  const rest = part.slice(tag ? tag.length : 0);
  const classesInSel = rest.match(/\.[A-Za-z_][\w-]*/g) ?? [];
  const idsInSel = rest.match(/#[A-Za-z_][\w-]*/g) ?? [];
  const nodeClasses = (node.attrs.class ?? '').split(/\s+/).filter(Boolean);
  for (const cls of classesInSel) if (!nodeClasses.includes(cls.slice(1))) return false;
  for (const id of idsInSel) if (node.attrs.id !== id.slice(1)) return false;
  return true;
}

function matches(selector, node, ancestors) {
  // Descendant combinator only (space). Rightmost compound matches `node`.
  const parts = selector.split(/\s+/).filter(Boolean);
  const last = parts.pop();
  if (!selectorMatchesSelf(last, node)) return false;
  let i = ancestors.length - 1;
  for (let p = parts.length - 1; p >= 0; p--) {
    const need = parts[p];
    let found = false;
    while (i >= 0) {
      if (selectorMatchesSelf(need, ancestors[i--])) { found = true; break; }
    }
    if (!found) return false;
  }
  return true;
}

/** Returns one merged declaration map for a node (inline + all matching rules). */
export function matchedDeclarations(node, ancestors, stylesheet) {
  const decls = {};
  const winning = {}; // prop → { specificity, order }

  const put = (source, spec, ord) => {
    for (const [prop, value] of Object.entries(source)) {
      const cur = winning[prop];
      if (!cur || spec > cur.specificity || (spec === cur.specificity && ord >= cur.order)) {
        decls[prop] = value;
        winning[prop] = { specificity: spec, order: ord };
      }
    }
  };

  // Inherited properties — a very short list that Excel actually cares about.
  const INHERITED = new Set(['color', 'font-family', 'font-size', 'font-weight', 'font-style',
    'text-align', 'text-indent', 'direction', 'line-height', 'white-space']);
  for (const ancestor of ancestors) {
    if (!(ancestor instanceof HtmlNode)) continue;
    const inline = parseInlineStyle(ancestor.attrs.style);
    for (const prop of Object.keys(inline)) if (!INHERITED.has(prop)) delete inline[prop];
    put(inline, 0, -1);
  }

  if (stylesheet) {
    for (const rule of stylesheet) {
      if (matches(rule.selector, node, ancestors)) put(rule.declarations, rule.specificity, rule.order);
    }
  }
  put(parseInlineStyle(node.attrs.style), 1_000_000, Infinity);
  return decls;
}
