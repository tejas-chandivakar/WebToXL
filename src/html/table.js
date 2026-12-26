// Extracts a logical grid from an HTML <table>, resolving colspan and rowspan
// into cell positions and merge ranges, and reading data-xl-* overrides.

import { toNode, findFirst, findAll, childrenByTag, textContent, normalizeWhitespace } from './domAdapter.js';
import { HtmlNode } from './parse.js';

const truthy = (v) => v !== undefined && v !== 'false' && v !== '0';

/** Reads a data-xl-* attribute (also accepts the plain name). */
function xlAttr(attrs, name) {
  return attrs[`data-xl-${name}`] ?? attrs[`data-${name}`];
}

function cellText(node) {
  // A single <a href> with no other text: keep the text, remember the link.
  const text = normalizeWhitespace(textContent(node));
  return text;
}

function firstLink(node) {
  const a = findFirst(node, 'a');
  const href = a?.attrs.href;
  return href && /^(https?:|mailto:|tel:|ftp:|#)/i.test(href) ? href : null;
}

/**
 * @typedef {object} ExtractedCell
 * @property {number} row 0-based
 * @property {number} col 0-based
 * @property {string} text normalized text content
 * @property {boolean} header true for <th> or cells inside <thead>
 * @property {string|null} link href of a single anchor, if any (used in Phase 5)
 * @property {Record<string,string>} attrs the cell's attributes
 */

/**
 * Extracts one table.
 * @param {string|HtmlNode|Element} input selector, HTML, node or DOM table
 * @returns {{ cells: ExtractedCell[], merges: {top,left,bottom,right}[], rowCount:number, colCount:number }}
 */
export function extractTable(input) {
  const root = toNode(input);
  const table = root.tag === 'table' ? root : findFirst(root, 'table');
  if (!table) throw new Error('No <table> found in the input');

  // Collect <tr> in rendered order: thead, then tbody/loose rows, then tfoot.
  const headRows = [], bodyRows = [], footRows = [];
  const inSection = new Set();
  for (const section of findAll(table, ['thead', 'tbody', 'tfoot'])) {
    const target = section.tag === 'thead' ? headRows : section.tag === 'tfoot' ? footRows : bodyRows;
    for (const tr of childrenByTag(section, 'tr')) {
      target.push({ tr, head: section.tag === 'thead', section });
      inSection.add(tr);
    }
  }
  // Rows directly under <table> (no section).
  for (const tr of findAll(table, 'tr')) {
    if (!inSection.has(tr) && tr.children) {
      const parentIsSection = ['thead', 'tbody', 'tfoot'].includes(trParentTag(table, tr));
      if (!parentIsSection) bodyRows.push({ tr, head: false, section: null });
    }
  }
  const trList = [...headRows, ...bodyRows, ...footRows].filter(({ tr }) => !truthy(xlAttr(tr.attrs, 'skip')));

  const cells = [];
  const merges = [];
  const pending = []; // active rowspans: { colStart, colEnd, rowsLeft }
  let rowCount = 0;
  let colCount = 0;

  trList.forEach(({ tr, head, section }, r) => {
    let c = 0;
    const occupied = (col) => pending.some((p) => p.rowsLeft > 0 && col >= p.colStart && col <= p.colEnd);

    for (const td of childrenByTag(tr, ['td', 'th'])) {
      if (truthy(xlAttr(td.attrs, 'skip'))) continue;
      while (occupied(c)) c++;

      const colspan = clampSpan(td.attrs.colspan);
      const rowspan = clampSpan(td.attrs.rowspan);

      cells.push({
        row: r,
        col: c,
        text: cellText(td),
        header: head || td.tag === 'th',
        link: firstLink(td),
        attrs: td.attrs,
        node: td,
        rowNode: tr,
        section,
      });

      if (colspan > 1 || rowspan > 1) {
        merges.push({ top: r, left: c, bottom: r + rowspan - 1, right: c + colspan - 1 });
      }
      if (rowspan > 1) pending.push({ colStart: c, colEnd: c + colspan - 1, rowsLeft: rowspan });

      c += colspan;
      colCount = Math.max(colCount, c);
    }
    rowCount = r + 1;
    for (const p of pending) p.rowsLeft--;
  });

  return { cells, merges, rowCount, colCount };
}

function clampSpan(value) {
  const n = Number.parseInt(value, 10);
  return Number.isFinite(n) && n > 0 ? Math.min(n, 1000) : 1;
}

function trParentTag(table, tr) {
  // Walk to find tr's parent tag (only sections matter here).
  const find = (node) => {
    for (const child of node.children) {
      if (child instanceof HtmlNode) {
        if (child === tr) return node.tag;
        const got = find(child);
        if (got) return got;
      }
    }
    return null;
  };
  return find(table);
}
