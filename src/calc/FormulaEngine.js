const TOKEN = {
  NUMBER: 'num', STRING: 'str', BOOL: 'bool', ERROR: 'err',
  REF: 'ref', RANGE: 'range', FUNC: 'func', OP: 'op',
  OPEN: '(', CLOSE: ')', COMMA: ',', COLON: ':',
};

function tokenize(expr) {
  const tokens = [];
  let i = 0;
  const len = expr.length;
  while (i < len) {
    const ch = expr[i];
    if (ch === ' ') { i++; continue; }
    if (ch === '(') { tokens.push({ type: TOKEN.OPEN }); i++; continue; }
    if (ch === ')') { tokens.push({ type: TOKEN.CLOSE }); i++; continue; }
    if (ch === ',') { tokens.push({ type: TOKEN.COMMA }); i++; continue; }
    if (ch === ':') { tokens.push({ type: TOKEN.COLON }); i++; continue; }
    if ('+-'.includes(ch) && (tokens.length === 0 || [TOKEN.OPEN, TOKEN.COMMA, TOKEN.OP].includes(tokens[tokens.length - 1]?.type))) {
      if (i + 1 < len && (isDigit(expr[i + 1]) || expr[i + 1] === '.')) {
        let num = ch; i++;
        while (i < len && (isDigit(expr[i]) || expr[i] === '.')) num += expr[i++];
        tokens.push({ type: TOKEN.NUMBER, value: parseFloat(num) });
        continue;
      }
      tokens.push({ type: TOKEN.OP, value: ch }); i++; continue;
    }
    if ('+-*/%^&'.includes(ch)) { tokens.push({ type: TOKEN.OP, value: ch }); i++; continue; }
    if ('<>=!'.includes(ch)) {
      let op = ch; i++;
      if (i < len && '>='.includes(expr[i])) { op += expr[i]; i++; }
      tokens.push({ type: TOKEN.OP, value: op }); continue;
    }
    if (ch === '"') {
      let s = ''; i++;
      while (i < len) {
        if (expr[i] === '"') { if (expr[i + 1] === '"') { s += '"'; i += 2; } else { i++; break; } }
        else { s += expr[i]; i++; }
      }
      tokens.push({ type: TOKEN.STRING, value: s }); continue;
    }
    if (isDigit(ch) || (ch === '.' && i + 1 < len && isDigit(expr[i + 1]))) {
      let num = '';
      while (i < len && (isDigit(expr[i]) || expr[i] === '.' || expr[i] === 'E' || expr[i] === 'e')) {
        num += expr[i]; i++;
        if ((expr[i - 1] === 'E' || expr[i - 1] === 'e') && i < len && '+-'.includes(expr[i])) { num += expr[i]; i++; }
      }
      if (expr[i] === '%') { tokens.push({ type: TOKEN.NUMBER, value: parseFloat(num) / 100 }); i++; }
      else tokens.push({ type: TOKEN.NUMBER, value: parseFloat(num) });
      continue;
    }
    if (ch === '#') {
      let err = '#';
      i++;
      while (i < len && expr[i] !== '!' && expr[i] !== ' ') err += expr[i++];
      if (i < len && expr[i] === '!') { err += '!'; i++; }
      tokens.push({ type: TOKEN.ERROR, value: err }); continue;
    }
    if (isAlpha(ch) || ch === '_' || ch === '$') {
      let word = '';
      while (i < len && (isAlNum(expr[i]) || '$_'.includes(expr[i]))) word += expr[i++];
      if (i < len && expr[i] === '(') {
        tokens.push({ type: TOKEN.FUNC, value: word.toUpperCase() });
      } else if (word === 'TRUE' || word === 'FALSE') {
        tokens.push({ type: TOKEN.BOOL, value: word === 'TRUE' });
      } else {
        tokens.push({ type: TOKEN.REF, value: word.replace(/\$/g, '') });
      }
      continue;
    }
    throw new Error(`Unexpected character: ${ch} at position ${i}`);
  }
  return tokens;
}

function isDigit(c) { return c >= '0' && c <= '9'; }
function isAlpha(c) { return (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z'); }
function isAlNum(c) { return isDigit(c) || isAlpha(c); }

function parse(tokens) {
  let pos = 0;
  function peek() { return tokens[pos]; }
  function eat(type) {
    const t = tokens[pos];
    if (type && t?.type !== type) throw new Error(`Expected ${type}, got ${t?.type}`);
    pos++;
    return t;
  }

  function parseExpr() { return parseCompare(); }

  function parseCompare() {
    let left = parseAdd();
    while (peek()?.type === TOKEN.OP && '<>=!'.includes(peek().value[0])) {
      const op = eat().value;
      left = { type: 'binary', op, left, right: parseAdd() };
    }
    return left;
  }

  function parseAdd() {
    let left = parseMul();
    while (peek()?.type === TOKEN.OP && '+-&'.includes(peek().value)) {
      const op = eat().value;
      left = { type: 'binary', op, left, right: parseMul() };
    }
    return left;
  }

  function parseMul() {
    let left = parsePow();
    while (peek()?.type === TOKEN.OP && '*/%'.includes(peek().value)) {
      const op = eat().value;
      left = { type: 'binary', op, left, right: parsePow() };
    }
    return left;
  }

  function parsePow() {
    let left = parseUnary();
    if (peek()?.type === TOKEN.OP && peek().value === '^') {
      eat();
      left = { type: 'binary', op: '^', left, right: parsePow() };
    }
    return left;
  }

  function parseUnary() {
    if (peek()?.type === TOKEN.OP && (peek().value === '-' || peek().value === '+')) {
      const op = eat().value;
      return { type: 'unary', op, operand: parseUnary() };
    }
    return parsePrimary();
  }

  function parsePrimary() {
    const t = peek();
    if (!t) throw new Error('Unexpected end of expression');
    if (t.type === TOKEN.NUMBER) { eat(); return { type: 'number', value: t.value }; }
    if (t.type === TOKEN.STRING) { eat(); return { type: 'string', value: t.value }; }
    if (t.type === TOKEN.BOOL) { eat(); return { type: 'boolean', value: t.value }; }
    if (t.type === TOKEN.ERROR) { eat(); return { type: 'error', value: t.value }; }
    if (t.type === TOKEN.OPEN) {
      eat();
      const expr = parseExpr();
      eat(TOKEN.CLOSE);
      return expr;
    }
    if (t.type === TOKEN.FUNC) {
      const name = eat().value;
      eat(TOKEN.OPEN);
      const args = [];
      if (peek()?.type !== TOKEN.CLOSE) {
        args.push(parseExpr());
        while (peek()?.type === TOKEN.COMMA) { eat(); args.push(parseExpr()); }
      }
      eat(TOKEN.CLOSE);
      return { type: 'call', name, args };
    }
    if (t.type === TOKEN.REF) {
      const ref = eat().value;
      if (peek()?.type === TOKEN.COLON) {
        eat();
        const end = eat(TOKEN.REF).value;
        return { type: 'range', start: ref, end };
      }
      return { type: 'ref', value: ref };
    }
    throw new Error(`Unexpected token: ${t.type} ${t.value ?? ''}`);
  }

  const ast = parseExpr();
  if (pos < tokens.length) throw new Error(`Unexpected token at position ${pos}`);
  return ast;
}

function decodeRef(ref) {
  const m = ref.match(/^([A-Z]+)(\d+)$/i);
  if (!m) return null;
  let col = 0;
  for (const c of m[1].toUpperCase()) col = col * 26 + (c.charCodeAt(0) - 64);
  return { row: parseInt(m[2], 10), col };
}

function expandRange(start, end) {
  const s = decodeRef(start);
  const e = decodeRef(end);
  if (!s || !e) return [];
  const refs = [];
  for (let r = s.row; r <= e.row; r++) {
    for (let c = s.col; c <= e.col; c++) {
      refs.push({ row: r, col: c });
    }
  }
  return refs;
}

const FUNCTIONS = {};

function registerFn(name, fn) { FUNCTIONS[name.toUpperCase()] = fn; }

function flattenArgs(args) {
  const flat = [];
  for (const a of args) {
    if (Array.isArray(a)) flat.push(...a.filter(v => typeof v === 'number'));
    else if (typeof a === 'number') flat.push(a);
  }
  return flat;
}

registerFn('SUM', (args) => flattenArgs(args).reduce((s, v) => s + v, 0));
registerFn('AVERAGE', (args) => { const f = flattenArgs(args); return f.length ? f.reduce((s, v) => s + v, 0) / f.length : '#DIV/0!'; });
registerFn('COUNT', (args) => flattenArgs(args).length);
registerFn('COUNTA', (args) => {
  let count = 0;
  for (const a of args) {
    if (Array.isArray(a)) count += a.filter(v => v !== null && v !== undefined && v !== '').length;
    else if (a !== null && a !== undefined && a !== '') count++;
  }
  return count;
});
registerFn('MIN', (args) => { const f = flattenArgs(args); return f.length ? Math.min(...f) : 0; });
registerFn('MAX', (args) => { const f = flattenArgs(args); return f.length ? Math.max(...f) : 0; });
registerFn('IF', (args) => args[0] ? args[1] ?? true : (args[2] ?? false));
registerFn('AND', (args) => args.every(a => Boolean(a)));
registerFn('OR', (args) => args.some(a => Boolean(a)));
registerFn('NOT', (args) => !args[0]);
registerFn('ABS', (args) => Math.abs(args[0]));
registerFn('ROUND', (args) => { const d = args[1] ?? 0; const f = 10 ** d; return Math.round(args[0] * f) / f; });
registerFn('ROUNDUP', (args) => { const d = args[1] ?? 0; const f = 10 ** d; return Math.ceil(args[0] * f) / f; });
registerFn('ROUNDDOWN', (args) => { const d = args[1] ?? 0; const f = 10 ** d; return Math.floor(args[0] * f) / f; });
registerFn('INT', (args) => Math.floor(args[0]));
registerFn('MOD', (args) => args[0] % args[1]);
registerFn('POWER', (args) => args[0] ** args[1]);
registerFn('SQRT', (args) => Math.sqrt(args[0]));
registerFn('LN', (args) => Math.log(args[0]));
registerFn('LOG', (args) => Math.log(args[0]) / Math.log(args[1] ?? 10));
registerFn('LOG10', (args) => Math.log10(args[0]));
registerFn('EXP', (args) => Math.exp(args[0]));
registerFn('PI', () => Math.PI);
registerFn('RAND', () => Math.random());
registerFn('LEN', (args) => String(args[0]).length);
registerFn('LEFT', (args) => String(args[0]).substring(0, args[1] ?? 1));
registerFn('RIGHT', (args) => { const s = String(args[0]); return s.substring(s.length - (args[1] ?? 1)); });
registerFn('MID', (args) => String(args[0]).substring(args[1] - 1, args[1] - 1 + args[2]));
registerFn('TRIM', (args) => String(args[0]).trim());
registerFn('LOWER', (args) => String(args[0]).toLowerCase());
registerFn('UPPER', (args) => String(args[0]).toUpperCase());
registerFn('PROPER', (args) => String(args[0]).replace(/\w\S*/g, t => t.charAt(0).toUpperCase() + t.substr(1).toLowerCase()));
registerFn('CONCATENATE', (args) => args.map(a => Array.isArray(a) ? a.join('') : String(a ?? '')).join(''));
registerFn('SUBSTITUTE', (args) => {
  const s = String(args[0]);
  const old = String(args[1]);
  const nw = String(args[2]);
  if (args[3]) {
    let count = 0;
    return s.replace(new RegExp(old.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'g'), m => { count++; return count === args[3] ? nw : m; });
  }
  return s.split(old).join(nw);
});
registerFn('ISNUMBER', (args) => typeof args[0] === 'number');
registerFn('ISTEXT', (args) => typeof args[0] === 'string');
registerFn('ISBLANK', (args) => args[0] === null || args[0] === undefined || args[0] === '');
registerFn('ISERROR', (args) => typeof args[0] === 'string' && args[0].startsWith('#'));
registerFn('SUMIF', (args) => {
  const range = Array.isArray(args[0]) ? args[0] : [args[0]];
  const criteria = args[1];
  const sumRange = Array.isArray(args[2]) ? args[2] : range;
  let sum = 0;
  for (let i = 0; i < range.length; i++) {
    if (matchCriteria(range[i], criteria)) sum += (typeof sumRange[i] === 'number' ? sumRange[i] : 0);
  }
  return sum;
});
registerFn('COUNTIF', (args) => {
  const range = Array.isArray(args[0]) ? args[0] : [args[0]];
  const criteria = args[1];
  let count = 0;
  for (const v of range) { if (matchCriteria(v, criteria)) count++; }
  return count;
});
registerFn('VLOOKUP', (args) => {
  const lookup = args[0];
  const table = args[1];
  const colIdx = args[2];
  const exact = args[3] === false || args[3] === 0;
  if (!Array.isArray(table) || !Array.isArray(table[0])) return '#N/A';
  for (const row of table) {
    if (exact ? row[0] === lookup : row[0] <= lookup) {
      if (colIdx - 1 < row.length) return row[colIdx - 1];
    }
  }
  return '#N/A';
});
registerFn('INDEX', (args) => {
  const arr = args[0];
  const row = args[1];
  if (!Array.isArray(arr)) return arr;
  return arr[row - 1] ?? '#REF!';
});
registerFn('MATCH', (args) => {
  const lookup = args[0];
  const arr = Array.isArray(args[1]) ? args[1] : [args[1]];
  const type = args[2] ?? 1;
  if (type === 0) {
    const idx = arr.indexOf(lookup);
    return idx >= 0 ? idx + 1 : '#N/A';
  }
  for (let i = arr.length - 1; i >= 0; i--) {
    if (type === 1 && arr[i] <= lookup) return i + 1;
    if (type === -1 && arr[i] >= lookup) return i + 1;
  }
  return '#N/A';
});

function matchCriteria(value, criteria) {
  if (typeof criteria === 'string') {
    if (criteria.startsWith('>=')) return value >= Number(criteria.slice(2));
    if (criteria.startsWith('<=')) return value <= Number(criteria.slice(2));
    if (criteria.startsWith('<>')) return value != criteria.slice(2);
    if (criteria.startsWith('>')) return value > Number(criteria.slice(1));
    if (criteria.startsWith('<')) return value < Number(criteria.slice(1));
    if (criteria.startsWith('=')) return value == criteria.slice(1);
    return value == criteria;
  }
  return value === criteria;
}

function evaluate(ast, getCellValue) {
  function ev(node) {
    switch (node.type) {
      case 'number': return node.value;
      case 'string': return node.value;
      case 'boolean': return node.value;
      case 'error': return node.value;
      case 'ref': {
        const decoded = decodeRef(node.value);
        return decoded ? getCellValue(decoded.row, decoded.col) : '#REF!';
      }
      case 'range': {
        const cells = expandRange(node.start, node.end);
        return cells.map(c => getCellValue(c.row, c.col));
      }
      case 'unary':
        if (node.op === '-') return -ev(node.operand);
        return ev(node.operand);
      case 'binary': {
        const left = ev(node.left);
        const right = ev(node.right);
        switch (node.op) {
          case '+': return (Number(left) || 0) + (Number(right) || 0);
          case '-': return (Number(left) || 0) - (Number(right) || 0);
          case '*': return (Number(left) || 0) * (Number(right) || 0);
          case '/': return right === 0 ? '#DIV/0!' : (Number(left) || 0) / (Number(right) || 0);
          case '%': return (Number(left) || 0) % (Number(right) || 0);
          case '^': return (Number(left) || 0) ** (Number(right) || 0);
          case '&': return String(left ?? '') + String(right ?? '');
          case '=': case '==': return left === right;
          case '<>': case '!=': return left !== right;
          case '>': return left > right;
          case '<': return left < right;
          case '>=': return left >= right;
          case '<=': return left <= right;
          default: return '#VALUE!';
        }
      }
      case 'call': {
        const fn = FUNCTIONS[node.name];
        if (!fn) return `#NAME?`;
        const args = node.args.map(a => ev(a));
        return fn(args);
      }
      default: return '#VALUE!';
    }
  }
  return ev(ast);
}

export class FormulaEngine {
  #getCellValue;

  constructor(getCellValue) {
    this.#getCellValue = getCellValue;
  }

  calculate(expression) {
    const expr = expression.startsWith('=') ? expression.slice(1) : expression;
    const tokens = tokenize(expr);
    const ast = parse(tokens);
    return evaluate(ast, this.#getCellValue);
  }

  static registerFunction(name, fn) {
    registerFn(name, fn);
  }

  static get functions() {
    return Object.keys(FUNCTIONS);
  }
}

export { tokenize, parse, evaluate, FUNCTIONS };
