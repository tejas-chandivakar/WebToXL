import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { FormulaEngine, Workbook } from '../src/index.js';

describe('Phase 14 – Formula calculation engine', () => {

  // --- Tokenizer + Parser ---
  it('evaluates basic arithmetic', () => {
    const eng = new FormulaEngine(() => 0);
    assert.strictEqual(eng.calculate('=2+3'), 5);
    assert.strictEqual(eng.calculate('=10-4'), 6);
    assert.strictEqual(eng.calculate('=3*4'), 12);
    assert.strictEqual(eng.calculate('=15/3'), 5);
  });

  it('handles operator precedence', () => {
    const eng = new FormulaEngine(() => 0);
    assert.strictEqual(eng.calculate('=2+3*4'), 14);
    assert.strictEqual(eng.calculate('=(2+3)*4'), 20);
  });

  it('handles power operator', () => {
    const eng = new FormulaEngine(() => 0);
    assert.strictEqual(eng.calculate('=2^10'), 1024);
  });

  it('handles string concatenation with &', () => {
    const eng = new FormulaEngine(() => 0);
    assert.strictEqual(eng.calculate('="Hello"&" "&"World"'), 'Hello World');
  });

  it('handles comparison operators', () => {
    const eng = new FormulaEngine(() => 0);
    assert.strictEqual(eng.calculate('=1>0'), true);
    assert.strictEqual(eng.calculate('=1<0'), false);
    assert.strictEqual(eng.calculate('=5>=5'), true);
    assert.strictEqual(eng.calculate('=5<=4'), false);
    assert.strictEqual(eng.calculate('=1=1'), true);
    assert.strictEqual(eng.calculate('=1<>2'), true);
  });

  it('handles boolean literals', () => {
    const eng = new FormulaEngine(() => 0);
    assert.strictEqual(eng.calculate('=TRUE'), true);
    assert.strictEqual(eng.calculate('=FALSE'), false);
  });

  it('handles unary minus', () => {
    const eng = new FormulaEngine(() => 0);
    assert.strictEqual(eng.calculate('=-5'), -5);
    assert.strictEqual(eng.calculate('=-(-3)'), 3);
  });

  it('handles percentage', () => {
    const eng = new FormulaEngine(() => 0);
    assert.strictEqual(eng.calculate('=50%'), 0.5);
  });

  it('handles division by zero', () => {
    const eng = new FormulaEngine(() => 0);
    assert.strictEqual(eng.calculate('=1/0'), '#DIV/0!');
  });

  // --- Cell references ---
  it('resolves cell references', () => {
    const cells = { '1,1': 10, '1,2': 20 };
    const eng = new FormulaEngine((r, c) => cells[`${r},${c}`] ?? null);
    assert.strictEqual(eng.calculate('=A1+B1'), 30);
  });

  it('resolves cell range (SUM)', () => {
    const cells = { '1,1': 1, '2,1': 2, '3,1': 3, '4,1': 4 };
    const eng = new FormulaEngine((r, c) => cells[`${r},${c}`] ?? null);
    assert.strictEqual(eng.calculate('=SUM(A1:A4)'), 10);
  });

  // --- Math functions ---
  it('SUM with multiple arguments', () => {
    const eng = new FormulaEngine(() => 0);
    assert.strictEqual(eng.calculate('=SUM(1,2,3)'), 6);
  });

  it('AVERAGE', () => {
    const cells = { '1,1': 10, '2,1': 20, '3,1': 30 };
    const eng = new FormulaEngine((r, c) => cells[`${r},${c}`] ?? null);
    assert.strictEqual(eng.calculate('=AVERAGE(A1:A3)'), 20);
  });

  it('AVERAGE of empty range', () => {
    const eng = new FormulaEngine(() => null);
    assert.strictEqual(eng.calculate('=AVERAGE(A1:A3)'), '#DIV/0!');
  });

  it('COUNT', () => {
    const cells = { '1,1': 1, '2,1': 'text', '3,1': 3 };
    const eng = new FormulaEngine((r, c) => cells[`${r},${c}`] ?? null);
    assert.strictEqual(eng.calculate('=COUNT(A1:A3)'), 2);
  });

  it('COUNTA', () => {
    const cells = { '1,1': 1, '2,1': 'text', '3,1': null };
    const eng = new FormulaEngine((r, c) => cells[`${r},${c}`] ?? null);
    assert.strictEqual(eng.calculate('=COUNTA(A1:A3)'), 2);
  });

  it('MIN and MAX', () => {
    const cells = { '1,1': 5, '2,1': 3, '3,1': 8 };
    const eng = new FormulaEngine((r, c) => cells[`${r},${c}`] ?? null);
    assert.strictEqual(eng.calculate('=MIN(A1:A3)'), 3);
    assert.strictEqual(eng.calculate('=MAX(A1:A3)'), 8);
  });

  it('ABS, SQRT, POWER', () => {
    const eng = new FormulaEngine(() => 0);
    assert.strictEqual(eng.calculate('=ABS(-7)'), 7);
    assert.strictEqual(eng.calculate('=SQRT(16)'), 4);
    assert.strictEqual(eng.calculate('=POWER(2,8)'), 256);
  });

  it('ROUND, ROUNDUP, ROUNDDOWN', () => {
    const eng = new FormulaEngine(() => 0);
    assert.strictEqual(eng.calculate('=ROUND(2.567,2)'), 2.57);
    assert.strictEqual(eng.calculate('=ROUNDUP(2.561,2)'), 2.57);
    assert.strictEqual(eng.calculate('=ROUNDDOWN(2.569,2)'), 2.56);
  });

  it('INT, MOD', () => {
    const eng = new FormulaEngine(() => 0);
    assert.strictEqual(eng.calculate('=INT(5.9)'), 5);
    assert.strictEqual(eng.calculate('=MOD(10,3)'), 1);
  });

  it('LN, LOG, LOG10, EXP', () => {
    const eng = new FormulaEngine(() => 0);
    assert.ok(Math.abs(eng.calculate('=LN(1)') - 0) < 1e-10);
    assert.ok(Math.abs(eng.calculate('=LOG10(100)') - 2) < 1e-10);
    assert.ok(Math.abs(eng.calculate('=EXP(0)') - 1) < 1e-10);
  });

  it('PI', () => {
    const eng = new FormulaEngine(() => 0);
    assert.ok(Math.abs(eng.calculate('=PI()') - Math.PI) < 1e-10);
  });

  // --- Logical functions ---
  it('IF', () => {
    const eng = new FormulaEngine(() => 0);
    assert.strictEqual(eng.calculate('=IF(1>0,"yes","no")'), 'yes');
    assert.strictEqual(eng.calculate('=IF(1<0,"yes","no")'), 'no');
  });

  it('AND, OR, NOT', () => {
    const eng = new FormulaEngine(() => 0);
    assert.strictEqual(eng.calculate('=AND(TRUE,TRUE)'), true);
    assert.strictEqual(eng.calculate('=AND(TRUE,FALSE)'), false);
    assert.strictEqual(eng.calculate('=OR(FALSE,TRUE)'), true);
    assert.strictEqual(eng.calculate('=NOT(FALSE)'), true);
  });

  // --- String functions ---
  it('LEN, LEFT, RIGHT, MID', () => {
    const eng = new FormulaEngine(() => 0);
    assert.strictEqual(eng.calculate('=LEN("Hello")'), 5);
    assert.strictEqual(eng.calculate('=LEFT("Hello",3)'), 'Hel');
    assert.strictEqual(eng.calculate('=RIGHT("Hello",2)'), 'lo');
    assert.strictEqual(eng.calculate('=MID("Hello",2,3)'), 'ell');
  });

  it('TRIM, LOWER, UPPER, PROPER', () => {
    const eng = new FormulaEngine(() => 0);
    assert.strictEqual(eng.calculate('=TRIM("  hi  ")'), 'hi');
    assert.strictEqual(eng.calculate('=LOWER("HELLO")'), 'hello');
    assert.strictEqual(eng.calculate('=UPPER("hello")'), 'HELLO');
    assert.strictEqual(eng.calculate('=PROPER("hello world")'), 'Hello World');
  });

  it('CONCATENATE', () => {
    const eng = new FormulaEngine(() => 0);
    assert.strictEqual(eng.calculate('=CONCATENATE("A","B","C")'), 'ABC');
  });

  it('SUBSTITUTE', () => {
    const eng = new FormulaEngine(() => 0);
    assert.strictEqual(eng.calculate('=SUBSTITUTE("aab","a","x")'), 'xxb');
    assert.strictEqual(eng.calculate('=SUBSTITUTE("aab","a","x",2)'), 'axb');
  });

  // --- Info functions ---
  it('ISNUMBER, ISTEXT, ISBLANK', () => {
    const eng = new FormulaEngine(() => 0);
    assert.strictEqual(eng.calculate('=ISNUMBER(42)'), true);
    assert.strictEqual(eng.calculate('=ISNUMBER("hi")'), false);
    assert.strictEqual(eng.calculate('=ISTEXT("hi")'), true);
  });

  // --- Lookup functions ---
  it('SUMIF', () => {
    const cells = { '1,1': 'A', '2,1': 'B', '3,1': 'A', '1,2': 10, '2,2': 20, '3,2': 30 };
    const eng = new FormulaEngine((r, c) => cells[`${r},${c}`] ?? null);
    assert.strictEqual(eng.calculate('=SUMIF(A1:A3,"A",B1:B3)'), 40);
  });

  it('COUNTIF', () => {
    const cells = { '1,1': 'A', '2,1': 'B', '3,1': 'A' };
    const eng = new FormulaEngine((r, c) => cells[`${r},${c}`] ?? null);
    assert.strictEqual(eng.calculate('=COUNTIF(A1:A3,"A")'), 2);
  });

  it('INDEX and MATCH', () => {
    const cells = { '1,1': 10, '2,1': 20, '3,1': 30 };
    const eng = new FormulaEngine((r, c) => cells[`${r},${c}`] ?? null);
    assert.strictEqual(eng.calculate('=INDEX(A1:A3,2)'), 20);
    assert.strictEqual(eng.calculate('=MATCH(20,A1:A3,0)'), 2);
  });

  // --- Custom function registration ---
  it('allows registering custom functions', () => {
    FormulaEngine.registerFunction('DOUBLE', (args) => args[0] * 2);
    const eng = new FormulaEngine(() => 0);
    assert.strictEqual(eng.calculate('=DOUBLE(21)'), 42);
  });

  it('lists available functions', () => {
    const fns = FormulaEngine.functions;
    assert.ok(fns.includes('SUM'));
    assert.ok(fns.includes('IF'));
    assert.ok(fns.includes('VLOOKUP'));
  });

  // --- Integration with Workbook ---
  it('works with Workbook cells', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([10, 20, 30]);
    ws.addRow([40, 50, 60]);

    const getCellValue = (r, c) => {
      for (const { row, cells } of ws._sortedRows()) {
        if (row === r) {
          for (const cell of cells) {
            if (cell.col === c) return cell.value;
          }
        }
      }
      return null;
    };

    const eng = new FormulaEngine(getCellValue);
    assert.strictEqual(eng.calculate('=SUM(A1:C1)'), 60);
    assert.strictEqual(eng.calculate('=A1+B2'), 60);
    assert.strictEqual(eng.calculate('=AVERAGE(A1:C2)'), 35);
  });

  // --- Error handling ---
  it('returns #NAME? for unknown functions', () => {
    const eng = new FormulaEngine(() => 0);
    assert.strictEqual(eng.calculate('=UNKNOWN(1)'), '#NAME?');
  });

  it('handles nested functions', () => {
    const eng = new FormulaEngine(() => 0);
    assert.strictEqual(eng.calculate('=IF(SUM(1,2,3)>5,"big","small")'), 'big');
    assert.strictEqual(eng.calculate('=ROUND(SQRT(2),4)'), 1.4142);
  });

  it('handles string in formula', () => {
    const eng = new FormulaEngine(() => 0);
    assert.strictEqual(eng.calculate('="Hello"'), 'Hello');
  });

  it('handles escaped quotes in strings', () => {
    const eng = new FormulaEngine(() => 0);
    assert.strictEqual(eng.calculate('="She said ""hi"""'), 'She said "hi"');
  });

  it('handles formulas without leading =', () => {
    const eng = new FormulaEngine(() => 0);
    assert.strictEqual(eng.calculate('2+3'), 5);
  });
});
