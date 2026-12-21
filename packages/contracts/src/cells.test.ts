import { describe, expect, it } from 'vitest';
import { cellsMatchRequest, fillRange, shiftFormula } from './cells.js';
import type { CellSnapshot, CellValue } from './analysis.js';
import { asChangeId } from './brand.js';
import type { ActuationRequest } from './capability.js';

describe('shiftFormula', () => {
  it('shifts relative references and keeps absolute ones', () => {
    expect(shiftFormula('=IF(A2=A1,(F2-F1)/F1,"")', 3, 0)).toBe('=IF(A5=A4,(F5-F4)/F4,"")');
    expect(shiftFormula('=C2*$B$1+B$1+$A2', 2, 1)).toBe('=D4*$B$1+C$1+$A4');
    expect(shiftFormula("=SUM('Branch Performance'!F2:F9)", 1, 0)).toBe(
      "=SUM('Branch Performance'!F3:F10)",
    );
  });

  it('leaves text in quotes, function names and whole-column references alone', () => {
    expect(shiftFormula('=IF(B2>0,"A1 ok",LOG10(B2))', 1, 0)).toBe('=IF(B3>0,"A1 ok",LOG10(B3))');
    expect(shiftFormula('=SUM(A:A)', 4, 0)).toBe('=SUM(A:A)');
  });

  it('never shifts a quoted sheet name, and turns a reference moved off the sheet into #REF!', () => {
    // Was a throw; PR #4 (Gautam) matches Excel's fill handle. fillRange still refuses the fill.
    expect(shiftFormula("='Q1'!A1+'FY 2024'!B2", 1, 0)).toBe("='Q1'!A2+'FY 2024'!B3");
    expect(shiftFormula('=XFD1', 0, 1)).toBe('=#REF!');
    expect(shiftFormula('=A1048576*2', 1, 0)).toBe('=#REF!*2');
  });

  // From PR #4 by Gautam Rana.
  it('keeps $-anchored parts fixed', () => {
    expect(shiftFormula('=$A$1+A$1+$A1+A1', 2, 1)).toBe('=$A$1+B$1+$A3+B3');
  });

  it('leaves quoted text, sheet names, function names, and table references unchanged', () => {
    expect(shiftFormula(`='Q1 2026'!B2&"A1"`, 1, 0)).toBe(`='Q1 2026'!B3&"A1"`);
    expect(shiftFormula('=LOG10(B2)+SUM(Sheet2!B2:B9)+Table1[@[Col A1]]', 1, 0)).toBe(
      '=LOG10(B3)+SUM(Sheet2!B3:B10)+Table1[@[Col A1]]',
    );
    expect(shiftFormula('=Table1[@[Q1]]*B2', 1, 1)).toBe('=Table1[@[Q1]]*C3');
  });

  it('moves whole-column and whole-row references only along their own axis', () => {
    expect(shiftFormula('=F2/SUM(F:F)+SUM(1:1)', 1, 0)).toBe('=F3/SUM(F:F)+SUM(2:2)');
    expect(shiftFormula('=F2/SUM(F:F)+SUM(1:1)', 0, 1)).toBe('=G2/SUM(G:G)+SUM(1:1)');
  });

  it('returns a value that is not a formula unchanged', () => {
    expect(shiftFormula('Total', 5, 0)).toBe('Total');
  });
});

describe('fillRange', () => {
  it('fills a column with one formula, shifted per row like Excel fill-down (CIMB UAT #7)', () => {
    expect(fillRange("'Branch Performance'!I2:I4", '=IF(A2=A1,(F2-F1)/F1,"")')).toEqual([
      ['=IF(A2=A1,(F2-F1)/F1,"")'],
      ['=IF(A3=A2,(F3-F2)/F2,"")'],
      ['=IF(A4=A3,(F4-F3)/F3,"")'],
    ]);
  });

  it('fills a block across columns too, and repeats a plain value', () => {
    expect(fillRange('B2:C3', '=A2')).toEqual([
      ['=A2', '=B2'],
      ['=A3', '=B3'],
    ]);
    expect(fillRange('B2:B3', 'n/a')).toEqual([['n/a'], ['n/a']]);
  });

  it('is undefined for a single cell, so set keeps writing one cell', () => {
    expect(fillRange('Sales!F2', '=C2-D2')).toBeUndefined();
    expect(fillRange('F2:F2', '=C2-D2')).toBeUndefined();
  });

  it('refuses a reversed range, a range over the cell budget, and a fill that leaves the sheet', () => {
    // From PR #4 by Gautam Rana; ours throws so the compile path returns a correction.
    expect(() => fillRange('B5:A1', '=F2')).toThrow(/top-left/);
    expect(() => fillRange('R57:R2', '=F2')).toThrow(/top-left/);
    expect(() => fillRange('A1:A100001', '=B1')).toThrow(/budget/);
    expect(() => fillRange('A1:B2', '=XFD1')).toThrow(/off the worksheet/);
    // A `#REF!` already in the text does not hide one the fill would add.
    expect(() => fillRange('A1:B2', '=IF(XFD1=0,"#REF!",1)')).toThrow(/off the worksheet/);
  });
});

describe('cellsMatchRequest reads back what Excel stores (CIMB T6)', () => {
  const request = (value: string): ActuationRequest => ({
    changeId: asChangeId('t6'),
    surface: 'excel',
    kind: 'write-cells',
    params: { target: { range: 'Sheet1!D2' }, cells: [[value]] },
  });
  const snap = (value: CellValue, formula = '') =>
    ({
      surface: 'excel',
      documentId: 'doc',
      objectId: 'sheet-1',
      locator: 'Sheet1!D2',
      hash: `sha256:${'0'.repeat(64)}`,
      capturedAt: '2026-12-21T00:00:00.000Z',
      values: [[value]],
      formulas: [[formula]],
    }) satisfies CellSnapshot;
  it.each([
    ['10%', 0.1],
    ['12.5%', 0.125],
    ['1,000', 1000],
    ['1,234.50', 1234.5],
    ['25', 25],
    [' 7 ', 7],
    ['TRUE', true],
  ])('accepts %j stored by Excel as %j', (typed, stored) => {
    expect(cellsMatchRequest(snap(stored), request(typed))).toBe(true);
  });
  it('accepts a formula Excel stored in its own case and spacing', () => {
    expect(cellsMatchRequest(snap(3, '=SUM(A1:A2)'), request('=sum( a1:a2 )'))).toBe(true);
    expect(cellsMatchRequest(snap('ab', '=CONCAT("a ", B1)'), request('=concat("a ",b1)'))).toBe(
      true,
    );
  });
  it('still refuses a value or formula that differs', () => {
    expect(cellsMatchRequest(snap(10), request('10%'))).toBe(false);
    expect(cellsMatchRequest(snap(0.2), request('10%'))).toBe(false);
    expect(cellsMatchRequest(snap('abc'), request('ABC'))).toBe(false);
    expect(cellsMatchRequest(snap(3, '=SUM(A1:A3)'), request('=sum(a1:a2)'))).toBe(false);
    expect(cellsMatchRequest(snap('x', '=CONCAT("A",B1)'), request('=concat("a",b1)'))).toBe(false);
  });
  it('refuses numbers Excel changed: leading zeros, digits past 15, a large amount off by one', () => {
    expect(cellsMatchRequest(snap(12345678), request('0012345678'))).toBe(false);
    expect(cellsMatchRequest(snap(4111111111111111000), request('4111111111111111111'))).toBe(
      false,
    );
    expect(cellsMatchRequest(snap(1_000_000_000_001), request('1000000000000'))).toBe(false);
    expect(cellsMatchRequest(snap(1_000_000_000_000), request('1,000,000,000,000'))).toBe(true);
  });
  it('keeps spaces inside quoted sheet names and structured references', () => {
    expect(cellsMatchRequest(snap(1, "='Q1 - SALES'!A1"), request("='q1 - sales'!a1"))).toBe(true);
    expect(cellsMatchRequest(snap(1, "='Q1-SALES'!A1"), request("='Q1 - Sales'!A1"))).toBe(false);
    expect(cellsMatchRequest(snap(1, "='A B'!A1"), request("='A  B'!A1"))).toBe(false);
    expect(
      cellsMatchRequest(snap(1, '=SUM(TABLE1[Q1-SALES])'), request('=sum(Table1[Q1 - Sales])')),
    ).toBe(false);
    expect(cellsMatchRequest(snap(1, "='IT''S'!A1+1"), request("='it''s'!a1 + 1"))).toBe(true);
  });
});
