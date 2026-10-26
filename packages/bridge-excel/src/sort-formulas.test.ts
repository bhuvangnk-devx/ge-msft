import { describe, it, expect } from 'vitest';
import { formulasStayInRow, lockedSheetRefs } from './actuate-plan.js';

describe('formulasStayInRow — formulas a sort can move with their row', () => {
  // One formula in row 2 of a range spanning columns A:F.
  const ok = (formula: string) => formulasStayInRow([['', '', '', '', '', formula]], 2, 'A', false);

  it('allows built-in formulas that use only cells of their own row inside the range', () => {
    for (const f of [
      '=E2/D2',
      '=$E2/$D2',
      '=ROUND(E2/D2,2)',
      '=IF(A2="x 9",B2*2,0)',
      '=SUM(C2:F2)',
      '=LOG10(B2)',
      '=B2*1E5',
      '=TRUE',
      '=B2&" (Rp)"',
      '=IFERROR(E2/D2,"")',
    ])
      expect(ok(f), f).toBe(true);
    expect(
      formulasStayInRow(
        [
          ['', '=B2*2'],
          ['', '=B3*2'],
        ],
        2,
        'A',
        false,
      ),
    ).toBe(true);
  });

  it('refuses anything that points outside its row or range, or depends on position', () => {
    for (const f of [
      '=E3/D2',
      '=SUM(C2:C7)',
      '=E$2',
      '=$E$2',
      '=Z2*2',
      '=Sheet2!A2',
      "='Q1 Sales'!A2",
      '=[@Deposits]',
      '=SUM(A:A)',
      '=SUM(2:2)',
      '=SUM(B2:.B9)',
      '=SUM(A2#)',
      '=Rate*E2',
      '=\\rate*B2',
      '=税率*B2',
      '=XFE2*2',
      '=OFFSET(A2,0,1)',
      '=_xlfn.OFFSET(A2,0,1)',
      '=MYFN(B2)',
      '=INDIRECT("A2")',
      '=ROW()',
      '=INDEX(A2:C2,1)',
      '=RAND()*A2',
      '=@A2:A9',
    ])
      expect(ok(f), f).toBe(false);
  });

  it('allows fixed ranges on another sheet, so a per-row SUMIF summary can be sorted (live 2026-10-26)', () => {
    const onSheet = (formula: string, sheet: string | undefined = 'Ringkasan Cabang') =>
      formulasStayInRow([['', '', '', '', '', formula]], 2, 'A', false, sheet);
    for (const f of [
      "=SUMIF('Branch Performance'!$A$2:$A$25,A2,'Branch Performance'!$F$2:$F$25)",
      "=AVERAGEIF('Branch Performance'!$A$2:$A$25, A2, 'Branch Performance'!$G$2:$G$25)",
      `=(SUMIFS('Branch Performance'!$F$2:$F$25,'Branch Performance'!$A$2:$A$25,A2,'Branch Performance'!$C$2:$C$25,"Jun 2026")-1)`,
      '=COUNTIFS(Data!A$2:A$99,B2)',
      '=Data!$B$5*E2',
    ])
      expect(onSheet(f), f).toBe(true);
    for (const f of [
      '=Data!A2', // relative row: Excel shifts it when the row moves
      '=SUMIF(Data!$A2:$A$25,A2,Data!$F$2:$F$25)', // one end not row-locked
      "=SUMIF('Ringkasan Cabang'!$A$2:$A$5,A2)", // the sorted sheet itself, by name
      '=SUM(Jan:Mar!$B$2)', // 3-D reference
      "=SUM('Jan:Mar'!$B$2)",
      '=[Book.xlsx]Data!$B$2', // another workbook
      '=SUMPRODUCT(Data!$A$2:$A$9)', // not on the function allow-list
      // Security review: a `"` in a quoted sheet name must not hide text from the guard.
      `='x"y'!$A$1+B9+RAND()+OFFSET(A1,3,0)+'x"y'!$A$1`,
      "='[Book2.xlsx]Data'!$A$2:$A$25", // another workbook, quoted
      '=SUM(Data!$A$2:$A$9:B5)', // a chained relative cell
    ])
      expect(onSheet(f), f).toBe(false);
    // The sorted sheet's name is unknown: no sheet-qualified reference can be shown to be elsewhere.
    expect(formulasStayInRow([['', '', '', '', '', '=Data!$B$5*E2']], 2, 'A', false)).toBe(false);
  });

  it('skips the header row when the range has headers', () => {
    expect(formulasStayInRow([['=SUM(A2:A9)'], ['=A2*2']], 1, 'A', true)).toBe(true);
    expect(formulasStayInRow([['=SUM(A2:A9)'], ['=A2*2']], 1, 'A', false)).toBe(false);
  });
});

describe('lockedSheetRefs — the other-sheet ranges a sort must find constant', () => {
  it('lists each other-sheet area once, sheet names unquoted', () => {
    expect(
      lockedSheetRefs(
        [
          ['Cabang', 'Total'],
          [
            "=SUMIF('Branch Performance'!$A$2:$A$25,A2,'Branch Performance'!$F$2:$F$25)",
            '=Data!$B$5',
          ],
          [
            "=SUMIF('Branch Performance'!$A$2:$A$25,A3,'Branch Performance'!$F$2:$F$25)",
            '="Data!$Z$1"',
          ],
        ],
        true,
      ),
    ).toEqual([
      { sheet: 'Branch Performance', area: '$A$2:$A$25' },
      { sheet: 'Branch Performance', area: '$F$2:$F$25' },
      { sheet: 'Data', area: '$B$5' },
    ]);
  });
});

describe('row-locked ranges on the sorted sheet, outside the sorted block (live 2026-10-26)', () => {
  // A summary in K1:N5 next to its data in A:H; one formula in row 2, column L.
  const guard = (formula: string, sheet: string | undefined = 'Branch Performance') =>
    formulasStayInRow([['', formula, '', '']], 2, 'K', false, sheet);

  it('allows fixed areas that the sort cannot move', () => {
    for (const f of [
      '=SUMIF($A$2:$A$25,K2,$F$2:$F$25)',
      '=AVERAGEIF(A$2:A$25,K2,G$2:G$25)',
      '=SUMIF($A$2:$A$25,K2,$F$2:$F$25)/$Z$1',
    ])
      expect(guard(f), f).toBe(true);
  });

  it('refuses fixed areas inside the sorted block, half-locked areas, or an unknown sheet', () => {
    for (const f of [
      '=SUM($L$2:$L$5)', // inside K:N rows 2-5
      '=SUM($K$1:$K$9)', // overlaps the block
      '=SUMIF($A$2:A25,K2,$F$2:$F$25)', // one end not row-locked
      '=SUMIF(A2:$A$25,K2,$F$2:$F$25)',
    ])
      expect(guard(f), f).toBe(false);
    expect(
      formulasStayInRow([['', '=SUMIF($A$2:$A$25,K2,$F$2:$F$25)', '', '']], 2, 'K', false),
    ).toBe(false);
  });

  it('lists the same-sheet areas for the constants check', () => {
    expect(
      lockedSheetRefs(
        [['', '=SUMIF($A$2:$A$25,K2,$F$2:$F$25)+Data!$B$1']],
        false,
        'Branch Performance',
      ),
    ).toEqual([
      { sheet: 'Data', area: '$B$1' },
      { sheet: 'Branch Performance', area: '$A$2:$A$25' },
      { sheet: 'Branch Performance', area: '$F$2:$F$25' },
    ]);
  });
});
