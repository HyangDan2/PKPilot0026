import type { Cell, Sheet, Workbook } from './model.js';

const KRW = '#,##0';
const PCT = '0.0%';

const headerStyle = {
  bold: true,
  color: '#FFFFFF',
  fill: '#8B6CE8',
  align: 'center',
} as const;

function headerRow(labels: readonly string[]): readonly Cell[] {
  return labels.map((label) => ({ value: label, style: headerStyle }));
}

function text(value: string): Cell {
  return { value };
}

function money(value: number): Cell {
  return { value, style: { numFmt: KRW, align: 'right' } };
}

function columnTotal(rows: readonly (readonly Cell[])[], column: number): number {
  return rows.reduce((acc, row) => {
    const value = row[column]?.value;
    return acc + (typeof value === 'number' ? value : 0);
  }, 0);
}

/**
 * 합계 행 — 값은 캐시된 결과, 셀은 SUM 수식으로 저장한다.
 * 데이터는 2행부터 시작하고(1행은 헤더), 합계 행은 데이터 마지막 다음 행이다.
 */
function sumRow(label: string, rows: readonly (readonly Cell[])[]): Cell[] {
  const firstRow = 2;
  const lastRow = rows.length + 1;
  const totalStyle = { bold: true, fill: '#F4F1FC', numFmt: KRW, align: 'right' } as const;
  const cells: Cell[] = [{ value: label, style: { bold: true, fill: '#F4F1FC' } }];
  for (const column of [1, 2, 3, 4]) {
    const letter = String.fromCharCode(65 + column);
    cells.push({
      value: { formula: `SUM(${letter}${firstRow}:${letter}${lastRow})`, result: columnTotal(rows, column) },
      style: totalStyle,
    });
  }
  cells.push({
    value: {
      formula: `SUM(F${firstRow}:F${lastRow})`,
      result: [1, 2, 3, 4].reduce((acc, column) => acc + columnTotal(rows, column), 0),
    },
    style: totalStyle,
  });
  // 성장률 열은 합계 행에서 비운다(열 폭 유지).
  cells.push({ value: null });
  return cells;
}

/**
 * 워크벤치 데모 워크북 — 수식·서식·병합·틀 고정을 모두 포함한다.
 * PoC(`poc/generate-fixtures.ts`)가 이 모델을 실제 `.xlsx`로 저장하고,
 * 워크벤치는 같은 모델을 그대로 화면에 그린다(웹 번들에 ExcelJS 미포함).
 */
export function createDemoWorkbook(): Workbook {
  const regions: ReadonlyArray<readonly [string, number, number, number, number]> = [
    ['서울', 12_400_000, 13_150_000, 14_020_000, 15_900_000],
    ['부산', 8_200_000, 8_650_000, 9_100_000, 9_800_000],
    ['대구', 5_400_000, 5_600_000, 5_950_000, 6_300_000],
    ['광주', 3_100_000, 3_250_000, 3_420_000, 3_700_000],
    ['대전', 4_250_000, 4_480_000, 4_710_000, 5_050_000],
  ];

  const salesRows: Cell[][] = [headerRow(['지역', '1분기', '2분기', '3분기', '4분기', '연간 합계', '성장률']) as Cell[]];
  for (const [name, q1, q2, q3, q4] of regions) {
    const rowNumber = salesRows.length + 1;
    const growth = q1 === 0 ? 0 : (q4 - q1) / q1;
    salesRows.push([
      text(name),
      money(q1),
      money(q2),
      money(q3),
      money(q4),
      { value: { formula: `SUM(B${rowNumber}:E${rowNumber})`, result: q1 + q2 + q3 + q4 }, style: { numFmt: KRW, align: 'right', bold: true } },
      { value: { formula: `(E${rowNumber}-B${rowNumber})/B${rowNumber}`, result: Math.round(growth * 1000) / 1000 }, style: { numFmt: PCT, align: 'right' } },
    ]);
  }
  const dataRows = salesRows.slice(1);
  salesRows.push(sumRow('합계', dataRows));

  const sales: Sheet = {
    name: '매출 요약',
    rows: salesRows,
    columns: [{ width: 10 }, { width: 13 }, { width: 13 }, { width: 13 }, { width: 13 }, { width: 15 }, { width: 11 }],
    frozen: { rows: 1, columns: 1 },
    tabColor: '#8B6CE8',
  };

  const schedule: Sheet = {
    name: '일정',
    rows: [
      headerRow(['구분', '항목', '담당', '시작', '마감', '상태']),
      [text('Gate'), text('B004 XLSX OSS PoC'), text('Pickle B'), text('2026-12-08'), text('2026-12-11'), { value: '완료', style: { color: '#0F9D76', bold: true } }],
      [text('Gate'), text('B005 PPTX 프리뷰 후보 비교'), text('Pickle B'), text('2026-12-08'), text('2026-12-11'), { value: '완료', style: { color: '#0F9D76', bold: true } }],
      [text('Gate'), text('B006 DOCX 프리뷰 후보 비교'), text('Pickle B'), text('2026-12-08'), text('2026-12-11'), { value: '완료', style: { color: '#0F9D76', bold: true } }],
      [text('Gate'), text('B007 Grid UI 라이선스 검토'), text('Pickle B'), text('2026-12-08'), text('2026-12-11'), { value: '완료', style: { color: '#0F9D76', bold: true } }],
      [text('Gate'), text('B008 Workbench 골격 · Pages 배포'), text('Pickle B'), text('2026-12-11'), text('2026-12-11'), { value: '진행', style: { color: '#B8760A', bold: true } }],
      [text('인계'), text('A0 계약·OPC·DOCX/PPTX 코어'), text('Pickle A'), text('2026-12-12'), text('2026-12-19'), { value: '대기', style: { color: '#7C7690' } }],
    ],
    columns: [{ width: 8 }, { width: 32 }, { width: 11 }, { width: 12 }, { width: 12 }, { width: 9 }],
    frozen: { rows: 1, columns: 0 },
    tabColor: '#10B981',
  };

  const checklist: Sheet = {
    name: '체크리스트',
    rows: [
      headerRow(['ID', '검증 항목', '기준', '결과']),
      [text('B004'), text('ExcelJS 실행 PoC · 생성/읽기'), text('실제 Node/Vitest 실행'), { value: 'PASS', style: { bold: true, color: '#0F9D76' } }],
      [text('B005'), text('XLSX 수식 · 스타일 보존'), text('왕복 후 무손실'), { value: 'PASS', style: { bold: true, color: '#0F9D76' } }],
      [text('B006'), text('PPTX/DOCX 프리뷰 후보 · 라이선스'), text('MIT/Apache/BSD 한정'), { value: 'PASS', style: { bold: true, color: '#0F9D76' } }],
      [text('B007'), text('Grid UI 후보 비교'), text('MIT 이상 호환'), { value: 'PASS', style: { bold: true, color: '#0F9D76' } }],
      [text('B008'), text('Workbench 골격 · Pages 라이브'), text('HTTP 200 · 스크린샷'), { value: 'PASS', style: { bold: true, color: '#0F9D76' } }],
    ],
    columns: [{ width: 8 }, { width: 40 }, { width: 24 }, { width: 9 }],
    frozen: { rows: 1, columns: 0 },
    tabColor: '#2F6FE4',
  };

  const cover: Sheet = {
    name: '표지',
    rows: [
      [{ value: 'HD2Lab Office Standalone', style: { bold: true, color: '#6B4CD6', align: 'center' } }, { value: null }, { value: null }, { value: null }],
      [text('워크북'), text('매출 요약 · 일정 · 체크리스트'), { value: null }, { value: null }],
      [text('기준'), text('WO-0000B · Repository Bootstrap & Product Foundation'), { value: null }, { value: null }],
      [text('생성'), text('2026-12-11'), { value: null }, { value: null }],
    ],
    columns: [{ width: 12 }, { width: 46 }, { width: 12 }, { width: 12 }],
    merges: ['A1:D1'],
    tabColor: '#F59E0B',
  };

  return {
    meta: {
      title: 'HD2Lab Office Standalone — WO-0000B 데모',
      creator: 'HyangDan2',
      createdAt: '2026-12-11T00:00:00.000Z',
      generator: '@pkpilot0026/xlsx demo',
    },
    sheets: [cover, sales, schedule, checklist],
  };
}
