import { workbookSummary } from '../src/index.js';
import { createDemoWorkbook } from '../src/demo.js';
import { readXlsx, writeXlsx } from '../src/exceljs/index.js';

async function main() {
  const m = createDemoWorkbook();
  const parsed = await readXlsx(await writeXlsx(m));
  console.log('model', workbookSummary(m));
  console.log('parsed', workbookSummary(parsed));
  for (const [i, s] of m.sheets.entries()) {
    const p = parsed.sheets[i]!;
    console.log(s.name, 'rows', s.rows.length, p.rows.length, 'widths', s.rows.map((r) => r.length).join(','), '|', p.rows.map((r) => r.length).join(','));
  }
}
await main();
