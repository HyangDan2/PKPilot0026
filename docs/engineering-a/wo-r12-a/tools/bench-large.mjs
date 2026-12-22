/**
 * R1.2 — 대형 문서 엔진 단독 벤치 하네스 (계약 §7.2 · 결정 4).
 *
 * 워크오프 1회: open → discovery(inspect / render.inspect) → edit 1 op → export → reopen.
 * 측정 N회의 median·p95(nearest-rank), heapUsed delta·RSS·출력 bytes를 기록한다.
 * 각 측정은 자식 프로세스에서 실행해 ops timeout을 부모가 강제한다(60~280초 미완료를 정직하게 기록).
 *
 * 실행(오케스트레이터):
 *   npx tsx docs/engineering-a/wo-r12-a/tools/bench-large.mjs --dir <fixtures> --label r11-baseline \
 *       --out <evidence.json> [--grades s1,s2,s3] [--only pptx,docx,xlsx] [--iterations s1:9,s2:1] [--timeout-ms 120000]
 * 단일 실행(자식):
 *   npx tsx docs/engineering-a/wo-r12-a/tools/bench-large.mjs --once <format> <file>
 */
import { spawnSync } from 'node:child_process';
import { readFileSync, writeFileSync } from 'node:fs';
import { cpus, platform, release, totalmem } from 'node:os';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const scriptPath = fileURLToPath(import.meta.url);
const args = process.argv.slice(2);
function flag(name, fallback) {
  const index = args.indexOf(`--${name}`);
  return index >= 0 ? args[index + 1] : fallback;
}

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

/* ── 자식 모드: 단일 워크오프 ─────────────────────────────────────── */

async function runOnce(format, file) {
  const bytes = new Uint8Array(readFileSync(file));
  const result = {
    format,
    file,
    inputBytes: bytes.length,
    ops: {},
    ok: false,
    error: null,
  };
  const time = async (name, fn) => {
    const start = performance.now();
    try {
      const value = await fn();
      const small =
        value !== undefined &&
        (value === null ||
          typeof value !== 'object' ||
          (Object.getPrototypeOf(value) === Object.prototype && JSON.stringify(value).length < 2000));
      result.ops[name] = { ok: true, ms: Number((performance.now() - start).toFixed(2)), ...(small ? { value } : {}) };
      return value;
    } catch (error) {
      result.ops[name] = {
        ok: false,
        ms: Number((performance.now() - start).toFixed(2)),
        error: error instanceof Error ? error.name : 'Error',
        message: error instanceof Error ? error.message.slice(0, 300) : String(error),
      };
      return null;
    }
  };
  const heapStart = process.memoryUsage().heapUsed;
  const rssStart = process.memoryUsage().rss;

  if (format === 'pptx') {
    const { PptxDocument } = await import('@pkpilot0026/pptx');
    const doc = await time('open', () => PptxDocument.open(bytes));
    if (!doc) return finish(result, heapStart, rssStart);
    const discovery = await time('discovery', async () => {
      const modern = await doc.execute({ functionId: 'pptx.render.inspect', request: { slideIndex: 1, limit: 200 } });
      if (modern.ok) return { functionId: 'pptx.render.inspect', ok: true };
      const legacy = await doc.execute({ functionId: 'pptx.slide.inspect', request: { slideIndex: 1 } });
      return { functionId: 'pptx.slide.inspect', ok: legacy.ok };
    });
    void discovery;
    await time('edit', async () => {
      const edit = await doc.execute({ functionId: 'pptx.shape.setGeometry', request: { slideIndex: 1, shapeId: '2', x: 100001 } });
      if (!edit.ok) throw new Error(`${edit.error.code}: ${edit.error.message}`);
      return { functionId: 'pptx.shape.setGeometry' };
    });
    let out = null;
    await time('export', () => {
      out = doc.save();
      return { bytes: out.length };
    });
    if (out) {
      await time('reopen', async () => {
        const reopened = PptxDocument.open(out);
        return { slides: reopened.slides().length };
      });
      result.outputBytes = out.length;
    }
  } else if (format === 'docx') {
    const { DocxDocument } = await import('@pkpilot0026/docx');
    const doc = await time('open', () => DocxDocument.open(bytes));
    if (!doc) return finish(result, heapStart, rssStart);
    await time('discovery', async () => {
      const modern = await doc.execute({ functionId: 'docx.render.inspect', request: { limit: 50 } });
      if (modern.ok) return { functionId: 'docx.render.inspect', ok: true };
      const legacy = await doc.execute({ functionId: 'docx.paragraph.list', request: { limit: 100 } });
      return { functionId: 'docx.paragraph.list', ok: legacy.ok };
    });
    await time('edit', async () => {
      const edit = await doc.execute({ functionId: 'docx.paragraph.setText', request: { index: 1, text: 'bench edit' } });
      if (!edit.ok) throw new Error(`${edit.error.code}: ${edit.error.message}`);
      return { functionId: 'docx.paragraph.setText' };
    });
    let out = null;
    await time('export', () => {
      out = doc.save();
      return { bytes: out.length };
    });
    if (out) {
      await time('reopen', async () => {
        const reopened = DocxDocument.open(out);
        return { paragraphs: reopened.paragraphs().length };
      });
      result.outputBytes = out.length;
    }
  } else if (format === 'xlsx') {
    const { XlsxDocument } = await import('@pkpilot0026/xlsx/session');
    const doc = await time('open', () => XlsxDocument.open(bytes));
    if (!doc) return finish(result, heapStart, rssStart);
    let sheetName = null;
    await time('discovery', async () => {
      const list = await doc.execute({ functionId: 'xlsx.sheet.list', request: {} });
      if (!list.ok) throw new Error(`${list.error.code}: ${list.error.message}`);
      sheetName = list.value.sheets[0]?.sheet ?? null;
      return { functionId: 'xlsx.sheet.list', sheets: list.value.sheets.length };
    });
    if (sheetName !== null) {
      await time('edit', async () => {
        const edit = await doc.execute({
          functionId: 'xlsx.cell.set',
          request: { sheet: sheetName, address: 'A1', value: { kind: 'string', value: 'bench' } },
        });
        if (!edit.ok) throw new Error(`${edit.error.code}: ${edit.error.message}`);
        return { functionId: 'xlsx.cell.set' };
      });
    }
    let out = null;
    await time('export', async () => {
      out = await doc.export();
      return { bytes: out.length };
    });
    if (out) {
      await time('reopen', async () => {
        const reopened = XlsxDocument.open(out);
        return { valid: reopened.validate().ok };
      });
      result.outputBytes = out.length;
    }
  }
  return finish(result, heapStart, rssStart);
}

function finish(result, heapStart, rssStart) {
  const mem = process.memoryUsage();
  result.heapUsedDelta = mem.heapUsed - heapStart;
  result.rssDelta = mem.rss - rssStart;
  result.rss = mem.rss;
  result.ok = Object.values(result.ops).every((op) => op.ok);
  return result;
}

/* ── 오케스트레이터 ───────────────────────────────────────────────── */

function median(values) {
  const sorted = [...values].sort((a, b) => a - b);
  const mid = Math.floor(sorted.length / 2);
  return sorted.length === 0 ? null : sorted.length % 2 === 1 ? sorted[mid] : (sorted[mid - 1] + sorted[mid]) / 2;
}
function p95(values) {
  const sorted = [...values].sort((a, b) => a - b);
  if (sorted.length === 0) return null;
  const rank = Math.ceil(0.95 * sorted.length);
  return sorted[Math.min(sorted.length - 1, Math.max(0, rank - 1))];
}
function sum(a, b) {
  return a == null || b == null ? null : Number((a + b).toFixed(2));
}

function runChild(format, file, timeoutMs) {
  const started = performance.now();
  const child = spawnSync('npx', ['tsx', scriptPath, '--once', format, file], {
    encoding: 'utf8',
    timeout: timeoutMs,
    maxBuffer: 32 * 1024 * 1024,
    env: process.env,
  });
  const elapsedMs = Number((performance.now() - started).toFixed(2));
  if (child.error && child.error.code === 'ETIMEDOUT') {
    return { timedOut: true, elapsedMs, raw: null };
  }
  const line = (child.stdout ?? '')
    .split('\n')
    .map((entry) => entry.trim())
    .filter((entry) => entry.startsWith('{'))
    .pop();
  if (!line) {
    return { timedOut: false, elapsedMs, raw: null, stderr: (child.stderr ?? '').slice(0, 500), status: child.status };
  }
  try {
    return { timedOut: false, elapsedMs, raw: JSON.parse(line), status: child.status };
  } catch {
    return { timedOut: false, elapsedMs, raw: null, stderr: (child.stderr ?? '').slice(0, 500), status: child.status };
  }
}

async function main() {
  if (args[0] === '--once') {
    const result = await runOnce(args[1], args[2]);
    process.stdout.write(`${JSON.stringify(result)}\n`);
    return;
  }
  const dir = resolve(flag('dir', '.'));
  const label = flag('label', 'run');
  const outPath = flag('out', null);
  const grades = String(flag('grades', 's1,s2,s3')).split(',').map((value) => value.trim()).filter(Boolean);
  const only = String(flag('only', 'pptx,docx,xlsx')).split(',').map((value) => value.trim()).filter(Boolean);
  const timeoutMs = Number(flag('timeout-ms', 120000));
  const iterSpec = String(flag('iterations', 'pptx:s1=9,s2=1,s3=1;docx:s1=9,s2=1,s3=1;xlsx:s1=3,s2=1,s3=0'));
  const iterationsFor = (format, grade) => {
    const entry = iterSpec.split(';').find((part) => part.startsWith(`${format}:`));
    if (!entry) return 1;
    const map = Object.fromEntries(entry.slice(format.length + 1).split(',').map((pair) => pair.split('=')));
    return Number(map[grade] ?? 1);
  };
  const fixtureEvidencePath = resolve(dir, 'fixture-evidence.json');
  let fixtureEvidence = {};
  try {
    fixtureEvidence = JSON.parse(readFileSync(fixtureEvidencePath, 'utf8'));
  } catch {
    /* 없으면 파일 크기만 기록 */
  }

  const report = {
    label,
    generatedAt: new Date().toISOString(),
    iterationsSpec: iterSpec,
    timeoutMs,
    environment: {
      node: process.version,
      platform: platform(),
      release: release(),
      cpus: cpus().map((cpu) => cpu.model),
      cpuCount: cpus().length,
      totalmemBytes: totalmem(),
    },
    fixtures: { dir, evidence: fixtureEvidence.grades ?? null },
    results: {},
    notes: [
      '워크오프 = open → discovery(self 엔진 inspect; R1.2 미지원 시 기존 inspect로 폴백) → edit 1 op → export → reopen.',
      '각 측정은 자식 프로세스에서 실행하고 부모가 timeoutMs로 강제 종료한다. timeout이면 그 op 이후는 기록되지 않는다(timeout:true).',
      'Desktop WebView 실기는 NOT RUN(승격 금지). Chromium 헤드리스는 B 소관(qa:perf:b)으로 합산 보고.',
    ],
  };

  for (const grade of grades) {
    report.results[grade] = {};
    for (const format of only) {
      const file = resolve(dir, `${grade}-${format}.${format}`);
      let inputBytes = null;
      try {
        inputBytes = readFileSync(file).length;
      } catch {
        report.results[grade][format] = { status: 'NOT_RUN', reason: `fixture 없음: ${file}` };
        continue;
      }
      const count = iterationsFor(format, grade);
      if (count <= 0) {
        report.results[grade][format] = { status: 'NOT_RUN', inputBytes, reason: 'iterations=0 (이번 실행 범위 밖)' };
        continue;
      }
      console.log(`[bench] ${label} ${grade} ${format} iterations=${count} timeout=${timeoutMs}ms`);
      const warmup = runChild(format, file, timeoutMs);
      const samples = [];
      let timedOut = false;
      for (let i = 0; i < count; i += 1) {
        const run = runChild(format, file, timeoutMs);
        if (run.timedOut) {
          timedOut = true;
          samples.push({ timedOut: true, elapsedMs: run.elapsedMs });
          break;
        }
        samples.push(run);
      }
      const metrics = {};
      for (const op of ['open', 'discovery', 'edit', 'export', 'reopen']) {
        const values = samples
          .map((sample) => sample.raw?.ops?.[op]?.ms)
          .filter((value) => typeof value === 'number');
        metrics[op] = {
          samples: values,
          medianMs: median(values),
          p95Ms: p95(values),
          ok: samples.every((sample) => sample.raw?.ops?.[op]?.ok === true),
        };
      }
      const okSamples = samples.filter((sample) => sample.raw?.ok === true);
      const result = {
        status: timedOut ? 'TIMEOUT' : samples.every((sample) => sample.raw?.ok === true) ? 'RUN' : 'ERROR',
        inputBytes,
        iterationsRequested: count,
        iterationsDone: samples.length,
        warmup: warmup.timedOut
          ? { timedOut: true, elapsedMs: warmup.elapsedMs }
          : {
              timedOut: false,
              ok: warmup.raw?.ok ?? false,
              totalMs: warmup.elapsedMs,
              ops: warmup.raw?.ops ?? null,
            },
        metrics,
        totalWorkflowMs: {
          samples: samples.map((sample) => sample.elapsedMs),
          median: median(samples.map((sample) => sample.elapsedMs)),
          p95: p95(samples.map((sample) => sample.elapsedMs)),
        },
        memory: okSamples.length === 0
          ? null
          : {
              heapUsedDeltaMedian: median(okSamples.map((sample) => sample.raw.heapUsedDelta)),
              rssMedian: median(okSamples.map((sample) => sample.raw.rss)),
              rssDeltaMedian: median(okSamples.map((sample) => sample.raw.rssDelta)),
            },
        outputBytes: okSamples.length === 0 ? null : median(okSamples.map((sample) => sample.raw.outputBytes ?? null)),
        errors: samples.map((sample) => sample.raw?.ops ?? null).filter(Boolean).flatMap((ops) => Object.entries(ops).filter(([, op]) => op.ok === false).map(([name, op]) => `${name}: ${op.error}: ${op.message}`)).slice(0, 5),
      };
      report.results[grade][format] = result;
      console.log(
        `  → ${result.status} open=${metrics.open.medianMs ?? '-'}ms discovery=${metrics.discovery.medianMs ?? '-'}ms edit=${metrics.edit.medianMs ?? '-'}ms export=${metrics.export.medianMs ?? '-'}ms reopen=${metrics.reopen.medianMs ?? '-'}ms`,
      );
      if (outPath) writeFileSync(resolve(outPath), JSON.stringify(report, null, 2));
      await sleep(50);
    }
  }
  if (outPath) {
    writeFileSync(resolve(outPath), JSON.stringify(report, null, 2));
    console.log(`[bench] evidence: ${resolve(outPath)}`);
  } else {
    console.log(JSON.stringify(report, null, 2));
  }
}

main().catch((error) => {
  console.error(error);
  process.exit(1);
});
void sum;
void dirname;
