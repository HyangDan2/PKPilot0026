/**
 * R1.2 — 대형 문서 합성 픽스처 생성기 (계약 §7.1 · 결정 4).
 *
 * 고정 시드(20261222) 결정론적 생성. 대상 등급 S1·S2·S3 = 10·30·50 MiB(±5%).
 * 템플릿은 저장소의 작은 골든 픽스처를 그대로 재사용하고, 슬라이드/문단/행/미디어만
 * 결정론적으로 만들어 최종 ZIP 크기를 목표 ±5% 안으로 맞춘다. 생성물은 커밋하지 않는다.
 *
 * 실행: `node docs/engineering-a/wo-r12-a/tools/large-fixtures.mjs --out <dir> [--only pptx,docx,xlsx] [--grades s1,s2,s3]`
 * 증빙: `<out>/fixture-evidence.json` — 실제 bytes·sha256·요소 수·비압축 최대 파트 크기.
 */
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { unzipSync, zipSync } from 'fflate';

const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, '../../../..');
const seed = 20261222;

const args = process.argv.slice(2);
function flag(name, fallback) {
  const index = args.indexOf(`--${name}`);
  return index >= 0 ? args[index + 1] : fallback;
}
const outDir = resolve(flag('out', join(repoRoot, '.r12-large-fixtures')));
const only = new Set(String(flag('only', 'pptx,docx,xlsx')).split(',').map((value) => value.trim()));
const gradesArg = flag('grades', 's1,s2,s3');
const GRADES = {
  s1: { label: 'S1', target: 10 * 1024 * 1024 },
  s2: { label: 'S2', target: 30 * 1024 * 1024 },
  s3: { label: 'S3', target: 50 * 1024 * 1024 },
};

/* ── 결정론 PRNG·유틸 ─────────────────────────────────────────────── */

function mulberry32(a) {
  return function next() {
    a |= 0;
    a = (a + 0x6d2b79f5) | 0;
    let t = Math.imul(a ^ (a >>> 15), 1 | a);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}
const ALPHABET = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789';
function randomToken(rng, length) {
  let out = '';
  for (let i = 0; i < length; i += 1) out += ALPHABET[Math.floor(rng() * ALPHABET.length)];
  return out;
}
const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');
const enc = new TextEncoder();
const dec = new TextDecoder();

function medianPartSize(entries) {
  let max = 0;
  let maxName = '';
  for (const [name, data] of Object.entries(entries)) {
    if (data.length > max) {
      max = data.length;
      maxName = name;
    }
  }
  return { largestPart: maxName, largestPartBytes: max };
}

function templateZip(relative) {
  return unzipSync(new Uint8Array(readFileSync(join(repoRoot, relative))));
}

/* ── PPTX ─────────────────────────────────────────────────────────── */

const PPTX_GRADES = {
  s1: { slides: 80, shapes: 10, paragraphs: 6, runs: 3, pictures: 24 },
  s2: { slides: 240, shapes: 10, paragraphs: 6, runs: 3, pictures: 72 },
  s3: { slides: 400, shapes: 10, paragraphs: 6, runs: 3, pictures: 120 },
};

function pngPayload(size, rng) {
  const out = new Uint8Array(size);
  const sig = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a];
  out.set(sig, 0);
  for (let i = 8; i < size; i += 1) out[i] = Math.floor(rng() * 256);
  return out;
}

function buildPptxBase(gradeKey) {
  const cfg = PPTX_GRADES[gradeKey];
  const rng = mulberry32(seed + 101);
  const template = templateZip('fixtures/pptx/golden/01-minimal.pptx');
  const parts = {};
  for (const [name, data] of Object.entries(template)) {
    if (name === 'ppt/slides/slide1.xml' || name === 'ppt/slides/_rels/slide1.xml.rels') continue;
    parts[name] = data;
  }
  // presentation.xml — sldIdLst를 N장으로.
  const sldIds = Array.from({ length: cfg.slides }, (_, i) => `<p:sldId id="${256 + i}" r:id="rId${i + 7}"/>`).join('');
  parts['ppt/presentation.xml'] = enc.encode(
    dec.decode(template['ppt/presentation.xml']).replace(/<p:sldIdLst>[\s\S]*?<\/p:sldIdLst>/, `<p:sldIdLst>${sldIds}</p:sldIdLst>`),
  );
  // presentation rels — 기존 rId1..rId6 유지 + 슬라이드 rId7.. + 슬라이드별 미디어.
  const templateRels = dec.decode(template['ppt/_rels/presentation.xml.rels']).replace(/<Relationship[^>]*Type="[^"]*\/slide"[^>]*\/>/g, '');
  const slideRels = Array.from({ length: cfg.slides }, (_, i) =>
    `<Relationship Id="rId${i + 7}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${i + 1}.xml"/>`).join('');
  parts['ppt/_rels/presentation.xml.rels'] = enc.encode(templateRels.replace('</Relationships>', `${slideRels}</Relationships>`));
  // Content_Types — 슬라이드 Override + png Default.
  let ct = dec.decode(template['[Content_Types].xml']).replace(/<Override PartName="\/ppt\/slides\/slide1\.xml"[^>]*\/>/, '');
  const slideOverrides = Array.from({ length: cfg.slides }, (_, i) =>
    `<Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`).join('');
  if (!ct.includes('Extension="png"')) ct = ct.replace('</Types>', '<Default Extension="png" ContentType="image/png"/></Types>');
  parts['[Content_Types].xml'] = enc.encode(ct.replace('</Types>', `${slideOverrides}</Types>`));

  // 슬라이드 XML + rels
  let shapeId = 2;
  for (let slide = 1; slide <= cfg.slides; slide += 1) {
    let spTree = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>';
    for (let s = 0; s < cfg.shapes; s += 1) {
      const id = shapeId;
      shapeId += 1;
      const paras = [];
      for (let p = 0; p < cfg.paragraphs; p += 1) {
        const runs = [];
        for (let r = 0; r < cfg.runs; r += 1) {
          runs.push(`<a:r><a:rPr lang="ko-KR" sz="1400" b="${r % 2}"/><a:t>${randomToken(rng, 24)}</a:t></a:r>`);
        }
        paras.push(`<a:p><a:pPr algn="l"/><a:r><a:t>p${p}</a:t></a:r>${runs.join('')}</a:p>`);
      }
      spTree += `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Shape ${id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${100000 + (s % 5) * 400000}" y="${100000 + Math.floor(s / 5) * 800000}"/><a:ext cx="1600000" cy="600000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="4F81BD"/></a:solidFill></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>${paras.join('')}</p:txBody></p:sp>`;
    }
    const picIndex = (slide - 1) % cfg.pictures + 1;
    const picRel = `rId${(slide - 1) % cfg.pictures + 2}`;
    spTree += `<p:pic><p:nvPicPr><p:cNvPr id="${shapeId}" name="Picture ${picIndex}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${picRel}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="5000000" y="500000"/><a:ext cx="1600000" cy="900000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
    shapeId += 1;
    parts[`ppt/slides/slide${slide}.xml`] = enc.encode(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:cSld><p:spTree>${spTree}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`,
    );
    const rels = [`<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>`];
    for (let p = 1; p <= cfg.pictures; p += 1) {
      rels.push(`<Relationship Id="rId${p + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image${p}.png"/>`);
    }
    parts[`ppt/slides/_rels/slide${slide}.xml.rels`] = enc.encode(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join('')}</Relationships>`,
    );
  }
  return { parts, cfg, rng };
}

function generatePptx(gradeKey, target) {
  const { parts, cfg } = buildPptxBase(gradeKey);
  const mediaRng = mulberry32(seed + 202);
  let mediaTotal = Math.floor(target * 0.5);
  let best = null;
  for (let attempt = 0; attempt < 6; attempt += 1) {
    const entries = { ...parts };
    const perPic = Math.max(1024, Math.floor(mediaTotal / cfg.pictures));
    const mediaBytes = [];
    for (let p = 1; p <= cfg.pictures; p += 1) {
      mediaBytes.push(pngPayload(perPic, mediaRng));
    }
    for (let p = 1; p <= cfg.pictures; p += 1) entries[`ppt/media/image${p}.png`] = mediaBytes[p - 1];
    const zipped = zipSync(entries, { level: 6 });
    const size = zipped.length;
    best = { zipped, entries, size, mediaTotal };
    const ratio = (target - size) / target;
    if (Math.abs(ratio) <= 0.045) break;
    mediaTotal = Math.max(1024, mediaTotal + (target - size));
  }
  const slots = cfg.slides * cfg.shapes * cfg.paragraphs * cfg.runs;
  return {
    bytes: best.zipped,
    counts: {
      slides: cfg.slides,
      shapesPerSlide: cfg.shapes,
      paragraphsPerShape: cfg.paragraphs,
      runsPerParagraph: cfg.runs,
      runsTotal: slots,
      pictures: cfg.pictures,
      mediaBytes: best.mediaTotal,
    },
  };
}

/* ── DOCX ─────────────────────────────────────────────────────────── */

const DOCX_GRADES = {
  s1: { paragraphs: 40000, runs: 2, tables: 150, tableRows: 20, tableCols: 5 },
  s2: { paragraphs: 120000, runs: 2, tables: 450, tableRows: 20, tableCols: 5 },
  s3: { paragraphs: 200000, runs: 2, tables: 750, tableRows: 20, tableCols: 5 },
};

function generateDocx(gradeKey, target) {
  const cfg = DOCX_GRADES[gradeKey];
  const rng = mulberry32(seed + 303);
  const template = templateZip('fixtures/docx/base-report.docx');
  const templateDoc = dec.decode(template['word/document.xml']);
  const sectPrMatch = /<w:sectPr\b[\s\S]*?<\/w:sectPr>/.exec(templateDoc);
  const sectPr = sectPrMatch ? sectPrMatch[0] : '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1000" w:right="900" w:bottom="1000" w:left="900" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>';
  const parts = { ...template };

  const chunks = [];
  chunks.push('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><w:body>');
  const tableEvery = Math.max(1, Math.floor(cfg.paragraphs / cfg.tables));
  let tablesMade = 0;
  for (let i = 0; i < cfg.paragraphs; i += 1) {
    const runs = [];
    for (let r = 0; r < cfg.runs; r += 1) {
      runs.push(`<w:r><w:rPr><w:b w:val="${r % 2 === 0 ? '1' : '0'}"/><w:sz w:val="20"/></w:rPr><w:t>${randomToken(rng, 20)}</w:t></w:r>`);
    }
    chunks.push(`<w:p><w:pPr><w:pStyle w:val="Normal"/></w:pPr>${runs.join('')}</w:p>`);
    if (i > 0 && i % tableEvery === 0 && tablesMade < cfg.tables) {
      tablesMade += 1;
      let rows = '';
      for (let r = 0; r < cfg.tableRows; r += 1) {
        let cells = '';
        for (let c = 0; c < cfg.tableCols; c += 1) {
          cells += `<w:tc><w:tcPr><w:tcW w:w="1800" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${randomToken(rng, 10)}</w:t></w:r></w:p></w:tc>`;
        }
        rows += `<w:tr>${cells}</w:tr>`;
      }
      chunks.push(`<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="1800"/>'.repeat(cfg.tableCols)}</w:tblGrid>${rows}</w:tbl>`);
    }
  }
  chunks.push(`${sectPr}</w:body></w:document>`);
  parts['word/document.xml'] = enc.encode(chunks.join(''));
  // 문서 관계에 image1.png가 있으면 첫 문단에 작은 drawing을 넣지 않아도 파트 존재만으로 유효하다(관계 타깃 존재).
  return buildWithMedia({ parts, mediaPart: 'word/media/image1.png', sig: [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a], target, rngSeed: seed + 404, counts: { paragraphs: cfg.paragraphs, runsPerParagraph: cfg.runs, tables: tablesMade, tableRows: cfg.tableRows, tableCols: cfg.tableCols, cellsTotal: tablesMade * cfg.tableRows * cfg.tableCols } });
}

function buildWithMedia({ parts, mediaPart, sig, target, rngSeed, counts }) {
  const rng = mulberry32(rngSeed);
  let mediaSize = Math.floor(target * 0.3);
  let best = null;
  for (let attempt = 0; attempt < 6; attempt += 1) {
    const entries = { ...parts };
    const payload = new Uint8Array(mediaSize);
    payload.set(sig, 0);
    for (let i = sig.length; i < mediaSize; i += 1) payload[i] = Math.floor(rng() * 256);
    entries[mediaPart] = payload;
    const zipped = zipSync(entries, { level: 6 });
    best = { zipped, size: zipped.length, mediaSize };
    if (Math.abs((target - zipped.length) / target) <= 0.045) break;
    mediaSize = Math.max(1024, mediaSize + (target - zipped.length));
  }
  return { bytes: best.zipped, counts: { ...counts, mediaBytes: best.mediaSize } };
}

/* ── XLSX ─────────────────────────────────────────────────────────── */

function generateXlsx(gradeKey, target) {
  const rng = mulberry32(seed + 505);
  const template = templateZip('fixtures/xlsx/demo-workbook.xlsx');
  const parts = { ...template };
  // XML 요소 한도(DEFAULT_XML_RESOURCE_LIMITS.maxElements = 1,000,000/파트)를 넘지 않게 시트를 분산한다.
  const sheetNames = gradeKey === 's1' ? 4 : gradeKey === 's2' ? 12 : 20;
  if (sheetNames > 4) {
    let wb = dec.decode(template['xl/workbook.xml']);
    let rels = dec.decode(template['xl/_rels/workbook.xml.rels']);
    let ct = dec.decode(template['[Content_Types].xml']);
    const extraSheets = [];
    const extraRels = [];
    const extraCt = [];
    for (let sheet = 5; sheet <= sheetNames; sheet += 1) {
      const rid = `rId${sheet + 3}`;
      extraSheets.push(`<sheet sheetId="${sheet}" name="분산 ${sheet}" state="visible" r:id="${rid}"/>`);
      extraRels.push(`<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${sheet}.xml"/>`);
      extraCt.push(`<Override PartName="/xl/worksheets/sheet${sheet}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`);
    }
    wb = wb.replace('</sheets>', `${extraSheets.join('')}</sheets>`);
    rels = rels.replace('</Relationships>', `${extraRels.join('')}</Relationships>`);
    ct = ct.replace('</Types>', `${extraCt.join('')}</Types>`);
    parts['xl/workbook.xml'] = enc.encode(wb);
    parts['xl/_rels/workbook.xml.rels'] = enc.encode(rels);
    parts['[Content_Types].xml'] = enc.encode(ct);
  }
  const cols = 12;
  const colLetter = (index) => {
    let n = index;
    let out = '';
    do {
      out = String.fromCharCode(65 + (n % 26)) + out;
      n = Math.floor(n / 26) - 1;
    } while (n >= 0);
    return out;
  };
  const header = (() => {
    const cells = Array.from({ length: cols }, (_, c) => `<c r="${colLetter(c)}1" t="inlineStr"><is><t>Col ${c + 1}</t></is></c>`).join('');
    return `<row r="1">${cells}</row>`;
  })();

  const buildSheets = (rowsPerSheet) => {
    const entries = { ...parts };
    const sheetRng = mulberry32(seed + 606);
    for (let s = 1; s <= sheetNames; s += 1) {
      const chunks = [`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:${colLetter(cols - 1)}${rowsPerSheet + 1}"/><sheetData>`, header];
      for (let r = 2; r <= rowsPerSheet + 1; r += 1) {
        const cells = [];
        for (let c = 0; c < cols; c += 1) {
          const ref = `${colLetter(c)}${r}`;
          const kind = (r * 7 + c * 13 + s) % 10;
          if (kind < 3) {
            cells.push(`<c r="${ref}" s="${(r + c) % 6}"><f>SUM(A${Math.max(1, r - 3)}:A${r - 1})</f><v>${r}</v></c>`);
          } else if (kind < 6) {
            cells.push(`<c r="${ref}" s="${(r * 3 + c) % 6}"><v>${(r * 31 + c * 17 + s) % 100000}</v></c>`);
          } else {
            cells.push(`<c r="${ref}" t="inlineStr"><is><t>${randomToken(sheetRng, 12)}</t></is></c>`);
          }
        }
        chunks.push(`<row r="${r}">${cells.join('')}</row>`);
      }
      chunks.push('</sheetData></worksheet>');
      entries[`xl/worksheets/sheet${s}.xml`] = enc.encode(chunks.join(''));
    }
    return zipSync(entries, { level: 6 });
  };

  let rowsPerSheet = Math.max(1000, Math.floor((target / 1400) * 4 / sheetNames));
  let best = null;
  for (let attempt = 0; attempt < 6; attempt += 1) {
    const zipped = buildSheets(rowsPerSheet);
    best = { zipped, rowsPerSheet, size: zipped.length };
    if (Math.abs((target - zipped.length) / target) <= 0.045) break;
    rowsPerSheet = Math.max(500, Math.floor(rowsPerSheet * (target / zipped.length)));
  }
  return {
    bytes: best.zipped,
    counts: {
      sheets: sheetNames,
      rowsPerSheet: best.rowsPerSheet,
      cols,
      cellsTotal: sheetNames * best.rowsPerSheet * cols,
      formulaRatio: 0.3,
      styleRatio: 0.6,
    },
  };
}

/* ── 메인 ─────────────────────────────────────────────────────────── */

mkdirSync(outDir, { recursive: true });
const evidencePath = join(outDir, 'fixture-evidence.json');
let evidence = { seed, generatedAt: new Date().toISOString(), grades: {} };
try {
  evidence = JSON.parse(readFileSync(evidencePath, 'utf8'));
  evidence.grades = evidence.grades ?? {};
} catch {
  /* 첫 생성 */
}
evidence.seed = seed;

for (const gradeKey of gradesArg.split(',').map((value) => value.trim()).filter(Boolean)) {
  const grade = GRADES[gradeKey];
  if (!grade) continue;
  evidence.grades[gradeKey] = evidence.grades[gradeKey] ?? { label: grade.label, targetBytes: grade.target, formats: {} };
  for (const format of ['pptx', 'docx', 'xlsx']) {
    if (!only.has(format)) continue;
    const started = Date.now();
    const lines = [];
    console.log(`[gen] ${grade.label} ${format} 목표 ${grade.target} bytes`);
    const result =
      format === 'pptx'
        ? generatePptx(gradeKey, grade.target)
        : format === 'docx'
          ? generateDocx(gradeKey, grade.target)
          : generateXlsx(gradeKey, grade.target);
    const fileName = `${gradeKey}-${format}.${format}`;
    writeFileSync(join(outDir, fileName), result.bytes);
    const entries = unzipSync(result.bytes);
    const largest = medianPartSize(entries);
    const body = {
      file: fileName,
      bytes: result.bytes.length,
      targetBytes: grade.target,
      deviationPct: Number((((result.bytes.length - grade.target) / grade.target) * 100).toFixed(2)),
      sha256: sha256(result.bytes),
      parts: Object.keys(entries).length,
      largestPart: largest.largestPart,
      largestPartBytes: largest.largestPartBytes,
      counts: result.counts,
      generateMs: Date.now() - started,
    };
    evidence.grades[gradeKey].formats[format] = body;
    writeFileSync(evidencePath, JSON.stringify(evidence, null, 2));
    console.log(`  → ${body.bytes} bytes (${body.deviationPct}%) sha=${body.sha256.slice(0, 12)} largestPart=${body.largestPart} ${body.largestPartBytes} bytes (${body.generateMs} ms)`);
    void lines;
  }
}
console.log(`[gen] evidence: ${evidencePath}`);
