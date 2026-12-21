/**
 * 시트 이름 참조 스캔 — `xlsx.sheet.rename`/`xlsx.sheet.remove`의 `meta.unsupported` 보고용.
 *
 * R1.1은 수식 안 시트 이름 참조를 재작성하지 않는다(known limitation — R1.2). 대신 이름 변경·삭제
 * 직후 깨질 수 있는 참조를 **정규식 수준으로** 결정적으로 세어
 * `meta.unsupported {feature:'sheet.formulaReference', action:'ignored', detail}` 로 보고한다.
 *
 * 스캔 범위(보수적·결정적):
 *  - 각 시트 XML의 수식 셀 `<f>`와 조건부 서식·데이터 유효성의 `<formula>` (xml 파싱 아님)
 *  - `xl/workbook.xml`의 `<definedName>` 텍스트
 *  - `xl/charts/*.xml`의 `<c:f>`/`<f>`
 *
 * 토큰 규칙:
 *  - 시트 이름 대소문자 무시(Excel과 동일)
 *  - 작은따옴표 형식 `'이름'!`(내부 `'` → `''` 이스케이프 해제)과 식별자 형태 `이름!` 모두
 *  - 문자열 리터럴(`"…"`, 내부 `""` 이스케이프) 안은 건너뛴다
 */
import { strFromU8 } from 'fflate';

export interface SheetReferenceScan {
  /** 시트 XML의 수식 셀 `<f>` 중 시트 이름 토큰을 참조하는 수. */
  readonly formulaCells: number;
  /** `workbook.xml`의 `<definedName>` 중 참조하는 수. */
  readonly definedNames: number;
  /** 차트 XML 수식 중 참조하는 수. */
  readonly charts: number;
  /** 조건부 서식·데이터 유효성 `<formula>` 중 참조하는 수. */
  readonly conditionalAndValidation: number;
  readonly total: number;
  /** 참조가 발견된 파트 이름(정렬). */
  readonly parts: readonly string[];
}

function decodeXmlEntities(input: string): string {
  return input
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');
}

function escapeRegExp(input: string): string {
  return input.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

/** 수식 문자열 리터럴(`"…"`)을 빈 리터럴로 치환해 안의 시트명 토큰을 무시한다. */
function maskStringLiterals(text: string): string {
  return text.replace(/"(?:[^"]|"")*"/g, '""');
}

/** 수식 텍스트가 `sheetName` 시트를 참조하는지(토큰 수준). */
export function formulaReferencesSheet(text: string, sheetName: string): boolean {
  if (sheetName.trim() === '') return false;
  const masked = maskStringLiterals(text);
  const lower = masked.toLowerCase();
  const quoted = `'${sheetName.replace(/'/g, "''")}'!`.toLowerCase();
  if (lower.includes(quoted)) return true;
  const pattern = new RegExp(`(^|[^\\p{L}\\p{N}_.])${escapeRegExp(sheetName.toLowerCase())}!`, 'u');
  return pattern.test(lower);
}

function textOf(parts: ReadonlyMap<string, Uint8Array>, name: string): string | undefined {
  const data = parts.get(name);
  return data === undefined ? undefined : strFromU8(data);
}

/**
 * 패키지 파트에서 시트 이름 참조를 센다. `excludeParts`는 스캔하지 않을 파트(삭제한 시트 등)다.
 */
export function scanSheetReferences(
  parts: ReadonlyMap<string, Uint8Array>,
  sheetName: string,
  options: { readonly excludeParts?: ReadonlySet<string>; readonly mainPart?: string } = {},
): SheetReferenceScan {
  const exclude = options.excludeParts ?? new Set<string>();
  const mainPart = options.mainPart ?? 'xl/workbook.xml';
  const partsHit = new Set<string>();
  let formulaCells = 0;
  let definedNames = 0;
  let charts = 0;
  let conditionalAndValidation = 0;

  for (const name of [...parts.keys()].sort()) {
    if (exclude.has(name)) continue;
    if (/^xl\/worksheets\/[^/]+\.xml$/.test(name)) {
      const xml = textOf(parts, name);
      if (xml === undefined) continue;
      let hit = false;
      for (const match of xml.matchAll(/<f\b[^>]*>([\s\S]*?)<\/f>/g)) {
        const text = decodeXmlEntities(match[1] ?? '');
        if (formulaReferencesSheet(text, sheetName)) {
          formulaCells += 1;
          hit = true;
        }
      }
      for (const match of xml.matchAll(/<formula\b[^>]*>([\s\S]*?)<\/formula>/g)) {
        const text = decodeXmlEntities(match[1] ?? '');
        if (formulaReferencesSheet(text, sheetName)) {
          conditionalAndValidation += 1;
          hit = true;
        }
      }
      if (hit) partsHit.add(name);
      continue;
    }
    if (name === mainPart) {
      const xml = textOf(parts, name);
      if (xml === undefined) continue;
      let hit = false;
      for (const match of xml.matchAll(/<definedName\b[^>]*>([\s\S]*?)<\/definedName>/g)) {
        const text = decodeXmlEntities(match[1] ?? '');
        if (formulaReferencesSheet(text, sheetName)) {
          definedNames += 1;
          hit = true;
        }
      }
      if (hit) partsHit.add(name);
      continue;
    }
    if (/^xl\/charts\/[^/]+\.xml$/.test(name)) {
      const xml = textOf(parts, name);
      if (xml === undefined) continue;
      let hit = false;
      for (const match of xml.matchAll(/<(?:c:)?f\b[^>]*>([\s\S]*?)<\/(?:c:)?f>/g)) {
        const text = decodeXmlEntities(match[1] ?? '');
        if (formulaReferencesSheet(text, sheetName)) {
          charts += 1;
          hit = true;
        }
      }
      if (hit) partsHit.add(name);
    }
  }

  return {
    formulaCells,
    definedNames,
    charts,
    conditionalAndValidation,
    total: formulaCells + definedNames + charts + conditionalAndValidation,
    parts: [...partsHit].sort(),
  };
}

/** `meta.unsupported` detail 문구 — 결정적 1줄. */
export function sheetReferenceDetail(scan: SheetReferenceScan, action: 'rename' | 'remove'): string {
  const verb = action === 'rename' ? '시트 이름 참조' : '삭제한 시트 참조';
  return `${verb} ${scan.total}건(시트 수식 ${scan.formulaCells}, definedNames ${scan.definedNames}, 차트 ${scan.charts}, 조건부·유효성 ${scan.conditionalAndValidation})은 갱신하지 않았다 — #REF! 또는 미해결 참조가 될 수 있음(R1.2)`;
}
