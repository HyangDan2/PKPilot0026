/**
 * `fixtures/pptx/base-deck.pptx` 스키마 정규화 — 차트 `c:axId` 음수 보정 (WO-0002A).
 *
 * 배경: python-pptx 1.0.2가 만든 `base-deck.pptx`의 `ppt/charts/chart1.xml`에는
 * `c:axId val="-2068027336"`처럼 **음수** axis id가 있다. OOXML `CT_UnsignedInt`는
 * 0~4294967295만 허용하므로 Open XML SDK 검증(`ooxml-validate`)에서 invalid(6건)로 잡힌다.
 * 이 값은 차트 안에서만 상호 참조되는 식별자라, **부호만 제거한 절대값**으로 바꾸면
 * 참조 일관성(`c:axId`/`c:crossAx` ↔ `c:ser/c:axId`)이 그대로 유지된다.
 * (SDK는 이름과 달리 `MaxInclusive 2147483647`을 적용한다 — 절대값이 그 범위 안이다.)
 *
 * 원칙: 차트 파트의 해당 속성 값만 바꾸고 다른 파트 바이트는 건드리지 않는다.
 * 출력은 `zipParts`(고정 mtime·정렬)로 결정론적으로 다시 쓴다.
 *
 * 실행: npx tsx docs/engineering-a/wo-0002/tools/normalize-axid.ts fixtures/pptx/base-deck.pptx
 */
import { readFileSync, writeFileSync } from 'node:fs';

import { partText, textBytes, unzipMap, zipParts } from '@pkpilot0026/opc';

const target = process.argv[2] ?? 'fixtures/pptx/base-deck.pptx';
const bytes = new Uint8Array(readFileSync(target));
const parts = unzipMap(bytes);
const changed: Array<{ partName: string; replacements: number }> = [];

for (const [partName, data] of parts) {
  if (!/^ppt\/charts\/.*\.xml$/.test(partName)) continue;
  let count = 0;
  const next = partText(data).replace(
    /(<c:(?:axId|crossAx)\b[^>]*\bval=")(-?\d+)(")/g,
    (_match, head: string, value: string, tail: string) => {
      const normalized = value.startsWith('-') ? value.slice(1) : value;
      if (normalized === value) return `${head}${value}${tail}`;
      count += 1;
      return `${head}${normalized}${tail}`;
    },
  );
  if (count > 0) {
    parts.set(partName, textBytes(next));
    changed.push({ partName, replacements: count });
  }
}

if (changed.length === 0) {
  console.log(`${target}: 음수 axis id가 없다(변경 없음)`);
} else {
  const out = zipParts([...parts.entries()].map(([name, data]) => ({ name, data })));
  writeFileSync(target, out);
  for (const entry of changed) console.log(`${target} ← ${entry.partName}: ${entry.replacements}건 보정`);
  console.log(`${target}: ${bytes.length} → ${out.length} bytes, 파트 ${parts.size}개 유지`);
}
