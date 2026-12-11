/**
 * 런타임 패리티 실행 엔트리 (WO-0005A A503).
 *
 * 브라우저 번들(esbuild)과 Node 테스트가 **같은 파일**을 쓴다. 런타임 분기는 없다 —
 * 입력은 base64 픽스처 바이트와 시나리오 정의뿐이고, 출력은 관측값(다이제스트)이다.
 *
 * 브라우저에서는 `engineParity.run(...)`이 번들 전역으로 노출된다(패리티 하네스).
 */

import { DocxDocument } from '@pkpilot0026/docx';
import { PptxDocument } from '@pkpilot0026/pptx';
import { PARITY_COMPARED_FIELDS, compareParity, observeParity, type ParityScenario } from '@pkpilot0026/core';

export type FixtureMap = Readonly<Record<string, string>>;

function decodeBase64(value: string): Uint8Array {
  const alphabet = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';
  const clean = value.replace(/=+$/, '');
  const out: number[] = [];
  let buffer = 0;
  let bits = 0;
  for (const char of clean) {
    const index = alphabet.indexOf(char);
    if (index < 0) continue;
    buffer = (buffer << 6) | index;
    bits += 6;
    if (bits >= 8) {
      bits -= 8;
      out.push((buffer >> bits) & 0xff);
    }
  }
  return Uint8Array.from(out);
}

/** 시나리오 하나를 해당 포맷 엔진으로 실행한다. */
export async function runScenario(
  scenarios: readonly ParityScenario[],
  fixtures: FixtureMap,
  runner: string,
  runtimeCapabilities: readonly string[] = [],
) {
  const observations = [];
  for (const scenario of scenarios) {
    const base64 = fixtures[scenario.format];
    if (base64 === undefined) throw new Error(`${scenario.format} 픽스처 바이트가 없다`);
    const bytes = decodeBase64(base64);
    const session =
      scenario.format === 'pptx'
        ? PptxDocument.open(bytes, { documentId: scenario.documentId, validatePackage: true })
        : DocxDocument.open(bytes, { documentId: scenario.documentId, validatePackage: true });
    observations.push(await observeParity(session, scenario, runner, runtimeCapabilities));
  }
  return observations;
}

/**
 * 여러 런타임의 관측값을 비교한다. 런타임별로 시나리오 집합이 같아야 하며, 첫 런타임을
 * 기준으로 전 필드를 비교한다.
 */
export function compareRunners(runs: Readonly<Record<string, Awaited<ReturnType<typeof runScenario>>>>) {
  const perScenario: Record<string, { pass: boolean; differences: number; detail: unknown }> = {};
  const names = Object.keys(runs);
  const scenarioIds = (runs[names[0]!] ?? []).map((entry) => entry.scenarioId);
  let pass = names.length >= 2;
  for (const scenarioId of scenarioIds) {
    const observations = names.map((name) => runs[name]!.find((entry) => entry.scenarioId === scenarioId)!);
    const comparison = compareParity(observations);
    perScenario[scenarioId] = {
      pass: comparison.pass,
      differences: comparison.differences.length,
      detail: comparison.differences.slice(0, 10),
    };
    if (!comparison.pass) pass = false;
  }
  return { pass, runners: names, scenarios: perScenario, comparedFields: [...PARITY_COMPARED_FIELDS] };
}
