/**
 * 런타임 패리티 시나리오 (WO-0005A A503).
 *
 * 모든 런타임(Node·Chromium 페이지·Web Worker·Tauri WebView)이 **이 정의 하나**를 실행한다.
 * 요청 값이 정적 JSON이므로 런타임마다 다른 입력이 생길 수 없고, 이전 단계의 값이 필요한
 * 경우에만 `$fromStep` 참조를 쓴다(패리티 러너가 해석한다).
 */

import type { ParityScenario } from '@pkpilot0026/core';

export const PARITY_FIXTURES = {
  'fixtures/pptx/complex-deck.pptx': 'pptx',
  'fixtures/docx/complex-report.docx': 'docx',
} as const;

export type ParityFixturePath = keyof typeof PARITY_FIXTURES;

/** 이전 단계 값 참조 — `{"$fromStep":"s5","path":"transactionId"}` (경로는 그 단계의 값 기준). */
export interface StepRef {
  $fromStep: string;
  path: string;
}

export const PARITY_SCENARIOS: ParityScenario[] = [
  {
    scenarioId: 'pptx-inspect-edit-transaction-export',
    format: 'pptx',
    documentId: 'doc:pptx:parity-fixture',
    steps: [
      { stepId: 's1', functionId: 'pptx.slide.inspect', request: {} },
      { stepId: 's2', functionId: 'pptx.text.find', request: { text: 'REPLACE_ME_RUN' } },
      { stepId: 's3', functionId: 'pptx.text.replace', request: { find: 'REPLACE_ME_RUN', replace: 'PARITY_OK' } },
      {
        stepId: 's4',
        functionId: 'pptx.batch.execute',
        request: {
          batchId: 'parity-batch',
          atomicity: 'all-or-nothing',
          conflictScope: 'object',
          operations: [
            {
              operationId: 'b1',
              functionId: 'pptx.text.set',
              request: { slideIndex: 1, shapeId: '2', paragraphIndex: 0, runIndex: 0, text: 'PARITY BATCH' },
            },
          ],
        },
      },
      { stepId: 's5', functionId: 'pptx.transaction.begin', request: {} },
      {
        stepId: 's6',
        functionId: 'pptx.transaction.apply',
        request: {
          transactionId: { $fromStep: 's5', path: 'transactionId' },
          operationId: 'tx-1',
          functionId: 'pptx.notes.setText',
          request: { slideIndex: 2, text: 'PARITY NOTES' },
        },
      },
      {
        stepId: 's7',
        functionId: 'pptx.transaction.commit',
        request: { transactionId: { $fromStep: 's5', path: 'transactionId' } },
      },
      { stepId: 's8', functionId: 'pptx.capability.inventory', request: {} },
      { stepId: 's9', functionId: 'pptx.slide.inspect', request: {} },
    ],
  },
  {
    scenarioId: 'pptx-error-contract',
    format: 'pptx',
    documentId: 'doc:pptx:parity-errors',
    steps: [
      { stepId: 'e1', functionId: 'pptx.text.set', request: { slideIndex: 1 } },
      { stepId: 'e2', functionId: 'pptx.slide.delete', request: { slideIndex: 99 } },
      { stepId: 'e3', functionId: 'pptx.unknown.function', request: {} },
      {
        stepId: 'e4',
        functionId: 'pptx.text.set',
        request: { slideIndex: 1, shapeId: '2', paragraphIndex: 0, runIndex: 0, text: 'STALE' },
        expectedRevision: 'sha256:000000000000:1',
      },
      { stepId: 'e5', functionId: 'pptx.history.undo', request: {} },
    ],
  },
  {
    scenarioId: 'docx-inspect-edit-export',
    format: 'docx',
    documentId: 'doc:docx:parity-fixture',
    steps: [
      { stepId: 'd1', functionId: 'docx.paragraph.list', request: {} },
      { stepId: 'd2', functionId: 'docx.text.set', request: { kind: 'paragraph', paragraphIndex: 1, runIndex: 0, text: 'PARITY DOCX' } },
      { stepId: 'd3', functionId: 'docx.table.setCellText', request: { table: 0, row: 0, col: 0, text: 'PARITY CELL' } },
      { stepId: 'd4', functionId: 'docx.section.inspect', request: {} },
      { stepId: 'd5', functionId: 'docx.capability.inventory', request: {} },
    ],
  },
  {
    scenarioId: 'docx-error-contract',
    format: 'docx',
    documentId: 'doc:docx:parity-errors',
    steps: [
      { stepId: 'f1', functionId: 'docx.paragraph.delete', request: { index: 999 } },
      { stepId: 'f2', functionId: 'docx.text.set', request: { kind: 'paragraph', paragraphIndex: 1, runIndex: 0, text: 'X', extra: true } },
      { stepId: 'f3', functionId: 'docx.image.replace', request: { imageIndex: 0, dataBase64: 'not-base64' } },
    ],
  },
];

export function scenariosFor(format: 'pptx' | 'docx'): ParityScenario[] {
  return PARITY_SCENARIOS.filter((scenario) => scenario.format === format);
}
