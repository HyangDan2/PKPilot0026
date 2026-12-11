/**
 * XLSX Web Worker — ZIP 전개/압축·XML 파싱처럼 CPU를 오래 잡는 작업을 메인 스레드 밖에서 한다 (B405).
 *
 * 워커는 엔진을 그대로 쓴다(런타임별 fork 금지). 네트워크 호출은 없다 —
 * 입력 바이트는 메인 스레드가 넘겨주고 결과 바이트만 돌려준다.
 */
import {
  openWorkbook,
  openWorkbookPackage,
  runCommand,
  withBaseFingerprints,
  type CommandContext,
} from '@pkpilot0026/xlsx';

import { fromPortPackage, toPortPackage } from './xlsx-worker-protocol.js';
import type { WorkerRequest, WorkerResponse } from './xlsx-worker-protocol.js';

function respond(message: WorkerResponse): void {
  (self as unknown as { postMessage: (value: WorkerResponse) => void }).postMessage(message);
}

self.onmessage = (event: MessageEvent<WorkerRequest>) => {
  const request = event.data;
  void (async () => {
    try {
      if (request.kind === 'open') {
        const startedAt = performance.now();
        const opened = await openWorkbook(request.bytes, request.fileName);
        let pkg = null as ReturnType<typeof openWorkbookPackage> | null;
        let packageWarning = '';
        try {
          pkg = withBaseFingerprints(
            openWorkbookPackage(request.bytes, request.fileName, { structure: false }),
            opened.workbook,
          );
        } catch (cause) {
          packageWarning = cause instanceof Error ? cause.message : String(cause);
        }
        respond({
          id: request.id,
          kind: 'open',
          ok: true,
          value: {
            workbook: opened.workbook,
            package: toPortPackage(
              pkg ?? {
                bytes: request.bytes,
                fileName: request.fileName,
                mainPart: 'xl/workbook.xml',
                entries: [],
                sheetParts: [],
                created: new Map(),
                patched: new Map(),
                removed: [],
                baseFingerprints: new Map(),
                warnings: [],
              },
            ),
            probe: {
              format: opened.probe.format,
              mainPart: opened.probe.mainPart,
              contentType: opened.probe.contentType,
            },
            byteLength: request.bytes.byteLength,
            durationMs: performance.now() - startedAt,
            packageWarning,
          },
        });
        return;
      }

      const context: CommandContext = {
        workbook: request.workbook,
        fileName: request.fileName,
        currentSheet: request.currentSheet,
        package: fromPortPackage(request.pkg),
      };
      const outcome = await runCommand('export-xlsx', {}, context);
      respond({
        id: request.id,
        kind: 'export',
        ok: true,
        value: {
          result: outcome.result,
          artifacts: outcome.artifacts.map((artifact) => ({
            fileName: artifact.fileName,
            mediaType: artifact.mediaType,
            bytes: artifact.bytes,
          })),
          structure: outcome.structure,
          workbook: outcome.workbook,
          package: outcome.package === undefined ? undefined : toPortPackage(outcome.package),
        },
      });
    } catch (cause) {
      const error = {
        code:
          typeof cause === 'object' && cause !== null && 'code' in cause
            ? String((cause as { code: unknown }).code)
            : 'WORKER_ERROR',
        message: cause instanceof Error ? cause.message : String(cause),
      };
      respond({ id: request.id, kind: request.kind, ok: false, error } as WorkerResponse);
    }
  })();
};
