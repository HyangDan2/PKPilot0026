/**
 * XLSX 워커 클라이언트 — 워커가 없거나 실패하면 호출자가 동기 경로로 되돌아간다 (B405).
 *
 * 워커는 시작 비용이 있으므로 첫 대형 파일에서 지연 생성한다.
 * `?worker=off`(또는 `localStorage.pk_worker='off'`)로 끌 수 있다 — 성능 비교 측정에 쓴다.
 */
import { fromPortPackage, toPortPackage } from './xlsx-worker-protocol.js';
import type {
  PortCommandOutcome,
  PortWorkbookOpen,
  WorkerRequest,
  WorkerRequestInput,
  WorkerResponse,
} from './xlsx-worker-protocol.js';
import type { CommandOutcome, Workbook, WorkbookPackage } from '@pkpilot0026/xlsx';

type Pending = {
  readonly resolve: (value: WorkerResponse) => void;
  readonly reject: (error: Error) => void;
  readonly timer: ReturnType<typeof setTimeout>;
};

let worker: Worker | null = null;
let workerBroken = false;
let nextId = 1;
const pending = new Map<number, Pending>();

export function workerEnabled(): boolean {
  if (typeof Worker === 'undefined') return false;
  if (workerBroken) return false;
  try {
    const params = new URLSearchParams(globalThis.location?.search ?? '');
    if (params.get('worker') === 'off') return false;
    if (globalThis.localStorage?.getItem('pk_worker') === 'off') return false;
  } catch {
    /* 접근 불가 환경은 기본값 사용 */
  }
  return true;
}

function ensureWorker(): Worker {
  if (worker !== null) return worker;
  const instance = new Worker(new URL('./xlsx-worker.ts', import.meta.url), { type: 'module', name: 'pkpilot-xlsx' });
  instance.onmessage = (event: MessageEvent<WorkerResponse>) => {
    const response = event.data;
    const waiter = pending.get(response.id);
    if (waiter === undefined) return;
    pending.delete(response.id);
    clearTimeout(waiter.timer);
    waiter.resolve(response);
  };
  instance.onerror = (event) => {
    workerBroken = true;
    const error = new Error(`XLSX 워커 오류: ${event.message}`);
    for (const [id, waiter] of pending) {
      pending.delete(id);
      clearTimeout(waiter.timer);
      waiter.reject(error);
    }
    worker = null;
  };
  worker = instance;
  return instance;
}

function request(message: WorkerRequestInput, timeoutMs = 60_000): Promise<WorkerResponse> {
  const id = nextId;
  nextId += 1;
  const instance = ensureWorker();
  return new Promise<WorkerResponse>((resolve, reject) => {
    const timer = setTimeout(() => {
      pending.delete(id);
      reject(new Error(`XLSX 워커 응답 시간 초과(${timeoutMs} ms)`));
    }, timeoutMs);
    pending.set(id, { resolve, reject, timer });
    instance.postMessage({ ...message, id } as WorkerRequest);
  });
}

/** 워커에서 XLSX를 연다. 실패하면 예외 — 호출자는 동기 경로로 재시도한다. */
export async function openWorkbookInWorker(
  bytes: Uint8Array,
  fileName: string,
): Promise<{ opened: PortWorkbookOpen; workbook: Workbook; pkg: WorkbookPackage | null }> {
  const response = await request({ kind: 'open', bytes, fileName });
  if (response.kind !== 'open') throw new Error('워커 응답 종류가 다릅니다.');
  if (!response.ok) throw Object.assign(new Error(response.error.message), { code: response.error.code });
  const value = response.value;
  return {
    opened: value,
    workbook: value.workbook,
    pkg: value.package.entries.length === 0 ? null : fromPortPackage(value.package),
  };
}

/** 워커에서 `export-xlsx`를 실행한다. 결과는 메인 스레드 `runCommand`와 같은 모양이다. */
export async function exportWorkbookInWorker(
  workbook: Workbook,
  pkg: WorkbookPackage,
  fileName: string,
  currentSheet: string,
): Promise<CommandOutcome> {
  const response = await request({ kind: 'export', workbook, pkg: toPortPackage(pkg), fileName, currentSheet });
  if (response.kind !== 'export') throw new Error('워커 응답 종류가 다릅니다.');
  if (!response.ok) throw Object.assign(new Error(response.error.message), { code: response.error.code });
  const value: PortCommandOutcome = response.value;
  return {
    result: value.result,
    artifacts: value.artifacts,
    ...(value.structure === undefined ? {} : { structure: value.structure }),
    ...(value.workbook === undefined ? {} : { workbook: value.workbook }),
    ...(value.package === undefined ? {} : { package: fromPortPackage(value.package) }),
  };
}
