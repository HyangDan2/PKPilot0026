/** 열기/내보내기 지연 기록 — 성능 검증(B406)과 상태 표시가 같은 값을 본다. */
export interface PerfRecord {
  readonly op: 'open' | 'export';
  readonly mode: 'worker' | 'main';
  readonly durationMs: number;
  readonly byteLength: number;
  readonly at: string;
}

export interface PerfSnapshot {
  readonly lastOpen?: PerfRecord;
  readonly lastExport?: PerfRecord;
  readonly openCount: number;
  readonly exportCount: number;
}

const state: { open?: PerfRecord; export?: PerfRecord; openCount: number; exportCount: number } = {
  openCount: 0,
  exportCount: 0,
};

export function recordPerf(record: PerfRecord): void {
  if (record.op === 'open') {
    state.open = record;
    state.openCount += 1;
  } else {
    state.export = record;
    state.exportCount += 1;
  }
  const target = globalThis as unknown as { __pkpilotPerf?: PerfSnapshot };
  target.__pkpilotPerf = snapshot();
}

export function snapshot(): PerfSnapshot {
  return {
    ...(state.open === undefined ? {} : { lastOpen: state.open }),
    ...(state.export === undefined ? {} : { lastExport: state.export }),
    openCount: state.openCount,
    exportCount: state.exportCount,
  };
}
