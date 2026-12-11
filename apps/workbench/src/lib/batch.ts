/** 배치 명령 모델 — B311. */

export type BatchAtomicity = 'all-or-nothing' | 'best-effort';

export interface BatchStep {
  readonly id: string;
  /** XLSX는 명령 이름, PPTX·DOCX는 `functionId`. */
  readonly command: string;
  /** XLSX 명령 인자(JSON). */
  readonly args: string;
  /** PPTX·DOCX 요청(JSON). */
  readonly request: string;
}

export interface BatchStepOutcome {
  readonly id: string;
  readonly label: string;
  readonly ok: boolean;
  readonly skipped: boolean;
  readonly summary: string;
  readonly error?: string;
}

export interface BatchRunOutcome {
  readonly committed: boolean;
  readonly atomicity: BatchAtomicity;
  readonly steps: readonly BatchStepOutcome[];
  readonly summary: string;
  readonly revisionAfter?: string;
}

let counter = 0;

export function newBatchStep(patch: Partial<BatchStep> = {}): BatchStep {
  counter += 1;
  return {
    id: `step-${Date.now().toString(36)}-${counter}`,
    command: '',
    args: '{}',
    request: '{}',
    ...patch,
  };
}

export function parseJsonObject(text: string, label: string): Record<string, unknown> {
  let parsed: unknown;
  try {
    parsed = JSON.parse(text === '' ? '{}' : text);
  } catch {
    throw new Error(`${label}: JSON을 해석할 수 없습니다.`);
  }
  if (typeof parsed !== 'object' || parsed === null || Array.isArray(parsed)) {
    throw new Error(`${label}: JSON 객체({})여야 합니다.`);
  }
  return parsed as Record<string, unknown>;
}

/** XLSX 명령 인자는 문자열 레코드다(값은 전부 텍스트). */
export function argsRecord(step: BatchStep): Record<string, string> {
  const parsed = parseJsonObject(step.args, '인자');
  const out: Record<string, string> = {};
  for (const [key, value] of Object.entries(parsed)) {
    out[key] = value === null || value === undefined ? '' : String(value);
  }
  return out;
}
