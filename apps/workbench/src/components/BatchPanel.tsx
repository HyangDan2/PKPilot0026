import { useState } from 'react';

import type { BatchAtomicity, BatchRunOutcome, BatchStep } from '../lib/batch';
import { newBatchStep } from '../lib/batch';
import type { PanelCommand, PanelFormat } from '../lib/commands';

interface BatchPanelProps {
  readonly format: PanelFormat;
  readonly commands: readonly PanelCommand[];
  readonly running: boolean;
  readonly outcome: BatchRunOutcome | null;
  readonly onRun: (steps: readonly BatchStep[], atomicity: BatchAtomicity) => Promise<void>;
  readonly onClearResult: () => void;
}

/**
 * 배치 명령 인터페이스 — B311.
 *
 * 여러 명령을 한 번에 보내고 **단계별 결과**와 중단 지점을 보여 준다.
 * `all-or-nothing`이면 실패 시 엔진/워크벤치가 문서를 시작 상태로 되돌리고,
 * 실행하지 않은 단계는 `skipped`로 남는다 — 실패를 성공처럼 감추지 않는다.
 */
export function BatchPanel({ format, commands, running, outcome, onRun, onClearResult }: BatchPanelProps): React.JSX.Element {
  const [steps, setSteps] = useState<BatchStep[]>([newBatchStep()]);
  const [atomicity, setAtomicity] = useState<BatchAtomicity>('all-or-nothing');
  const [importError, setImportError] = useState<string | null>(null);

  const update = (id: string, patch: Partial<BatchStep>): void => {
    setSteps((current) => current.map((step) => (step.id === id ? { ...step, ...patch } : step)));
  };

  const move = (index: number, delta: number): void => {
    setSteps((current) => {
      const target = index + delta;
      if (target < 0 || target >= current.length) return current;
      const next = [...current];
      const [item] = next.splice(index, 1);
      if (item !== undefined) next.splice(target, 0, item);
      return next;
    });
  };

  const exportBatch = (): void => {
    const payload = JSON.stringify({ atomicity, steps }, null, 2);
    const blob = new Blob([payload], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const anchor = document.createElement('a');
    anchor.href = url;
    anchor.download = `batch-${format}.json`;
    document.body.appendChild(anchor);
    anchor.click();
    anchor.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1_000);
  };

  return (
    <section className="batch" aria-label="배치 명령" data-testid="batch-panel">
      <div className="batch__head">
        <span className="panel__count">단계 {steps.length}개</span>
        <label className="field field--inline">
          <span className="field__label">원자성</span>
          <select
            className="field__input field__input--tiny"
            data-testid="batch-atomicity"
            value={atomicity}
            onChange={(event) => setAtomicity(event.target.value as BatchAtomicity)}
          >
            <option value="all-or-nothing">all-or-nothing (실패 시 전부 취소)</option>
            <option value="best-effort">best-effort (성공한 것만 남김)</option>
          </select>
        </label>
      </div>

      <ol className="batch__steps" data-testid="batch-steps">
        {steps.map((step, index) => (
          <li key={step.id} className="batch__step" data-testid="batch-step">
            <div className="batch__step-head">
              <span className="batch__index">{index + 1}</span>
              {format === 'xlsx' ? (
                <select
                  className="field__input field__input--tiny"
                  data-testid={`batch-command-${index}`}
                  value={step.command}
                  onChange={(event) => update(step.id, { command: event.target.value })}
                >
                  <option value="">명령 선택…</option>
                  {commands
                    .filter((command) => command.status !== 'unsupported')
                    .map((command) => (
                      <option key={command.name} value={command.name}>
                        {command.label} ({command.name})
                      </option>
                    ))}
                </select>
              ) : (
                <input
                  className="field__input field__input--tiny"
                  data-testid={`batch-command-${index}`}
                  placeholder={`functionId (예: ${format}.slide.add)`}
                  value={step.command}
                  onChange={(event) => update(step.id, { command: event.target.value })}
                />
              )}
              <button type="button" className="btn btn--tiny" onClick={() => move(index, -1)} aria-label="위로" data-testid={`batch-up-${index}`}>
                ↑
              </button>
              <button type="button" className="btn btn--tiny" onClick={() => move(index, 1)} aria-label="아래로" data-testid={`batch-down-${index}`}>
                ↓
              </button>
              <button
                type="button"
                className="btn btn--tiny"
                onClick={() => setSteps((current) => current.filter((candidate) => candidate.id !== step.id))}
                aria-label="단계 삭제"
                data-testid={`batch-remove-${index}`}
              >
                ✕
              </button>
            </div>
            <textarea
              className="field__input field__input--json"
              data-testid={`batch-json-${index}`}
              spellCheck={false}
              value={format === 'xlsx' ? step.args : step.request}
              onChange={(event) =>
                update(step.id, format === 'xlsx' ? { args: event.target.value } : { request: event.target.value })
              }
              aria-label={format === 'xlsx' ? `단계 ${index + 1} 인자 JSON` : `단계 ${index + 1} 요청 JSON`}
            />
          </li>
        ))}
      </ol>

      <div className="batch__actions">
        <button type="button" className="btn btn--tiny" onClick={() => setSteps((current) => [...current, newBatchStep()])} data-testid="batch-add">
          + 단계
        </button>
        <button type="button" className="btn btn--tiny" onClick={exportBatch} data-testid="batch-export">
          JSON 내보내기
        </button>
        <button
          type="button"
          className="btn btn--tiny"
          data-testid="batch-import"
          onClick={() => {
            const input = document.createElement('input');
            input.type = 'file';
            input.accept = '.json,application/json';
            input.onchange = () => {
              const file = input.files?.[0];
              if (file === undefined) return;
              void file.text().then((text) => {
                try {
                  const parsed = JSON.parse(text) as { atomicity?: BatchAtomicity; steps?: unknown };
                  if (!Array.isArray(parsed.steps)) throw new Error('steps 배열이 없습니다.');
                  const next = (parsed.steps as Array<Record<string, unknown>>).map((entry) =>
                    newBatchStep({
                      command: String(entry['command'] ?? ''),
                      args: typeof entry['args'] === 'string' ? entry['args'] : JSON.stringify(entry['args'] ?? {}),
                      request: typeof entry['request'] === 'string' ? entry['request'] : JSON.stringify(entry['request'] ?? {}),
                    }),
                  );
                  setSteps(next);
                  if (parsed.atomicity !== undefined) setAtomicity(parsed.atomicity);
                  setImportError(null);
                } catch (cause) {
                  setImportError(cause instanceof Error ? cause.message : String(cause));
                }
              });
            };
            input.click();
          }}
        >
          JSON 가져오기
        </button>
        <span className="toolbar__spacer" />
        <button
          type="button"
          className="btn btn--primary btn--tiny"
          disabled={running || steps.length === 0 || steps.some((step) => step.command.trim() === '')}
          onClick={() => void onRun(steps, atomicity)}
          data-testid="batch-run"
        >
          {running ? '실행 중…' : `일괄 실행 (${steps.length})`}
        </button>
      </div>
      {importError === null ? null : <p className="command__error">{importError}</p>}

      {outcome === null ? null : (
        <div className="batch__result" data-testid="batch-result" data-committed={outcome.committed ? 'true' : 'false'}>
          <div className="batch__result-head">
            <span className={`history__badge history__badge--${outcome.committed ? 'ok' : 'err'}`}>
              {outcome.committed ? 'COMMITTED' : 'ROLLED BACK'}
            </span>
            <span>{outcome.summary}</span>
            <button type="button" className="btn btn--tiny" onClick={onClearResult} data-testid="batch-result-clear">
              지우기
            </button>
          </div>
          <ol className="batch__outcomes">
            {outcome.steps.map((step) => (
              <li key={step.id} data-testid="batch-outcome" data-status={step.skipped ? 'skipped' : step.ok ? 'ok' : 'error'}>
                <span className={`history__badge history__badge--${step.skipped ? 'ok' : step.ok ? 'ok' : 'err'}`}>
                  {step.skipped ? 'SKIP' : step.ok ? 'OK' : 'ERR'}
                </span>
                <span className="history__label">{step.label}</span>
                <span className="history__summary">{step.summary}</span>
              </li>
            ))}
          </ol>
        </div>
      )}
    </section>
  );
}
