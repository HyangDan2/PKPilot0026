import { useMemo, useState } from 'react';

import type { CommandResult } from '@pkpilot0026/xlsx';

import type { PanelCommand, PanelFormat } from '../lib/commands';
import { useImeGuard } from '../lib/use-ime-guard';

export interface CommandContextInfo {
  /** 현재 워크북의 시트 이름. */
  readonly sheets: readonly string[];
  /** 현재 선택 셀 주소(예: B3). */
  readonly cell: string;
  /** 현재 선택 범위(예: B3:D5). */
  readonly range: string;
}

interface CommandPanelProps {
  readonly commands: readonly PanelCommand[];
  readonly format: PanelFormat;
  readonly currentSheet: string;
  readonly history: readonly CommandResult[];
  readonly activeResultId: string | null;
  readonly onSelectResult: (id: string) => void;
  readonly onRun: (name: string, args: Record<string, string>) => Promise<void>;
  readonly onClear: () => void;
  readonly busy: boolean;
  readonly context?: CommandContextInfo;
  /** 배치 탭 내용(B311). */
  readonly batchPanel?: React.ReactNode;
}

const CELL_PATTERN = /^[A-Z]{1,3}[1-9][0-9]{0,6}$/i;
const RANGE_PATTERN = /^[A-Z]{1,3}[1-9][0-9]{0,6}(:[A-Z]{1,3}[1-9][0-9]{0,6})?$/i;

function initialParams(command: PanelCommand, currentSheet: string, context?: CommandContextInfo): Record<string, string> {
  const values: Record<string, string> = {};
  for (const param of command.params) {
    if (param.kind === 'sheet') {
      values[param.name] = currentSheet;
      continue;
    }
    if (param.kind === 'range' && context !== undefined) {
      values[param.name] = context.range;
      continue;
    }
    if (param.kind === 'cell' && context !== undefined) {
      values[param.name] = context.cell;
      continue;
    }
    values[param.name] = param.defaultValue ?? '';
  }
  return values;
}

/** B309 — 파라미터 검증(형식별). 비어 있는 값은 여기서 막지 않는다(엔진이 판단). */
function paramProblem(param: PanelCommand['params'][number], value: string): string | null {
  const trimmed = value.trim();
  if (trimmed === '') return null;
  if (param.kind === 'range' && !RANGE_PATTERN.test(trimmed)) return `${param.label}: A1 또는 A1:C3 형식이어야 합니다.`;
  if (param.kind === 'cell' && !CELL_PATTERN.test(trimmed)) return `${param.label}: A1 형식이어야 합니다.`;
  if (param.kind === 'number' && !Number.isFinite(Number(trimmed))) return `${param.label}: 숫자를 입력하세요.`;
  return null;
}

const STATUS_LABEL: Readonly<Record<PanelCommand['status'], string>> = {
  supported: '지원',
  partial: '부분',
  unsupported: '미지원',
};

/**
 * 형식 인식 명령 패널 (B207·B309·B310).
 * 현재 문서 형식의 명령만 보여 주고, 미지원 명령은 이유와 함께 실행을 막는다.
 * 파라미터는 현재 선택(셀·범위·시트)에서 기본값을 채우고, 형식 오류는 실행 전에 잡는다.
 */
export function CommandPanel({
  commands,
  format,
  currentSheet,
  history,
  activeResultId,
  onSelectResult,
  onRun,
  onClear,
  busy,
  context,
  batchPanel,
}: CommandPanelProps): React.JSX.Element {
  const [mode, setMode] = useState<'command' | 'batch'>('command');
  const ime = useImeGuard();
  const [selectedName, setSelectedName] = useState(commands[0]?.name ?? '');
  const selected = useMemo(
    () => commands.find((candidate) => candidate.name === selectedName) ?? commands[0],
    [commands, selectedName],
  );
  const [params, setParams] = useState<Record<string, string>>(() =>
    selected === undefined ? {} : initialParams(selected, currentSheet, context),
  );

  const active = history.find((result) => result.id === activeResultId) ?? history[0];
  const supported = selected !== undefined && selected.status !== 'unsupported';
  const problems = (selected?.params ?? [])
    .map((param) => paramProblem(param, params[param.name] ?? ''))
    .filter((problem): problem is string => problem !== null);

  const changeCommand = (name: string): void => {
    setSelectedName(name);
    const next = commands.find((candidate) => candidate.name === name);
    setParams(next === undefined ? {} : initialParams(next, currentSheet, context));
  };

  const run = (): void => {
    if (selected === undefined || !supported || problems.length > 0) return;
    void onRun(selected.name, { ...params });
  };

  const selectedAddress = context === undefined ? '' : `${context.cell} · ${context.range}`;

  return (
    <section className="panel panel--command" aria-label="명령 실행" data-testid="command-panel" data-format={format} data-mode={mode}>
      <div className="panel__head">
        <span>명령 실행 · 이력</span>
        <span className="panel__count">
          <button
            type="button"
            className={`btn btn--tiny${mode === 'command' ? ' btn--on' : ''}`}
            onClick={() => setMode('command')}
            data-testid="command-tab-command"
            aria-pressed={mode === 'command'}
          >
            명령 · 이력
          </button>
          <button
            type="button"
            className={`btn btn--tiny${mode === 'batch' ? ' btn--on' : ''}`}
            onClick={() => setMode('batch')}
            data-testid="command-tab-batch"
            aria-pressed={mode === 'batch'}
          >
            배치
          </button>
        </span>
      </div>

      {mode === 'batch' ? (
        <div className="command command--batch">{batchPanel ?? <p className="card__hint">이 형식에서는 배치를 쓸 수 없습니다.</p>}</div>
      ) : (
        <div className="command">
          <div className="command__form" role="form" aria-label="명령 선택">
            <label className="field">
              <span className="field__label">명령</span>
              <select
                className="field__input"
                data-testid="command-select"
                value={selected?.name ?? ''}
                onChange={(event) => changeCommand(event.target.value)}
              >
                {commands.map((candidate) => (
                  <option key={candidate.name} value={candidate.name}>
                    [{STATUS_LABEL[candidate.status]}] {candidate.label} ({candidate.name})
                  </option>
                ))}
              </select>
            </label>

            {selected?.params.map((param) => (
              <label className="field" key={param.name}>
                <span className="field__label">
                  {param.label}
                  {context === undefined || (param.kind !== 'range' && param.kind !== 'cell') ? null : (
                    <button
                      type="button"
                      className="field__inline-action"
                      title={`현재 선택 ${selectedAddress} 사용`}
                      data-testid={`command-param-fill-${param.name}`}
                      onClick={() =>
                        setParams((current) => ({
                          ...current,
                          [param.name]: param.kind === 'range' ? (context.range ?? '') : (context.cell ?? ''),
                        }))
                      }
                    >
                      선택 사용
                    </button>
                  )}
                </span>
                {param.kind === 'values-one-of' ? (
                  <select
                    className="field__input"
                    data-testid={`command-param-${param.name}`}
                    value={params[param.name] ?? ''}
                    onChange={(event) => setParams((current) => ({ ...current, [param.name]: event.target.value }))}
                  >
                    {(param.options ?? []).map((option) => (
                      <option key={option} value={option}>
                        {option === '' ? '(없음)' : option}
                      </option>
                    ))}
                  </select>
                ) : param.kind === 'sheet' ? (
                  <>
                    <input
                      className="field__input"
                      data-testid={`command-param-${param.name}`}
                      value={params[param.name] ?? ''}
                      placeholder={currentSheet}
                      list={`sheet-options-${param.name}`}
                      onChange={(event) => setParams((current) => ({ ...current, [param.name]: event.target.value }))}
                      onCompositionStart={ime.onCompositionStart}
                      onCompositionEnd={ime.onCompositionEnd}
                      onKeyDown={(event) => {
                        if (ime.shouldIgnoreKey(event)) return;
                        if (event.key === 'Enter') {
                          event.preventDefault();
                          run();
                        }
                      }}
                    />
                    <datalist id={`sheet-options-${param.name}`}>
                      {(context?.sheets ?? [currentSheet]).map((sheet) => (
                        <option key={sheet} value={sheet} />
                      ))}
                    </datalist>
                  </>
                ) : (
                  <input
                    className="field__input"
                    data-testid={`command-param-${param.name}`}
                    value={params[param.name] ?? ''}
                    placeholder={param.placeholder}
                    inputMode={param.kind === 'number' ? 'numeric' : 'text'}
                    aria-invalid={paramProblem(param, params[param.name] ?? '') !== null}
                    onChange={(event) => setParams((current) => ({ ...current, [param.name]: event.target.value }))}
                    onCompositionStart={ime.onCompositionStart}
                    onCompositionEnd={ime.onCompositionEnd}
                    onKeyDown={(event) => {
                      if (ime.shouldIgnoreKey(event)) return;
                      if (event.key === 'Enter') {
                        event.preventDefault();
                        run();
                      }
                    }}
                  />
                )}
                {paramProblem(param, params[param.name] ?? '') === null ? null : (
                  <span className="field__error">{paramProblem(param, params[param.name] ?? '')}</span>
                )}
              </label>
            ))}

            <button
              type="button"
              className="btn btn--primary"
              data-testid="command-run"
              disabled={busy || !supported || problems.length > 0}
              title={supported ? (problems[0] ?? undefined) : selected?.statusNote}
              onClick={run}
            >
              실행
            </button>
            <button type="button" className="btn" onClick={onClear} data-testid="command-clear">
              이력 지우기
            </button>
          </div>

          <p className="command__hint">{selected?.description}</p>
          {selected === undefined || selected.status === 'supported' ? null : (
            <p
              className={`command__status command__status--${selected.status}`}
              data-testid="command-status"
              data-status={selected.status}
            >
              <span className={`history__badge history__badge--${selected.status === 'partial' ? 'ok' : 'err'}`}>
                {STATUS_LABEL[selected.status]}
              </span>
              {selected.statusNote ?? '이 형식에서는 지원하지 않습니다.'}
            </p>
          )}

          <div className="command__grid">
            <ol className="history" data-testid="command-history" aria-label="명령 이력">
              {history.length === 0 ? <li className="history__empty">아직 실행한 명령이 없습니다.</li> : null}
              {history.map((result) => (
                <li key={result.id}>
                  <button
                    type="button"
                    className={`history__item${result.id === active?.id ? ' history__item--active' : ''}`}
                    onClick={() => onSelectResult(result.id)}
                    data-testid="command-history-item"
                    data-status={result.status}
                  >
                    <span className={`history__badge history__badge--${result.status}`}>
                      {result.status === 'ok' ? 'OK' : 'ERR'}
                    </span>
                    <span className="history__label">{result.label}</span>
                    <span className="history__time">{result.durationMs}ms</span>
                    <span className="history__summary">{result.summary}</span>
                  </button>
                </li>
              ))}
            </ol>

            <div className="command__result" data-testid="command-result">
              {active === undefined ? (
                <p className="card__hint">명령을 실행하면 결과 JSON이 여기에 쌓입니다.</p>
              ) : (
                <>
                  <div className="command__result-head">
                    <span className={`history__badge history__badge--${active.status}`}>
                      {active.status === 'ok' ? 'OK' : 'ERR'}
                    </span>
                    <code>{active.command}</code>
                    <span className="history__time">{active.durationMs}ms</span>
                    <span className="history__time" title={active.startedAt}>
                      {active.startedAt.slice(11, 19)}
                    </span>
                  </div>
                  <p className="command__summary">{active.summary}</p>
                  {active.warnings.length > 0 ? (
                    <ul className="command__warnings">
                      {active.warnings.map((warning) => (
                        <li key={warning}>{warning}</li>
                      ))}
                    </ul>
                  ) : null}
                  {active.error === undefined ? null : (
                    <p className="command__error">
                      {active.error.code}: {active.error.message}
                    </p>
                  )}
                  <pre className="command__json" data-testid="command-result-json">
                    {JSON.stringify(
                      {
                        id: active.id,
                        command: active.command,
                        status: active.status,
                        startedAt: active.startedAt,
                        finishedAt: active.finishedAt,
                        durationMs: active.durationMs,
                        summary: active.summary,
                        data: active.data,
                        warnings: active.warnings,
                        error: active.error ?? null,
                      },
                      null,
                      2,
                    )}
                  </pre>
                </>
              )}
            </div>
          </div>
        </div>
      )}
    </section>
  );
}
