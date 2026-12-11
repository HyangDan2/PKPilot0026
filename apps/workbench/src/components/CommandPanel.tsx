import { useMemo, useState } from 'react';

import { COMMAND_SPECS } from '@pkpilot0026/xlsx';
import type { CommandResult, CommandSpec } from '@pkpilot0026/xlsx';

interface CommandPanelProps {
  readonly specs: readonly CommandSpec[];
  readonly currentSheet: string;
  readonly history: readonly CommandResult[];
  readonly activeResultId: string | null;
  readonly onSelectResult: (id: string) => void;
  readonly onRun: (name: string, args: Record<string, string>) => Promise<void>;
  readonly onClear: () => void;
  readonly busy: boolean;
}

function initialParams(spec: CommandSpec, currentSheet: string): Record<string, string> {
  const values: Record<string, string> = {};
  for (const param of spec.params) {
    values[param.name] = param.kind === 'sheet' ? currentSheet : (param.defaultValue ?? '');
  }
  return values;
}

/**
 * 명령 실행·이력 패널 (B105·B107).
 * 각 실행 결과는 `CommandResult`(id·status·duration·summary·data·warnings)로 남는다.
 */
export function CommandPanel({
  specs,
  currentSheet,
  history,
  activeResultId,
  onSelectResult,
  onRun,
  onClear,
  busy,
}: CommandPanelProps): React.JSX.Element {
  const [selectedName, setSelectedName] = useState('list-sheets');
  const spec = useMemo(() => specs.find((candidate) => candidate.name === selectedName) ?? specs[0], [selectedName, specs]);
  const [params, setParams] = useState<Record<string, string>>(() => (spec === undefined ? {} : initialParams(spec, currentSheet)));

  const active = history.find((result) => result.id === activeResultId) ?? history[0];

  const changeCommand = (name: string): void => {
    setSelectedName(name);
    const next = specs.find((candidate) => candidate.name === name);
    setParams(next === undefined ? {} : initialParams(next, currentSheet));
  };

  return (
    <section className="panel panel--command" aria-label="명령 실행" data-testid="command-panel">
      <div className="panel__head">
        <span>명령 실행 · 이력</span>
        <span className="panel__count">{history.length}건</span>
      </div>
      <div className="command">
        <div className="command__form" role="form" aria-label="명령 선택">
          <label className="field">
            <span className="field__label">명령</span>
            <select
              className="field__input"
              data-testid="command-select"
              value={spec?.name ?? ''}
              onChange={(event) => changeCommand(event.target.value)}
            >
              {specs.map((candidate) => (
                <option key={candidate.name} value={candidate.name}>
                  {candidate.label} ({candidate.name})
                </option>
              ))}
            </select>
          </label>

          {spec?.params.map((param) => (
            <label className="field" key={param.name}>
              <span className="field__label">{param.label}</span>
              <input
                className="field__input"
                data-testid={`command-param-${param.name}`}
                value={params[param.name] ?? ''}
                placeholder={param.placeholder}
                inputMode={param.kind === 'number' ? 'numeric' : 'text'}
                onChange={(event) => setParams((current) => ({ ...current, [param.name]: event.target.value }))}
                onKeyDown={(event) => {
                  if (event.key === 'Enter' && spec !== undefined) {
                    event.preventDefault();
                    void onRun(spec.name, { ...params });
                  }
                }}
              />
            </label>
          ))}

          <button
            type="button"
            className="btn btn--primary"
            data-testid="command-run"
            disabled={busy || spec === undefined}
            onClick={() => {
              if (spec !== undefined) void onRun(spec.name, { ...params });
            }}
          >
            실행
          </button>
          <button type="button" className="btn" onClick={onClear} data-testid="command-clear">
            이력 지우기
          </button>
        </div>

        <p className="command__hint">{spec?.description}</p>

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
    </section>
  );
}

export { COMMAND_SPECS };
