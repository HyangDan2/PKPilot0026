import { useMemo, useState } from 'react';

import type { CommandResult } from '@pkpilot0026/xlsx';

import type { PanelCommand, PanelFormat } from '../lib/commands';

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
}

function initialParams(command: PanelCommand, currentSheet: string): Record<string, string> {
  const values: Record<string, string> = {};
  for (const param of command.params) {
    values[param.name] = param.kind === 'sheet' ? currentSheet : (param.defaultValue ?? '');
  }
  return values;
}

const STATUS_LABEL: Readonly<Record<PanelCommand['status'], string>> = {
  supported: '지원',
  partial: '부분',
  unsupported: '미지원',
};

/**
 * 형식 인식 명령 패널 (B207).
 * 현재 문서 형식의 명령만 보여 주고, 미지원 명령은 이유와 함께 실행을 막는다.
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
}: CommandPanelProps): React.JSX.Element {
  const [selectedName, setSelectedName] = useState(commands[0]?.name ?? '');
  const selected = useMemo(
    () => commands.find((candidate) => candidate.name === selectedName) ?? commands[0],
    [commands, selectedName],
  );
  const [params, setParams] = useState<Record<string, string>>(() =>
    selected === undefined ? {} : initialParams(selected, currentSheet),
  );

  const active = history.find((result) => result.id === activeResultId) ?? history[0];
  const supported = selected !== undefined && selected.status !== 'unsupported';

  const changeCommand = (name: string): void => {
    setSelectedName(name);
    const next = commands.find((candidate) => candidate.name === name);
    setParams(next === undefined ? {} : initialParams(next, currentSheet));
  };

  const run = (): void => {
    if (selected === undefined || !supported) return;
    void onRun(selected.name, { ...params });
  };

  return (
    <section className="panel panel--command" aria-label="명령 실행" data-testid="command-panel" data-format={format}>
      <div className="panel__head">
        <span>명령 실행 · 이력</span>
        <span className="panel__count">{commands.length}개 · {history.length}건 실행</span>
      </div>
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
              <span className="field__label">{param.label}</span>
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
              ) : (
                <input
                  className="field__input"
                  data-testid={`command-param-${param.name}`}
                  value={params[param.name] ?? ''}
                  placeholder={param.placeholder}
                  inputMode={param.kind === 'number' ? 'numeric' : 'text'}
                  onChange={(event) => setParams((current) => ({ ...current, [param.name]: event.target.value }))}
                  onKeyDown={(event) => {
                    if (event.key === 'Enter') {
                      event.preventDefault();
                      run();
                    }
                  }}
                />
              )}
            </label>
          ))}

          <button
            type="button"
            className="btn btn--primary"
            data-testid="command-run"
            disabled={busy || !supported}
            title={supported ? undefined : selected?.statusNote}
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
