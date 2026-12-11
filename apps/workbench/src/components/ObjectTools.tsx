import { useMemo, useState } from 'react';

import type { InspectTarget } from '../lib/inspect';
import type { ToolAction, ToolFile } from '../lib/object-tools';

export interface ToolRunResult {
  readonly ok: boolean;
  readonly summary: string;
  readonly data: unknown;
}

interface ObjectToolsProps {
  readonly target: InspectTarget | null;
  readonly tools: readonly ToolAction[];
  readonly busy: boolean;
  readonly onRun: (action: ToolAction, values: Record<string, string>, file: ToolFile | null) => Promise<ToolRunResult>;
}

function initialValues(action: ToolAction): Record<string, string> {
  const values: Record<string, string> = {};
  for (const field of action.fields) values[field.name] = field.defaultValue ?? '';
  return values;
}

async function readFileBase64(file: File): Promise<ToolFile> {
  const bytes = new Uint8Array(await file.arrayBuffer());
  let binary = '';
  for (let index = 0; index < bytes.length; index += 1) binary += String.fromCharCode(bytes[index] ?? 0);
  return { name: file.name, base64: btoa(binary) };
}

/**
 * 선택 객체 도구 패널 (B208) — 엔진 계약 함수 28종을 실행한다.
 * 결과의 changedParts·unsupported를 그대로 보여 준다.
 */
export function ObjectTools({ target, tools, busy, onRun }: ObjectToolsProps): React.JSX.Element | null {
  const [selectedId, setSelectedId] = useState<string>(tools[0]?.id ?? '');
  const action = useMemo(() => tools.find((tool) => tool.id === selectedId) ?? tools[0], [selectedId, tools]);
  const [values, setValues] = useState<Record<string, string>>(() => (action === undefined ? {} : initialValues(action)));
  const [file, setFile] = useState<ToolFile | null>(null);
  const [result, setResult] = useState<ToolRunResult | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [running, setRunning] = useState(false);

  if (target === null || tools[0] === undefined) return null;

  const choose = (id: string): void => {
    setSelectedId(id);
    const next = tools.find((tool) => tool.id === id);
    setValues(next === undefined ? {} : initialValues(next));
    setFile(null);
    setResult(null);
    setError(null);
  };

  const run = async (): Promise<void> => {
    if (action === undefined) return;
    setRunning(true);
    setError(null);
    try {
      const outcome = await onRun(action, values, file);
      setResult(outcome);
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : String(cause));
    } finally {
      setRunning(false);
    }
  };

  return (
    <section className="object-tools" data-testid="object-tools" aria-label="객체 도구">
      <div className="panel__head">
        <span>객체 도구</span>
        <span className="panel__count">{tools.length}개 · {target.format.toUpperCase()}</span>
      </div>
      <div className="object-tools__body">
        <div className="object-tools__form">
          <label className="field">
            <span className="field__label">동작</span>
            <select
              className="field__input"
              data-testid="tool-select"
              value={action?.id ?? ''}
              onChange={(event) => choose(event.target.value)}
            >
              {tools.map((tool) => (
                <option key={tool.id} value={tool.id}>
                  {tool.label} ({tool.functionId})
                </option>
              ))}
            </select>
          </label>

          {action?.fields.map((field) => (
            <label className="field" key={field.name}>
              <span className="field__label">{field.label}</span>
              {field.kind === 'textarea' ? (
                <textarea
                  className="field__input"
                  data-testid={`tool-field-${field.name}`}
                  rows={2}
                  value={values[field.name] ?? ''}
                  placeholder={field.placeholder}
                  onChange={(event) => setValues((current) => ({ ...current, [field.name]: event.target.value }))}
                />
              ) : field.kind === 'file' ? (
                <input
                  className="field__input"
                  data-testid={`tool-field-${field.name}`}
                  type="file"
                  accept="image/png,image/jpeg,image/gif,image/webp,image/bmp"
                  onChange={(event) => {
                    const chosen = event.target.files?.[0];
                    if (chosen === undefined) return;
                    void readFileBase64(chosen).then(setFile);
                  }}
                />
              ) : (
                <input
                  className="field__input"
                  data-testid={`tool-field-${field.name}`}
                  value={values[field.name] ?? ''}
                  placeholder={field.placeholder}
                  inputMode={field.kind === 'number' ? 'decimal' : 'text'}
                  onChange={(event) => setValues((current) => ({ ...current, [field.name]: event.target.value }))}
                />
              )}
              {field.help === undefined ? null : <span className="field__hint">{field.help}</span>}
            </label>
          ))}

          <button
            type="button"
            className="btn btn--primary"
            data-testid="tool-run"
            disabled={busy || running || action === undefined}
            onClick={() => void run()}
          >
            실행
          </button>
        </div>
        <p className="command__hint">{action?.description}</p>
        {error === null ? null : <p className="command__error" data-testid="tool-error">{error}</p>}
        {result === null ? null : (
          <div className={`object-tools__result${result.ok ? '' : ' object-tools__result--error'}`} data-testid="tool-result">
            <span className={`history__badge history__badge--${result.ok ? 'ok' : 'err'}`}>{result.ok ? 'OK' : 'ERR'}</span>
            <span>{result.summary}</span>
            <pre className="command__json">{JSON.stringify(result.data, null, 2)}</pre>
          </div>
        )}
      </div>
    </section>
  );
}
