import { useState } from 'react';

import type { OfficeRunView } from '../lib/office';

interface OfficeDocumentViewProps {
  readonly doc: import('../lib/office').OfficeDocument;
  readonly groupIndex: number;
  readonly onSelectGroup: (index: number) => void;
  readonly onEditRun: (run: OfficeRunView, text: string) => Promise<string | null>;
  readonly sourceBytes: number;
  readonly dirty: boolean;
  readonly selectedRunKey: string | null;
  readonly dragging: boolean;
  readonly onDragOver: (event: React.DragEvent<HTMLElement>) => void;
  readonly onDragLeave: () => void;
  readonly onDrop: (event: React.DragEvent<HTMLElement>) => void;
}

/**
 * PPTX·DOCX 가운데 화면 — 구역 탭 + 텍스트 런 표 (B108 · WO-0002 탐색기 연계).
 * 객체 계층·속성은 왼쪽 공통 탐색기(B205)와 오른쪽 공통 검사기(B206)가 맡는다.
 */
export function OfficeDocumentView({
  doc,
  groupIndex,
  onSelectGroup,
  onEditRun,
  sourceBytes,
  dirty,
  selectedRunKey,
  dragging,
  onDragOver,
  onDragLeave,
  onDrop,
}: OfficeDocumentViewProps): React.JSX.Element {
  // 편집 후 엔진 상태가 바뀌므로 캐시하지 않는다(슬라이드 추가·삭제가 즉시 보여야 한다).
  const groups = doc.groups();
  const runs = doc.runs(groupIndex);
  const [drafts, setDrafts] = useState<Record<string, string>>({});
  const [applied, setApplied] = useState<Record<string, string>>({});
  const [errors, setErrors] = useState<Record<string, string>>({});
  const [busyKey, setBusyKey] = useState<string | null>(null);

  const apply = async (run: OfficeRunView): Promise<void> => {
    const next = drafts[run.key] ?? run.text;
    if (next === run.text) {
      setDrafts((current) => ({ ...current, [run.key]: run.text }));
      setErrors((current) => ({ ...current, [run.key]: '' }));
      return;
    }
    setBusyKey(run.key);
    const error = await onEditRun(run, next);
    setBusyKey(null);
    if (error === null) {
      setApplied((current) => ({ ...current, [run.key]: next }));
      setDrafts((current) => ({ ...current, [run.key]: next }));
      setErrors((current) => ({ ...current, [run.key]: '' }));
    } else {
      setErrors((current) => ({ ...current, [run.key]: error }));
    }
  };

  return (
    <section
      className={`panel panel--preview office${dragging ? ' sheet--dragging' : ''}`}
      aria-label="문서 미리보기"
      data-testid="pane-preview"
      data-kind={doc.kind}
      onDragOver={onDragOver}
      onDragLeave={onDragLeave}
      onDrop={onDrop}
    >
      <div className="sheet__bar" role="tablist" aria-label={doc.kind === 'pptx' ? '슬라이드' : '구역'}>
        {groups.map((group) => (
          <button
            key={group.partName}
            type="button"
            role="tab"
            className="sheet__tab"
            aria-selected={group.index === groupIndex}
            onClick={() => onSelectGroup(group.index)}
            data-testid={`office-group-${group.index}`}
          >
            <span className="sheet__tab-dot" aria-hidden="true" />
            {group.label}
            <span className="tree__meta">{group.runCount}런</span>
          </button>
        ))}
      </div>

      <div className="office__runs" data-testid="office-runs">
        <div className="panel__head">
          <span>텍스트 런</span>
          <span className="panel__count">{runs.length}개 · Enter로 적용</span>
        </div>
        <div className="office__body">
          {runs.length === 0 ? (
            <p className="card__hint">이 구역에는 편집 가능한 텍스트 런이 없습니다.</p>
          ) : (
            <table className="runs">
              <thead>
                <tr>
                  <th>#</th>
                  <th>주소</th>
                  <th>텍스트</th>
                  <th aria-label="적용" />
                </tr>
              </thead>
              <tbody key={groupIndex}>
                {runs.map((run, index) => (
                  <tr
                    key={`${groupIndex}:${index}:${run.key}`}
                    data-testid="office-run"
                    data-selected={run.key === selectedRunKey}
                    className={run.key === selectedRunKey ? 'runs__row--selected' : undefined}
                  >
                    <td className="runs__index">{index + 1}</td>
                    <td className="runs__addr">
                      {run.shapeId === undefined ? '' : `shape ${run.shapeId} · `}
                      {`p${run.paragraphIndex + 1}/r${run.runIndex + 1}`}
                    </td>
                    <td>
                      <input
                        className="runs__input"
                        data-testid="office-run-input"
                        value={drafts[run.key] ?? applied[run.key] ?? run.text}
                        onChange={(event) => setDrafts((current) => ({ ...current, [run.key]: event.target.value }))}
                        onKeyDown={(event) => {
                          if (event.key === 'Enter') {
                            event.preventDefault();
                            void apply(run);
                          }
                        }}
                        aria-label={`런 ${index + 1} 텍스트`}
                      />
                      {errors[run.key] ? <span className="runs__error">{errors[run.key]}</span> : null}
                    </td>
                    <td>
                      <button
                        type="button"
                        className="btn btn--tiny"
                        disabled={busyKey === run.key}
                        onClick={() => void apply(run)}
                        data-testid="office-run-apply"
                      >
                        적용
                      </button>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          )}
        </div>
      </div>

      <div className="office__footer">
        <span className="chip">{doc.kind.toUpperCase()}</span>
        <span className="chip">{(sourceBytes / 1024).toFixed(1)} kB</span>
        <span className="chip" data-testid="office-dirty">{dirty ? '편집됨' : '원본'}</span>
        <span className="chip chip--wide" data-testid="office-document-id">{doc.identity.documentId}</span>
        <span className="chip chip--wide" data-testid="office-revision">{doc.revision().slice(0, 26)}…</span>
        <span className="chip" data-testid="office-validation">
          {doc.inventory.validation.ok ? '구조 정상' : `오류 ${doc.inventory.validation.errors.length}`}
        </span>
      </div>
    </section>
  );
}
