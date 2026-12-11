import { useMemo, useState } from 'react';

import type { OfficeDocument, OfficeRunView } from '../lib/office';
import { formatBytes } from '../lib/format';

interface OfficeDocumentViewProps {
  readonly doc: OfficeDocument;
  readonly groupIndex: number;
  readonly onSelectGroup: (index: number) => void;
  readonly onEditRun: (run: OfficeRunView, text: string) => Promise<string | null>;
  readonly sourceBytes: number;
  readonly dirty: boolean;
}

/**
 * PPTX·DOCX 화면 — Pickle A 엔진의 인벤토리와 텍스트 런 편집을 그대로 노출한다.
 * 편집은 런 단위 외과적 치환이며, 바뀐 파트 밖은 바이트 동일이다.
 */
export function OfficeDocumentView({
  doc,
  groupIndex,
  onSelectGroup,
  onEditRun,
  sourceBytes,
  dirty,
}: OfficeDocumentViewProps): React.JSX.Element {
  const groups = useMemo(() => doc.groups(), [doc]);
  const runs = useMemo(() => doc.runs(groupIndex), [doc, groupIndex]);
  // A1 인벤토리(도형·표)를 현재 구역 기준으로 보여 준다 — 탐색기의 하위 트리.
  const shapes = useMemo(
    () =>
      doc.inventory.objects
        .filter((entry) => entry.object.kind === 'shape' || entry.object.kind === 'table')
        .filter((entry) => Number(entry.object.locator['slideIndex'] ?? -1) === groupIndex && groupIndex > 0)
        .slice(0, 40),
    [doc, groupIndex],
  );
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

  const inventory = doc.inventory;
  const objectCounts = inventory.objects.reduce<Record<string, number>>((counts, entry) => {
    const kind = entry.object.kind;
    counts[kind] = (counts[kind] ?? 0) + 1;
    return counts;
  }, {});

  return (
    <div className="office" data-testid="office-view" data-kind={doc.kind}>
      <aside className="office__groups panel" aria-label="슬라이드/구역">
        <div className="panel__head">
          <span>{doc.kind === 'pptx' ? '슬라이드' : '구역'}</span>
          <span className="panel__count">{groups.length}개</span>
        </div>
        <div className="panel__body">
          <ul className="tree">
            {groups.map((group) => (
              <li key={group.partName}>
                <button
                  type="button"
                  className="tree__item"
                  aria-current={group.index === groupIndex}
                  onClick={() => onSelectGroup(group.index)}
                  data-testid={`office-group-${group.index}`}
                >
                  <span className="tree__dot" aria-hidden="true" />
                  <span className="office__group-label">
                    {group.label}
                    <span className="office__group-part">{group.partName}</span>
                  </span>
                  <span className="tree__meta">{group.runCount}런</span>
                </button>
              </li>
            ))}
          </ul>
          {shapes.length === 0 ? null : (
            <ul className="tree" aria-label="도형" data-testid="office-shapes">
              <li className="tree__group">도형 · 표</li>
              {shapes.map((entry) => (
                <li key={`${entry.object.partName}:${String(entry.object.locator['shapeId'] ?? '')}`}>
                  <span className="tree__item tree__item--static">
                    <span className="tree__dot" aria-hidden="true" />
                    <span className="office__group-label">
                      {entry.object.kind === 'table' ? '표' : '도형'} {String(entry.object.locator['shapeId'] ?? '')}
                      <span className="office__group-part">{entry.text ?? ''}</span>
                    </span>
                  </span>
                </li>
              ))}
            </ul>
          )}
        </div>
      </aside>

      <section className="office__runs panel" aria-label="텍스트 런">
        <div className="panel__head">
          <span>텍스트 런</span>
          <span className="panel__count">
            {runs.length}개 · Enter로 적용
          </span>
        </div>
        <div className="panel__body office__body">
          {runs.length === 0 ? (
            <p className="card__hint">이 구역에는 편집 가능한 텍스트 런이 없습니다.</p>
          ) : (
            <table className="runs" data-testid="office-runs">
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
                  <tr key={`${groupIndex}:${index}:${run.key}`} data-testid="office-run">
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
      </section>

      <aside className="office__meta panel" aria-label="문서 정보">
        <div className="panel__head">
          <span>문서</span>
          <span className="panel__count">{doc.kind.toUpperCase()}</span>
        </div>
        <div className="panel__body">
          <div className="inspect">
            <section className="card" aria-label="정체성">
              <h2 className="card__title">정체성</h2>
              <dl className="kv">
                <dt>파일</dt>
                <dd>{doc.fileName}</dd>
                <dt>documentId</dt>
                <dd data-testid="office-document-id"><code>{doc.identity.documentId}</code></dd>
                <dt>리비전</dt>
                <dd data-testid="office-revision"><code>{doc.revision()}</code></dd>
                <dt>크기</dt>
                <dd>{formatBytes(sourceBytes)}</dd>
                <dt>상태</dt>
                <dd data-testid="office-dirty">{dirty ? '편집됨' : '원본'}</dd>
              </dl>
            </section>

            <section className="card" aria-label="패키지 검증">
              <h2 className="card__title">패키지</h2>
              <dl className="kv">
                <dt>파트</dt>
                <dd>
                  {inventory.validation.stats.parts}개 (XML {inventory.validation.stats.xmlParts} · 이진{' '}
                  {inventory.validation.stats.binaryParts})
                </dd>
                <dt>관계</dt>
                <dd>
                  {inventory.validation.stats.relationships}개 · 외부{' '}
                  {inventory.validation.stats.externalRelationships}
                </dd>
                <dt>검증</dt>
                <dd data-testid="office-validation">
                  {inventory.validation.ok ? '구조 정상' : `오류 ${inventory.validation.errors.length}건`}
                </dd>
              </dl>
            </section>

            <section className="card" aria-label="객체 인벤토리">
              <h2 className="card__title">객체</h2>
              <dl className="kv" data-testid="office-objects">
                <dt>전체</dt>
                <dd>{inventory.objects.length}개</dd>
                {Object.entries(objectCounts).map(([kind, count]) => (
                  <span key={kind} style={{ display: 'contents' }}>
                    <dt>{kind}</dt>
                    <dd>{count}</dd>
                  </span>
                ))}
              </dl>
            </section>

            <section className="card" aria-label="미지원 기능">
              <h2 className="card__title">미지원 기능</h2>
              {inventory.unsupported.length === 0 ? (
                <p className="card__hint">보고할 미지원 기능이 없습니다.</p>
              ) : (
                <ul className="gate-list">
                  {inventory.unsupported.map((entry) => (
                    <li key={`${entry.feature}:${entry.partName ?? ''}`} className="gate-list__item">
                      <span className="gate-list__id">{entry.action}</span>
                      {entry.feature}
                    </li>
                  ))}
                </ul>
              )}
            </section>

            <section className="card" aria-label="엔진">
              <h2 className="card__title">엔진</h2>
              <dl className="kv">
                <dt>모듈</dt>
                <dd><code>@pkpilot0026/{doc.kind}</code></dd>
                <dt>편집</dt>
                <dd>텍스트 런 외과적 치환</dd>
                <dt>보존</dt>
                <dd>바뀐 파트 밖은 바이트 동일</dd>
              </dl>
            </section>
          </div>
        </div>
      </aside>
    </div>
  );
}
