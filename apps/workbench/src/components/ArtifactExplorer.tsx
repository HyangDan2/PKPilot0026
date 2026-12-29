import { useRef, useState, type DragEvent } from 'react';

import type { ArtifactRole, OfficeArtifact } from '../agent/artifact-client';
import type { ArtifactSessionHandle } from '../agent/artifact-session';
import { formatBytes } from '../lib/format';

type RoleFilter = 'all' | ArtifactRole;

const ROLE_LABEL: Readonly<Record<ArtifactRole, string>> = {
  source: '입력',
  target: '대상',
  output: '산출물',
};

const FILTER_OPTIONS: readonly { readonly id: RoleFilter; readonly label: string }[] = [
  { id: 'all', label: '전체' },
  { id: 'source', label: '입력' },
  { id: 'target', label: '대상' },
  { id: 'output', label: '산출물' },
];

const ACCEPTED_EXT = /\.(xlsx|docx|pptx)$/i;

function isSupportedOfficeFile(file: File): boolean {
  return ACCEPTED_EXT.test(file.name);
}

export interface ArtifactExplorerProps {
  readonly session: ArtifactSessionHandle;
  /** 현재 캔버스에 열린 파일명 (강조 표시용). */
  readonly activeFileName?: string | null;
  /** 아티팩트 카드를 눌러 캔버스에 연 직후 호출 (모바일 드로어 자동 닫힘 등). */
  readonly onOpened?: () => void;
}

/**
 * PC 사이드바 & 모바일 드로어 공용 멀티 아티팩트 탐색기.
 * `.xlsx` / `.docx` / `.pptx` 파일을 드래그·업로드·역할 전환·캔버스 열기·ZIP 저장한다.
 */
export function ArtifactExplorer({
  session,
  activeFileName,
  onOpened,
}: ArtifactExplorerProps): React.JSX.Element {
  const [filter, setFilter] = useState<RoleFilter>('all');
  const [dragOver, setDragOver] = useState(false);
  const dragDepthRef = useRef(0);
  const fileInputRef = useRef<HTMLInputElement>(null);

  const currentFileName = activeFileName ?? session.activeFileName;
  const visibleArtifacts =
    filter === 'all' ? session.artifacts : session.artifacts.filter((item) => item.role === filter);

  const handleDragEnter = (event: DragEvent<HTMLDivElement>): void => {
    event.preventDefault();
    event.stopPropagation();
    dragDepthRef.current += 1;
    if (!dragOver) setDragOver(true);
  };

  const handleDragOver = (event: DragEvent<HTMLDivElement>): void => {
    event.preventDefault();
    event.stopPropagation();
    if (event.dataTransfer) {
      event.dataTransfer.dropEffect = 'copy';
    }
  };

  const handleDragLeave = (event: DragEvent<HTMLDivElement>): void => {
    event.preventDefault();
    event.stopPropagation();
    dragDepthRef.current = Math.max(0, dragDepthRef.current - 1);
    if (dragDepthRef.current === 0) {
      setDragOver(false);
    }
  };

  const handleDrop = (event: DragEvent<HTMLDivElement>): void => {
    event.preventDefault();
    event.stopPropagation();
    dragDepthRef.current = 0;
    setDragOver(false);
    const dropped = Array.from(event.dataTransfer?.files ?? []).filter(isSupportedOfficeFile);
    if (dropped.length === 0) return;
    void session.uploadFiles(dropped);
  };

  const handleOpen = async (artifact: OfficeArtifact): Promise<void> => {
    const opened = await session.openInCanvas(artifact);
    if (opened) {
      onOpened?.();
    }
  };

  return (
    <div
      className={`artifact-explorer${dragOver ? ' artifact-explorer--dragover' : ''}`}
      data-testid="artifact-explorer"
      onDragEnter={handleDragEnter}
      onDragOver={handleDragOver}
      onDragLeave={handleDragLeave}
      onDrop={handleDrop}
    >
      <div className="artifact-explorer__head">
        <div className="artifact-explorer__title-row">
          <span className="artifact-explorer__title">멀티 아티팩트</span>
          <span className="artifact-explorer__badge" data-testid="artifact-count">
            {session.artifacts.length}
          </span>
        </div>
        <div className="artifact-explorer__actions">
          <button
            type="button"
            className="artifact-explorer__btn artifact-explorer__btn--primary"
            disabled={session.busy}
            onClick={() => fileInputRef.current?.click()}
            data-testid="artifact-add"
            title="XLSX · DOCX · PPTX 파일 추가"
          >
            + 추가
          </button>
          <input
            ref={fileInputRef}
            type="file"
            hidden
            multiple
            accept=".xlsx,.docx,.pptx"
            data-testid="artifact-file-input"
            onChange={(event) => {
              const files = event.target.files;
              void session.uploadFiles(files);
              event.target.value = '';
            }}
          />
          <button
            type="button"
            className="artifact-explorer__btn"
            disabled={session.busy}
            onClick={() => void session.syncActive()}
            data-testid="artifact-sync-active"
            title="현재 캔버스 문서를 세션에 올리기"
          >
            현재 문서
          </button>
          {session.artifacts.length >= 2 ? (
            <button
              type="button"
              className="artifact-explorer__btn"
              disabled={session.busy}
              onClick={() => void session.downloadAllZip()}
              data-testid="artifact-download-zip"
              title="모든 아티팩트를 ZIP으로 묶어 다운로드"
            >
              ZIP
            </button>
          ) : null}
          <button
            type="button"
            className="artifact-explorer__btn artifact-explorer__btn--icon"
            disabled={session.busy}
            onClick={() => void session.refresh(false)}
            data-testid="artifact-refresh"
            aria-label="아티팩트 목록 새로고침"
            title="새로고침"
          >
            ↻
          </button>
        </div>
      </div>

      {session.artifacts.length > 0 ? (
        <div className="artifact-explorer__filters" role="tablist" aria-label="아티팩트 역할 필터">
          {FILTER_OPTIONS.map((option) => (
            <button
              key={option.id}
              type="button"
              role="tab"
              aria-selected={filter === option.id}
              className={`artifact-filter${filter === option.id ? ' artifact-filter--active' : ''}`}
              onClick={() => setFilter(option.id)}
              data-testid={`artifact-filter-${option.id}`}
            >
              {option.label}
            </button>
          ))}
        </div>
      ) : null}

      {session.offline ? (
        <p className="artifact-explorer__notice" role="status" data-testid="artifact-offline">
          아티팩트 서버에 연결할 수 없습니다. 로컬 문서 편집은 계속할 수 있습니다.
        </p>
      ) : null}

      {session.error !== '' ? (
        <p className="artifact-explorer__error" role="alert" data-testid="artifact-error">
          {session.error}
        </p>
      ) : null}

      {session.artifacts.length === 0 ? (
        <div className="artifact-explorer__empty" data-testid="artifact-empty">
          <p className="artifact-explorer__empty-text">
            XLSX · DOCX · PPTX 파일을 드래그하거나 추가해 크로스 작업을 시작하세요.
          </p>
        </div>
      ) : visibleArtifacts.length === 0 ? (
        <div className="artifact-explorer__empty" data-testid="artifact-empty-filtered">
          <p className="artifact-explorer__empty-text">선택한 역할의 아티팩트가 없습니다.</p>
        </div>
      ) : (
        <ul className="artifact-explorer__list" data-testid="artifact-list">
          {visibleArtifacts.map((artifact) => {
            const isActive = currentFileName !== null && currentFileName === artifact.name;
            return (
              <li
                key={artifact.artifactId}
                className={`artifact-card${isActive ? ' artifact-card--active' : ''}`}
                data-role={artifact.role}
                data-testid={`artifact-card-${artifact.artifactId}`}
              >
                <button
                  type="button"
                  className="artifact-card__main"
                  disabled={session.busy}
                  onClick={() => void handleOpen(artifact)}
                  title={`${artifact.name} — 클릭하여 캔버스에서 열기`}
                  data-testid={`artifact-open-${artifact.artifactId}`}
                >
                  <span className={`artifact-card__kind artifact-card__kind--${artifact.kind}`}>
                    {artifact.kind.toUpperCase()}
                  </span>
                  <span className="artifact-card__info">
                    <span className="artifact-card__name" title={artifact.name}>
                      {artifact.name}
                    </span>
                    <span className="artifact-card__meta">{formatBytes(artifact.sizeBytes)}</span>
                  </span>
                </button>
                <div className="artifact-card__ops">
                  {artifact.role === 'output' ? (
                    <span
                      className="artifact-card__role artifact-card__role--output"
                      title="에이전트가 생성한 산출물"
                    >
                      {ROLE_LABEL.output}
                    </span>
                  ) : (
                    <button
                      type="button"
                      className={`artifact-card__role artifact-card__role--${artifact.role}`}
                      disabled={session.busy}
                      onClick={() => void session.toggleRole(artifact)}
                      title="클릭하여 입력/대상 역할 전환"
                      data-testid={`artifact-role-${artifact.artifactId}`}
                    >
                      {ROLE_LABEL[artifact.role]}
                    </button>
                  )}
                  <button
                    type="button"
                    className="artifact-card__op"
                    disabled={session.busy}
                    onClick={() => void session.downloadOne(artifact)}
                    title="파일 다운로드"
                    data-testid={`artifact-download-${artifact.artifactId}`}
                  >
                    저장
                  </button>
                  <button
                    type="button"
                    className="artifact-card__op artifact-card__op--remove"
                    disabled={session.busy}
                    onClick={() => void session.remove(artifact)}
                    aria-label={`${artifact.name} 삭제`}
                    title="목록에서 제거"
                    data-testid={`artifact-remove-${artifact.artifactId}`}
                  >
                    ✕
                  </button>
                </div>
              </li>
            );
          })}
        </ul>
      )}
    </div>
  );
}
