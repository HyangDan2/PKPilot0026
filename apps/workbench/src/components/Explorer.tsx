import { useEffect, useRef, useState } from 'react';

import type { FileInfo } from '../App';
import { useArtifactSession } from '../agent/artifact-session';
import type { DocumentHostRef } from '../lib/document-host';
import { formatBytes } from '../lib/format';
import type { OutlineItem } from '../lib/outline';
import type { TreeNode } from '../lib/tree';
import type { UiMode } from '../lib/ui-mode';
import { useFocusTrap } from '../lib/use-focus-trap';
import { ArtifactExplorer } from './ArtifactExplorer';
import { Icon } from './Icon';

export interface SheetActions {
  readonly onAdd: () => void;
  readonly onDuplicate: () => void;
  readonly onDelete: () => void;
  readonly onRename: (name: string) => void;
  /** R1.2 H-3 — `xlsx.styles.compact`(미사용 스타일 정리). */
  readonly onCompactStyles?: () => void;
}

interface ExplorerProps {
  readonly tree: readonly TreeNode[];
  readonly selectedId: string | null;
  readonly onSelect: (node: TreeNode) => void;
  readonly fileName: string;
  readonly fileInfo: FileInfo | null;
  readonly dirty: boolean;
  readonly format: string;
  readonly activeSheetName?: string;
  readonly sheetActions?: SheetActions;
  readonly mode: UiMode;
  /** 일반 모드의 단순 문서 목록(시트·슬라이드·구역). */
  readonly outline: readonly OutlineItem[];
  readonly onOutlineSelect: (index: number) => void;
  /** 데스크톱에서 아이콘 레일로 접힌 상태. */
  readonly collapsed: boolean;
  readonly onCollapse: () => void;
  readonly onExpand: () => void;
  /** 모바일 드로어로 열린 상태 — Esc·포커스 트랩이 켜진다. */
  readonly drawerOpen: boolean;
  readonly onCloseDrawer: () => void;
  /** 서버 모드에서만 전달되는 문서 호스트 참조 — 있으면 멀티 아티팩트 탐색기를 활성화한다. */
  readonly hostRef?: DocumentHostRef;
}

const KIND_ICON: Readonly<Record<string, string>> = {
  workbook: '▦',
  sheet: '▤',
  range: '▭',
  cell: 'ƒ',
  merge: '⬚',
  part: '◫',
  group: '▸',
  slide: '▢',
  shape: '◇',
  table: '▥',
  picture: '▨',
  chart: '◔',
  paragraph: '¶',
  run: 'T',
  image: '▨',
};

function NodeList({
  nodes,
  depth,
  selectedId,
  collapsed,
  onToggle,
  onSelect,
}: {
  readonly nodes: readonly TreeNode[];
  readonly depth: number;
  readonly selectedId: string | null;
  readonly collapsed: ReadonlySet<string>;
  readonly onToggle: (id: string) => void;
  readonly onSelect: (node: TreeNode) => void;
}): React.JSX.Element {
  return (
    <ul className="tree" role={depth === 0 ? 'tree' : 'group'}>
      {nodes.map((node) => {
        const hasChildren = (node.children?.length ?? 0) > 0;
        const isCollapsed = collapsed.has(node.id);
        return (
          <li key={node.id}>
            <button
              type="button"
              className="tree__item"
              aria-current={node.id === selectedId}
              aria-expanded={hasChildren ? !isCollapsed : undefined}
              data-testid={`tree-node-${node.kind}`}
              data-node-id={node.id}
              onClick={() => {
                if (hasChildren) onToggle(node.id);
                onSelect(node);
              }}
              title={node.id}
            >
              <span className="tree__dot" aria-hidden="true">
                {hasChildren ? (isCollapsed ? '+' : '−') : (KIND_ICON[node.kind] ?? '·')}
              </span>
              <span className="tree__label">{node.label}</span>
              {node.ref === undefined ? null : (
                <span className="tag tag--ref" title={node.ref} data-testid="tree-ref">
                  pkref
                </span>
              )}
              {node.meta === undefined ? null : <span className="tree__meta">{node.meta}</span>}
            </button>
            {node.hint === undefined ? null : <span className="tree__hint">{node.hint}</span>}
            {hasChildren && !isCollapsed ? (
              <NodeList
                nodes={node.children ?? []}
                depth={depth + 1}
                selectedId={selectedId}
                collapsed={collapsed}
                onToggle={onToggle}
                onSelect={onSelect}
              />
            ) : null}
          </li>
        );
      })}
    </ul>
  );
}

/**
 * 문서 탐색기 (B205) + 접이식 아이콘 레일 (WO-UI-0001 Phase 2 요구사항 2·3).
 *
 * 일반 모드는 **시트·슬라이드·구역 이름**만 나열하고, 개발자 모드에서만 OPC 파트·pkref·런
 * 주소가 있는 트리를 보여 준다. 모바일에서는 드로어로 열리며 Esc·포커스 트랩이 동작한다.
 */
export function Explorer({
  tree,
  selectedId,
  onSelect,
  fileName,
  fileInfo,
  dirty,
  format,
  activeSheetName,
  sheetActions,
  mode,
  outline,
  onOutlineSelect,
  collapsed,
  onCollapse,
  onExpand,
  drawerOpen,
  onCloseDrawer,
  hostRef,
}: ExplorerProps): React.JSX.Element {
  const [collapsedNodes, setCollapsedNodes] = useState<ReadonlySet<string>>(new Set());
  const [renaming, setRenaming] = useState(false);
  const [renameValue, setRenameValue] = useState('');
  const artifactSession = useArtifactSession(hostRef);
  const [activeTab, setActiveTab] = useState<'artifacts' | 'structure'>(() =>
    artifactSession.artifacts.length > 0 ? 'artifacts' : 'structure',
  );
  const userSelectedTabRef = useRef(false);
  const prevCountRef = useRef(artifactSession.artifacts.length);
  const panelRef = useRef<HTMLElement>(null);
  useFocusTrap(panelRef, drawerOpen, onCloseDrawer);

  useEffect(() => {
    const prevCount = prevCountRef.current;
    const nextCount = artifactSession.artifacts.length;
    prevCountRef.current = nextCount;
    if (prevCount === 0 && nextCount > 0 && !userSelectedTabRef.current) {
      setActiveTab('artifacts');
    }
  }, [artifactSession.artifacts.length]);

  const toggle = (id: string): void => {
    setCollapsedNodes((current) => {
      const next = new Set(current);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  if (collapsed) {
    return (
      <aside className="panel panel--rail" aria-label="탐색기 (접힘)" data-testid="pane-explorer-rail">
        <button
          type="button"
          className="rail__btn"
          onClick={onExpand}
          aria-label="문서 구조 열기"
          title="문서 구조 열기"
          data-testid="panel-expand-explorer"
        >
          <Icon name="menu" size={18} />
        </button>
        <span className={`rail__dot${dirty ? ' rail__dot--dirty' : ''}`} aria-hidden="true" />
      </aside>
    );
  }

  const showArtifactsTab = artifactSession.enabled && activeTab === 'artifacts';
  const developer = mode === 'developer';
  const formatLabel = developer
    ? format
    : format === 'XLSX'
      ? '스프레드시트'
      : format === 'PPTX'
        ? '프레젠테이션'
        : format === 'DOCX'
          ? '문서'
          : format;

  return (
    <section
      className="panel panel--explorer"
      aria-label={artifactSession.enabled ? '탐색기' : '문서 구조'}
      data-testid="pane-explorer"
      ref={panelRef}
      data-mode={mode}
    >
      <div className="panel__head">
        <span>{artifactSession.enabled ? (showArtifactsTab ? '멀티 아티팩트' : '문서 구조') : '문서 구조'}</span>
        <span className="panel__actions">
          <span className="panel__count">
            {showArtifactsTab ? `${artifactSession.artifacts.length}개` : formatLabel}
          </span>
          <button
            type="button"
            className="icon-btn icon-btn--xs panel__collapse"
            onClick={onCollapse}
            aria-label="문서 구조 접기"
            title="문서 구조 접기"
            data-testid="panel-collapse-explorer"
          >
            <Icon name="chevron-left" size={15} />
          </button>
          <button
            type="button"
            className="icon-btn icon-btn--xs drawer-close"
            onClick={onCloseDrawer}
            aria-label="패널 닫기"
            title="패널 닫기"
            data-testid="drawer-close-explorer"
          >
            <Icon name="close" size={15} />
          </button>
        </span>
      </div>
      {artifactSession.enabled ? (
        <div className="explorer-tabs" role="tablist" aria-label="탐색기 보기 전환">
          <button
            type="button"
            role="tab"
            aria-selected={activeTab === 'artifacts'}
            className={`explorer-tabs__btn${activeTab === 'artifacts' ? ' explorer-tabs__btn--active' : ''}`}
            onClick={() => {
              userSelectedTabRef.current = true;
              setActiveTab('artifacts');
            }}
            data-testid="explorer-tab-artifacts"
          >
            <span>아티팩트</span>
            <span className="explorer-tabs__count">{artifactSession.artifacts.length}</span>
          </button>
          <button
            type="button"
            role="tab"
            aria-selected={activeTab === 'structure'}
            className={`explorer-tabs__btn${activeTab === 'structure' ? ' explorer-tabs__btn--active' : ''}`}
            onClick={() => {
              userSelectedTabRef.current = true;
              setActiveTab('structure');
            }}
            data-testid="explorer-tab-structure"
          >
            <span>문서 구조</span>
          </button>
        </div>
      ) : null}
      <div className="panel__body">
        {showArtifactsTab ? (
          <ArtifactExplorer
            session={artifactSession}
            activeFileName={fileName === '문서 없음' ? null : fileName}
            onOpened={drawerOpen ? onCloseDrawer : undefined}
          />
        ) : (
          <>
            {developer ? (
              <NodeList nodes={tree} depth={0} selectedId={selectedId} collapsed={collapsedNodes} onToggle={toggle} onSelect={onSelect} />
            ) : (
              <ul className="outline" data-testid="document-outline">
                {outline.map((item, index) => (
                  <li key={item.id}>
                    <button
                      type="button"
                      className="outline__item"
                      aria-current={item.active ? 'true' : 'false'}
                      onClick={() => onOutlineSelect(index)}
                      data-testid={`outline-item-${index}`}
                    >
                      <Icon name={format === 'PPTX' ? 'slide' : format === 'DOCX' ? 'page' : 'sheet'} size={15} />
                      <span className="outline__label">{item.label}</span>
                    </button>
                  </li>
                ))}
              </ul>
            )}

            {sheetActions === undefined ? null : (
              <div className="tree-actions" data-testid="sheet-actions">
                <button type="button" className="btn btn--tiny" onClick={sheetActions.onAdd} data-testid="tree-add-sheet">
                  시트 추가
                </button>
                <button type="button" className="btn btn--tiny" onClick={sheetActions.onDuplicate} data-testid="tree-duplicate-sheet">
                  복제
                </button>
                <button
                  type="button"
                  className="btn btn--tiny"
                  onClick={() => {
                    setRenameValue(activeSheetName ?? '');
                    setRenaming((open) => !open);
                  }}
                  data-testid="tree-rename-sheet"
                >
                  이름 변경
                </button>
                <button type="button" className="btn btn--tiny" onClick={sheetActions.onDelete} data-testid="tree-delete-sheet">
                  삭제
                </button>
                {sheetActions.onCompactStyles === undefined ? null : (
                  <button
                    type="button"
                    className="btn btn--tiny"
                    onClick={sheetActions.onCompactStyles}
                    data-testid="tree-compact-styles"
                    title="미사용 스타일을 정리하고 시트의 스타일 참조를 재매핑합니다."
                  >
                    스타일 정리
                  </button>
                )}
                {renaming ? (
                  <form
                    className="tree-rename"
                    data-testid="tree-rename-form"
                    onSubmit={(event) => {
                      event.preventDefault();
                      if (renameValue.trim() === '') return;
                      sheetActions.onRename(renameValue.trim());
                      setRenaming(false);
                    }}
                  >
                    <input
                      className="field__input field__input--tiny"
                      data-testid="tree-rename-input"
                      value={renameValue}
                      onChange={(event) => setRenameValue(event.target.value)}
                      aria-label="새 시트 이름"
                      autoFocus
                    />
                    <button type="submit" className="btn btn--tiny" data-testid="tree-rename-apply">
                      확인
                    </button>
                  </form>
                ) : null}
              </div>
            )}

            <ul className="tree">
              <li className="tree__group">{developer ? '파일' : '문서 정보'}</li>
              <li>
                <span className="tree__item tree__item--static" data-testid="explorer-file">
                  <span className={`tree__dot${dirty ? ' tree__dot--dirty' : ''}`} aria-hidden="true" />
                  {fileName}
                  <span className="tree__meta">{dirty ? '편집됨' : '저장됨'}</span>
                </span>
              </li>
              <li>
                <span className="tree__item tree__item--static">
                  <span className="tree__dot" aria-hidden="true" />
                  {fileInfo === null ? '새 문서' : developer ? `${formatBytes(fileInfo.bytes)} · 열기` : `크기 ${formatBytes(fileInfo.bytes)}`}
                  {developer ? <span className="tree__meta">{fileInfo === null ? '—' : 'OPC'}</span> : null}
                </span>
              </li>
            </ul>
          </>
        )}
      </div>
    </section>
  );
}
