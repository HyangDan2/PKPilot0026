import { useState } from 'react';

import type { FileInfo } from '../App';
import { formatBytes } from '../lib/format';
import type { TreeNode } from '../lib/tree';

export interface SheetActions {
  readonly onAdd: () => void;
  readonly onDuplicate: () => void;
  readonly onDelete: () => void;
  readonly onRename: (name: string) => void;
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

/** 형식 공통 문서 탐색기 (B205). */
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
}: ExplorerProps): React.JSX.Element {
  const [collapsed, setCollapsed] = useState<ReadonlySet<string>>(new Set());
  const [renaming, setRenaming] = useState(false);
  const [renameValue, setRenameValue] = useState('');
  const toggle = (id: string): void => {
    setCollapsed((current) => {
      const next = new Set(current);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  return (
    <section className="panel panel--explorer" aria-label="탐색기" data-testid="pane-explorer">
      <div className="panel__head">
        <span>탐색기</span>
        <span className="panel__count">{format}</span>
      </div>
      <div className="panel__body">
        <NodeList nodes={tree} depth={0} selectedId={selectedId} collapsed={collapsed} onToggle={toggle} onSelect={onSelect} />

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
          <li className="tree__group">파일</li>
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
              {fileInfo === null ? '메모리 모델' : `${formatBytes(fileInfo.bytes)} · 열기`}
              <span className="tree__meta">{fileInfo === null ? '—' : 'OPC'}</span>
            </span>
          </li>
        </ul>
      </div>
    </section>
  );
}
