import { useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react';
import { createPortal } from 'react-dom';

import { Icon } from './Icon';

export interface StructureMenuProps {
  readonly disabled?: boolean;
  readonly onRowInsert: () => void;
  readonly onRowDelete: () => void;
  readonly onColInsert: () => void;
  readonly onColDelete: () => void;
}

interface MenuItem {
  readonly id: string;
  readonly label: string;
  readonly icon: 'row-plus' | 'row-minus' | 'col-plus' | 'col-minus';
  readonly shortcut?: string;
  readonly testId: string;
  readonly onSelect: () => void;
}

/**
 * XLSX 행·열 삽입/삭제 — 상단 아이콘 메뉴 1개(R1.3 Final B).
 *
 * 툴바는 한 줄 가로 스크롤이라 팝업을 툴바 안에 두면 잘린다 — `document.body` 포털에
 * `position: fixed`로 띄운다. 항목은 키보드(화살표·Enter·Esc)와 터치 모두로 접근한다.
 * 실제 편집은 App의 `xlsxStructureShift`(엔진 `xlsx.rows.*`·`xlsx.cols.*`)를 그대로 부른다.
 */
export function StructureMenu({
  disabled = false,
  onRowInsert,
  onRowDelete,
  onColInsert,
  onColDelete,
}: StructureMenuProps): React.JSX.Element {
  const [open, setOpen] = useState(false);
  const [pos, setPos] = useState<{ readonly left: number; readonly top: number } | null>(null);
  const triggerRef = useRef<HTMLButtonElement>(null);
  const menuRef = useRef<HTMLDivElement>(null);

  const items: readonly MenuItem[] = [
    { id: 'row-insert', label: '행 삽입', icon: 'row-plus', shortcut: 'Ctrl+Shift++', testId: 'xlsx-row-insert', onSelect: onRowInsert },
    { id: 'row-delete', label: '행 삭제', icon: 'row-minus', shortcut: 'Ctrl+Shift+-', testId: 'xlsx-row-delete', onSelect: onRowDelete },
    { id: 'col-insert', label: '열 삽입', icon: 'col-plus', testId: 'xlsx-col-insert', onSelect: onColInsert },
    { id: 'col-delete', label: '열 삭제', icon: 'col-minus', testId: 'xlsx-col-delete', onSelect: onColDelete },
  ];

  const close = useCallback((restoreFocus: boolean) => {
    setOpen(false);
    setPos(null);
    if (restoreFocus) triggerRef.current?.focus();
  }, []);

  const openMenu = useCallback(() => {
    const rect = triggerRef.current?.getBoundingClientRect();
    if (rect === undefined) return;
    setPos({ left: Math.max(6, rect.left), top: rect.bottom + 6 });
    setOpen(true);
  }, []);

  useLayoutEffect(() => {
    if (!open || pos === null) return;
    const menu = menuRef.current;
    if (menu === null) return;
    const rect = menu.getBoundingClientRect();
    const maxLeft = Math.max(6, window.innerWidth - rect.width - 6);
    const maxTop = Math.max(6, window.innerHeight - rect.height - 6);
    const nextLeft = Math.min(pos.left, maxLeft);
    const nextTop = Math.min(pos.top, maxTop);
    if (nextLeft !== pos.left || nextTop !== pos.top) setPos({ left: nextLeft, top: nextTop });
  }, [open, pos]);

  // 열리면 첫 항목으로 포커스 — 키보드만으로 삽입·삭제에 도달한다.
  useEffect(() => {
    if (!open) return;
    const first = menuRef.current?.querySelector<HTMLButtonElement>('[role="menuitem"]:not(:disabled)');
    first?.focus();
  }, [open]);

  useEffect(() => {
    if (!open) return;
    const onPointerDown = (event: PointerEvent): void => {
      const target = event.target as Node;
      if (menuRef.current?.contains(target) === true) return;
      if (triggerRef.current?.contains(target) === true) return;
      close(false);
    };
    const onKeyDown = (event: KeyboardEvent): void => {
      if (event.key === 'Escape') {
        event.preventDefault();
        close(true);
      }
    };
    const onScroll = (): void => close(false);
    document.addEventListener('pointerdown', onPointerDown, true);
    document.addEventListener('keydown', onKeyDown);
    window.addEventListener('resize', onScroll);
    return () => {
      document.removeEventListener('pointerdown', onPointerDown, true);
      document.removeEventListener('keydown', onKeyDown);
      window.removeEventListener('resize', onScroll);
    };
  }, [close, open]);

  const onMenuKeyDown = (event: React.KeyboardEvent<HTMLDivElement>): void => {
    if (event.key !== 'ArrowDown' && event.key !== 'ArrowUp' && event.key !== 'Home' && event.key !== 'End') return;
    event.preventDefault();
    const buttons = Array.from(menuRef.current?.querySelectorAll<HTMLButtonElement>('[role="menuitem"]:not(:disabled)') ?? []);
    if (buttons.length === 0) return;
    const current = buttons.indexOf(document.activeElement as HTMLButtonElement);
    let next = current + 1;
    if (event.key === 'ArrowUp') next = current - 1;
    if (event.key === 'Home') next = 0;
    if (event.key === 'End') next = buttons.length - 1;
    next = ((next % buttons.length) + buttons.length) % buttons.length;
    buttons[next]?.focus();
  };

  return (
    <>
      <button
        ref={triggerRef}
        type="button"
        className={`icon-btn toolbar__structure-trigger${open ? ' icon-btn--on' : ''}`}
        onClick={() => (open ? close(false) : openMenu())}
        onKeyDown={(event) => {
          if (event.key === 'ArrowDown') {
            event.preventDefault();
            if (!open) openMenu();
          }
        }}
        disabled={disabled}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-label="행·열 삽입·삭제 메뉴"
        title="행·열 삽입·삭제"
        data-testid="xlsx-structure-menu"
      >
        <Icon name="rows" size={17} />
      </button>
      {open && pos !== null
        ? createPortal(
            <div
              ref={menuRef}
              className="menu__list menu__list--fixed"
              role="menu"
              aria-label="행·열 삽입·삭제"
              data-testid="xlsx-structure-menu-list"
              style={{ position: 'fixed', left: `${pos.left}px`, top: `${pos.top}px`, right: 'auto' }}
              onKeyDown={onMenuKeyDown}
            >
              {items.map((item, index) => (
                <div key={item.id}>
                  {index === 2 ? <div className="menu__sep" role="separator" /> : null}
                  <button
                    type="button"
                    role="menuitem"
                    className="menu__item"
                    data-testid={item.testId}
                    onClick={() => {
                      close(false);
                      item.onSelect();
                    }}
                  >
                    <Icon name={item.icon} size={16} />
                    <span>{item.label}</span>
                    {item.shortcut === undefined ? null : <span className="menu__kbd">{item.shortcut}</span>}
                  </button>
                </div>
              ))}
            </div>,
            document.body,
          )
        : null}
    </>
  );
}
