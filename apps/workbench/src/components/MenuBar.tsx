import { useCallback, useEffect, useId, useRef, useState } from 'react';

import { Icon } from './Icon';

export type MenuEntry =
  | {
      readonly kind: 'item';
      readonly id: string;
      /** 테스트·접근성용 식별자(예: btn-new-workbook / menu-open). */
      readonly testId?: string;
      readonly label: string;
      readonly shortcut?: string;
      readonly disabled?: boolean;
      readonly checked?: boolean;
      readonly dangerous?: boolean;
      readonly icon?: 'sheet' | 'slide' | 'page' | 'open' | 'save' | 'download' | 'undo' | 'redo' | 'eraser' | 'bold' | 'close';
      readonly onSelect: () => void;
    }
  | {
      readonly kind: 'submenu';
      readonly id: string;
      readonly testId?: string;
      readonly label: string;
      readonly items: readonly MenuEntry[];
    }
  | { readonly kind: 'separator'; readonly id: string }
  | { readonly kind: 'hint'; readonly id: string; readonly testId?: string; readonly text: string };

export interface MenuDefinition {
  readonly id: string;
  readonly label: string;
  readonly testId: string;
  readonly listTestId: string;
  readonly items: readonly MenuEntry[];
}

interface MenuBarProps {
  readonly ariaLabel: string;
  readonly menus: readonly MenuDefinition[];
}

/** 하위 메뉴 판정 — 항목 배열이 있는 서브메뉴만 펼친다. */
function isSubmenu(entry: MenuEntry): entry is Extract<MenuEntry, { kind: 'submenu' }> {
  return entry.kind === 'submenu';
}

/** 활성 항목(disabled 아님)만 포커스 이동 대상으로 삼는다. */
function focusableItems(container: HTMLElement): HTMLElement[] {
  return Array.from(container.querySelectorAll<HTMLElement>('[data-menu-focusable="true"]:not([aria-disabled="true"])'));
}

/**
 * 데스크톱 사무용 메뉴 막대 — 파일/편집처럼 2개 이상의 최상위 메뉴를 공통 헤더에 둔다.
 *
 * 키보드: ArrowDown/Enter/Space로 열고 첫 항목 포커스, ArrowUp/Down 순환, Home/End,
 * ArrowRight로 서브메뉴 열기(또는 다음 최상위 메뉴), ArrowLeft로 서브메뉴 닫기, Esc로 닫고
 * 트리거로 포커스 복귀, 바깥 pointerdown으로 닫기. 메뉴 항목은 `role="menuitem"`.
 */
export function MenuBar({ ariaLabel, menus }: MenuBarProps): React.JSX.Element {
  const [openId, setOpenId] = useState<string | null>(null);
  const [openSubmenu, setOpenSubmenu] = useState<string | null>(null);
  const barRef = useRef<HTMLDivElement>(null);
  const triggerRefs = useRef<Record<string, HTMLButtonElement | null>>({});
  const menuRefs = useRef<Record<string, HTMLDivElement | null>>({});
  const submenuRefs = useRef<Record<string, HTMLDivElement | null>>({});
  const barId = useId();

  const closeAll = useCallback((restoreFocus: boolean): void => {
    const id = openId;
    setOpenId(null);
    setOpenSubmenu(null);
    if (restoreFocus && id !== null) triggerRefs.current[id]?.focus();
  }, [openId]);

  useEffect(() => {
    if (openId === null) return;
    const onPointerDown = (event: PointerEvent): void => {
      if (barRef.current !== null && !barRef.current.contains(event.target as Node)) {
        setOpenId(null);
        setOpenSubmenu(null);
      }
    };
    document.addEventListener('pointerdown', onPointerDown);
    return () => document.removeEventListener('pointerdown', onPointerDown);
  }, [openId]);

  // 메뉴가 열리면 첫 항목으로 포커스를 옮긴다(마우스로 열었을 때도 키보드로 이어 갈 수 있게).
  useEffect(() => {
    if (openId === null) return;
    const menu = menuRefs.current[openId];
    if (menu === null || menu === undefined) return;
    const first = focusableItems(menu)[0];
    first?.focus();
  }, [openId]);

  useEffect(() => {
    if (openSubmenu === null) return;
    const submenu = submenuRefs.current[openSubmenu];
    const first = submenu === undefined || submenu === null ? undefined : focusableItems(submenu)[0];
    first?.focus();
  }, [openSubmenu]);

  const openMenu = (id: string): void => {
    setOpenId(id);
    setOpenSubmenu(null);
  };

  const moveInContainer = (container: HTMLElement, current: HTMLElement, delta: 1 | -1): void => {
    const items = focusableItems(container);
    if (items.length === 0) return;
    const index = items.indexOf(current);
    const next = index < 0 ? (delta > 0 ? 0 : items.length - 1) : (index + delta + items.length) % items.length;
    items[next]?.focus();
  };

  const handleMenuKeyDown = (event: React.KeyboardEvent<HTMLDivElement>, menu: MenuDefinition): void => {
    const container = event.currentTarget;
    const target = event.target as HTMLElement;
    if (event.key === 'Escape') {
      event.preventDefault();
      event.stopPropagation();
      if (openSubmenu !== null) {
        setOpenSubmenu(null);
        return;
      }
      closeAll(true);
      return;
    }
    if (event.key === 'ArrowDown') {
      event.preventDefault();
      moveInContainer(container, target, 1);
      return;
    }
    if (event.key === 'ArrowUp') {
      event.preventDefault();
      moveInContainer(container, target, -1);
      return;
    }
    if (event.key === 'Home' || event.key === 'End') {
      event.preventDefault();
      const items = focusableItems(container);
      const item = event.key === 'Home' ? items[0] : items[items.length - 1];
      item?.focus();
      return;
    }
    if (event.key === 'ArrowRight') {
      const submenuId = target.getAttribute('data-submenu-id');
      if (submenuId !== null) {
        event.preventDefault();
        setOpenSubmenu(submenuId);
        return;
      }
      // 서브메뉴 항목 위에서 ArrowLeft → 부모 목록으로
      const parentId = target.getAttribute('data-parent-submenu');
      if (parentId !== null) {
        event.preventDefault();
        return;
      }
      event.preventDefault();
      const currentIndex = menus.findIndex((candidate) => candidate.id === menu.id);
      const next = menus[(currentIndex + 1) % menus.length];
      if (next !== undefined) openMenu(next.id);
      return;
    }
    if (event.key === 'ArrowLeft') {
      const parentId = target.getAttribute('data-parent-submenu');
      if (parentId !== null) {
        event.preventDefault();
        setOpenSubmenu(null);
        const parent = barRef.current?.querySelector<HTMLElement>(`[data-submenu-id="${parentId}"]`);
        parent?.focus();
        return;
      }
      event.preventDefault();
      const currentIndex = menus.findIndex((candidate) => candidate.id === menu.id);
      const prev = menus[(currentIndex - 1 + menus.length) % menus.length];
      if (prev !== undefined) openMenu(prev.id);
      return;
    }
    if (event.key === 'Tab') {
      // 메뉴 안에서 Tab을 누르면 닫고 일반 포커스 흐름으로 보낸다.
      setOpenId(null);
      setOpenSubmenu(null);
    }
  };

  const handleMenuKeyDownSub = (event: React.KeyboardEvent<HTMLDivElement>, parentItemId: string): void => {
    const container = event.currentTarget;
    const target = event.target as HTMLElement;
    if (event.key === 'Escape' || event.key === 'ArrowLeft') {
      event.preventDefault();
      event.stopPropagation();
      setOpenSubmenu(null);
      const parent = barRef.current?.querySelector<HTMLElement>(`[data-submenu-id="${parentItemId}"]`);
      parent?.focus();
      return;
    }
    if (event.key === 'ArrowDown') {
      event.preventDefault();
      event.stopPropagation();
      moveInContainer(container, target, 1);
      return;
    }
    if (event.key === 'ArrowUp') {
      event.preventDefault();
      event.stopPropagation();
      moveInContainer(container, target, -1);
      return;
    }
    if (event.key === 'Tab') {
      setOpenId(null);
      setOpenSubmenu(null);
    }
  };

  const renderEntry = (
    entry: MenuEntry,
    menuId: string,
    parentSubmenuId: string | null,
    level: number,
  ): React.JSX.Element => {
    if (entry.kind === 'separator') return <div key={entry.id} className="menu__sep" role="separator" />;
    if (entry.kind === 'hint') {
      return (
        <p key={entry.id} className="menu__hint" data-testid={entry.testId}>
          {entry.text}
        </p>
      );
    }
    if (isSubmenu(entry)) {
      const submenuId = `${menuId}:${entry.id}`;
      const open = openSubmenu === submenuId;
      return (
        <div key={entry.id} className="menu__subwrap">
          <button
            type="button"
            role="menuitem"
            aria-haspopup="menu"
            aria-expanded={open}
            className="menu__item menu__item--submenu"
            data-testid={entry.testId}
            data-submenu-id={submenuId}
            data-menu-focusable="true"
            {...(parentSubmenuId === null ? {} : { 'data-parent-submenu': parentSubmenuId })}
            onMouseDown={(e) => e.preventDefault()}
            onClick={() => setOpenSubmenu(open ? null : submenuId)}
            onMouseEnter={() => {
              if (level === 0) setOpenSubmenu(submenuId);
            }}
            onKeyDown={(event) => {
              if (event.key === 'ArrowRight' || event.key === 'Enter' || event.key === ' ') {
                event.preventDefault();
                event.stopPropagation();
                setOpenSubmenu(submenuId);
              } else if (event.key === 'Escape') {
                event.preventDefault();
                event.stopPropagation();
                setOpenId(null);
                setOpenSubmenu(null);
                triggerRefs.current[menuId]?.focus();
              } else if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
                event.stopPropagation();
                moveInContainer(event.currentTarget.closest('[role="menu"]') as HTMLElement, event.currentTarget, event.key === 'ArrowDown' ? 1 : -1);
              }
            }}
          >
            <span className="menu__item-main">{entry.label}</span>
            <Icon name="chevron-right" size={13} />
          </button>
          {open ? (
            <div
              className="menu__list menu__list--sub"
              role="menu"
              aria-label={entry.label}
              ref={(node) => {
                submenuRefs.current[submenuId] = node;
              }}
              onKeyDown={(event) => handleMenuKeyDownSub(event, submenuId)}
            >
              {entry.items.map((child) => renderEntry(child, menuId, submenuId, level + 1))}
            </div>
          ) : null}
        </div>
      );
    }
    const disabled = entry.disabled === true;
    return (
      <button
        key={entry.id}
        type="button"
        role="menuitem"
        className={`menu__item${entry.dangerous === true ? ' menu__item--danger' : ''}`}
        data-testid={entry.testId}
        data-menu-focusable="true"
        aria-disabled={disabled ? 'true' : undefined}
        disabled={disabled}
        {...(parentSubmenuId === null ? {} : { 'data-parent-submenu': parentSubmenuId })}
        onMouseDown={(e) => e.preventDefault()}
        onClick={() => {
          if (disabled) return;
          setOpenId(null);
          setOpenSubmenu(null);
          entry.onSelect();
          triggerRefs.current[menuId]?.focus();
        }}
        onKeyDown={(event) => {
          if (event.key === 'Enter' || event.key === ' ') {
            event.preventDefault();
            event.stopPropagation();
            if (disabled) return;
            setOpenId(null);
            setOpenSubmenu(null);
            entry.onSelect();
            triggerRefs.current[menuId]?.focus();
          } else if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
            event.preventDefault();
            event.stopPropagation();
            const container = event.currentTarget.closest('[role="menu"]') as HTMLElement | null;
            if (container !== null) moveInContainer(container, event.currentTarget, event.key === 'ArrowDown' ? 1 : -1);
          } else if (event.key === 'Escape') {
            event.preventDefault();
            event.stopPropagation();
            if (parentSubmenuId !== null) {
              setOpenSubmenu(null);
              const parent = barRef.current?.querySelector<HTMLElement>(`[data-submenu-id="${parentSubmenuId}"]`);
              parent?.focus();
            } else {
              closeAll(true);
            }
          } else if (event.key === 'ArrowLeft' && parentSubmenuId !== null) {
            event.preventDefault();
            event.stopPropagation();
            setOpenSubmenu(null);
            const parent = barRef.current?.querySelector<HTMLElement>(`[data-submenu-id="${parentSubmenuId}"]`);
            parent?.focus();
          } else if (event.key === 'ArrowRight') {
            event.preventDefault();
            event.stopPropagation();
            const currentIndex = menus.findIndex((candidate) => candidate.id === menuId);
            const next = menus[(currentIndex + 1) % menus.length];
            if (next !== undefined) openMenu(next.id);
          }
        }}
      >
        {entry.icon === undefined ? null : (
          <span className="menu__icon" aria-hidden="true">
            <Icon name={entry.icon} size={15} />
          </span>
        )}
        <span className="menu__item-main">{entry.label}</span>
        {entry.checked === true ? <span className="menu__state">켜짐</span> : null}
        {entry.shortcut === undefined ? null : <kbd className="menu__kbd">{entry.shortcut}</kbd>}
      </button>
    );
  };

  return (
    <div className="menubar" role="menubar" aria-label={ariaLabel} ref={barRef} data-testid="menubar">
      {menus.map((menu) => {
        const open = openId === menu.id;
        const menuId = `${barId}-${menu.id}`;
        return (
          <div className="menu" key={menu.id}>
            <button
              type="button"
              ref={(node) => {
                triggerRefs.current[menu.id] = node;
              }}
              className={`menubar__trigger${open ? ' menubar__trigger--on' : ''}`}
              aria-haspopup="menu"
              aria-expanded={open}
              aria-controls={`${menuId}-list`}
              data-testid={menu.testId}
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => {
                if (open) {
                  setOpenId(null);
                  setOpenSubmenu(null);
                } else {
                  openMenu(menu.id);
                }
              }}
              onKeyDown={(event) => {
                if (event.key === 'ArrowDown' || event.key === 'Enter' || event.key === ' ') {
                  event.preventDefault();
                  openMenu(menu.id);
                } else if (event.key === 'ArrowRight' || event.key === 'ArrowLeft') {
                  event.preventDefault();
                  const index = menus.findIndex((candidate) => candidate.id === menu.id);
                  const delta = event.key === 'ArrowRight' ? 1 : -1;
                  const next = menus[(index + delta + menus.length) % menus.length];
                  if (next !== undefined) {
                    openMenu(next.id);
                  }
                } else if (event.key === 'Escape') {
                  setOpenId(null);
                  setOpenSubmenu(null);
                }
              }}
            >
              {menu.label}
            </button>
            {open ? (
              <div
                id={`${menuId}-list`}
                className="menu__list menu__list--top"
                role="menu"
                aria-label={menu.label}
                data-testid={menu.listTestId}
                ref={(node) => {
                  menuRefs.current[menu.id] = node;
                }}
                onKeyDown={(event) => handleMenuKeyDown(event, menu)}
              >
                {menu.items.map((entry) => renderEntry(entry, menu.id, null, 0))}
              </div>
            ) : null}
          </div>
        );
      })}
    </div>
  );
}
