/**
 * 워크벤치 아이콘 — 의존성 없는 인라인 SVG(선 1.7, 24 그리드).
 * 버튼은 아이콘만 쓰고 이름은 aria-label·title로 제공한다(WO-UI-0001 Phase 2 요구사항 1).
 */
export type IconName =
  | 'menu'
  | 'sidebar'
  | 'close'
  | 'plus'
  | 'open'
  | 'save'
  | 'undo'
  | 'redo'
  | 'sun'
  | 'moon'
  | 'more'
  | 'chevron-down'
  | 'bold'
  | 'palette'
  | 'fill'
  | 'merge'
  | 'split'
  | 'eraser'
  | 'zoom-in'
  | 'zoom-out'
  | 'fit'
  | 'grid'
  | 'sheet'
  | 'slide'
  | 'page'
  | 'sliders'
  | 'text'
  | 'download'
  | 'check'
  | 'chevron-left'
  | 'chevron-right';

const PATHS: Readonly<Record<IconName, React.ReactNode>> = {
  menu: <path d="M4 7h16M4 12h16M4 17h16" strokeLinecap="round" />,
  sidebar: <path d="M4 5h16v14H4ZM9.5 5v14" strokeLinejoin="round" />,
  close: <path d="M6 6l12 12M18 6L6 18" strokeLinecap="round" />,
  plus: <path d="M12 5v14M5 12h14" strokeLinecap="round" />,
  open: <path d="M4 7.5A1.5 1.5 0 0 1 5.5 6H10l2 2.5h6.5A1.5 1.5 0 0 1 20 10v7a1.5 1.5 0 0 1-1.5 1.5h-13A1.5 1.5 0 0 1 4 17Z" strokeLinejoin="round" />,
  save: (
    <>
      <path d="M5 4h11l3 3v13H5Z" strokeLinejoin="round" />
      <path d="M8 4v5h7V4M8 20v-6h8v6" strokeLinejoin="round" />
    </>
  ),
  undo: <path d="M8 8H5V5M5.2 8.2A8 8 0 1 1 4 14" strokeLinecap="round" strokeLinejoin="round" />,
  redo: <path d="M16 8h3V5M18.8 8.2A8 8 0 1 0 20 14" strokeLinecap="round" strokeLinejoin="round" />,
  sun: (
    <>
      <circle cx="12" cy="12" r="4" />
      <path d="M12 2.8v2M12 19.2v2M2.8 12h2M19.2 12h2M5.5 5.5l1.4 1.4M17.1 17.1l1.4 1.4M18.5 5.5l-1.4 1.4M6.9 17.1L5.5 18.5" strokeLinecap="round" />
    </>
  ),
  moon: <path d="M20.4 14.4A8.4 8.4 0 0 1 9.6 3.6a8.4 8.4 0 1 0 10.8 10.8Z" strokeLinejoin="round" />,
  more: (
    <>
      <circle cx="5.5" cy="12" r="1.3" fill="currentColor" stroke="none" />
      <circle cx="12" cy="12" r="1.3" fill="currentColor" stroke="none" />
      <circle cx="18.5" cy="12" r="1.3" fill="currentColor" stroke="none" />
    </>
  ),
  'chevron-down': <path d="M6 9.5l6 6 6-6" strokeLinecap="round" strokeLinejoin="round" />,
  bold: <path d="M7 5h6.2a3.5 3.5 0 0 1 0 7H7ZM7 12h7a3.5 3.5 0 0 1 0 7H7Z" strokeLinejoin="round" />,
  palette: (
    <>
      <path d="M12 3a9 9 0 1 0 0 18h1.6a2 2 0 0 0 0-4H12a7 7 0 0 1 0-14Z" strokeLinejoin="round" />
      <circle cx="8" cy="10" r="1.1" fill="currentColor" stroke="none" />
      <circle cx="12" cy="7.4" r="1.1" fill="currentColor" stroke="none" />
      <circle cx="15.6" cy="10" r="1.1" fill="currentColor" stroke="none" />
    </>
  ),
  fill: (
    <>
      <path d="M4 13.5 11 6.5l6.5 6.5L11 19.5Z" strokeLinejoin="round" />
      <path d="M20 15.5c0 1.2-.8 2-1.8 2s-1.7-.8-1.7-2 1.7-3 1.7-3 1.8 1.8 1.8 3Z" strokeLinejoin="round" />
    </>
  ),
  merge: <path d="M4 5h7l4 4h5M4 19h7l4-4h5M15 9l2 2-2 2M15 15l2-2-2-2" strokeLinecap="round" strokeLinejoin="round" />,
  split: <path d="M20 5h-7l-4 4H4M20 19h-7l-4-4H4M6 7l-2 2 2 2M6 13l-2 2 2 2" strokeLinecap="round" strokeLinejoin="round" />,
  eraser: <path d="M8 20h11M5.5 15.5l7-7 5 5-5.5 5.5H8Z" strokeLinejoin="round" />,
  'zoom-in': (
    <>
      <circle cx="10.5" cy="10.5" r="6" />
      <path d="M15 15l4.5 4.5M10.5 7.8v5.4M7.8 10.5h5.4" strokeLinecap="round" />
    </>
  ),
  'zoom-out': (
    <>
      <circle cx="10.5" cy="10.5" r="6" />
      <path d="M15 15l4.5 4.5M7.8 10.5h5.4" strokeLinecap="round" />
    </>
  ),
  fit: <path d="M4 9V4h5M20 9V4h-5M4 15v5h5M20 15v5h-5" strokeLinecap="round" strokeLinejoin="round" />,
  grid: <path d="M4 4h16v16H4Zm0 5.3h16M4 14.7h16M9.3 4v16M14.7 4v16" strokeLinejoin="round" />,
  sheet: <path d="M4 5h16v14H4Zm0 4.5h16M10.5 9.5V19" strokeLinejoin="round" />,
  slide: <path d="M3 5h18v12H3Zm6.5 16h5M12 17v4" strokeLinejoin="round" />,
  page: <path d="M6 3h8l4 4v14H6Z" strokeLinejoin="round" />,
  sliders: <path d="M5 7h14M5 12h14M5 17h14M9 5v4M15 10v4M8 15v4" strokeLinecap="round" />,
  text: <path d="M5 6h14M12 6v13M9 19h6" strokeLinecap="round" />,
  download: <path d="M12 4v10M8 10.5l4 4 4-4M5 19h14" strokeLinecap="round" strokeLinejoin="round" />,
  check: <path d="M5 12.8l4.3 4.2L19 6.8" strokeLinecap="round" strokeLinejoin="round" />,
  'chevron-left': <path d="M14.5 6l-6 6 6 6" strokeLinecap="round" strokeLinejoin="round" />,
  'chevron-right': <path d="M9.5 6l6 6-6 6" strokeLinecap="round" strokeLinejoin="round" />,
};

export function Icon({
  name,
  size = 17,
}: {
  readonly name: IconName;
  readonly size?: number;
}): React.JSX.Element {
  return (
    <svg
      width={size}
      height={size}
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth={1.7}
      aria-hidden="true"
      focusable="false"
    >
      {PATHS[name]}
    </svg>
  );
}
