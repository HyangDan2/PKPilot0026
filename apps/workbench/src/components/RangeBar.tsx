import { useState } from 'react';

import { Icon } from './Icon';

interface RangeBarProps {
  readonly range: string;
  readonly multi: boolean;
  readonly disabled: boolean;
  readonly onBold: () => void;
  readonly onColor: () => void;
  readonly onFill: (color: string) => void;
  readonly onNumFmt: (code: string) => void;
  readonly onMerge: () => void;
  readonly onUnmerge: () => void;
  readonly onClear: () => void;
  /** 컴팩트 모드 — 툴바 안의 아이콘 그룹으로 그린다(일반 사용자 모드). */
  readonly compact?: boolean;
  /** R1.3 — 이미 승인된 기본 글자 서식(기울임·밑줄·정렬). 엔진 `xlsx.range.style`. */
  readonly italic?: boolean;
  readonly underline?: boolean;
  readonly align?: 'left' | 'center' | 'right' | null;
  readonly onItalic?: () => void;
  readonly onUnderline?: () => void;
  readonly onAlign?: (align: 'left' | 'center' | 'right') => void;
  /** R1.3 Gate 2 — 기본 글꼴명·크기·테두리(`xlsx.range.style` 10필드 additive). */
  readonly fontFamily?: string | null;
  readonly fontSizePt?: number | null;
  readonly borderStyle?: BorderLineStyle | null;
  readonly onFontFamily?: (family: string | null) => void;
  readonly onFontSize?: (pt: number | null) => void;
  readonly onBorder?: (border: { readonly all: BorderLineStyle; readonly color: string } | null) => void;
}

export type BorderLineStyle = 'thin' | 'medium' | 'thick' | 'dashed' | 'dotted' | 'double';

const FONT_FAMILIES = [
  { value: '', label: '글꼴' },
  { value: 'Calibri', label: 'Calibri' },
  { value: 'Arial', label: 'Arial' },
  { value: 'Times New Roman', label: 'Times New Roman' },
  { value: 'Malgun Gothic', label: '맑은 고딕' },
  { value: 'Batang', label: '바탕' },
] as const;
const FONT_SIZES = [9, 10, 11, 12, 14, 16, 18, 24] as const;
const BORDER_STYLES: ReadonlyArray<{ readonly value: string; readonly label: string }> = [
  { value: '', label: '테두리' },
  { value: 'thin', label: '얇게' },
  { value: 'medium', label: '보통' },
  { value: 'thick', label: '굵게' },
  { value: 'dashed', label: '파선' },
  { value: 'dotted', label: '점선' },
  { value: 'double', label: '이중' },
  { value: 'none', label: '없음' },
];
const BORDER_COLOR = '#1F2937';

const FILL_PRESETS = [
  { value: '#FFD966', label: '노랑' },
  { value: '#D9EAD3', label: '연두' },
  { value: '#DDEBF7', label: '하늘' },
  { value: '#F4CCCC', label: '분홍' },
  { value: '#EAD1DC', label: '연보라' },
] as const;
const NUM_FMTS = [
  { value: '', label: '표시 형식' },
  { value: '#,##0', label: '#,##0' },
  { value: '#,##0.00', label: '#,##0.00' },
  { value: '0.0%', label: '0.0%' },
  { value: '0.00', label: '0.00' },
  { value: 'yyyy-mm-dd', label: 'yyyy-mm-dd' },
] as const;

/**
 * 선택 범위 서식·병합 도구 (B201·B203·B204 · R1.3 Final B).
 *
 * 모든 action 버튼은 아이콘만 표시하고 `aria-label`·`title`을 제공한다. 글꼴명·크기·채움색·
 * 표시 형식·테두리처럼 **상태 값이 보여야 하는 컨트롤만** 압축 선택기로 둔다. 범위 주소는
 * 컴팩트 모드에서 수식 입력줄이 이미 보여 주므로 중복 표시하지 않는다. 행·열 삽입/삭제는
 * 툴바의 구조 아이콘 메뉴와 그리드 컨텍스트 메뉴가 담당한다(문자 버튼 나열 제거).
 */
export function RangeBar({
  range,
  multi,
  disabled,
  onBold,
  onColor,
  onFill,
  onNumFmt,
  onMerge,
  onUnmerge,
  onClear,
  compact = false,
  italic = false,
  underline = false,
  align = null,
  onItalic,
  onUnderline,
  onAlign,
  fontFamily = null,
  fontSizePt = null,
  borderStyle = null,
  onFontFamily,
  onFontSize,
  onBorder,
}: RangeBarProps): React.JSX.Element {
  const [fill, setFill] = useState<string>(FILL_PRESETS[0].value);
  const [numFmt, setNumFmt] = useState<string>('');
  const [borderChoice, setBorderChoice] = useState<string>('');
  const buttonClass = compact ? 'icon-btn' : 'icon-btn icon-btn--sm';

  return (
    <div className={compact ? 'range-tools' : 'range-bar'} data-testid="range-bar" aria-label="범위 도구" data-compact={compact ? 'true' : 'false'}>
      {compact ? null : (
        <span className="range-bar__address" data-testid="range-address">
          {range}
          {multi ? <span className="tag tag--computed">범위</span> : null}
        </span>
      )}
      <button
        type="button"
        className={buttonClass}
        disabled={disabled}
        onClick={onBold}
        data-testid="range-bold"
        aria-label="굵게"
        title="굵게 (Ctrl+B)"
      >
        <Icon name="bold" size={16} />
      </button>
      {onItalic === undefined ? null : (
        <button
          type="button"
          className={`${buttonClass}${italic ? ' icon-btn--on' : ''}`}
          disabled={disabled}
          onClick={onItalic}
          data-testid="range-italic"
          aria-label="기울임"
          aria-pressed={italic}
          title="기울임"
        >
          <Icon name="italic" size={16} />
        </button>
      )}
      {onUnderline === undefined ? null : (
        <button
          type="button"
          className={`${buttonClass}${underline ? ' icon-btn--on' : ''}`}
          disabled={disabled}
          onClick={onUnderline}
          data-testid="range-underline"
          aria-label="밑줄"
          aria-pressed={underline}
          title="밑줄"
        >
          <Icon name="underline" size={16} />
        </button>
      )}
      {onAlign === undefined ? null : (
        <span className="range-bar__group" role="group" aria-label="정렬">
          {(
            [
              ['left', 'align-left', '왼쪽 정렬'],
              ['center', 'align-center', '가운데 정렬'],
              ['right', 'align-right', '오른쪽 정렬'],
            ] as const
          ).map(([value, icon, label]) => (
            <button
              key={value}
              type="button"
              className={`${buttonClass}${align === value ? ' icon-btn--on' : ''}`}
              disabled={disabled}
              onClick={() => onAlign(value)}
              data-testid={`range-align-${value}`}
              aria-label={label}
              aria-pressed={align === value}
              title={label}
            >
              <Icon name={icon} size={16} />
            </button>
          ))}
        </span>
      )}
      <button
        type="button"
        className={buttonClass}
        disabled={disabled}
        onClick={onColor}
        data-testid="range-color"
        aria-label="글자색"
        title="글자색"
      >
        <Icon name="text-color" size={16} />
      </button>
      <span className="range-bar__group">
        <select
          className="field__input field__input--tiny"
          value={fill}
          onChange={(event) => setFill(event.target.value)}
          aria-label="채움색"
          data-testid="range-fill-color"
          title="채움색"
        >
          {FILL_PRESETS.map((preset) => (
            <option key={preset.value} value={preset.value}>
              {preset.label}
            </option>
          ))}
        </select>
        <button
          type="button"
          className={buttonClass}
          disabled={disabled}
          onClick={() => onFill(fill)}
          data-testid="range-fill"
          aria-label="채우기 적용"
          title="채우기 적용"
        >
          <Icon name="fill" size={16} />
        </button>
      </span>
      <span className="range-bar__group">
        <select
          className="field__input field__input--tiny"
          value={numFmt}
          onChange={(event) => setNumFmt(event.target.value)}
          aria-label="표시 형식"
          data-testid="range-numfmt-select"
          title="표시 형식"
        >
          {NUM_FMTS.map((format) => (
            <option key={format.value} value={format.value}>
              {format.label}
            </option>
          ))}
        </select>
        <button
          type="button"
          className={buttonClass}
          disabled={disabled || numFmt === ''}
          onClick={() => onNumFmt(numFmt)}
          data-testid="range-numfmt"
          aria-label="표시 형식 적용"
          title="표시 형식 적용"
        >
          <Icon name="check" size={16} />
        </button>
      </span>
      <button
        type="button"
        className={buttonClass}
        disabled={disabled || !multi}
        onClick={onMerge}
        data-testid="range-merge"
        aria-label="셀 병합"
        title="셀 병합"
      >
        <Icon name="merge" size={16} />
      </button>
      <button
        type="button"
        className={buttonClass}
        disabled={disabled}
        onClick={onUnmerge}
        data-testid="range-unmerge"
        aria-label="병합 해제"
        title="병합 해제"
      >
        <Icon name="split" size={16} />
      </button>
      {onFontFamily === undefined ? null : (
        <select
          className="field__input field__input--tiny"
          value={fontFamily ?? ''}
          onChange={(event) => onFontFamily(event.target.value === '' ? null : event.target.value)}
          aria-label="글꼴"
          data-testid="range-font-family"
          title="글꼴"
          disabled={disabled}
        >
          {FONT_FAMILIES.map((entry) => (
            <option key={entry.value} value={entry.value}>
              {entry.label}
            </option>
          ))}
        </select>
      )}
      {onFontSize === undefined ? null : (
        <select
          className="field__input field__input--tiny"
          value={fontSizePt === null || fontSizePt === undefined ? '' : String(fontSizePt)}
          onChange={(event) => onFontSize(event.target.value === '' ? null : Number(event.target.value))}
          aria-label="글꼴 크기"
          data-testid="range-font-size"
          title="글꼴 크기(pt)"
          disabled={disabled}
        >
          <option value="">크기</option>
          {FONT_SIZES.map((size) => (
            <option key={size} value={String(size)}>
              {size}pt
            </option>
          ))}
        </select>
      )}
      <span className="range-bar__group">
        <select
          className="field__input field__input--tiny"
          value={borderChoice === '' && borderStyle !== null ? borderStyle : borderChoice}
          onChange={(event) => setBorderChoice(event.target.value)}
          aria-label="테두리 종류"
          data-testid="range-border-style"
          title="테두리 종류"
          disabled={disabled}
        >
          {BORDER_STYLES.map((entry) => (
            <option key={entry.value} value={entry.value}>
              {entry.label}
            </option>
          ))}
        </select>
        <button
          type="button"
          className={buttonClass}
          disabled={disabled || borderChoice === ''}
          onClick={() => {
            if (borderChoice === 'none') onBorder?.(null);
            else if (borderChoice !== '') onBorder?.({ all: borderChoice as BorderLineStyle, color: BORDER_COLOR });
          }}
          data-testid="range-border"
          aria-label="테두리 적용"
          title="선택 범위에 테두리 적용"
        >
          <Icon name="border" size={16} />
        </button>
      </span>
      <button
        type="button"
        className={buttonClass}
        disabled={disabled}
        onClick={onClear}
        data-testid="range-clear"
        aria-label="내용 지우기"
        title="내용 지우기"
      >
        <Icon name="eraser" size={16} />
      </button>
    </div>
  );
}
