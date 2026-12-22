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
  /** R1.3 — 행·열 삽입/삭제(`xlsx.rows.*` · `xlsx.cols.*`). */
  readonly onRowInsert?: () => void;
  readonly onRowDelete?: () => void;
  readonly onColInsert?: () => void;
  readonly onColDelete?: () => void;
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
 * 선택 범위 서식·병합 도구 (B201·B203·B204).
 *
 * 일반 모드에서는 툴바 안의 컴팩트 아이콘 그룹(주소 + B · 색 · 채움 · 표시 형식 · 병합/해제 ·
 * 지우기)이고, 개발자 모드에서는 기존처럼 한 줄 전체 도구 막대다.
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
  onRowInsert,
  onRowDelete,
  onColInsert,
  onColDelete,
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
  const glyphClass = compact ? 'icon-btn icon-btn--sm range-bar__glyph' : 'btn btn--tiny range-bar__glyph';

  return (
    <div className={compact ? 'range-tools' : 'range-bar'} data-testid="range-bar" aria-label="범위 도구" data-compact={compact ? 'true' : 'false'}>
      <span className="range-bar__address" data-testid="range-address">
        {range}
        {multi ? <span className="tag tag--computed">범위</span> : null}
      </span>
      <button
        type="button"
        className={compact ? 'icon-btn icon-btn--sm' : 'btn btn--tiny'}
        disabled={disabled}
        onClick={onBold}
        data-testid="range-bold"
        aria-label="굵게"
        title="굵게 (Ctrl+B)"
      >
        <Icon name="bold" size={15} />
        {compact ? null : ' 굵게'}
      </button>
      {onItalic === undefined ? null : (
        <button
          type="button"
          className={`${glyphClass}${italic ? ' icon-btn--on' : ''}`}
          disabled={disabled}
          onClick={onItalic}
          data-testid="range-italic"
          aria-label="기울임"
          aria-pressed={italic}
          title="기울임"
        >
          <span className="range-bar__glyph-i" aria-hidden="true">
            I
          </span>
        </button>
      )}
      {onUnderline === undefined ? null : (
        <button
          type="button"
          className={`${glyphClass}${underline ? ' icon-btn--on' : ''}`}
          disabled={disabled}
          onClick={onUnderline}
          data-testid="range-underline"
          aria-label="밑줄"
          aria-pressed={underline}
          title="밑줄"
        >
          <span className="range-bar__glyph-u" aria-hidden="true">
            U
          </span>
        </button>
      )}
      {onAlign === undefined ? null : (
        <span className="range-bar__group" role="group" aria-label="정렬">
          {(
            [
              ['left', '왼', '왼쪽 정렬'],
              ['center', '가', '가운데 정렬'],
              ['right', '오', '오른쪽 정렬'],
            ] as const
          ).map(([value, glyph, label]) => (
            <button
              key={value}
              type="button"
              className={`${glyphClass}${align === value ? ' icon-btn--on' : ''}`}
              disabled={disabled}
              onClick={() => onAlign(value)}
              data-testid={`range-align-${value}`}
              aria-label={label}
              aria-pressed={align === value}
              title={label}
            >
              <span aria-hidden="true">{glyph}</span>
            </button>
          ))}
        </span>
      )}
      <button
        type="button"
        className={compact ? 'icon-btn icon-btn--sm' : 'btn btn--tiny'}
        disabled={disabled}
        onClick={onColor}
        data-testid="range-color"
        aria-label="글자색"
        title="글자색"
      >
        <Icon name="palette" size={15} />
        {compact ? null : ' 글자색'}
      </button>
      <span className="range-bar__group">
        <select
          className="field__input field__input--tiny"
          value={fill}
          onChange={(event) => setFill(event.target.value)}
          aria-label="채움색"
          data-testid="range-fill-color"
        >
          {FILL_PRESETS.map((preset) => (
            <option key={preset.value} value={preset.value}>
              {compact ? preset.label : `${preset.label} ${preset.value}`}
            </option>
          ))}
        </select>
        <button
          type="button"
          className={compact ? 'icon-btn icon-btn--sm' : 'btn btn--tiny'}
          disabled={disabled}
          onClick={() => onFill(fill)}
          data-testid="range-fill"
          aria-label="채움"
          title="채움"
        >
          <Icon name="fill" size={15} />
          {compact ? null : ' 채움'}
        </button>
      </span>
      <span className="range-bar__group">
        <select
          className="field__input field__input--tiny"
          value={numFmt}
          onChange={(event) => setNumFmt(event.target.value)}
          aria-label="표시 형식"
          data-testid="range-numfmt-select"
        >
          {NUM_FMTS.map((format) => (
            <option key={format.value} value={format.value}>
              {format.label}
            </option>
          ))}
        </select>
        <button
          type="button"
          className={compact ? 'icon-btn icon-btn--sm' : 'btn btn--tiny'}
          disabled={disabled || numFmt === ''}
          onClick={() => onNumFmt(numFmt)}
          data-testid="range-numfmt"
          aria-label="표시 형식 적용"
          title="표시 형식 적용"
        >
          {compact ? <Icon name="check" size={15} /> : '적용'}
        </button>
      </span>
      <button
        type="button"
        className={compact ? 'icon-btn icon-btn--sm' : 'btn btn--tiny'}
        disabled={disabled || !multi}
        onClick={onMerge}
        data-testid="range-merge"
        aria-label="셀 병합"
        title="셀 병합"
      >
        <Icon name="merge" size={15} />
        {compact ? null : ' 병합'}
      </button>
      <button
        type="button"
        className={compact ? 'icon-btn icon-btn--sm' : 'btn btn--tiny'}
        disabled={disabled}
        onClick={onUnmerge}
        data-testid="range-unmerge"
        aria-label="병합 해제"
        title="병합 해제"
      >
        <Icon name="split" size={15} />
        {compact ? null : ' 병합 해제'}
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
          className={compact ? 'icon-btn icon-btn--sm range-bar__glyph' : 'btn btn--tiny'}
          disabled={disabled || borderChoice === ''}
          onClick={() => {
            if (borderChoice === 'none') onBorder?.(null);
            else if (borderChoice !== '') onBorder?.({ all: borderChoice as BorderLineStyle, color: BORDER_COLOR });
          }}
          data-testid="range-border"
          aria-label="테두리 적용"
          title="선택 범위에 테두리 적용"
        >
          {compact ? '⊞' : '테두리'}
        </button>
      </span>
      <button
        type="button"
        className={compact ? 'icon-btn icon-btn--sm' : 'btn btn--tiny'}
        disabled={disabled}
        onClick={onClear}
        data-testid="range-clear"
        aria-label="내용 지우기"
        title="내용 지우기"
      >
        <Icon name="eraser" size={15} />
        {compact ? null : ' 지우기'}
      </button>
      {onRowInsert === undefined && onRowDelete === undefined && onColInsert === undefined && onColDelete === undefined ? null : (
        <span className="range-bar__group range-bar__structure" role="group" aria-label="행·열">
          {onRowInsert === undefined ? null : (
            <button
              type="button"
              className={compact ? 'icon-btn icon-btn--sm range-bar__glyph' : 'btn btn--tiny'}
              disabled={disabled}
              onClick={onRowInsert}
              data-testid="xlsx-row-insert"
              aria-label="행 삽입"
              title="선택한 행 위에 행 삽입"
            >
              행+
            </button>
          )}
          {onRowDelete === undefined ? null : (
            <button
              type="button"
              className={compact ? 'icon-btn icon-btn--sm range-bar__glyph' : 'btn btn--tiny'}
              disabled={disabled}
              onClick={onRowDelete}
              data-testid="xlsx-row-delete"
              aria-label="행 삭제"
              title="선택한 행 삭제"
            >
              행−
            </button>
          )}
          {onColInsert === undefined ? null : (
            <button
              type="button"
              className={compact ? 'icon-btn icon-btn--sm range-bar__glyph' : 'btn btn--tiny'}
              disabled={disabled}
              onClick={onColInsert}
              data-testid="xlsx-col-insert"
              aria-label="열 삽입"
              title="선택한 열 왼쪽에 열 삽입"
            >
              열+
            </button>
          )}
          {onColDelete === undefined ? null : (
            <button
              type="button"
              className={compact ? 'icon-btn icon-btn--sm range-bar__glyph' : 'btn btn--tiny'}
              disabled={disabled}
              onClick={onColDelete}
              data-testid="xlsx-col-delete"
              aria-label="열 삭제"
              title="선택한 열 삭제"
            >
              열−
            </button>
          )}
        </span>
      )}
    </div>
  );
}
