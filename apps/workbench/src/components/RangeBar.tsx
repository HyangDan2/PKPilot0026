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
}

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
}: RangeBarProps): React.JSX.Element {
  const [fill, setFill] = useState<string>(FILL_PRESETS[0].value);
  const [numFmt, setNumFmt] = useState<string>('');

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
    </div>
  );
}
