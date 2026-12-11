import { useState } from 'react';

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
}

const FILL_PRESETS = ['#FFD966', '#D9EAD3', '#DDEBF7', '#F4CCCC', '#EAD1DC'] as const;
const NUM_FMTS = [
  { value: '', label: '표시 형식' },
  { value: '#,##0', label: '#,##0' },
  { value: '#,##0.00', label: '#,##0.00' },
  { value: '0.0%', label: '0.0%' },
  { value: '0.00', label: '0.00' },
  { value: 'yyyy-mm-dd', label: 'yyyy-mm-dd' },
] as const;

/**
 * 범위 서식·병합 도구 막대 (B201·B203·B204).
 * 선택 범위(앵커 + 포커스)에 바로 적용한다.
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
}: RangeBarProps): React.JSX.Element {
  const [fill, setFill] = useState<string>(FILL_PRESETS[0]);
  const [numFmt, setNumFmt] = useState<string>('');

  return (
    <div className="range-bar" data-testid="range-bar" aria-label="범위 도구">
      <span className="range-bar__address" data-testid="range-address">
        {range}
        {multi ? <span className="tag tag--computed">범위</span> : null}
      </span>
      <button type="button" className="btn btn--tiny" disabled={disabled} onClick={onBold} data-testid="range-bold">
        <b>B</b> 굵게
      </button>
      <button type="button" className="btn btn--tiny" disabled={disabled} onClick={onColor} data-testid="range-color">
        글자색
      </button>
      <span className="range-bar__group">
        <select
          className="field__input field__input--tiny"
          value={fill}
          onChange={(event) => setFill(event.target.value)}
          aria-label="채움색"
          data-testid="range-fill-color"
        >
          {FILL_PRESETS.map((color) => (
            <option key={color} value={color}>
              {color}
            </option>
          ))}
        </select>
        <button type="button" className="btn btn--tiny" disabled={disabled} onClick={() => onFill(fill)} data-testid="range-fill">
          채움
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
          className="btn btn--tiny"
          disabled={disabled || numFmt === ''}
          onClick={() => onNumFmt(numFmt)}
          data-testid="range-numfmt"
        >
          적용
        </button>
      </span>
      <button type="button" className="btn btn--tiny" disabled={disabled || !multi} onClick={onMerge} data-testid="range-merge">
        병합
      </button>
      <button type="button" className="btn btn--tiny" disabled={disabled} onClick={onUnmerge} data-testid="range-unmerge">
        병합 해제
      </button>
      <button type="button" className="btn btn--tiny" disabled={disabled} onClick={onClear} data-testid="range-clear">
        지우기
      </button>
    </div>
  );
}
