/**
 * R1.1 Q7 — 한글 IME 조합 가드 단위 회귀 테스트.
 *
 * 실제 OS IME(macOS 두벌식·Windows MS IME)는 실행 환경에 없어 NOT RUN이다(실브라우저
 * 조합 이벤트는 tests/e2e/wo-r11-b-indep.spec.ts가 CDP로 확인한다). 여기서는 순수
 * 판정 함수가 `isComposing`·`keyCode 229`·compositionstart~end 경계를 빠짐없이
 * 양보하는지 고정한다.
 */
import { describe, expect, it } from 'vitest';

import { CompositionTracker, createCompositionTracker, isComposingKeyEvent } from '../composition';
import { isEditableTarget, shortcutFor } from '../shortcuts';

describe('isComposingKeyEvent — 조합 중 키다운 판정', () => {
  it('isComposing=true면 참', () => {
    expect(isComposingKeyEvent({ isComposing: true, keyCode: 13 })).toBe(true);
  });

  it('keyCode 229면 참(구형 WebView·일부 브라우저)', () => {
    expect(isComposingKeyEvent({ keyCode: 229 })).toBe(true);
    expect(isComposingKeyEvent({ isComposing: false, keyCode: 229 })).toBe(true);
  });

  it('React 합성 이벤트의 nativeEvent에 표시돼도 잡는다', () => {
    expect(isComposingKeyEvent({ nativeEvent: { isComposing: true } })).toBe(true);
    expect(isComposingKeyEvent({ nativeEvent: { keyCode: 229 } })).toBe(true);
  });

  it('일반 키다운은 거짓', () => {
    expect(isComposingKeyEvent({ key: 'Enter', isComposing: false, keyCode: 13 })).toBe(false);
    expect(isComposingKeyEvent({ key: 'z', keyCode: 90 })).toBe(false);
  });
});

describe('CompositionTracker — compositionstart ~ compositionend 구간', () => {
  it('조합 중에는 이벤트가 조합 표시를 안 해도 키를 양보하고 blur 커밋을 막는다', () => {
    const tracker = createCompositionTracker();
    expect(tracker.shouldIgnoreKey({ key: 'Enter', keyCode: 13 })).toBe(false);
    expect(tracker.canCommitOnBlur()).toBe(true);

    tracker.start();
    expect(tracker.composing).toBe(true);
    expect(tracker.shouldIgnoreKey({ key: 'Enter', keyCode: 13 })).toBe(true);
    expect(tracker.shouldIgnoreKey({ key: 'Escape', keyCode: 27 })).toBe(true);
    expect(tracker.shouldIgnoreKey({ key: 'z', keyCode: 90 })).toBe(true);
    expect(tracker.canCommitOnBlur()).toBe(false);
  });

  it('compositionend 직후 같은 태스크의 키다운도 1회 양보한 뒤 풀린다', async () => {
    const tracker = new CompositionTracker();
    tracker.start();
    tracker.end();
    expect(tracker.composing).toBe(false);
    expect(tracker.shouldIgnoreKey({ key: 'Enter', keyCode: 13 })).toBe(true);
    expect(tracker.canCommitOnBlur()).toBe(false);

    await new Promise((resolve) => setTimeout(resolve, 0));
    expect(tracker.shouldIgnoreKey({ key: 'Enter', keyCode: 13 })).toBe(false);
    expect(tracker.canCommitOnBlur()).toBe(true);
  });

  it('조합 종료 뒤에도 keyCode 229 Enter는 계속 양보한다', () => {
    const tracker = new CompositionTracker();
    tracker.reset();
    expect(tracker.shouldIgnoreKey({ key: 'Enter', keyCode: 229 })).toBe(true);
  });

  it('reset은 타이머와 상태를 모두 지운다', () => {
    const tracker = new CompositionTracker();
    tracker.start();
    tracker.end();
    tracker.reset();
    expect(tracker.composing).toBe(false);
    expect(tracker.shouldIgnoreKey({ key: 'Enter', keyCode: 13 })).toBe(false);
  });
});

describe('shortcutFor — 조합 중 엔진 단축키 양보(Duet X4)', () => {
  it('조합 중에는 Ctrl+Z·Ctrl+S·⌘+Z 모두 null', () => {
    expect(shortcutFor({ key: 'z', ctrlKey: true, isComposing: true })).toBeNull();
    expect(shortcutFor({ key: 's', metaKey: true, isComposing: true })).toBeNull();
    expect(shortcutFor({ key: 'b', ctrlKey: true, keyCode: 229 })).toBeNull();
  });

  it('조합이 아니면 기존 단축키가 그대로 남는다', () => {
    expect(shortcutFor({ key: 'z', ctrlKey: true })).toBe('undo');
    expect(shortcutFor({ key: 'z', ctrlKey: true, shiftKey: true })).toBe('redo');
    expect(shortcutFor({ key: 's', metaKey: true })).toBe('save');
    expect(shortcutFor({ key: 'b', ctrlKey: true })).toBe('bold');
  });
});

describe('isEditableTarget — contenteditable 변형도 입력 대상', () => {
  const fakeTarget = (closestResult: unknown): EventTarget =>
    ({
      closest: () => closestResult,
    }) as unknown as EventTarget;

  it('입력 요소면 참', () => {
    expect(isEditableTarget(fakeTarget({}))).toBe(true);
  });

  it('입력 요소가 아니면 거짓, null도 거짓', () => {
    expect(isEditableTarget(fakeTarget(null))).toBe(false);
    expect(isEditableTarget(null)).toBe(false);
  });
});
