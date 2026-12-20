/**
 * 한글 IME 조합 상태 가드 — R1.1 Q7 / Duet X3·X4.
 *
 * 한글 두벌식 입력은 글자 하나를 조합(composition)하는 동안 `keydown`마다
 * `isComposing === true`(Chromium 계열) 또는 `keyCode === 229`(구형·WebView)를 보낸다.
 * 이때 Enter·Esc·Ctrl/⌘+Z 같은 키를 엔진 단축키나 자동 커밋으로 처리하면
 *   · 조합 도중 글자가 커밋되거나(중복·깨짐)
 *   · 조합을 끝내려는 Enter가 문서 편집 커밋으로 소비되고
 *   · Esc가 드로어를 닫거나 편집을 취소해 버린다.
 *
 * 이 파일은 React·DOM에 의존하지 않는 순수 상태 기계다(Vitest에서 그대로 검증).
 * 브라우저의 `compositionstart` ~ `compositionend` 구간을 추적하고, 같은 틱에
 * 뒤따르는 Enter(keydown)까지 한 번 더 양보한다(Safari·Firefox가 조합 종료 뒤
 * `isComposing:false` Enter를 보내는 경우 방어).
 */

/** 키보드 이벤트에서 조합 여부 판정에 필요한 최소 필드(네이티브·React 합성 모두 구조적으로 만족). */
export interface CompositionKeyLike {
  readonly key?: string;
  readonly isComposing?: boolean;
  readonly keyCode?: number;
  readonly nativeEvent?: {
    readonly isComposing?: boolean;
    readonly keyCode?: number;
  };
}

/** 이 키 이벤트 자체가 IME 조합 중에 발생했는가. */
export function isComposingKeyEvent(event: CompositionKeyLike): boolean {
  if (event.isComposing === true) return true;
  if (event.keyCode === 229) return true;
  const native = event.nativeEvent;
  if (native !== undefined && (native.isComposing === true || native.keyCode === 229)) return true;
  return false;
}

type TimerHandle = ReturnType<typeof setTimeout>;

/**
 * 조합 구간 추적기. 인스턴스 하나를 화면(App) 또는 입력 컴포넌트가 공유한다.
 *
 * - `start()`: compositionstart — 조합 중.
 * - `end()`: compositionend — 조합 종료. 같은 태스크에 뒤따르는 키다운 1회를 더 양보한다.
 * - `shouldIgnoreKey(event)`: 조합 중이거나 그 직후의 키다운이면 true → 호출자는 키를
 *   preventDefault·커밋·단축키 실행 없이 그대로 돌려보내야 한다.
 * - `canCommitOnBlur()`: blur 커밋 가드 — 조합 중에는 blur로 커밋하지 않는다.
 */
export class CompositionTracker {
  private active = false;
  private recentEnd = false;
  private releaseTimer: TimerHandle | null = null;

  start(): void {
    this.active = true;
    this.recentEnd = false;
    if (this.releaseTimer !== null) {
      clearTimeout(this.releaseTimer);
      this.releaseTimer = null;
    }
  }

  end(): void {
    this.active = false;
    this.recentEnd = true;
    if (this.releaseTimer !== null) clearTimeout(this.releaseTimer);
    this.releaseTimer = setTimeout(() => {
      this.recentEnd = false;
      this.releaseTimer = null;
    }, 0);
  }

  /** 테스트·포커스 이동에서 상태를 초기화한다. */
  reset(): void {
    this.active = false;
    this.recentEnd = false;
    if (this.releaseTimer !== null) {
      clearTimeout(this.releaseTimer);
      this.releaseTimer = null;
    }
  }

  /** 지금 조합 중인가(compositionstart ~ compositionend). */
  get composing(): boolean {
    return this.active;
  }

  /** 조합 중이거나 조합 종료 직후(같은 태스크)인가 — blur 커밋을 막는 기준. */
  get justEnded(): boolean {
    return this.recentEnd;
  }

  /** 이 키다운을 엔진·커밋·단축키에서 양보해야 하는가. */
  shouldIgnoreKey(event: CompositionKeyLike): boolean {
    return this.active || this.recentEnd || isComposingKeyEvent(event);
  }

  /** blur·포커스 이탈 시 자동 커밋을 해도 되는가. */
  canCommitOnBlur(): boolean {
    return !this.active && !this.recentEnd;
  }
}

export function createCompositionTracker(): CompositionTracker {
  return new CompositionTracker();
}
