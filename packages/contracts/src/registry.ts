/**
 * 함수 레지스트리 · 적합성 검사(Conformance).
 *
 * `DocumentOperation`은 계약의 실행 단위다. 함수 카탈로그(레지스트리)는 빌드 타임
 * 메타데이터이고, 실행은 엔진이 바인딩한다.
 */

import type { DocumentFormat } from './format.js';
import type { ExecutionContext, FunctionDescription, FunctionIdentity } from './identity.js';
import type { ErrorCode, ErrorContract } from './errors.js';
import type { Capability, PreservationGrade, UnsupportedHandling } from './capability.js';
import type { InputSchema, OutputSchema } from './schema.js';
import type { ExecutionResult } from './result.js';

export interface DocumentOperation<Req, Res> {
  identity: FunctionIdentity;
  description: FunctionDescription;
  input: InputSchema;
  output: OutputSchema;
  errors: ErrorContract;
  capability: Capability;
  unsupported: UnsupportedHandling;
  execute(ctx: ExecutionContext, request: Req): Promise<ExecutionResult<Res>>;
}

export interface FunctionRegistryEntry {
  identity: FunctionIdentity;
  documentFormats: DocumentFormat[];
  inputSchemaId: string;
  outputSchemaId: string;
  errorCodes: ErrorCode[];
  preservation: PreservationGrade;
  creates: boolean;
  /** 이 함수가 계약을 지킨다는 증거(테스트 파일 경로). */
  evidence: string[];
}

export interface ConformanceCheck {
  id: string;
  description: string;
  /** 함수가 적합하려면 관측되어야 하는 것. */
  assert: string;
}

export const CONFORMANCE_CHECKS: readonly ConformanceCheck[] = [
  {
    id: 'CC-01',
    description: '정체성은 명시적이다',
    assert:
      '모든 명령은 documentId·revision과 ObjectIdentity를 지목한다. "현재 문서"라는 암묵적 대상은 없다.',
  },
  {
    id: 'CC-02',
    description: '쓰기 전 스키마 검증',
    assert: '요청은 입력 JSON Schema로 검증되고, 위반 시 파트를 한 바이트도 쓰지 않는다.',
  },
  {
    id: 'CC-03',
    description: '바이트 보존 성공',
    assert: 'meta.changedParts 밖의 파트는 입력 패키지와 바이트 동일하다.',
  },
  {
    id: 'CC-04',
    description: '미지원 기능은 살아남는다',
    assert: 'meta.unsupported가 보존된 기능을 나열하며, 삭제·재작성된 것은 없다.',
  },
  {
    id: 'CC-05',
    description: '리비전은 콘텐츠 주소다',
    assert: 'revisionAfter는 내보낸 바이트의 sha256과 같고, 실제 변경 뒤 revisionBefore와 다르다.',
  },
  {
    id: 'CC-06',
    description: '실패는 무변경이다',
    assert: '!ok일 때 내보낸 바이트는 입력 바이트와 같다(부분 쓰기 없음).',
  },
  {
    id: 'CC-07',
    description: '배치는 원자적이다',
    assert:
      'all-or-nothing 배치는 한 명령이라도 실패하면 문서를 바꾸지 않고, 같은 객체 중복은 BATCH_CONFLICT다.',
  },
  {
    id: 'CC-08',
    description: '엔진 간 동일 계약',
    assert:
      'XLSX 명령도 PPTX/DOCX와 같은 PartStore·ExecutionResult·정체성·리비전 타입을 쓴다.',
  },
  {
    id: 'CC-09',
    description: '배치는 선언한 원자성을 지킨다',
    assert:
      'all-or-nothing 배치는 한 명령이라도 실패하면 커밋 전 파트·리비전을 복원하고, 건너뛴 명령을 skipped로 보고한다.',
  },
  {
    id: 'CC-10',
    description: '트랜잭션은 실패를 삼키지 않는다',
    assert:
      'apply 실패는 ok:false로 돌려주고 기존 스테이징을 훼손하지 않는다. commit은 성공한 변경만 반영하며 abort는 시작 상태를 복원한다.',
  },
  {
    id: 'CC-11',
    description: 'Undo/Redo는 유효한 상태를 복원한다',
    assert:
      'undo 뒤 내보낸 바이트·리비전·파트가 직전 커밋 상태와 같고, redo가 그 상태를 다시 만든다.',
  },
  {
    id: 'CC-12',
    description: '참조 수명주기는 명시적이다',
    assert:
      'ref.check는 valid/moved/invalidated 중 하나를 돌려주며, invalidated를 found:true로 바꾸지 않는다. moved는 canonicalRef를 준다.',
  },
  {
    id: 'CC-13',
    description: '명령 결과는 공용 봉투다',
    assert:
      'CommandResult는 id·command·label·status·startedAt·finishedAt·durationMs·summary·data·warnings를 갖고, 실패는 status:error + error.code다.',
  },
];
