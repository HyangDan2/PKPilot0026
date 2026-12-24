# R2.0 client config examples — `HDAI/HD2AI` · `CHAI/CH2AI` (candidate, NOT RUN)

> **합성 placeholder만 있다.** 실제 경로·키·비밀·운영 데이터·비공개 SDK 소스 없음.
> 소비자 레포(`HDAI/HD2AI`, `CHAI/CH2AI`)는 **접근·수정·실등록·실행 모두 NOT RUN**이다.
> 소비자 레포 변경은 각 레포 PO의 별도 승인으로 제한된다(이 저장소는 소비자 레포를 건드리지 않는다).

## 파일

| 파일 | 용도 |
| --- | --- |
| `hdai-hd2ai.client-config.example.json` | `HDAI/HD2AI`용 최소 MCP client 설정 예시(`@mcpilot/client` `AgentMcpClient` 옵션 모양) |
| `chai-ch2ai.client-config.example.json` | `CHAI/CH2AI`용 최소 MCP client 설정 예시 |
| `office-module.manifest.example.json` | Office Module 설치 manifest 모양(MCPilot0001 platform `ModuleManifest`, A 확정 전 placeholder) |

## 정확한 호환 후보

- 클라이언트: **`@mcpilot/client` 0.1.0-alpha** (MCPilot0001 동결 SDK, Node ≥ 22, 공식 MCP TypeScript SDK 1.32.2)
  — `AgentMcpClient({ identity, servers, allowlist })`, stdio 우선·Streamable HTTP는 승인된 플랫폼에서만.
- 서버/플랫폼: **MCPilot0001** Module SDK + Office Module(= A 확정 산출물). 이 후보 시점에 Office Module 패키지는
  아직 공유되지 않았다.
- 도구 목록의 원천: `adapters/mcp` 기술자 (R1.3 계약 `1.3.0`, 118함수 — xlsx 25 · pptx 51 · docx 42).
  권한 후보: allow 25 · ask 83 · deny 10(삭제 계열).
  도구 이름 투영 후보: `functionId`의 `.` → `_`(예: `pptx.text.set` → `pptx_text_set`, 원본 ID 보존).
  모듈 생명주기 도구(open/create/save/close/status)는 A 모듈의 `tools/list`에서 확인한다.

## 반드시 확인할 불일치(통합 전 정리 필요)

- MCPilot0001 도구 이름 규칙 `^[a-zA-Z0-9_-]{1,64}$`(권장 `{module}_{action}`)은 점(`.`)을 거부한다.
  A 예상 계약은 `.` → `_` 단일 기계적 투영·원본 functionId 보존을 제시했고 B 패널이 그 투영으로 표시한다.
  예시의 `allowlist[].name`은 placeholder이며, 실제 이름은 서버의 `tools/list` 결과에서 읽어야 한다(최종 매핑은 A 확정).
- 예시 JSON의 `servers[].cwd`·`args`는 합성 placeholder다. 승인된 테스트 환경에서만 실제 값으로 치환한다.
- `environment`(stdio) / `bearerToken`(HTTP) provider는 JSON이 아니라 소비자 코드에서 비밀 저장소·런타임 환경을
  읽어 공급한다.

## 적용 절차

1. 각 레포 PO 승인 → 승인된 테스트 환경에서만 placeholder 치환(비밀은 환경/비밀 저장소).
2. `client.connect('office')` → `client.listTools('office')`로 발견된 도구 확인 → `allowlist`에 명시.
3. `callTool`로 조회 도구부터 확인, 이어 문서 변경 도구는 호스트 승인(`ask`)을 거쳐 확인.
4. 결과(도구 목록 digest·호출 결과·저장/재개방 digest)를 기록하고, 실행하지 못한 항목은 `NOT RUN`으로 남긴다.

## NOT RUN

- `HDAI/HD2AI`, `CHAI/CH2AI`에서의 실제 등록·발견·실행.
- Office Module 패키지 빌드·등록·MCP `initialize → tools/list → tools/call → save/reopen`.
- 실제 키·자격 증명을 사용한 어떤 호출도 하지 않았다.
