/**
 * `@pkpilot0026/cli` — PLACEHOLDER (Pickle A 소유)
 *
 * Gate A0 이후 `hd2lab-office <format> convert|inspect` 명령이 들어온다.
 * 지금은 진입점과 종료 코드만 정의한다.
 */

export const CLI_SCAFFOLD_VERSION = '0.0.0-scaffold' as const;

export const EXIT = {
  ok: 0,
  usage: 64,
  notImplemented: 78,
} as const;

if (import.meta.url === `file://${process.argv[1] ?? ''}`) {
  process.stderr.write('hd2lab-office: CLI는 Gate A0 범위입니다.\n');
  process.exit(EXIT.notImplemented);
}
