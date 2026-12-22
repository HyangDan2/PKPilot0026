# OSS LICENSE REPORT — R1.0 RC

**PKPilot0026 — Office Standalone** · 생성기 `docs/engineering-a/wo-0006/tools/oss-license-report.mjs`
대상: `package-lock.json`(lockfileVersion 3)의 **런타임** 의존성 203개 · dev 전용 5개는 제품에 배포되지 않아 제외

## 1. 판정 요약

두 채널을 나눠 판정한다. **제품 릴리스 판정은 웹 배포물(정적 Workbench)** 기준이고, Node 전용 코덱 경로는 별도로 기록한다.

| 채널 | 패키지 | permissive | review | weak-copyleft | strong-copyleft | unknown |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| 웹 배포물(정적 Workbench) | 37 | 37 | 0 | 0 | 0 | 0 |
| Node 전용(exceljs 코덱) | 166 | 165 | 0 | 0 | 0 | 1 |

| 분류 | 개수(전체) | 판정 |
| --- | ---: | --- |
| permissive | 202 | 허용 — 저작권 고지 유지 |
| weak-copyleft | 0 | 조건부 — 라이브러리로만 링크, 고지·소스 제공 조건 확인 |
| strong-copyleft | 0 | **차단/PO 판단** — 제품 결합 방식 검토 필요 |
| review | 0 | **차단** — 라이선스 문구 확인 필요 |
| unknown | 1 | **차단** — 라이선스 미표기 |

**웹 배포물 결론: 배포 차단 사유 없음 (100% 퍼미시브).**

Node 전용 경로에 라이선스를 확인할 수 없는 패키지 **1건**이 있다(아래 §3). 정적 웹 배포물에는 포함되지 않지만, 데스크톱·CLI에서 ExcelJS 코덱을 배포하기 전에 정리가 필요하다 — Pickle B 조치 항목.

## 2. 라이선스 분포

| 라이선스 | 패키지 수 |
| --- | ---: |
| MIT | 177 |
| ISC | 13 |
| MIT OR Apache-2.0 | 2 |
| Apache-2.0 | 2 |
| BSD-3-Clause | 2 |
| Apache-2.0 OR MIT | 1 |
| Unlicense | 1 |
| (none) | 1 |
| MIT/X11 | 1 |
| BlueOak-1.0.0 | 1 |
| (MIT OR GPL-3.0-or-later) | 1 |
| (MIT AND Zlib) | 1 |

## 3. 라이선스 미확인 패키지 (Node 전용 경로)

| 패키지 | 버전 | 경로 | 왜 미확인인가 | 조치 |
| --- | --- | --- | --- | --- |
| `buffers` | 0.1.1 | `node_modules/buffers` | lock·registry·패키지에 license 필드가 없고 업스트림 저장소도 사라졌다(404) | `unzipper`를 쓰지 않도록 B가 ExcelJS 드라이버 경로를 정리하거나, 라이선스가 확인된 포크로 교체 |

이 패키지는 `exceljs → unzipper → binary → buffers` 경로로만 들어온다. 정적 Workbench 번들의 비공개 소스맵 빌드(소스맵 20개 · 공개 dist 소스맵 0개)가 가리키는 OSS는 `@nodable/entities` · `@tauri-apps/api` · `@tauri-apps/plugin-dialog` · `@tauri-apps/plugin-fs` · `anynum` · `docx` · `fast-xml-parser` · `fflate` · `is-unsafe` · `jszip` · `path-expression-matcher` · `pptxgenjs` · `react` · `react-dom` · `scheduler` · `strnum` · `xml-naming`뿐이며, `exceljs`·`unzipper`는 없다.

## 4. 직접 의존성 (워크스페이스별 런타임)

| 워크스페이스 | 런타임 의존성 |
| --- | --- |
| `adapters/mcp` | — |
| `adapters/node` | — |
| `apps/cli` | — |
| `apps/desktop` | — |
| `apps/workbench` | `@tauri-apps/api` · `@tauri-apps/plugin-dialog` · `@tauri-apps/plugin-fs` · `react` · `react-dom` |
| `apps/workbench/node_modules/@vitejs/plugin-react` | `@rolldown/pluginutils` |
| `packages/contracts` | — |
| `packages/core` | — |
| `packages/docx` | `docx` |
| `packages/opc` | `fast-xml-parser` · `fflate` |
| `packages/pptx` | `pptxgenjs` |
| `packages/xlsx` | `exceljs` · `fast-xml-parser` · `fflate` |

## 5. 전체 런타임 의존성

| 패키지 | 버전 | 라이선스 | 분류 | 채널 | 출처 |
| --- | --- | --- | --- | --- | --- |
| `@fast-csv/format` | 4.3.5 | MIT | permissive | node-only | npm:@fast-csv/format/-/format-4.3.5.tgz |
| `@fast-csv/parse` | 4.3.6 | MIT | permissive | node-only | npm:@fast-csv/parse/-/parse-4.3.6.tgz |
| `@nodable/entities` | 3.1.0 | MIT | permissive | web | npm:@nodable/entities/-/entities-3.1.0.tgz |
| `@rolldown/pluginutils` | 1.1.2 | MIT | permissive | web | npm:@rolldown/pluginutils/-/pluginutils-1.1.2.tgz |
| `@tauri-apps/api` | 2.13.0 | Apache-2.0 OR MIT | permissive | web | npm:@tauri-apps/api/-/api-2.13.0.tgz |
| `@tauri-apps/plugin-dialog` | 2.9.0 | MIT OR Apache-2.0 | permissive | web | npm:@tauri-apps/plugin-dialog/-/plugin-dialog-2.9.0.tgz |
| `@tauri-apps/plugin-fs` | 2.8.0 | MIT OR Apache-2.0 | permissive | web | npm:@tauri-apps/plugin-fs/-/plugin-fs-2.8.0.tgz |
| `@types/node` | 26.6.12 | MIT | permissive | web | npm:@types/node/-/node-26.6.12.tgz |
| `@types/node` | 22.20.8 | MIT | permissive | web | npm:@types/node/-/node-22.20.8.tgz |
| `@types/node` | 14.18.63 | MIT | permissive | node-only | npm:@types/node/-/node-14.18.63.tgz |
| `anynum` | 1.0.1 | MIT | permissive | web | npm:anynum/-/anynum-1.0.1.tgz |
| `archiver` | 5.3.2 | MIT | permissive | node-only | npm:archiver/-/archiver-5.3.2.tgz |
| `archiver-utils` | 2.1.0 | MIT | permissive | node-only | npm:archiver-utils/-/archiver-utils-2.1.0.tgz |
| `archiver-utils` | 3.0.4 | MIT | permissive | node-only | npm:archiver-utils/-/archiver-utils-3.0.4.tgz |
| `array-buffer-byte-length` | 1.0.2 | MIT | permissive | node-only | npm:array-buffer-byte-length/-/array-buffer-byte-length-1.0.2.tgz |
| `arraybuffer.prototype.slice` | 1.0.4 | MIT | permissive | node-only | npm:arraybuffer.prototype.slice/-/arraybuffer.prototype.slice-1.0.4.tgz |
| `async` | 3.2.6 | MIT | permissive | node-only | npm:async/-/async-3.2.6.tgz |
| `async-function` | 1.0.0 | MIT | permissive | node-only | npm:async-function/-/async-function-1.0.0.tgz |
| `available-typed-arrays` | 1.0.7 | MIT | permissive | node-only | npm:available-typed-arrays/-/available-typed-arrays-1.0.7.tgz |
| `balanced-match` | 1.0.2 | MIT | permissive | node-only | npm:balanced-match/-/balanced-match-1.0.2.tgz |
| `base64-js` | 1.5.1 | MIT | permissive | node-only | npm:base64-js/-/base64-js-1.5.1.tgz |
| `big-integer` | 1.6.52 | Unlicense | permissive | node-only | npm:big-integer/-/big-integer-1.6.52.tgz |
| `binary` | 0.3.0 | MIT | permissive | node-only | npm:binary/-/binary-0.3.0.tgz |
| `bl` | 4.1.0 | MIT | permissive | node-only | npm:bl/-/bl-4.1.0.tgz |
| `bluebird` | 3.4.7 | MIT | permissive | node-only | npm:bluebird/-/bluebird-3.4.7.tgz |
| `brace-expansion` | 2.1.8 | MIT | permissive | node-only | npm:brace-expansion/-/brace-expansion-2.1.8.tgz |
| `brace-expansion` | 1.1.22 | MIT | permissive | node-only | npm:brace-expansion/-/brace-expansion-1.1.22.tgz |
| `buffer` | 5.7.1 | MIT | permissive | node-only | npm:buffer/-/buffer-5.7.1.tgz |
| `buffer-crc32` | 0.2.13 | MIT | permissive | node-only | npm:buffer-crc32/-/buffer-crc32-0.2.13.tgz |
| `buffer-indexof-polyfill` | 1.0.2 | MIT | permissive | node-only | npm:buffer-indexof-polyfill/-/buffer-indexof-polyfill-1.0.2.tgz |
| `buffers` | 0.1.1 | (none) | unknown | node-only | npm:buffers/-/buffers-0.1.1.tgz |
| `call-bind` | 1.0.9 | MIT | permissive | node-only | npm:call-bind/-/call-bind-1.0.9.tgz |
| `call-bind-apply-helpers` | 1.0.2 | MIT | permissive | node-only | npm:call-bind-apply-helpers/-/call-bind-apply-helpers-1.0.2.tgz |
| `call-bound` | 1.0.4 | MIT | permissive | node-only | npm:call-bound/-/call-bound-1.0.4.tgz |
| `chainsaw` | 0.1.0 | MIT/X11 | permissive | node-only | npm:chainsaw/-/chainsaw-0.1.0.tgz |
| `compress-commons` | 4.1.2 | MIT | permissive | node-only | npm:compress-commons/-/compress-commons-4.1.2.tgz |
| `concat-map` | 0.0.1 | MIT | permissive | node-only | npm:concat-map/-/concat-map-0.0.1.tgz |
| `core-util-is` | 1.0.3 | MIT | permissive | web | npm:core-util-is/-/core-util-is-1.0.3.tgz |
| `crc-32` | 1.2.2 | Apache-2.0 | permissive | node-only | npm:crc-32/-/crc-32-1.2.2.tgz |
| `crc32-stream` | 4.0.3 | MIT | permissive | node-only | npm:crc32-stream/-/crc32-stream-4.0.3.tgz |
| `data-view-buffer` | 1.0.2 | MIT | permissive | node-only | npm:data-view-buffer/-/data-view-buffer-1.0.2.tgz |
| `data-view-byte-length` | 1.0.2 | MIT | permissive | node-only | npm:data-view-byte-length/-/data-view-byte-length-1.0.2.tgz |
| `data-view-byte-offset` | 1.0.1 | MIT | permissive | node-only | npm:data-view-byte-offset/-/data-view-byte-offset-1.0.1.tgz |
| `dayjs` | 1.11.23 | MIT | permissive | node-only | npm:dayjs/-/dayjs-1.11.23.tgz |
| `define-data-property` | 1.1.4 | MIT | permissive | node-only | npm:define-data-property/-/define-data-property-1.1.4.tgz |
| `define-properties` | 1.2.1 | MIT | permissive | node-only | npm:define-properties/-/define-properties-1.2.1.tgz |
| `docx` | 9.16.2 | MIT | permissive | web | npm:docx/-/docx-9.16.2.tgz |
| `dunder-proto` | 1.0.1 | MIT | permissive | node-only | npm:dunder-proto/-/dunder-proto-1.0.1.tgz |
| `duplexer2` | 0.1.4 | BSD-3-Clause | permissive | node-only | npm:duplexer2/-/duplexer2-0.1.4.tgz |
| `end-of-stream` | 1.4.5 | MIT | permissive | node-only | npm:end-of-stream/-/end-of-stream-1.4.5.tgz |
| `es-abstract` | 1.24.2 | MIT | permissive | node-only | npm:es-abstract/-/es-abstract-1.24.2.tgz |
| `es-abstract-get` | 1.0.0 | MIT | permissive | node-only | npm:es-abstract-get/-/es-abstract-get-1.0.0.tgz |
| `es-define-property` | 1.0.1 | MIT | permissive | node-only | npm:es-define-property/-/es-define-property-1.0.1.tgz |
| `es-errors` | 1.3.0 | MIT | permissive | node-only | npm:es-errors/-/es-errors-1.3.0.tgz |
| `es-object-atoms` | 1.1.2 | MIT | permissive | node-only | npm:es-object-atoms/-/es-object-atoms-1.1.2.tgz |
| `es-set-tostringtag` | 2.1.0 | MIT | permissive | node-only | npm:es-set-tostringtag/-/es-set-tostringtag-2.1.0.tgz |
| `es-to-primitive` | 1.3.4 | MIT | permissive | node-only | npm:es-to-primitive/-/es-to-primitive-1.3.4.tgz |
| `exceljs` | 4.4.0 | MIT | permissive | node-only | npm:exceljs/-/exceljs-4.4.0.tgz |
| `fast-csv` | 4.3.6 | MIT | permissive | node-only | npm:fast-csv/-/fast-csv-4.3.6.tgz |
| `fast-xml-builder` | 1.3.2 | MIT | permissive | web | npm:fast-xml-builder/-/fast-xml-builder-1.3.2.tgz |
| `fast-xml-parser` | 5.12.1 | MIT | permissive | web | npm:fast-xml-parser/-/fast-xml-parser-5.12.1.tgz |
| `fflate` | 0.8.4 | MIT | permissive | web | npm:fflate/-/fflate-0.8.4.tgz |
| `for-each` | 0.3.5 | MIT | permissive | node-only | npm:for-each/-/for-each-0.3.5.tgz |
| `fs-constants` | 1.0.0 | MIT | permissive | node-only | npm:fs-constants/-/fs-constants-1.0.0.tgz |
| `fs.realpath` | 1.0.0 | ISC | permissive | node-only | npm:fs.realpath/-/fs.realpath-1.0.0.tgz |
| `fstream` | 1.0.12 | ISC | permissive | node-only | npm:fstream/-/fstream-1.0.12.tgz |
| `function-bind` | 1.1.2 | MIT | permissive | node-only | npm:function-bind/-/function-bind-1.1.2.tgz |
| `function.prototype.name` | 1.2.0 | MIT | permissive | node-only | npm:function.prototype.name/-/function.prototype.name-1.2.0.tgz |
| `functions-have-names` | 1.2.3 | MIT | permissive | node-only | npm:functions-have-names/-/functions-have-names-1.2.3.tgz |
| `generator-function` | 2.0.1 | MIT | permissive | node-only | npm:generator-function/-/generator-function-2.0.1.tgz |
| `get-intrinsic` | 1.3.0 | MIT | permissive | node-only | npm:get-intrinsic/-/get-intrinsic-1.3.0.tgz |
| `get-proto` | 1.0.1 | MIT | permissive | node-only | npm:get-proto/-/get-proto-1.0.1.tgz |
| `get-symbol-description` | 1.1.0 | MIT | permissive | node-only | npm:get-symbol-description/-/get-symbol-description-1.1.0.tgz |
| `glob` | 7.2.3 | ISC | permissive | node-only | npm:glob/-/glob-7.2.3.tgz |
| `globalthis` | 1.0.4 | MIT | permissive | node-only | npm:globalthis/-/globalthis-1.0.4.tgz |
| `gopd` | 1.2.0 | MIT | permissive | node-only | npm:gopd/-/gopd-1.2.0.tgz |
| `graceful-fs` | 4.2.12 | BlueOak-1.0.0 | permissive | node-only | npm:graceful-fs/-/graceful-fs-4.2.12.tgz |
| `has-bigints` | 1.1.0 | MIT | permissive | node-only | npm:has-bigints/-/has-bigints-1.1.0.tgz |
| `has-property-descriptors` | 1.0.2 | MIT | permissive | node-only | npm:has-property-descriptors/-/has-property-descriptors-1.0.2.tgz |
| `has-proto` | 1.2.0 | MIT | permissive | node-only | npm:has-proto/-/has-proto-1.2.0.tgz |
| `has-symbols` | 1.1.0 | MIT | permissive | node-only | npm:has-symbols/-/has-symbols-1.1.0.tgz |
| `has-tostringtag` | 1.0.2 | MIT | permissive | node-only | npm:has-tostringtag/-/has-tostringtag-1.0.2.tgz |
| `hasown` | 2.0.4 | MIT | permissive | node-only | npm:hasown/-/hasown-2.0.4.tgz |
| `https` | 1.0.0 | ISC | permissive | web | npm:https/-/https-1.0.0.tgz |
| `ieee754` | 1.2.1 | BSD-3-Clause | permissive | node-only | npm:ieee754/-/ieee754-1.2.1.tgz |
| `image-size` | 1.2.1 | MIT | permissive | web | npm:image-size/-/image-size-1.2.1.tgz |
| `immediate` | 3.0.6 | MIT | permissive | web | npm:immediate/-/immediate-3.0.6.tgz |
| `inflight` | 1.0.6 | ISC | permissive | node-only | npm:inflight/-/inflight-1.0.6.tgz |
| `inherits` | 2.0.4 | ISC | permissive | node-only | npm:inherits/-/inherits-2.0.4.tgz |
| `internal-slot` | 1.1.0 | MIT | permissive | node-only | npm:internal-slot/-/internal-slot-1.1.0.tgz |
| `is-array-buffer` | 3.0.5 | MIT | permissive | node-only | npm:is-array-buffer/-/is-array-buffer-3.0.5.tgz |
| `is-async-function` | 2.1.1 | MIT | permissive | node-only | npm:is-async-function/-/is-async-function-2.1.1.tgz |
| `is-bigint` | 1.1.0 | MIT | permissive | node-only | npm:is-bigint/-/is-bigint-1.1.0.tgz |
| `is-boolean-object` | 1.2.2 | MIT | permissive | node-only | npm:is-boolean-object/-/is-boolean-object-1.2.2.tgz |
| `is-callable` | 1.2.7 | MIT | permissive | node-only | npm:is-callable/-/is-callable-1.2.7.tgz |
| `is-data-view` | 1.0.2 | MIT | permissive | node-only | npm:is-data-view/-/is-data-view-1.0.2.tgz |
| `is-date-object` | 1.1.0 | MIT | permissive | node-only | npm:is-date-object/-/is-date-object-1.1.0.tgz |
| `is-document.all` | 1.0.0 | MIT | permissive | node-only | npm:is-document.all/-/is-document.all-1.0.0.tgz |
| `is-finalizationregistry` | 1.1.1 | MIT | permissive | node-only | npm:is-finalizationregistry/-/is-finalizationregistry-1.1.1.tgz |
| `is-generator-function` | 1.1.2 | MIT | permissive | node-only | npm:is-generator-function/-/is-generator-function-1.1.2.tgz |
| `is-map` | 2.0.3 | MIT | permissive | node-only | npm:is-map/-/is-map-2.0.3.tgz |
| `is-negative-zero` | 2.0.3 | MIT | permissive | node-only | npm:is-negative-zero/-/is-negative-zero-2.0.3.tgz |
| `is-number-object` | 1.1.1 | MIT | permissive | node-only | npm:is-number-object/-/is-number-object-1.1.1.tgz |
| `is-regex` | 1.2.1 | MIT | permissive | node-only | npm:is-regex/-/is-regex-1.2.1.tgz |
| `is-set` | 2.0.3 | MIT | permissive | node-only | npm:is-set/-/is-set-2.0.3.tgz |
| `is-shared-array-buffer` | 1.0.4 | MIT | permissive | node-only | npm:is-shared-array-buffer/-/is-shared-array-buffer-1.0.4.tgz |
| `is-string` | 1.1.1 | MIT | permissive | node-only | npm:is-string/-/is-string-1.1.1.tgz |
| `is-symbol` | 1.1.1 | MIT | permissive | node-only | npm:is-symbol/-/is-symbol-1.1.1.tgz |
| `is-typed-array` | 1.1.15 | MIT | permissive | node-only | npm:is-typed-array/-/is-typed-array-1.1.15.tgz |
| `is-unsafe` | 2.0.3 | MIT | permissive | web | npm:is-unsafe/-/is-unsafe-2.0.3.tgz |
| `is-weakmap` | 2.0.2 | MIT | permissive | node-only | npm:is-weakmap/-/is-weakmap-2.0.2.tgz |
| `is-weakref` | 1.1.1 | MIT | permissive | node-only | npm:is-weakref/-/is-weakref-1.1.1.tgz |
| `is-weakset` | 2.0.4 | MIT | permissive | node-only | npm:is-weakset/-/is-weakset-2.0.4.tgz |
| `isarray` | 1.0.0 | MIT | permissive | web | npm:isarray/-/isarray-1.0.0.tgz |
| `isarray` | 2.0.5 | MIT | permissive | node-only | npm:isarray/-/isarray-2.0.5.tgz |
| `jszip` | 3.10.2 | (MIT OR GPL-3.0-or-later) | permissive | web | npm:jszip/-/jszip-3.10.2.tgz |
| `lazystream` | 1.0.1 | MIT | permissive | node-only | npm:lazystream/-/lazystream-1.0.1.tgz |
| `lie` | 3.3.0 | MIT | permissive | web | npm:lie/-/lie-3.3.0.tgz |
| `listenercount` | 1.0.1 | ISC | permissive | node-only | npm:listenercount/-/listenercount-1.0.1.tgz |
| `lodash.defaults` | 4.2.0 | MIT | permissive | node-only | npm:lodash.defaults/-/lodash.defaults-4.2.0.tgz |
| `lodash.difference` | 4.5.0 | MIT | permissive | node-only | npm:lodash.difference/-/lodash.difference-4.5.0.tgz |
| `lodash.escaperegexp` | 4.1.2 | MIT | permissive | node-only | npm:lodash.escaperegexp/-/lodash.escaperegexp-4.1.2.tgz |
| `lodash.flatten` | 4.4.0 | MIT | permissive | node-only | npm:lodash.flatten/-/lodash.flatten-4.4.0.tgz |
| `lodash.groupby` | 4.6.0 | MIT | permissive | node-only | npm:lodash.groupby/-/lodash.groupby-4.6.0.tgz |
| `lodash.isboolean` | 3.0.3 | MIT | permissive | node-only | npm:lodash.isboolean/-/lodash.isboolean-3.0.3.tgz |
| `lodash.isequal` | 4.5.0 | MIT | permissive | node-only | npm:lodash.isequal/-/lodash.isequal-4.5.0.tgz |
| `lodash.isfunction` | 3.0.9 | MIT | permissive | node-only | npm:lodash.isfunction/-/lodash.isfunction-3.0.9.tgz |
| `lodash.isnil` | 4.0.0 | MIT | permissive | node-only | npm:lodash.isnil/-/lodash.isnil-4.0.0.tgz |
| `lodash.isplainobject` | 4.0.6 | MIT | permissive | node-only | npm:lodash.isplainobject/-/lodash.isplainobject-4.0.6.tgz |
| `lodash.isundefined` | 3.0.1 | MIT | permissive | node-only | npm:lodash.isundefined/-/lodash.isundefined-3.0.1.tgz |
| `lodash.union` | 4.6.0 | MIT | permissive | node-only | npm:lodash.union/-/lodash.union-4.6.0.tgz |
| `lodash.uniq` | 4.5.0 | MIT | permissive | node-only | npm:lodash.uniq/-/lodash.uniq-4.5.0.tgz |
| `math-intrinsics` | 1.1.0 | MIT | permissive | node-only | npm:math-intrinsics/-/math-intrinsics-1.1.0.tgz |
| `minimatch` | 5.1.9 | ISC | permissive | node-only | npm:minimatch/-/minimatch-5.1.9.tgz |
| `minimatch` | 3.1.5 | ISC | permissive | node-only | npm:minimatch/-/minimatch-3.1.5.tgz |
| `minimist` | 1.2.8 | MIT | permissive | node-only | npm:minimist/-/minimist-1.2.8.tgz |
| `mkdirp` | 0.5.6 | MIT | permissive | node-only | npm:mkdirp/-/mkdirp-0.5.6.tgz |
| `nanoid` | 6.0.2 | MIT | permissive | web | npm:nanoid/-/nanoid-6.0.2.tgz |
| `normalize-path` | 3.0.0 | MIT | permissive | node-only | npm:normalize-path/-/normalize-path-3.0.0.tgz |
| `object-inspect` | 1.14.0 | MIT | permissive | node-only | npm:object-inspect/-/object-inspect-1.14.0.tgz |
| `object-keys` | 1.1.1 | MIT | permissive | node-only | npm:object-keys/-/object-keys-1.1.1.tgz |
| `object.assign` | 4.1.7 | MIT | permissive | node-only | npm:object.assign/-/object.assign-4.1.7.tgz |
| `once` | 1.4.0 | ISC | permissive | node-only | npm:once/-/once-1.4.0.tgz |
| `own-keys` | 1.0.2 | MIT | permissive | node-only | npm:own-keys/-/own-keys-1.0.2.tgz |
| `pako` | 1.0.11 | (MIT AND Zlib) | permissive | web | npm:pako/-/pako-1.0.11.tgz |
| `path-expression-matcher` | 1.6.2 | MIT | permissive | web | npm:path-expression-matcher/-/path-expression-matcher-1.6.2.tgz |
| `path-is-absolute` | 1.0.1 | MIT | permissive | node-only | npm:path-is-absolute/-/path-is-absolute-1.0.1.tgz |
| `possible-typed-array-names` | 1.1.0 | MIT | permissive | node-only | npm:possible-typed-array-names/-/possible-typed-array-names-1.1.0.tgz |
| `pptxgenjs` | 4.0.1 | MIT | permissive | web | npm:pptxgenjs/-/pptxgenjs-4.0.1.tgz |
| `process-nextick-args` | 2.0.1 | MIT | permissive | web | npm:process-nextick-args/-/process-nextick-args-2.0.1.tgz |
| `queue` | 6.0.2 | MIT | permissive | web | npm:queue/-/queue-6.0.2.tgz |
| `react` | 19.3.1 | MIT | permissive | web | npm:react/-/react-19.3.1.tgz |
| `react-dom` | 19.3.1 | MIT | permissive | web | npm:react-dom/-/react-dom-19.3.1.tgz |
| `readable-stream` | 3.6.2 | MIT | permissive | node-only | npm:readable-stream/-/readable-stream-3.6.2.tgz |
| `readable-stream` | 2.3.8 | MIT | permissive | web | npm:readable-stream/-/readable-stream-2.3.8.tgz |
| `readdir-glob` | 1.1.3 | Apache-2.0 | permissive | node-only | npm:readdir-glob/-/readdir-glob-1.1.3.tgz |
| `reflect.getprototypeof` | 1.0.10 | MIT | permissive | node-only | npm:reflect.getprototypeof/-/reflect.getprototypeof-1.0.10.tgz |
| `regexp.prototype.flags` | 1.5.4 | MIT | permissive | node-only | npm:regexp.prototype.flags/-/regexp.prototype.flags-1.5.4.tgz |
| `rimraf` | 2.7.1 | ISC | permissive | node-only | npm:rimraf/-/rimraf-2.7.1.tgz |
| `safe-array-concat` | 1.1.4 | MIT | permissive | node-only | npm:safe-array-concat/-/safe-array-concat-1.1.4.tgz |
| `safe-buffer` | 5.1.2 | MIT | permissive | web | npm:safe-buffer/-/safe-buffer-5.1.2.tgz |
| `safe-buffer` | 5.2.1 | MIT | permissive | node-only | npm:safe-buffer/-/safe-buffer-5.2.1.tgz |
| `safe-push-apply` | 1.0.0 | MIT | permissive | node-only | npm:safe-push-apply/-/safe-push-apply-1.0.0.tgz |
| `safe-regex-test` | 1.1.0 | MIT | permissive | node-only | npm:safe-regex-test/-/safe-regex-test-1.1.0.tgz |
| `saxes` | 5.0.1 | ISC | permissive | node-only | npm:saxes/-/saxes-5.0.1.tgz |
| `scheduler` | 0.28.0 | MIT | permissive | web | npm:scheduler/-/scheduler-0.28.0.tgz |
| `set-function-length` | 1.2.2 | MIT | permissive | node-only | npm:set-function-length/-/set-function-length-1.2.2.tgz |
| `set-function-name` | 2.0.2 | MIT | permissive | node-only | npm:set-function-name/-/set-function-name-2.0.2.tgz |
| `set-proto` | 1.0.0 | MIT | permissive | node-only | npm:set-proto/-/set-proto-1.0.0.tgz |
| `setimmediate` | 1.0.5 | MIT | permissive | web | npm:setimmediate/-/setimmediate-1.0.5.tgz |
| `side-channel` | 1.1.1 | MIT | permissive | node-only | npm:side-channel/-/side-channel-1.1.1.tgz |
| `side-channel-list` | 1.0.1 | MIT | permissive | node-only | npm:side-channel-list/-/side-channel-list-1.0.1.tgz |
| `side-channel-map` | 1.0.1 | MIT | permissive | node-only | npm:side-channel-map/-/side-channel-map-1.0.1.tgz |
| `side-channel-weakmap` | 1.0.2 | MIT | permissive | node-only | npm:side-channel-weakmap/-/side-channel-weakmap-1.0.2.tgz |
| `stop-iteration-iterator` | 1.1.0 | MIT | permissive | node-only | npm:stop-iteration-iterator/-/stop-iteration-iterator-1.1.0.tgz |
| `string.prototype.trim` | 1.2.11 | MIT | permissive | node-only | npm:string.prototype.trim/-/string.prototype.trim-1.2.11.tgz |
| `string.prototype.trimend` | 1.0.10 | MIT | permissive | node-only | npm:string.prototype.trimend/-/string.prototype.trimend-1.0.10.tgz |
| `string.prototype.trimstart` | 1.0.8 | MIT | permissive | node-only | npm:string.prototype.trimstart/-/string.prototype.trimstart-1.0.8.tgz |
| `string_decoder` | 1.4.0 | MIT | permissive | node-only | npm:string_decoder/-/string_decoder-1.4.0.tgz |
| `string_decoder` | 1.1.1 | MIT | permissive | web | npm:string_decoder/-/string_decoder-1.1.1.tgz |
| `strnum` | 2.5.1 | MIT | permissive | web | npm:strnum/-/strnum-2.5.1.tgz |
| `tar-stream` | 2.2.0 | MIT | permissive | node-only | npm:tar-stream/-/tar-stream-2.2.0.tgz |
| `tmp` | 0.2.7 | MIT | permissive | node-only | npm:tmp/-/tmp-0.2.7.tgz |
| `traverse` | 0.3.10 | MIT | permissive | node-only | npm:traverse/-/traverse-0.3.10.tgz |
| `typed-array-buffer` | 1.0.3 | MIT | permissive | node-only | npm:typed-array-buffer/-/typed-array-buffer-1.0.3.tgz |
| `typed-array-byte-length` | 1.0.3 | MIT | permissive | node-only | npm:typed-array-byte-length/-/typed-array-byte-length-1.0.3.tgz |
| `typed-array-byte-offset` | 1.0.5 | MIT | permissive | node-only | npm:typed-array-byte-offset/-/typed-array-byte-offset-1.0.5.tgz |
| `typed-array-length` | 1.0.8 | MIT | permissive | node-only | npm:typed-array-length/-/typed-array-length-1.0.8.tgz |
| `typedarray.prototype.slice` | 1.0.6 | MIT | permissive | node-only | npm:typedarray.prototype.slice/-/typedarray.prototype.slice-1.0.6.tgz |
| `unbox-primitive` | 1.1.0 | MIT | permissive | node-only | npm:unbox-primitive/-/unbox-primitive-1.1.0.tgz |
| `undici-types` | 8.9.0 | MIT | permissive | web | npm:undici-types/-/undici-types-8.9.0.tgz |
| `undici-types` | 6.21.0 | MIT | permissive | web | npm:undici-types/-/undici-types-6.21.0.tgz |
| `unzipper` | 0.10.14 | MIT | permissive | node-only | npm:unzipper/-/unzipper-0.10.14.tgz |
| `util-deprecate` | 1.0.2 | MIT | permissive | node-only | npm:util-deprecate/-/util-deprecate-1.0.2.tgz |
| `uuid` | 8.3.2 | MIT | permissive | node-only | npm:uuid/-/uuid-8.3.2.tgz |
| `which-boxed-primitive` | 1.1.1 | MIT | permissive | node-only | npm:which-boxed-primitive/-/which-boxed-primitive-1.1.1.tgz |
| `which-builtin-type` | 1.2.1 | MIT | permissive | node-only | npm:which-builtin-type/-/which-builtin-type-1.2.1.tgz |
| `which-collection` | 1.0.2 | MIT | permissive | node-only | npm:which-collection/-/which-collection-1.0.2.tgz |
| `which-typed-array` | 1.1.24 | MIT | permissive | node-only | npm:which-typed-array/-/which-typed-array-1.1.24.tgz |
| `wrappy` | 1.0.2 | ISC | permissive | node-only | npm:wrappy/-/wrappy-1.0.2.tgz |
| `xml-naming` | 0.3.1 | MIT | permissive | web | npm:xml-naming/-/xml-naming-0.3.1.tgz |
| `xmlchars` | 2.2.0 | MIT | permissive | node-only | npm:xmlchars/-/xmlchars-2.2.0.tgz |
| `zip-stream` | 4.1.1 | MIT | permissive | node-only | npm:zip-stream/-/zip-stream-4.1.1.tgz |

## 6. 고지·재사용 메모

- 모든 런타임 의존성은 **퍼미시브** 라이선스이며, 배포 시 저작권 고지와 라이선스 전문을 함께 싣는다(패키지 `LICENSE` 파일 원문).
- Pickle A가 채택한 OSS: `fflate`(MIT, ZIP), `fast-xml-parser`(MIT, XML), `pptxgenjs`(MIT, PPTX 생성), `docx`(MIT, DOCX 생성).
- Pickle B가 채택한 OSS: `exceljs`(MIT, XLSX 모델), `fflate`·`fast-xml-parser` 공유.
- `react`·`react-dom`(MIT)은 워크벤치 정적 번들에 포함된다.
- devDependency(`vitest`·`playwright`·`typescript`·`vite`·`tsx` 등)는 배포물에 포함되지 않는다(정적 번들은 빌드 산출물만 포함).

증빙: `docs/engineering-a/wo-0006/evidence/oss-licenses.json` (203개 패키지, sha256 `2adb380c6a63f0a3…` lock)

