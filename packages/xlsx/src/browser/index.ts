/**
 * 브라우저 실행 XLSX 엔진 공개 표면 (WO-0001B).
 *
 * ```ts
 * import { openWorkbook, exportWorkbook, runCommand } from '@pkpilot0026/xlsx';
 * const opened = await openWorkbook(bytes, 'sales.xlsx'); // Uint8Array → Workbook
 * const report = await exportWorkbook(opened.workbook, { fileName: 'sales.xlsx' });
 * // report.bytes: 실제 .xlsx, report.verified: 재개방 검증 통과 여부
 * ```
 */
export {
  ZipFormatError,
  entryText,
  hasEntry,
  hasZipSignature,
  readZip,
  textEntry,
  writeZip,
} from './zip.js';
export type { ZipEntry, ZipReadResult, ZipWriteOptions } from './zip.js';
export {
  XlsxFormatError,
  assertXlsx,
  findMainPart,
  probeFormat,
} from './detect.js';
export type { FormatProbe, ProbeFormat, XlsxFormatErrorCode } from './detect.js';
export { readXlsxBrowser, readWorkbookFromParts, countFormulaCells, translateFormula } from './reader.js';
export type { ReadOptions } from './reader.js';
export { writeXlsxBrowser, writeXlsxParts } from './writer.js';
export type { WriteOptions, WrittenWorkbook } from './writer.js';
export { StyleWriter, isDateFormat, readStylesheet } from './styles.js';
export type { Stylesheet } from './styles.js';
export {
  FormulaSyntaxError,
  SUPPORTED_FUNCTIONS,
  createSheetContext,
  evaluateCell,
  evaluateFormula,
  recalculateWorkbook,
  tokenizeFormula,
} from './formula.js';export type { EvaluationContext, FormulaResult, FormulaValue } from './formula.js';
export {
  addSheet,
  clearCell,
  findSheet,
  firstSheetName,
  getCell,
  listCells,
  listFormulas,
  normalizeCellRef,
  normalizeSheet,
  parseCellInput,
  removeSheet,
  renameSheet,
  setCellInput,
  setCellStyle,
  setCellValue,
  sheetNames,
  styleTags,
  validateSheetName,
} from './edit.js';
export type { SheetNameProblem } from './edit.js';
export {
  BROWSER_XLSX_CAPABILITIES,
  ENGINE_DEPENDENCIES,
  ENGINE_VERSION,
  WorkbookExportError,
  WorkbookOpenError,
  browserXlsxCodec,
  engineDescriptor,
  exportFileName,
  exportWorkbook,
  openWorkbook,
} from './engine.js';
export type { ExportOptions, ExportReport, OpenedWorkbook } from './engine.js';
export { COMMAND_SPECS, findCommand, resultLine, runCommand } from './command.js';
export type {
  CommandArtifact,
  CommandContext,
  CommandOutcome,
  CommandParam,
  CommandResult,
  CommandRunResult,
  CommandSpec,
  CommandStatus,
  StructureOp,
} from './command.js';
export {
  RangeInputError,
  clearRange,
  clearRangeValues,
  isMergeSlave,
  isSingleCell,
  mergeCellStyle,
  mergeContaining,
  mergeRange,
  mergesIntersecting,
  mergesOf,
  parseMatrixText,
  parseRange,
  rangeAddress,
  rangeCellCount,
  rangeFromPositions,
  rangesOverlap,
  readRange,
  setRangeStyle,
  styleRangeValues,
  unmergeRange,
  writeRange,
  writeRangeValues,
} from './range.js';
export type {
  CellBorderPatch,
  CellPosition,
  CellRange,
  CellStylePatch,
  MergeOwner,
  MergeResult,
  RangeCellView,
  RangeClearMode,
  RangeClearOptions,
  RangeClearResult,
  RangeReadResult,
  RangeReadStats,
  RangeStyleResult,
  RangeWriteResult,
  TypedRangeResult,
} from './range.js';
export { StylesPatcher, builtinNumberFormats } from './styles-patch.js';
export type { StylePatchStats } from './styles-patch.js';
export {
  PackageStructureError,
  addSheetToPackage,
  assertSheetAlignment,
  buildWorkbookPackageParts,
  classifyPreservedParts,
  deleteSheetFromPackage,
  duplicateSheetInPackage,
  exportWorkbookPackage,
  openWorkbookPackage,
  renameSheetInPackage,
  replacePartInPackage,
  sheetFingerprint,
  withBaseFingerprints,
  workbookPackageFromParts,
} from './package.js';
export type {
  PackageExportOptions,
  PackageExportReport,
  PreservedPartGroup,
  SheetPartRef,
  WorkbookPackage,
  WorkbookPackagePartsResult,
} from './package.js';
export { syncSheetTableHeaders, computeTableColumnNames } from './table-patch.js';
export type { ChangedRange, TableHeaderSyncResult } from './table-patch.js';
export { formulaReferencesSheet, scanSheetReferences, sheetReferenceDetail } from './reference-scan.js';
export type { SheetReferenceScan } from './reference-scan.js';
export { applyWorkbookStructureFixes } from './workbook-structure.js';
export type { WorkbookStructureFixResult } from './workbook-structure.js';
export {
  WORKSHEET_CONTENT_TYPE,
  emptyWorksheetXml,
  renderSheetData,
  renderSheetsBlock,
  renderWorksheet,
} from './writer.js';
export type { PreservedSheetData, StringTableSink, WorksheetRenderDeps } from './writer.js';
export {
  PRESERVED_SHEET_FEATURES,
  collectExtensionFeatures,
  collectSheetFeatures,
  patchWorksheetXml,
} from './sheet-patch.js';
export type { SheetFeatureCount, SheetPatchResult } from './sheet-patch.js';
export {
  listCharts,
  listTables,
  inspectXlsxObjects,
  setChartTitle,
  updateTable,
} from './objects.js';
export type {
  XlsxChartInfo,
  XlsxObjectEntry,
  XlsxObjectInventory,
  XlsxTableInfo,
} from './objects.js';
export { summarizeSheetNative } from './summary.js';
export type {
  NativeCategoryBreakdown,
  NativeCategoryGroup,
  NativeCategoryNumericSum,
  NativeColumnSummary,
  NativeSheetSummary,
  NativeSheetSummaryOptions,
  NativeTotalRowSummary,
} from './summary.js';
