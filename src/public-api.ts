/**
 * Public API of `open-office-webapp`.
 *
 * The package bundles the browser-side Office engine (DOCX/XLSX/PPTX/PDF/CSV
 * parsers, editors, save/round-trip and the formula engine) together with the
 * Angular workspace component and custom-element bootstrap.
 */

// Angular component + custom element bootstrap
export { OfficeWebappComponent } from './app/office-webapp.component';
export { ExcelGridComponent } from './app/ui/excel/excel-grid.component';
export {
  OFFICE_WEBAPP_ELEMENT_TAG,
  bootstrapOfficeWebapp,
  provideOfficeWebapp,
  registerOfficeWebappElement,
  type OfficeWebappBootstrapConfig,
} from './bootstrap';

// Configuration tokens
export {
  OFFICE_API_BASE_URL,
  OFFICE_APP_ROUTE_PATH,
  OFFICE_STORAGE_BASE_URL,
} from './app/core/config/office-config';

// i18n
export {
  OFFICE_LANG_STORAGE_KEY,
  OFFICE_LANGUAGE_CHANGE_EVENT,
  OfficeI18nService,
  type OfficeLangCode,
} from './app/core/i18n/office-i18n.service';
export { TranslatePipe } from './app/core/i18n/translate.pipe';
export { OFFICE_EN_DICTIONARY, OFFICE_VI_DICTIONARY } from './i18n/dictionaries';

// Helpers for deep links / opening files
export {
  DEFAULT_OFFICE_APP_ROUTE_PATH,
  buildOfficeOpenUrl,
  isOfficeFileName,
  officeAppPath,
  officeTargetFromLink,
  openOfficeTarget,
  resolveSameOriginFileUrl,
  type OfficeOpenTarget,
} from './app/core/office/office-open';

// Runtime limits / PDF configuration
export {
  DEFAULT_OFFICE_FILE_MAX_BYTES,
  DEFAULT_OFFICE_PDF_MAX_BYTES,
  MAX_OFFICE_FILE_BYTES,
  MIN_OFFICE_FILE_BYTES,
  OFFICE_CONFIG_GLOBAL_KEY,
  OFFICE_FILE_MAX_BYTES_ENV,
  OFFICE_PDF_MAX_BYTES_ENV,
  isPdfFileName,
  resolveOfficeRuntimeConfig,
  type OfficeConfigSources,
  type OfficeRuntimeConfig,
} from './app/core/office/office-runtime-config';

// Persistence adapters
export {
  OfficeDraftService,
  type OfficeDraftApp,
  type OfficeDraftRecord,
} from './app/core/persistence/office-draft.service';
export {
  OfficeStorageService,
  type OfficeDocumentMeta,
  type OfficeDocumentPermission,
  type OfficeDocumentVersion,
  type PagedData,
} from './app/core/persistence/office-storage.service';

// Engine namespaces (full surface)
export * as officeEngine from './app/core/office';
export * as officeBinary from './app/core/binary';

// Primary engine APIs (ergonomic named imports)
export { openOfficeFile } from './app/core/office/parser';
export { parseDocx } from './app/core/office/docx';
export { saveDocx } from './app/core/office/docx-save';
export { parseXlsx } from './app/core/office/xlsx';
export { saveXlsx } from './app/core/office/xlsx-save';
export { saveCsv } from './app/core/office/xlsx-save';
export { parsePptx } from './app/core/office/pptx';
export { savePptx } from './app/core/office/pptx-save';
export { parseCsv } from './app/core/office/csv';
export { parsePdfInfo } from './app/core/office/pdf';
export {
  evaluateFormula,
  evaluateFormulaDetailed,
  evaluateFormulaSteps,
  extractFormulaReferences,
  recalculateSheet,
  recalculateWorkbook,
  shiftFormulaRefs,
} from './app/core/office/formula';
export { buildPivot, buildWorkbookPivot } from './app/core/office/pivot';
export { buildChartModel, layoutChart } from './app/core/office/chart';
export type {
  ExcelCell,
  ExcelDocument,
  ExcelSheet,
  OfficeApp,
  OfficeDocument,
  PptDocument,
  WordBlock,
  WordDocument,
  WordParagraph,
} from './app/core/office/types';
