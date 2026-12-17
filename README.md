# open-office-webapp

Standalone browser-side Office document library: DOCX / XLSX / PPTX / PDF / CSV / ODT / RTF parsing, editing, save/round-trip, Excel formula engine, and an Angular workspace component + custom element (`op-office-webapp-app`).

The library is fully self-contained: it owns its i18n dictionaries (`vi` / `en`), styles, workers and configuration tokens, and does not import anything from a host application.

## Install

```bash
# from git (npm runs the library build through the "prepare" script)
npm install github:min3rd/open-office-webapp

# or build from a local clone and install the packed tarball
git clone https://github.com/min3rd/open-office-webapp.git
cd open-office-webapp
npm install
npm run build
npm pack
npm install ./open-office-webapp-1.0.0.tgz
```

Peer dependencies: Angular `>=22 <23` (`@angular/common`, `@angular/core`, `@angular/elements`, `@angular/platform-browser`) and `rxjs ^7.8`.

## Build from source

```bash
npm install
npm run build          # ngc partial compilation -> dist/ (JS + .d.ts + styles + i18n + calibration)
npm run typecheck
npm run test           # engine regression suite ported from scripts/smoke.mts
npm run test:entry     # verifies dist entry exports and runs pure engine checks
npm run pack:test      # npm pack --dry-run
```

## Usage

### 1. Custom element (standalone)

```ts
import { bootstrapOfficeWebapp } from 'open-office-webapp';
import 'open-office-webapp/styles.css';
import type { HttpInterceptorFn } from '@angular/common/http';

const authInterceptor: HttpInterceptorFn = (req, next) => {
  const token = localStorage.getItem('access_token');
  return next(token ? req.clone({ setHeaders: { Authorization: `Bearer ${token}` } }) : req);
};

await bootstrapOfficeWebapp({
  apiBaseUrl: '',                                          // same origin by default
  storageBaseUrl: '/api/v1/office/documents',              // optional storage adapter
  routePath: '/settings/apps/office-webapp',               // URL used for "open in new tab"
  interceptors: [authInterceptor],
});
```

```html
<op-office-webapp-app></op-office-webapp-app>
```

The component fills its host (`height: 100dvh`); give the host element a sized container. Deep links are query-param based: `?docId=...&version=...`, `?fileUrl=...&fileName=...`, plus `?tab=`, `?mode=view`, `?zoom=`, etc.

The optional `word-calibration` assets can be served by copying `node_modules/open-office-webapp/dist/word-calibration/` to `word-calibration/` on the host web root. Custom runtime limits can be set with `window.__OPEN_OFFICE_WEBAPP_CONFIG__ = { pdfMaxBytes, fileMaxBytes, pdfWorker, pdfServerFallbackUrl, pdfDecryptUrl }` or `<meta name="open-office-webapp-...">` tags.

### 2. Angular component

```ts
import { Component } from '@angular/core';
import { OfficeWebappComponent, provideOfficeWebapp } from 'open-office-webapp';

@Component({
  selector: 'app-docs',
  standalone: true,
  imports: [OfficeWebappComponent],
  template: '<op-office-webapp-app [theme]="\'light\'" />',
  providers: [provideOfficeWebapp({ storageBaseUrl: '/api/v1/office/documents' })],
})
export class DocsPageComponent {}
```

`provideOfficeWebapp()` registers `HttpClient` plus the library configuration tokens. Alternatively provide them individually:

| Token | Default | Purpose |
| --- | --- | --- |
| `OFFICE_API_BASE_URL` | `''` | Base URL for Office HTTP calls |
| `OFFICE_STORAGE_BASE_URL` | `'/api/v1/office/documents'` | Endpoint of the optional document storage adapter (`OfficeStorageService`) |
| `OFFICE_APP_ROUTE_PATH` | `'/settings/apps/office-webapp'` | Route targeted by new-tab open helpers |

### 3. i18n

Vietnamese and English dictionaries are bundled (`OFFICE_VI_DICTIONARY`, `OFFICE_EN_DICTIONARY`). `OfficeI18nService` exposes `t(code, params)`, `currentLang()`, `setLanguage(lang)`, `setDictionary(lang, dict)` and `registerDictionary(lang, dict)`. Override the service through Angular DI or extend dictionaries at runtime. The current language is persisted under `open-office-webapp.lang` and broadcast via the `open-office-webapp:language-change` window event.

### 4. Engine API

```ts
import {
  openOfficeFile,
  parseDocx, saveDocx,
  parseXlsx, saveXlsx,
  parsePptx, savePptx,
  parseCsv,
  evaluateFormula,
  recalculateWorkbook,
  officeEngine,
  officeBinary,
} from 'open-office-webapp';

const doc = await openOfficeFile('report.docx', arrayBuffer);
const results = evaluateFormula(workbook, '=SUM(A1:A10)');
```

Named exports cover the primary parsers/savers, formula engine, pivot/chart builders and types. `officeEngine` and `officeBinary` expose the full engine surface (all parsers, editors, XML/ZIP/CRC utilities, etc.).

### 5. Storage adapter

`OfficeStorageService` is an injectable REST adapter (`listPage`, `get`, `versions`, `content`, `create`, `update`, `delete`, `saveContent`, `permissions`, `share`, `revoke`) talking to `OFFICE_STORAGE_BASE_URL` using the standard paginated envelope. Replace it through Angular DI to connect any backend, or point the token at a compatible endpoint.

## Public API overview

- **Component / bootstrap**: `OfficeWebappComponent`, `ExcelGridComponent`, `bootstrapOfficeWebapp`, `registerOfficeWebappElement`, `provideOfficeWebapp`, `OFFICE_WEBAPP_ELEMENT_TAG`.
- **Config**: `OFFICE_API_BASE_URL`, `OFFICE_STORAGE_BASE_URL`, `OFFICE_APP_ROUTE_PATH`, `OfficeWebappBootstrapConfig`.
- **i18n**: `OfficeI18nService`, `TranslatePipe`, `OFFICE_VI_DICTIONARY`, `OFFICE_EN_DICTIONARY`, `OFFICE_LANG_STORAGE_KEY`, `OFFICE_LANGUAGE_CHANGE_EVENT`.
- **Helpers**: `isOfficeFileName`, `resolveSameOriginFileUrl`, `officeTargetFromLink`, `buildOfficeOpenUrl`, `openOfficeTarget`, `officeAppPath`.
- **Runtime config**: `resolveOfficeRuntimeConfig`, `OFFICE_CONFIG_GLOBAL_KEY`, limit constants.
- **Persistence**: `OfficeStorageService`, `OfficeDraftService` and DTO types.
- **Engine**: named primary exports + `officeEngine` / `officeBinary` namespaces.

## Project layout

```
src/
  index.ts / public-api.ts       public entry points
  bootstrap.ts                   standalone bootstrap + custom element
  app/office-webapp.component.*  workspace UI (Word / Excel / PPT / PDF)
  app/core/binary/               CRC32, ZIP reader/writer, OLE2, safe XML parser
  app/core/office/               parsers, editors, save, formula engine, PDF engines, workers
  app/core/i18n/                 self-contained i18n service + translate pipe
  app/core/config/               DI tokens
  app/core/persistence/          IndexedDB drafts + REST storage adapter
  app/ui/excel/                  Excel grid canvas component
  i18n/                          vi/en dictionaries (+ generated dictionaries.ts)
  styles.css                     self-contained workspace stylesheet
assets/word-calibration/         optional Word layout calibration data
samples/                         fixtures used by the engine regression suite
scripts/                         build, smoke suite, entry verification
```

## Notes

- No third-party Office/ZIP/PDF libraries are used; the engine is pure TypeScript.
- Format markers written by this library (`__OPEN_OFFICE_WEBAPP_THEME__`, `urn:open-office-webapp:pictureStyle`, `%OPEN-OFFICE-WEBAPP-ANNOTATIONS`, etc.) are namespaced under `open-office-webapp`.
- Extracted from the `open-erp` office-webapp plugin (`plugins/office-webapp/web/src`); fully decoupled from host-specific shared modules.
