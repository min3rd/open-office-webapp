import { provideBrowserGlobalErrorListeners, type ApplicationRef, type EnvironmentProviders, type Provider } from '@angular/core';
import { createCustomElement } from '@angular/elements';
import { createApplication } from '@angular/platform-browser';
import { provideHttpClient, withInterceptors, type HttpInterceptorFn } from '@angular/common/http';
import { OfficeWebappComponent } from './app/office-webapp.component';
import {
  OFFICE_API_BASE_URL,
  OFFICE_APP_ROUTE_PATH,
  OFFICE_STORAGE_BASE_URL,
} from './app/core/config/office-config';

export const OFFICE_WEBAPP_ELEMENT_TAG = 'op-office-webapp-app';

export interface OfficeWebappBootstrapConfig {
  /** Base URL for Office HTTP calls (default: same origin). */
  apiBaseUrl?: string;
  /** Base endpoint of the optional document-storage adapter. */
  storageBaseUrl?: string;
  /** Host route for opening a document in a new tab. */
  routePath?: string;
  /** Optional Angular HTTP interceptors (auth, tracing, ...). */
  interceptors?: HttpInterceptorFn[];
  /** Extra Angular providers merged into the standalone application. */
  providers?: Array<Provider | EnvironmentProviders>;
  /** Custom element tag (default: `op-office-webapp-app`). */
  elementTag?: string;
  /** Register the custom element during bootstrap (default: true). */
  registerElement?: boolean;
}

/** Angular providers for embedding the Office WebApp in an existing app. */
export function provideOfficeWebapp(config: OfficeWebappBootstrapConfig = {}): Array<Provider | EnvironmentProviders> {
  const httpFeatures = config.interceptors?.length ? [withInterceptors(config.interceptors)] : [];
  return [
    provideHttpClient(...httpFeatures),
    { provide: OFFICE_API_BASE_URL, useValue: config.apiBaseUrl ?? '' },
    ...(config.storageBaseUrl ? [{ provide: OFFICE_STORAGE_BASE_URL, useValue: config.storageBaseUrl }] : []),
    ...(config.routePath ? [{ provide: OFFICE_APP_ROUTE_PATH, useValue: config.routePath }] : []),
  ];
}

/**
 * Bootstraps a standalone Angular application and registers the Office WebApp
 * as a custom element. Returns the created application reference.
 */
export async function bootstrapOfficeWebapp(config: OfficeWebappBootstrapConfig = {}): Promise<ApplicationRef> {
  const app = await createApplication({
    providers: [
      provideBrowserGlobalErrorListeners(),
      ...provideOfficeWebapp(config),
      ...(config.providers ?? []),
    ],
  });

  if (config.registerElement !== false) {
    const tag = config.elementTag ?? OFFICE_WEBAPP_ELEMENT_TAG;
    if (typeof customElements !== 'undefined' && !customElements.get(tag)) {
      customElements.define(
        tag,
        createCustomElement(OfficeWebappComponent, { injector: app.injector }),
      );
    }
  }
  return app;
}

/** Alias that makes the intent explicit when only registering the element. */
export const registerOfficeWebappElement = bootstrapOfficeWebapp;
