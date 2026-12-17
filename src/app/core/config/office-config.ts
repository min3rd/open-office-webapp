import { InjectionToken } from '@angular/core';
import { DEFAULT_OFFICE_APP_ROUTE_PATH } from '../office/office-open';

/**
 * Base URL for HTTP calls made by the Office WebApp (empty string = same
 * origin, which is the usual case when the host proxies the API).
 */
export const OFFICE_API_BASE_URL = new InjectionToken<string>('OFFICE_API_BASE_URL', {
  providedIn: 'root',
  factory: () => '',
});

/**
 * Base endpoint of the optional document-storage adapter used by the "Open from
 * storage / Save to storage" panels. Defaults to a same-origin REST path.
 */
export const OFFICE_STORAGE_BASE_URL = new InjectionToken<string>('OFFICE_STORAGE_BASE_URL', {
  providedIn: 'root',
  factory: () => '/api/v1/office/documents',
});

/** Route path used when opening a document in a new browser tab. */
export const OFFICE_APP_ROUTE_PATH = new InjectionToken<string>('OFFICE_APP_ROUTE_PATH', {
  providedIn: 'root',
  factory: () => DEFAULT_OFFICE_APP_ROUTE_PATH,
});
