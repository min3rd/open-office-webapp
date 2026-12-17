import { Injectable, computed, signal } from '@angular/core';
import { OFFICE_EN_DICTIONARY, OFFICE_VI_DICTIONARY } from '../../../i18n/dictionaries';

export type OfficeLangCode = 'vi' | 'en' | (string & {});

export const OFFICE_LANG_STORAGE_KEY = 'open-office-webapp.lang';
export const OFFICE_LANGUAGE_CHANGE_EVENT = 'open-office-webapp:language-change';

/**
 * Self-contained i18n service for the Office WebApp library.
 *
 * Dictionaries for Vietnamese and English are bundled with the package; a host
 * can override or extend them with `setDictionary` / `registerDictionary`, or
 * replace the service through Angular DI.
 */
@Injectable({ providedIn: 'root' })
export class OfficeI18nService {
  private readonly langSignal = signal<OfficeLangCode>(this.readStoredLang());
  private readonly dictVersionSignal = signal<number>(0);
  readonly currentLang = computed(() => this.langSignal());
  readonly isLoaded = signal<boolean>(true);

  private readonly dictionaries = new Map<string, Record<string, string>>([
    ['vi', { ...OFFICE_VI_DICTIONARY }],
    ['en', { ...OFFICE_EN_DICTIONARY }],
  ]);

  constructor() {
    this.applyDocumentLanguage();
    if (typeof window !== 'undefined') {
      window.addEventListener(OFFICE_LANGUAGE_CHANGE_EVENT, (event: Event) => {
        const detail = (event as CustomEvent<{ lang?: string }>)?.detail;
        const next = detail?.lang;
        if (!next || next === this.langSignal()) return;
        this.langSignal.set(next);
        this.applyDocumentLanguage();
        this.dictVersionSignal.update((value) => value + 1);
      });
    }
  }

  setLanguage(lang: OfficeLangCode): void {
    if (!lang) return;
    const previous = this.langSignal();
    this.langSignal.set(lang);
    if (typeof localStorage !== 'undefined') {
      try { localStorage.setItem(OFFICE_LANG_STORAGE_KEY, lang); } catch { /* storage blocked */ }
    }
    this.applyDocumentLanguage();
    this.dictVersionSignal.update((value) => value + 1);
    if (typeof window !== 'undefined' && previous !== lang) {
      window.dispatchEvent(new CustomEvent(OFFICE_LANGUAGE_CHANGE_EVENT, { detail: { lang } }));
    }
  }

  /** Replace the dictionary for a language. */
  setDictionary(lang: OfficeLangCode, dictionary: Record<string, string>): void {
    this.dictionaries.set(lang, { ...dictionary });
    this.dictVersionSignal.update((value) => value + 1);
  }

  /** Merge extra translations into an existing language dictionary. */
  registerDictionary(lang: OfficeLangCode, dictionary: Record<string, string>): void {
    const current = this.dictionaries.get(lang) ?? {};
    this.dictionaries.set(lang, { ...current, ...dictionary });
    this.dictVersionSignal.update((value) => value + 1);
  }

  getDictionary(lang: OfficeLangCode): Record<string, string> {
    return { ...(this.dictionaries.get(lang) ?? {}) };
  }

  t(code: string, params?: Record<string, unknown>): string {
    // Read reactive signals so pipes/computed values re-evaluate on language change.
    const lang = this.langSignal();
    this.dictVersionSignal();

    const current = this.dictionaries.get(lang);
    const fallback = this.dictionaries.get('en') ?? this.dictionaries.get('vi');
    let text = current?.[code] ?? fallback?.[code] ?? this.dictionaries.get('vi')?.[code] ?? code;

    if (params) {
      for (const [key, value] of Object.entries(params)) {
        text = text.replace(new RegExp(`\\{${key}\\}`, 'g'), String(value));
      }
    }
    return text;
  }

  instant(code: string, params?: Record<string, unknown>): string {
    return this.t(code, params);
  }

  private applyDocumentLanguage(): void {
    if (typeof document === 'undefined') return;
    const lang = this.langSignal();
    document.documentElement.setAttribute('lang', lang);
    document.documentElement.setAttribute('dir', 'ltr');
  }

  private readStoredLang(): OfficeLangCode {
    if (typeof localStorage === 'undefined') return 'vi';
    try {
      const saved = localStorage.getItem(OFFICE_LANG_STORAGE_KEY);
      return saved && saved.trim() ? saved.trim() : 'vi';
    } catch {
      return 'vi';
    }
  }
}
