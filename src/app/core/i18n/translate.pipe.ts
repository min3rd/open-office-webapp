import { Pipe, type PipeTransform, inject } from '@angular/core';
import { OfficeI18nService } from './office-i18n.service';

@Pipe({
  name: 'translate',
  standalone: true,
  pure: false,
})
export class TranslatePipe implements PipeTransform {
  private readonly i18n = inject(OfficeI18nService);

  transform(key: string, params?: Record<string, unknown>): string {
    if (!key) return '';
    return this.i18n.t(key, params);
  }
}
