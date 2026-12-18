import { config, type PersonalFeature } from '../config.ts';
import { preferences, type Preferences } from '../domain/customization.ts';
import { AddinError } from '../domain/errors.ts';

const field = (name: string) =>
  document.getElementById('pref-' + name) as HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement;
export const form = document.getElementById('preferences') as HTMLFormElement;

export function clearPeriod(): void {
  for (const name of ['start', 'end', 'start-time', 'end-time', 'absence']) field(name).value = '';
}

export function fillForm(value: Preferences): void {
  for (const group of form.querySelectorAll<HTMLElement>('[data-feature]')) {
    const feature = group.dataset.feature as PersonalFeature;
    group.hidden = !config.PERSONAL_FEATURES.includes(feature);
  }
  field('audience').value = value.audience;
  field('hours').value = value.hours;
  field('bookings').value = value.bookings;
  field('note').value = value.note;
  field('start').value = value.absenceStart.slice(0, 10);
  field('start-time').value = value.absenceStart.slice(11);
  field('end').value = value.absenceEnd.slice(0, 10);
  field('end-time').value = value.absenceEnd.slice(11);
  field('absence').value = value.absenceText;
}

function date(name: 'start' | 'end'): string {
  const day = field(name).value;
  const time = field(name + '-time').value;
  if (time && !day) throw new AddinError('badPeriod');
  return time ? day + 'T' + time : day;
}

export function formValue(): Preferences {
  for (const name of ['start', 'start-time', 'end', 'end-time']) {
    if (!field(name).validity.valid) throw new AddinError('badPeriod');
  }
  return preferences(
    {
      Audience: field('audience').value,
      WorkHours: field('hours').value,
      BookingUrl: field('bookings').value,
      PersonalNote: field('note').value,
      AbsenceStart: date('start'),
      AbsenceEnd: date('end'),
      AbsenceText: field('absence').value,
    },
    config,
  );
}
