import { AddinError } from '../domain/errors.ts';
import type { Signature } from '../domain/signature.ts';
import { hasAppointmentSignature, type Format } from '../domain/validation.ts';
import { call, coercion, readBody } from './item.ts';

type Placement = 'cursor' | 'start';

async function placement(item: Office.AppointmentCompose, type: Format): Promise<Placement> {
  if (
    typeof item.getSelectedDataAsync !== 'function' ||
    typeof item.body.setSelectedDataAsync !== 'function'
  )
    return 'start';
  // An InvalidSelection response is normal while the cursor is in another field.
  // Prepending cannot overwrite selected content, even on a host with no caret information.
  const selected = await call<unknown>((cb) => item.getSelectedDataAsync(coercion(type), {}, cb)).catch(
    () => undefined,
  );
  if (
    !selected ||
    typeof selected !== 'object' ||
    !('sourceProperty' in selected) ||
    selected.sourceProperty !== 'body' ||
    !('data' in selected)
  )
    return 'start';
  if (selected.data !== '') throw new AddinError('calendarSelection');
  return 'cursor';
}

export async function insertAppointment(
  item: Office.AppointmentCompose,
  rendered: Signature,
  type: Format,
  names: readonly string[],
  beforeWrite: () => Promise<void>,
): Promise<void> {
  // Read only on an explicit insert. Never rewrite a whole meeting body, save an
  // appointment, send an update, or call the message-only signature API here.
  const body = await readBody(item);
  if (body.format !== type) throw new AddinError('changed');
  if (hasAppointmentSignature(body, names)) throw new AddinError('calendarDuplicate');
  const position = await placement(item, type);
  await beforeWrite();
  const separator = type === 'html' ? '<br>' : '\r\n\r\n';
  const content = (type === 'html' ? rendered.html : rendered.text) + separator;
  const options = { coercionType: coercion(type) };
  if (position === 'cursor') {
    await call<void>((cb) => item.body.setSelectedDataAsync(separator + content, options, cb));
  } else {
    await call<void>((cb) => item.body.prependAsync(content, options, cb));
  }
}
