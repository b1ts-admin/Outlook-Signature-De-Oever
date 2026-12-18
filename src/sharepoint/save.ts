import type { Configuration } from '../config.ts';
import { preferenceFields, preferences, type Preferences } from '../domain/customization.ts';
import { AddinError } from '../domain/errors.ts';
import { readPersonal, type PersonalRecord } from './data.ts';
import { openLists, type Access, type Employee } from './session.ts';

export async function savePersonal(
  settings: Configuration,
  actor: Employee,
  record: PersonalRecord,
  input: Preferences,
  checkContext: () => Promise<void>,
  access: Access = {},
): Promise<PersonalRecord> {
  if (!settings.PERSONAL_FEATURES.length) throw new AddinError('badSettings');
  const fields = preferenceFields(input, settings);
  const validated = preferences(fields, settings);
  const safe = preferenceFields(validated, settings);
  const session = await openLists(settings, actor, access);
  const current = await readPersonal(session, actor, settings);
  if (current.id !== record.id || current.etag !== record.etag) throw new AddinError('listConflict');
  await checkContext();
  if (current.id) await session.update(current.id, safe, current.etag);
  else await session.create({ Title: 'Mijn handtekening', SignatureOwner: actor.id, ...safe });
  const saved = await readPersonal(session, actor, settings);
  if (
    saved.review ||
    !saved.id ||
    (current.id && saved.id !== current.id) ||
    JSON.stringify(saved.value) !== JSON.stringify(validated)
  )
    throw new AddinError('listSave');
  await checkContext();
  return saved;
}
