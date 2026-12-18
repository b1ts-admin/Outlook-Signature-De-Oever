import { readFileSync } from 'node:fs';
import type { Configuration } from '../src/config.ts';
import { SaxesParser } from 'saxes';
import { ensure } from './settings.ts';

const runtime =
  '<Runtimes><Runtime resid="Events.Html"><Override type="javascript" resid="Events.Js"/></Runtime></Runtimes>';
function template(name: string) {
  return readFileSync('manifest/' + name + '.xml', 'utf8').trim();
}

function command(
  surface: 'MessageComposeCommandSurface' | 'AppointmentOrganizerCommandSurface',
): string {
  const calendar = surface === 'AppointmentOrganizerCommandSurface';
  return template('command')
    .replace('{{SURFACE}}', surface)
    .replace('{{GROUP_ID}}', calendar ? 'DeOever.CalendarSignatures' : 'DeOever.Signatures')
    .replace('{{COMMAND_ID}}', calendar ? 'DeOever.CalendarPane' : 'DeOever.OpenPane');
}

function fragment(xml: string, key: string, content: string): string {
  return xml.replace(new RegExp('^( *){{' + key + '}}$', 'gm'), (_match, indent: string) =>
    content
      .split('\n')
      .map((line) => indent + line)
      .join('\n'),
  );
}

export function manifest(settings: Configuration): string {
  const events: string[] = [];
  if (settings.AUTO_SIGNATURE_ENABLED)
    events.push(
      '<LaunchEvent Type="OnNewMessageCompose" FunctionName="onNewMessage"/>',
      '<LaunchEvent Type="OnMessageRecipientsChanged" FunctionName="onRecipientsChanged"/>',
      '<LaunchEvent Type="OnMessageFromChanged" FunctionName="onFromChanged"/>',
    );
  if (settings.SEND_VALIDATION_ENABLED)
    events.push(
      `<LaunchEvent Type="OnMessageSend" FunctionName="onMessageSend" SendMode="${settings.SEND_VALIDATION_MODE}"/>`,
    );
  const points = events.length
    ? `<ExtensionPoint xsi:type="LaunchEvent">
  <LaunchEvents>
    ${events.join('\n    ')}
  </LaunchEvents>
  <SourceLocation resid="Events.Html"/>
</ExtensionPoint>`
    : '';
  let xml = template('manifest.template');
  for (const [key, value] of Object.entries({
    COMMAND: [
      command('MessageComposeCommandSurface'),
      command('AppointmentOrganizerCommandSurface'),
    ].join('\n'),
    RESOURCES: template('resources'),
    RUNTIME: events.length ? runtime : '',
    LAUNCH_EVENTS: points,
  }))
    xml = fragment(xml, key, value);
  const result =
    xml
      .replaceAll('{{ADDIN_ID}}', settings.ADDIN_ID)
      .replaceAll('{{MANIFEST_VERSION}}', settings.MANIFEST_VERSION)
      .replaceAll(
        '{{REQUIREMENT}}',
        settings.AUTO_SIGNATURE_ENABLED ? '1.13' : settings.SEND_VALIDATION_ENABLED ? '1.12' : '1.10',
      )
      .replaceAll('{{BASE}}', settings.PUBLIC_BASE_URL) + '\n';
  ensure(!result.includes('{{'), 'manifest substitution');
  const parser = new SaxesParser({ xmlns: true });
  parser.write(result).close();
  return result;
}

export function allowlist(settings: Configuration): { allowed: string[] } {
  return {
    allowed:
      settings.AUTO_SIGNATURE_ENABLED || settings.SEND_VALIDATION_ENABLED
        ? [settings.PUBLIC_BASE_URL + 'events.js']
        : [],
  };
}
