import { handle } from './handlers.ts';

// Classic Outlook invokes the registered actions directly. Never wait for onReady to associate them.
Office.actions.associate('onNewMessage', (event: Office.MailboxEvent) => handle(event, 'new'));
Office.actions.associate('onRecipientsChanged', (event: Office.MailboxEvent) =>
  handle(event, 'recipients'),
);
Office.actions.associate('onFromChanged', (event: Office.MailboxEvent) => handle(event, 'from'));
Office.actions.associate('onMessageSend', (event: Office.MailboxEvent) => handle(event, 'send'));
if (typeof Office.onReady === 'function') void Office.onReady();
