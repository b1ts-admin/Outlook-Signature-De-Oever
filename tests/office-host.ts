// An isolated host fixture for the bundled code. No Outlook or Entra traffic is made.
export function officeHost() {
  const tenant = '11111111-1111-4111-8111-111111111111';
  const client = '22222222-2222-4222-8222-222222222222';
  const oid = '33333333-3333-4333-8333-333333333333';
  const address = 'sample@example.test';
  const attrs = {
    id: oid,
    givenName: 'Sam',
    surname: 'Voorbeeld',
    displayName: 'Sam Voorbeeld',
    mail: address,
    userPrincipalName: address,
    jobTitle: 'Begeleider',
    officeLocation: 'Leefgroep A | Leefgroep B',
    streetAddress: 'Straat 1 | Straat 2',
    postalCode: '3500 | 3600',
    city: 'Hasselt | Genk',
    businessPhones: ['011 00 00 00 | 089 00 00 00'],
    mobilePhone: '0470 00 00 01 | 0470 00 00 02',
  };
  const handlers: Record<
    string,
    (event: { completed: (options?: Office.SmartAlertsEventCompletedOptions) => void }) => void
  > = {};
  const memory = new Map<string, string>();
  const calls: string[] = [];
  const notifications: string[] = [];
  const settings = {
    from: address,
    displayName: 'Sam Voorbeeld',
    sharedOwner: '',
    sharedTarget: '',
    required: [] as string[],
    optional: [] as string[],
    cursor: -1,
    selection: '',
    calendarWrites: 0,
    appointmentError: false,
    to: ['recipient@deoever.be'],
    cc: [] as string[],
    bcc: [] as string[],
    type: 'html',
    body: '',
    noBroker: false,
    failWrite: false,
    stall: false,
    markup: '',
    interact: false,
    writes: 0,
    reads: 0,
    consent: false,
  };
  type Callback = (result: { status: string; value: unknown }) => void;
  const success = (callback: Callback, value: unknown = undefined) =>
    callback({ status: 'succeeded', value });
  const field = (property: 'to' | 'cc' | 'bcc' | 'required' | 'optional') => ({
    getAsync: (callback: Callback) =>
      success(
        callback,
        settings[property].map((emailAddress) => ({ emailAddress, recipientType: 'user' })),
      ),
  });
  let changed = () => {};
  const item = {
    itemType: 'message',
    from: {
      getAsync: (callback: Callback) => {
        if (item.itemType !== 'message') throw new Error('Wrong sender API');
        if (!settings.stall)
          success(callback, { emailAddress: settings.from, displayName: settings.displayName });
      },
    },
    organizer: {
      getAsync: (callback: Callback) => {
        if (item.itemType !== 'appointment') throw new Error('Wrong organizer API');
        success(callback, { emailAddress: settings.from, displayName: settings.displayName });
      },
    },
    requiredAttendees: field('required'),
    optionalAttendees: field('optional'),
    getSharedPropertiesAsync: (callback: Callback) => {
      if (settings.sharedOwner || settings.sharedTarget)
        success(callback, { owner: settings.sharedOwner, targetMailbox: settings.sharedTarget });
      else callback({ status: 'failed', value: null });
    },
    getSelectedDataAsync: (_type: string, _options: unknown, callback: Callback) => {
      if (settings.cursor < 0) return callback({ status: 'failed', value: null });
      success(callback, { sourceProperty: 'body', data: settings.selection });
    },
    to: field('to'),
    cc: field('cc'),
    bcc: field('bcc'),
    addHandlerAsync: (_key: string, cb: () => void) => {
      changed = cb;
    },
    body: {
      getTypeAsync: (callback: Callback) => success(callback, settings.type),
      getAsync: (type: string, options: unknown, callback?: Callback) => {
        if (type !== settings.type) throw new Error('Bad body format');
        settings.reads++;
        if (item.itemType === 'appointment' && typeof options === 'function') {
          success(options as Callback, settings.body);
          return;
        }
        if (!callback) throw new Error('Missing callback');
        success(callback, settings.body + settings.markup);
      },
      setSignatureAsync: (signature: string, options: { coercionType: string }, callback: Callback) => {
        if (item.itemType !== 'message')
          throw new Error('Cannot set a message signature on a calendar item');
        if (settings.failWrite || options.coercionType !== settings.type)
          return callback({ status: 'failed', value: null });
        settings.writes++;
        settings.markup = signature;
        success(callback);
      },
      setSelectedDataAsync: (
        signature: string,
        options: { coercionType: string },
        callback: Callback,
      ) => {
        if (
          item.itemType !== 'appointment' ||
          settings.cursor < 0 ||
          settings.selection ||
          options.coercionType !== settings.type ||
          settings.appointmentError
        )
          return callback({ status: 'failed', value: null });
        settings.body =
          settings.body.slice(0, settings.cursor) + signature + settings.body.slice(settings.cursor);
        settings.calendarWrites++;
        success(callback);
      },
      prependAsync: (signature: string, options: { coercionType: string }, callback: Callback) => {
        if (
          item.itemType !== 'appointment' ||
          options.coercionType !== settings.type ||
          settings.appointmentError
        )
          return callback({ status: 'failed', value: null });
        settings.body = signature + settings.body;
        settings.calendarWrites++;
        success(callback);
      },
    },
    sessionData: {
      getAsync: (key: string, callback: Callback) => success(callback, memory.get(key)),
      setAsync: (key: string, value: string, callback: Callback) => {
        memory.set(key, value);
        success(callback);
      },
    },
    notificationMessages: {
      replaceAsync: (_key: string, notice: { message: string }, callback: Callback) => {
        notifications.push(notice.message);
        success(callback);
      },
      removeAsync: (_key: string, callback: Callback) => {
        notifications.length = 0;
        success(callback);
      },
    },
  };
  const office = {
    onReady: async () => ({ host: 'Outlook' }),
    HostType: { Outlook: 'Outlook' },
    actions: {
      associate: (name: string, fn: (typeof handlers)[string]) => {
        handlers[name] = fn;
      },
    },
    context: {
      requirements: { isSetSupported: (set: string) => set !== 'NestedAppAuth' || !settings.noBroker },
      mailbox: { item, userProfile: { emailAddress: address } },
    },
    EventType: { RecipientsChanged: 'changed' },
    AsyncResultStatus: { Succeeded: 'succeeded', Failed: 'failed' },
    MailboxEnums: {
      ItemType: { Message: 'message', Appointment: 'appointment' },
      BodyMode: { HostConfig: 1 },
      ItemNotificationMessageType: { InsightMessage: 'insightMessage' },
      ActionType: { ShowTaskPane: 'showTaskPane' },
    },
    CoercionType: { Text: 'text', Html: 'html' },
  };
  // MSAL's test host supplies a synthetic, non-secret SDK response. Never use outside the test process.
  const listeners: ((data: string) => void)[] = [];
  const bridge = {
    addEventListener(_type: string, listener: (data: string) => void) {
      listeners.push(listener);
    },
    postMessage(data: string) {
      const { method, requestId, tokenParams } = JSON.parse(data);
      calls.push(method);
      const envelope = { messageType: 'NestedAppAuthResponse', requestId, success: true };
      const respond = (value: unknown) => {
        for (const listener of listeners)
          listener(JSON.stringify({ ...envelope, ...(value as object) }));
      };
      if (method === 'GetInitContext')
        return respond({ initContext: { sdkName: 'test-host', sdkVersion: '1.0' } });
      if (
        tokenParams.scope !== 'User.Read' ||
        tokenParams.authority !== 'https://login.microsoftonline.com/' + tenant ||
        tokenParams.clientId !== client
      )
        throw new Error('Unexpected request');
      if (method === 'GetToken' && settings.interact && !settings.consent) {
        return respond({
          success: false,
          error: { status: 'USER_INTERACTION_REQUIRED', code: 'interaction_required' },
        });
      }
      if (method === 'GetTokenPopup') settings.consent = true;
      const claims = { tid: tenant, oid, preferred_username: address, aud: client };
      const id = 'fixture.' + btoa(JSON.stringify(claims)) + '.fixture';
      return respond({
        account: {
          tenantId: tenant,
          environment: 'login.microsoftonline.com',
          username: address,
          localAccountId: oid,
          homeAccountId: oid + '.' + tenant,
        },
        token: { access_token: 'test-only', expires_in: 3600, id_token: id, scope: 'User.Read' },
      });
    },
  };
  const mockFetch = async (input: string, options: { headers: { Authorization: string } }) => {
    calls.push('Graph');
    if (
      !input.startsWith('https://graph.microsoft.com/v1.0/me?$select=') ||
      options.headers.Authorization !== 'Bearer test-only'
    )
      throw new Error('Unexpected request');
    return { ok: true, status: 200, json: async () => ({ ...attrs }) };
  };
  return {
    office,
    settings,
    attrs,
    bridge,
    mockFetch,
    calls,
    notifications,
    memory,
    handlers,
    openShared: (separateTab: boolean) => {
      settings.from = 'team@deoever.be';
      settings.displayName = 'Testteam';
      if (separateTab) {
        settings.sharedOwner = settings.from;
        office.context.mailbox.userProfile.emailAddress = settings.from;
      }
    },
    openCalendar: () => {
      item.itemType = 'appointment';
    },
    changed: () => changed(),
  };
}
