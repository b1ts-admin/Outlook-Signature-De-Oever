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
  const lists = {
    connected: false,
    deny: false,
    missingShared: false,
    conflict: false,
    prompt: false,
    reads: [] as string[],
    writes: [] as string[],
    version: 1,
    row: {
      SignatureOwner: oid,
      Audience: 'Intern',
      WorkHours: 'Maandag tot donderdag',
      PersonalNote: 'Teamlid in opleiding',
    } as Record<string, unknown> | null,
    campaign: {
      Enabled: true,
      Title: 'Winter',
      Audience: 'Beide',
      Greeting: 'Fijne feestdagen!',
      LinkUrl: 'https://www.deoever.be/winter',
      LinkLabel: 'Ontdek onze werking',
      BannerUrl: 'https://example.github.io/assets/banner-algemeen.png',
      BannerAlt: 'Wintergroet',
    } as Record<string, unknown>,
  };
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
      const selected = lists.connected && tokenParams.scope === 'Lists.SelectedOperations.Selected';
      if (
        (!selected && tokenParams.scope !== 'User.Read') ||
        tokenParams.authority !== 'https://login.microsoftonline.com/' + tenant ||
        tokenParams.clientId !== client
      )
        throw new Error('Unexpected request');
      if (
        method === 'GetToken' &&
        (settings.interact || (selected && lists.prompt)) &&
        !settings.consent
      ) {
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
        token: {
          access_token: selected ? 'lists-only' : 'test-only',
          expires_in: 3600,
          id_token: id,
          scope: tokenParams.scope,
        },
      });
    },
  };
  const mockFetch = async (
    input: string,
    options: { headers: Record<string, string>; method: string; body?: string },
  ) => {
    const root =
      'https://graph.microsoft.com/v1.0/sites/example.sharepoint.com,44444444-4444-4444-8444-444444444444,55555555-5555-4555-8555-555555555555/lists/';
    if (lists.connected && input.startsWith(root)) {
      if (options.headers.Authorization !== 'Bearer lists-only') throw new Error('Bad grant');
      const reply = (status: number, value: unknown[] = []) => ({
        status,
        ok: status < 300,
        headers: { get: () => null },
        json: async () => ({ value }),
      });
      if (lists.deny) return reply(403);
      const path = decodeURIComponent(input.slice(root.length));
      const tag = '"v' + lists.version + '"';
      const personal = path.startsWith('66666666-6666-4666-8666-666666666666/items');
      if (options.method === 'GET') {
        if (personal && path.includes("fields/SignatureOwner eq '" + oid + "'")) {
          lists.reads.push('personal');
          return reply(
            200,
            lists.row
              ? [{ id: '4', eTag: tag, createdBy: { user: { id: oid } }, fields: { ...lists.row } }]
              : [],
          );
        }
        if (
          path.startsWith('77777777-7777-4777-8777-777777777777/items?') &&
          path.includes("fields/MailboxAddress eq 'team@deoever.be'")
        ) {
          lists.reads.push('shared');
          return reply(
            200,
            lists.missingShared
              ? []
              : [
                  {
                    id: '6',
                    fields: {
                      Enabled: true,
                      Title: 'Dienst opvang',
                      JobTitle: 'Team permanentie',
                      MailboxAddress: 'team@deoever.be',
                      OfficeLocation: 'Vestiging Zuid',
                      BusinessPhones: '011 00 00 03',
                      MobilePhone: 'F: 0470 00 00 04',
                    },
                  },
                ],
          );
        }
        if (path.startsWith('88888888-8888-4888-8888-888888888888/items?')) {
          lists.reads.push('campaign');
          return reply(200, [{ id: '1', fields: { ...lists.campaign } }]);
        }
      } else if (personal && options.body) {
        const body = JSON.parse(options.body);
        if (options.method === 'POST' && !lists.row && body.fields.SignatureOwner === oid)
          lists.row = body.fields;
        else if (options.method === 'PATCH' && lists.row && path.endsWith('/items/4/fields')) {
          if (options.headers['If-Match'] !== tag || lists.conflict) return reply(412);
          if ('SignatureOwner' in body) throw new Error('Changing owner');
          lists.row = { ...lists.row, ...body };
        } else throw new Error('Unexpected mutation');
        lists.writes.push(options.method);
        lists.version++;
        return reply(200);
      }
      throw new Error('Unexpected list operation');
    }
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
    lists,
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
