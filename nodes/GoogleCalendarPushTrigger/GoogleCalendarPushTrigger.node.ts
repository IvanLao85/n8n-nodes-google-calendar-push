import {
  IHookFunctions,
  IWebhookFunctions,
  ILoadOptionsFunctions,
  INodePropertyOptions,
  IHttpRequestMethods,
  INodeType,
  INodeTypeDescription,
  IWebhookResponseData,
  IDataObject,
  NodeApiError,
  NodeOperationError,
} from "n8n-workflow";

// ─────────────────────────────────────────────────────────────
// MODULE-LEVEL IN-MEMORY CACHE
// Vive per tutta la durata del processo n8n.
// Sopravvive tra chiamate webhook consecutive (a differenza di
// staticData che non viene persistito tra esecuzioni).
// Viene azzerato solo al riavvio di n8n (comportamento accettabile:
// al primo ping dopo restart può arrivare un duplicato, poi funziona).
// ─────────────────────────────────────────────────────────────
const _mem = {
  /** calendarId → nextSyncToken */
  syncTokens: {} as Record<string, string>,
  /** channelId → calendarId */
  channels: {} as Record<string, string>,
  /** "eventId_updated" → timestamp (ms) — deduplication */
  processedEvents: {} as Record<string, number>,
  lastCleanup: 0,
};

/** Pulizia entries scadute (eseguita al max ogni 5 minuti) */
function memCleanup(): void {
  const now = Date.now();
  if (now - _mem.lastCleanup < 5 * 60 * 1000) return;
  _mem.lastCleanup = now;
  for (const k of Object.keys(_mem.processedEvents)) {
    if (now - _mem.processedEvents[k] > 10 * 60 * 1000) delete _mem.processedEvents[k];
  }
}

// ─────────────────────────────────────────────────────────────
// TYPES
// ─────────────────────────────────────────────────────────────

interface IChannelEntry {
  calendarId: string;
  calendarName: string;
  resourceId: string;
  expiration: number;
  webhookUrl: string;
}

interface IStaticData extends IDataObject {
  channels: { [channelId: string]: IChannelEntry };
  syncTokens: { [calendarId: string]: string };
}

interface IGoogleCalendarEvent extends IDataObject {
  id: string;
  status: string;
  summary?: string;
  description?: string;
  location?: string;
  created?: string;
  updated?: string;
  start?: { dateTime?: string; date?: string; timeZone?: string };
  end?: { dateTime?: string; date?: string; timeZone?: string };
  attendees?: IDataObject[];
  organizer?: IDataObject;
  recurrence?: string[];
  recurringEventId?: string;
  originalStartTime?: IDataObject;
  htmlLink?: string;
  conferenceData?: IDataObject;
}

interface IGoogleCalendarListItem extends IDataObject {
  id: string;
  summary: string;
  accessRole: "freeBusyReader" | "reader" | "writer" | "owner";
}

interface IEventsListResponse extends IDataObject {
  items?: IGoogleCalendarEvent[];
  nextPageToken?: string;
  nextSyncToken?: string;
}

// ─────────────────────────────────────────────────────────────
// HELPERS
// ─────────────────────────────────────────────────────────────

function determineEventStatus(
  event: IGoogleCalendarEvent,
): "CREATED" | "UPDATED" | "DELETED" {
  if (event.status === "cancelled") return "DELETED";
  const created = event.created ? new Date(event.created).getTime() : null;
  const updated = event.updated ? new Date(event.updated).getTime() : null;
  if (created !== null && updated !== null && Math.abs(updated - created) <= 30_000) {
    return "CREATED";
  }
  return "UPDATED";
}

function ensureStaticData(raw: IDataObject): IStaticData {
  const sd = raw as IStaticData;
  if (!sd.channels) sd.channels = {};
  if (!sd.syncTokens) sd.syncTokens = {};
  return sd;
}

function makeChannelId(workflowId: string, calendarId: string): string {
  const safeWfId = String(workflowId).replace(/[^a-zA-Z0-9_-]/g, "_").substring(0, 20);
  const safeCalId = calendarId.replace(/[^a-zA-Z0-9_-]/g, "_").substring(0, 43);
  return `${safeWfId}_${safeCalId}`;
}

function getCalendarIdFromChannelId(
  channelId: string,
  workflowId: string,
  calendarIds: string[],
): string | undefined {
  const safeWfId = String(workflowId).replace(/[^a-zA-Z0-9_-]/g, "_").substring(0, 20);
  for (const calId of calendarIds) {
    const safeCalId = calId.replace(/[^a-zA-Z0-9_-]/g, "_").substring(0, 43);
    if (channelId === `${safeWfId}_${safeCalId}`) return calId;
  }
  return undefined;
}

// ─────────────────────────────────────────────────────────────
// NODE
// ─────────────────────────────────────────────────────────────

export class GoogleCalendarPushTrigger implements INodeType {
  description: INodeTypeDescription = {
    displayName: "Google Calendar Push Trigger",
    name: "googleCalendarPushTrigger",
    icon: "file:google-calendar-push.svg",
    group: ["trigger"],
    version: 1,
    description:
      "🔔 Real-time push notifications from Google Calendar — zero polling, multi-calendar support. By Ivan Lao · laoivan.com",
    subtitle:
      '={{$parameter["calendarIds"].length + " calendar(s) | " + $parameter["events"].join(", ")}}',
    defaults: { name: "Google Calendar Push Trigger" },
    inputs: [],
    outputs: ["main"],
    credentials: [{ name: "googleCalendarOAuth2Api", required: true }],
    webhooks: [
      {
        name: "default",
        httpMethod: "POST",
        responseMode: "onReceived",
        path: "gcal-push",
      },
    ],
    properties: [
      {
        displayName:
          "ℹ️ This node uses Google Calendar Push Notifications (zero polling). " +
          "Your n8n domain must be verified in Google Search Console. " +
          '<a href="https://laoivan.com/gcal-push-setup" target="_blank">→ Setup guide</a> · ' +
          'Built by <a href="https://laoivan.com" target="_blank">Ivan Lao</a>',
        name: "mainNotice",
        type: "notice",
        default: "",
      },
      {
        displayName: "Calendars",
        name: "calendarIds",
        type: "multiOptions",
        typeOptions: { loadOptionsMethod: "getCalendars" },
        default: [],
        required: true,
        description: "Select one or more calendars to monitor.",
        hint: "Only calendars you own (accessRole = owner) are shown.",
      },
      {
        displayName: "Trigger On",
        name: "events",
        type: "multiOptions",
        options: [
          { name: "Event Created", value: "CREATED", description: "Fires when a new event is created" },
          { name: "Event Updated", value: "UPDATED", description: "Fires when an existing event is modified" },
          { name: "Event Deleted / Cancelled", value: "DELETED", description: "Fires when an event is deleted or cancelled" },
        ],
        default: ["CREATED", "UPDATED"],
        required: true,
      },
      {
        displayName: "Advanced Options",
        name: "advancedOptions",
        type: "collection",
        placeholder: "Add Option",
        default: {},
        options: [
          {
            displayName: "Max Events Per Trigger",
            name: "maxResults",
            type: "number",
            default: 10,
            typeOptions: { minValue: 1, maxValue: 250 },
            description: "Maximum number of events returned per webhook ping",
          },
          {
            displayName: "Keyword Filter",
            name: "keywordFilter",
            type: "string",
            default: "",
            placeholder: "e.g. Meeting",
            description: "Only emit events whose title contains this keyword (case-insensitive).",
          },
          {
            displayName: "Raw Google Response",
            name: "rawResponse",
            type: "boolean",
            default: false,
            description: "Whether to include the raw Google API response in the output",
          },
        ],
      },
    ],
  };

  methods = {
    loadOptions: {
      async getCalendars(this: ILoadOptionsFunctions): Promise<INodePropertyOptions[]> {
        const response = await googleApiRequest.call(this, "GET", "/calendar/v3/users/me/calendarList");
        const items = ((response as IDataObject).items as IGoogleCalendarListItem[]) ?? [];
        return items
          .filter((cal) => cal.accessRole === "owner")
          .map((cal) => ({ name: cal.summary || cal.id, value: cal.id }));
      },
    },
  };

  webhookMethods = {
    default: {
      async checkExists(this: IHookFunctions): Promise<boolean> {
        const staticData = ensureStaticData(this.getWorkflowStaticData("global"));
        const selectedIds = this.getNodeParameter("calendarIds") as string[];
        const currentWebhookUrl = this.getNodeWebhookUrl("default") as string;

        console.log(`[GCalPush] checkExists — URL: ${currentWebhookUrl}`);

        // Controlla sia staticData sia _mem
        const hasChannels =
          Object.keys(staticData.channels).length > 0 ||
          Object.keys(_mem.channels).length > 0;

        if (!selectedIds.length || !hasChannels) {
          console.log("[GCalPush] checkExists → false");
          return false;
        }

        const now = Date.now();
        for (const calId of selectedIds) {
          // Prima cerca in staticData, poi in _mem
          const entry = Object.values(staticData.channels).find((c) => c.calendarId === calId)
            ?? (Object.entries(_mem.channels).find(([, v]) => v === calId)
              ? { expiration: now + 1, webhookUrl: currentWebhookUrl } as IChannelEntry
              : undefined);

          if (!entry || entry.expiration < now || entry.webhookUrl !== currentWebhookUrl) {
            console.log(`[GCalPush] checkExists → false per ${calId}`);
            return false;
          }
        }

        console.log("[GCalPush] checkExists → true");
        return true;
      },

      async create(this: IHookFunctions): Promise<boolean> {
        const selectedIds = this.getNodeParameter("calendarIds") as string[];
        if (!selectedIds.length) {
          throw new NodeOperationError(this.getNode(), "Please select at least one calendar.");
        }

        const webhookUrl = this.getNodeWebhookUrl("default") as string;
        console.log(`[GCalPush] create() — webhook: ${webhookUrl}`);

        if (!webhookUrl.startsWith("https://")) {
          throw new NodeOperationError(
            this.getNode(),
            "❌ HTTPS is required for Google Calendar Push Notifications.",
          );
        }

        const rawStatic = this.getWorkflowStaticData("global");
        const staticData = ensureStaticData(rawStatic);

        // Ferma channel esistenti
        for (const [channelId, entry] of Object.entries(staticData.channels)) {
          try {
            await googleApiRequest.call(this, "POST", "/calendar/v3/channels/stop", {
              id: channelId,
              resourceId: entry.resourceId,
            });
            console.log(`[GCalPush] Fermato channel: ${channelId}`);
          } catch { /* ignora */ }
        }
        staticData.channels = {};
        staticData.syncTokens = {};

        // Reset cache _mem
        for (const k of Object.keys(_mem.channels)) delete _mem.channels[k];
        for (const k of Object.keys(_mem.syncTokens)) delete _mem.syncTokens[k];

        // Mappa nomi calendari
        const calListResponse = await googleApiRequest.call(this, "GET", "/calendar/v3/users/me/calendarList");
        const calItems = ((calListResponse as IDataObject).items as IGoogleCalendarListItem[]) ?? [];
        const calNameMap: Record<string, string> = {};
        for (const cal of calItems) calNameMap[cal.id] = cal.summary || cal.id;

        const workflowId = this.getWorkflow().id as string;

        for (const calId of selectedIds) {
          console.log(`[GCalPush] Configuring: ${calId}`);

          // Initial sync → ottieni syncToken
          const syncToken = await setupInitialSync.call(this, calId);
          // Salva in ENTRAMBI: staticData e _mem
          staticData.syncTokens[calId] = syncToken;
          _mem.syncTokens[calId] = syncToken;

          // Crea channel deterministico
          const channelId = makeChannelId(workflowId, calId);
          const expirationMs = Date.now() + 6 * 24 * 60 * 60 * 1000;

          // Prova a fermare channel deterministico esistente
          const existingEntry = staticData.channels[channelId];
          if (existingEntry) {
            try {
              await googleApiRequest.call(this, "POST", "/calendar/v3/channels/stop", {
                id: channelId,
                resourceId: existingEntry.resourceId,
              });
            } catch { /* ignora */ }
          }

          try {
            const response = (await googleApiRequest.call(
              this,
              "POST",
              `/calendar/v3/calendars/${encodeURIComponent(calId)}/events/watch`,
              {
                id: channelId,
                type: "web_hook",
                address: webhookUrl,
                expiration: String(expirationMs),
                token: `ivanlao-gcalpush-${channelId.slice(0, 8)}`,
              },
            )) as IDataObject;

            const channelEntry: IChannelEntry = {
              calendarId: calId,
              calendarName: calNameMap[calId] ?? calId,
              resourceId: response.resourceId as string,
              expiration: parseInt(response.expiration as string, 10),
              webhookUrl,
            };

            // Salva in ENTRAMBI
            staticData.channels[response.id as string] = channelEntry;
            _mem.channels[response.id as string] = calId;

            console.log(`[GCalPush] ✅ Channel creato per "${calNameMap[calId]}" → ${response.id}`);
          } catch (error: unknown) {
            const msg = (error as Error).message || "";
            if (msg.includes("domainNotVerified") || msg.includes("403")) {
              throw new NodeOperationError(
                this.getNode(),
                `❌ Domain not verified in Google Search Console.\nSetup guide: https://laoivan.com/gcal-push-setup`,
                { description: "Google requires domain ownership verification." },
              );
            }
            throw error;
          }
        }

        return true;
      },

      async delete(this: IHookFunctions): Promise<boolean> {
        const rawStatic = this.getWorkflowStaticData("global");
        const staticData = ensureStaticData(rawStatic);

        for (const [channelId, entry] of Object.entries(staticData.channels)) {
          try {
            await googleApiRequest.call(this, "POST", "/calendar/v3/channels/stop", {
              id: channelId,
              resourceId: entry.resourceId,
            });
            console.log(`[GCalPush] ✅ Channel fermato: ${channelId}`);
          } catch (e: unknown) {
            console.warn(`[GCalPush] Cannot stop ${channelId}: ${(e as Error).message}`);
          }
        }

        staticData.channels = {};
        staticData.syncTokens = {};

        // Reset _mem
        for (const k of Object.keys(_mem.channels)) delete _mem.channels[k];
        for (const k of Object.keys(_mem.syncTokens)) delete _mem.syncTokens[k];
        for (const k of Object.keys(_mem.processedEvents)) delete _mem.processedEvents[k];

        return true;
      },
    },
  };

  async webhook(this: IWebhookFunctions): Promise<IWebhookResponseData> {
    const headers = this.getHeaderData() as IDataObject;
    const rawStatic = this.getWorkflowStaticData("global");
    const staticData = ensureStaticData(rawStatic);

    const advancedOptions = this.getNodeParameter("advancedOptions", {}) as IDataObject;
    const selectedEvents = this.getNodeParameter("events") as string[];
    const maxResults = (advancedOptions.maxResults as number) ?? 10;
    const keywordFilter = ((advancedOptions.keywordFilter as string) ?? "").toLowerCase().trim();
    const rawResponse = (advancedOptions.rawResponse as boolean) ?? false;

    // ── 1. Sync ping iniziale ────────────────────────────────
    const resourceState = headers["x-goog-resource-state"] as string;
    if (resourceState === "sync") {
      console.log("[GCalPush] Sync ping — ignoring");
      return { webhookResponse: { status: 200 } };
    }

    // ── 2. Identifica channel ────────────────────────────────
    const incomingChannelId = headers["x-goog-channel-id"] as string;
    if (!incomingChannelId) {
      console.warn("[GCalPush] No X-Goog-Channel-ID — ignoring");
      return { webhookResponse: { status: 200 } };
    }

    // ── 3. Trova calendarId — prima _mem, poi staticData, poi ricostruzione ──
    let calendarId: string | undefined = _mem.channels[incomingChannelId];
    let calendarName: string = calendarId ?? incomingChannelId;
    let channelEntry: IChannelEntry | undefined = staticData.channels[incomingChannelId];

    if (!calendarId) {
      // Cerca in staticData
      if (channelEntry) {
        calendarId = channelEntry.calendarId;
        calendarName = channelEntry.calendarName;
        _mem.channels[incomingChannelId] = calendarId; // popola _mem
      } else {
        // Ricostruzione da channelId deterministico
        const workflowId = this.getWorkflow().id as string;
        const calendarIds = this.getNodeParameter("calendarIds") as string[];
        calendarId = getCalendarIdFromChannelId(incomingChannelId, workflowId, calendarIds);

        if (!calendarId) {
          console.warn(`[GCalPush] Unknown channel ${incomingChannelId} — ignoring`);
          return { webhookResponse: { status: 200 } };
        }

        // Fetch nome calendario
        try {
          const listResp = await googleApiRequest.call(this, "GET", "/calendar/v3/users/me/calendarList");
          const found = ((listResp.items ?? []) as IGoogleCalendarListItem[]).find(
            (c) => c.id === calendarId,
          );
          if (found) calendarName = found.summary ?? calendarId;
        } catch { calendarName = calendarId; }

        // Crea e salva entry in ENTRAMBI
        channelEntry = {
          calendarId,
          calendarName,
          resourceId: (headers["x-goog-resource-id"] as string) ?? "",
          expiration: Date.now() + 30 * 24 * 60 * 60 * 1000,
          webhookUrl: this.getNodeWebhookUrl("default") as string,
        };
        staticData.channels[incomingChannelId] = channelEntry;
        _mem.channels[incomingChannelId] = calendarId;
        console.log(`[GCalPush] ✅ Reconstructed for: ${calendarName}`);
      }
    } else {
      calendarName = channelEntry?.calendarName ?? calendarId;
    }

    // Garantisce che channelEntry esista
    if (!channelEntry) {
      channelEntry = {
        calendarId,
        calendarName,
        resourceId: (headers["x-goog-resource-id"] as string) ?? "",
        expiration: Date.now() + 30 * 24 * 60 * 60 * 1000,
        webhookUrl: this.getNodeWebhookUrl("default") as string,
      };
    }

    console.log(`[GCalPush] Ping from "${calendarName}" (${calendarId})`);

    // ── 4. Auto-renew se scade entro 48h ────────────────────
    const hoursLeft = (channelEntry.expiration - Date.now()) / (1000 * 60 * 60);
    if (hoursLeft < 48) {
      console.log(`[GCalPush] Channel scade in ${hoursLeft.toFixed(1)}h — rinnovo`);
      const webhookUrl = this.getNodeWebhookUrl("default") as string;
      await renewSingleChannel.call(this, incomingChannelId, channelEntry, webhookUrl, staticData);
    }

    // ── 5. Fetch eventi ──────────────────────────────────────
    let allEvents: IGoogleCalendarEvent[] = [];
    let lastResponse: IEventsListResponse = {};

    try {
      const result = await fetchChangedEvents.call(this, calendarId, staticData, maxResults);
      allEvents = result.events;
      lastResponse = result.lastResponse;
    } catch (error: unknown) {
      if ((error as NodeApiError).httpCode === "410") {
        console.warn(`[GCalPush] 410 Gone — full resync for ${calendarName}`);
        const newToken = await setupInitialSync.call(this, calendarId);
        staticData.syncTokens[calendarId] = newToken;
        _mem.syncTokens[calendarId] = newToken;
        return { webhookResponse: { status: 200 } };
      }
      throw error;
    }

    if (!allEvents.length) return { webhookResponse: { status: 200 } };

    // ── 6. Deduplication via _mem.processedEvents ────────────
    memCleanup();
    const nowMs = Date.now();
    allEvents = allEvents.filter((event) => {
      const key = `${event.id}_${event.updated}`;
      if (_mem.processedEvents[key]) {
        console.log(`[GCalPush] Dedup: skipping already-processed event ${event.id}`);
        return false;
      }
      _mem.processedEvents[key] = nowMs;
      return true;
    });

    if (!allEvents.length) return { webhookResponse: { status: 200 } };

    // ── 7. Costruisci output ─────────────────────────────────
    const outputItems = [];

    for (const event of allEvents) {
      const triggerType = determineEventStatus(event);
      if (!selectedEvents.includes(triggerType)) continue;
      if (keywordFilter && !(event.summary ?? "").toLowerCase().includes(keywordFilter)) continue;

      const item: IDataObject = {
        triggerType,
        event: {
          id: event.id,
          title: event.summary ?? "(no title)",
          description: event.description ?? "",
          location: event.location ?? "",
          status: event.status,
          start: event.start ?? {},
          end: event.end ?? {},
          created: event.created ?? "",
          updated: event.updated ?? "",
          attendees: event.attendees ?? [],
          organizer: event.organizer ?? {},
          recurrence: event.recurrence ?? [],
          recurringEventId: event.recurringEventId ?? null,
          originalStartTime: event.originalStartTime ?? null,
          htmlLink: event.htmlLink ?? "",
          conferenceData: event.conferenceData ?? null,
        },
        calendarId,
        calendarName,
        _sync: {
          channelId: incomingChannelId,
          channelExpiresAt: new Date(channelEntry.expiration).toISOString(),
          processedAt: new Date().toISOString(),
        },
      };

      if (rawResponse) (item as IDataObject)._rawApiResponse = lastResponse as IDataObject;
      outputItems.push({ json: item });
    }

    if (!outputItems.length) return { webhookResponse: { status: 200 } };

    return { workflowData: [outputItems], webhookResponse: { status: 200 } };
  }
}

// ─────────────────────────────────────────────────────────────
// FUNZIONI INTERNE
// ─────────────────────────────────────────────────────────────

type TFunctionThis = IHookFunctions | IWebhookFunctions | ILoadOptionsFunctions;

async function googleApiRequest(
  this: TFunctionThis,
  method: IHttpRequestMethods,
  endpoint: string,
  body?: IDataObject,
  qs?: IDataObject,
): Promise<IDataObject> {
  const options = {
    headers: { "Content-Type": "application/json" },
    method,
    body,
    qs,
    uri: `https://www.googleapis.com${endpoint}`,
    json: true,
  };
  return this.helpers.requestWithAuthentication.call(
    this,
    "googleCalendarOAuth2Api",
    options,
  ) as Promise<IDataObject>;
}

async function setupInitialSync(
  this: IHookFunctions | IWebhookFunctions,
  calendarId: string,
): Promise<string> {
  let pageToken: string | undefined;
  let syncToken = "";

  do {
    const qs: IDataObject = { maxResults: 250 };
    if (pageToken) qs.pageToken = pageToken;

    const response = (await googleApiRequest.call(
      this,
      "GET",
      `/calendar/v3/calendars/${encodeURIComponent(calendarId)}/events`,
      undefined,
      qs,
    )) as IEventsListResponse;

    pageToken = response.nextPageToken;
    if (response.nextSyncToken) syncToken = response.nextSyncToken;
  } while (pageToken);

  console.log(`[GCalPush] Initial sync OK: ${calendarId}`);
  return syncToken;
}

async function fetchChangedEvents(
  this: IHookFunctions | IWebhookFunctions,
  calendarId: string,
  staticData: IStaticData,
  maxResults: number,
): Promise<{ events: IGoogleCalendarEvent[]; lastResponse: IEventsListResponse }> {
  const allEvents: IGoogleCalendarEvent[] = [];
  let pageToken: string | undefined;
  let lastResponse: IEventsListResponse = {};

  // Usa _mem come sorgente primaria, staticData come fallback
  const syncToken = _mem.syncTokens[calendarId] ?? staticData.syncTokens[calendarId];

  do {
    const qs: IDataObject = { maxResults };
    if (pageToken) {
      qs.pageToken = pageToken;
    } else if (syncToken) {
      qs.syncToken = syncToken;
    } else {
      // Fallback: finestra ridotta a 60 secondi
      qs.updatedMin = new Date(Date.now() - 60 * 1000).toISOString();
      qs.showDeleted = "true";
      qs.singleEvents = "true";
    }

    const response = (await googleApiRequest.call(
      this,
      "GET",
      `/calendar/v3/calendars/${encodeURIComponent(calendarId)}/events`,
      undefined,
      qs,
    )) as IEventsListResponse;

    lastResponse = response;
    if (response.items) allEvents.push(...response.items);
    pageToken = response.nextPageToken;

    if (response.nextSyncToken) {
      // Salva in ENTRAMBI
      _mem.syncTokens[calendarId] = response.nextSyncToken;
      staticData.syncTokens[calendarId] = response.nextSyncToken;
    }
  } while (pageToken);

  return { events: allEvents, lastResponse };
}

async function renewSingleChannel(
  this: IHookFunctions | IWebhookFunctions,
  oldChannelId: string,
  entry: IChannelEntry,
  webhookUrl: string,
  staticData: IStaticData,
): Promise<void> {
  try {
    await googleApiRequest.call(this, "POST", "/calendar/v3/channels/stop", {
      id: oldChannelId,
      resourceId: entry.resourceId,
    });
  } catch { /* ignora */ }

  delete staticData.channels[oldChannelId];
  delete _mem.channels[oldChannelId];

  if (!webhookUrl) return;

  // ID deterministico per il nuovo channel
  const workflowId = (this.getWorkflow().id as string) ?? "";
  const newId = makeChannelId(workflowId, entry.calendarId);
  const expirationMs = Date.now() + 6 * 24 * 60 * 60 * 1000;

  const response = (await googleApiRequest.call(
    this,
    "POST",
    `/calendar/v3/calendars/${encodeURIComponent(entry.calendarId)}/events/watch`,
    {
      id: newId,
      type: "web_hook",
      address: webhookUrl,
      expiration: String(expirationMs),
      token: `ivanlao-gcalpush-${newId.slice(0, 8)}`,
    },
  )) as IDataObject;

  const newEntry: IChannelEntry = {
    calendarId: entry.calendarId,
    calendarName: entry.calendarName,
    resourceId: response.resourceId as string,
    expiration: parseInt(response.expiration as string, 10),
    webhookUrl,
  };

  staticData.channels[response.id as string] = newEntry;
  _mem.channels[response.id as string] = entry.calendarId;

  console.log(`[GCalPush] ✅ Channel rinnovato: ${entry.calendarName} → ${response.id}`);
}