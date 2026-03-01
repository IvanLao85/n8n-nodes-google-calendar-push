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
// TYPES
// ─────────────────────────────────────────────────────────────

/** Un entry per ogni watch channel attivo (uno per calendario) */
interface IChannelEntry {
  calendarId: string;
  calendarName: string;
  resourceId: string;
  expiration: number; // Unix ms
  webhookUrl: string; // traccia su quale URL è registrato il channel
}

/**
 * Struttura dello staticData persistito da n8n.
 * channels  → map channelId → IChannelEntry
 * syncTokens → map calendarId → nextSyncToken
 */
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

/** Algoritmo di Ivan Lao per determinare lo stato dell'evento */
function determineEventStatus(
  event: IGoogleCalendarEvent,
): "CREATED" | "UPDATED" | "DELETED" {
  if (event.status === "cancelled") return "DELETED";
  const created = event.created ? new Date(event.created).getTime() : null;
  const updated = event.updated ? new Date(event.updated).getTime() : null;
  if (
    created !== null &&
    updated !== null &&
    Math.abs(updated - created) <= 30_000
  ) {
    return "CREATED";
  }
  return "UPDATED";
}

/** Inizializza staticData con struttura vuota se non esiste */
function ensureStaticData(raw: IDataObject): IStaticData {
  const sd = raw as IStaticData;
  if (!sd.channels) sd.channels = {};
  if (!sd.syncTokens) sd.syncTokens = {};
  return sd;
}

function makeChannelId(workflowId: string, calendarId: string): string {
  const safeWfId = String(workflowId).replace(/[^a-zA-Z0-9_-]/g, '_').substring(0, 20);
  const safeCalId = calendarId.replace(/[^a-zA-Z0-9_-]/g, '_').substring(0, 43);
  return `${safeWfId}_${safeCalId}`;
}

function getCalendarIdFromChannelId(
  channelId: string,
  workflowId: string,
  calendarIds: string[],
): string | undefined {
  const safeWfId = String(workflowId).replace(/[^a-zA-Z0-9_-]/g, '_').substring(0, 20);
  for (const calId of calendarIds) {
    const safeCalId = calId.replace(/[^a-zA-Z0-9_-]/g, '_').substring(0, 43);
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
    credentials: [
      {
        name: "googleCalendarOAuth2Api",
        required: true,
      },
    ],
    webhooks: [
      {
        name: "default",
        httpMethod: "POST",
        responseMode: "onReceived",
        path: "gcal-push",
      },
    ],
    properties: [
      // ── NOTICE BOX ──────────────────────────────────────────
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

      // ── CALENDARI (multi-select) ─────────────────────────────
      {
        displayName: "Calendars",
        name: "calendarIds",
        type: "multiOptions",
        typeOptions: {
          loadOptionsMethod: "getCalendars",
        },
        default: [],
        required: true,
        description:
          "Select one or more calendars to monitor. Each calendar registers a separate watch channel.",
        hint:
          "Only calendars you own (accessRole = owner) are shown. " +
          "Shared calendars where you are reader/writer do not support Google watch channels.",
      },

      // ── TRIGGER ON ──────────────────────────────────────────
      {
        displayName: "Trigger On",
        name: "events",
        type: "multiOptions",
        options: [
          {
            name: "Event Created",
            value: "CREATED",
            description: "Fires when a new event is created",
          },
          {
            name: "Event Updated",
            value: "UPDATED",
            description: "Fires when an existing event is modified",
          },
          {
            name: "Event Deleted / Cancelled",
            value: "DELETED",
            description: "Fires when an event is deleted or cancelled",
          },
        ],
        default: ["CREATED", "UPDATED"],
        required: true,
      },

      // ── ADVANCED OPTIONS ────────────────────────────────────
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
            description:
              "Maximum number of events returned per webhook ping (max 250)",
          },
          {
            displayName: "Keyword Filter",
            name: "keywordFilter",
            type: "string",
            default: "",
            placeholder: "e.g. Meeting",
            description:
              "Only emit events whose title contains this keyword (case-insensitive). Leave empty for all events.",
          },
          {
            displayName: "Raw Google Response",
            name: "rawResponse",
            type: "boolean",
            default: false,
            description:
              "Whether to include the raw Google API response in the output",
          },
        ],
      },
    ],
  };

  // ── LOAD OPTIONS ────────────────────────────────────────────
  methods = {
    loadOptions: {
      async getCalendars(
        this: ILoadOptionsFunctions,
      ): Promise<INodePropertyOptions[]> {
        const response = await googleApiRequest.call(
          this,
          "GET",
          "/calendar/v3/users/me/calendarList",
        );
        const items =
          ((response as IDataObject).items as IGoogleCalendarListItem[]) ?? [];

        // Filtra solo i calendari di cui l'utente è proprietario.
        // accessRole 'owner' è l'unico che garantisce la possibilità
        // di registrare un watch channel senza ricevere 403.
        const owned = items.filter((cal) => cal.accessRole === "owner");

        return owned.map((cal) => ({
          name: cal.summary || cal.id,
          value: cal.id,
        }));
      },
    },
  };

  // ── WEBHOOK LIFECYCLE ────────────────────────────────────────
  webhookMethods = {
    default: {
      /** Verifica se tutti i channel selezionati esistono ancora */
      async checkExists(this: IHookFunctions): Promise<boolean> {
        const staticData = ensureStaticData(this.getWorkflowStaticData("global"));
        const selectedIds = this.getNodeParameter("calendarIds") as string[];
        const currentWebhookUrl = this.getNodeWebhookUrl("default") as string;

        console.log(`[GCalPush] checkExists — URL attuale: ${currentWebhookUrl}`);
        console.log(
          `[GCalPush] checkExists — Channels in staticData: ${JSON.stringify(Object.keys(staticData.channels))}`,
        );

        if (!selectedIds.length || !Object.keys(staticData.channels).length) {
          console.log("[GCalPush] checkExists → false (nessun channel salvato)");
          return false;
        }

        const now = Date.now();

        for (const calId of selectedIds) {
          const entry = Object.values(staticData.channels).find(
            (c) => c.calendarId === calId,
          );

          if (!entry) {
            console.log(
              `[GCalPush] checkExists → false (nessun channel per ${calId})`,
            );
            return false;
          }
          if (entry.expiration < now) {
            console.log(
              `[GCalPush] checkExists → false (channel scaduto per ${calId})`,
            );
            return false;
          }
          if (entry.webhookUrl !== currentWebhookUrl) {
            console.log(
              `[GCalPush] checkExists → false (URL diverso per ${calId})\n` +
                `  salvato:  ${entry.webhookUrl}\n` +
                `  attuale:  ${currentWebhookUrl}`,
            );
            return false;
          }
        }

        console.log("[GCalPush] checkExists → true (tutti i channel validi)");
        return true;
      },

      /**
       * Crea un watch channel per ogni calendario selezionato.
       * Salva tutto nella mappa staticData.channels.
       */
      async create(this: IHookFunctions): Promise<boolean> {
        const selectedIds = this.getNodeParameter("calendarIds") as string[];
        if (!selectedIds.length) {
          throw new NodeOperationError(
            this.getNode(),
            "Please select at least one calendar.",
          );
        }

        const webhookUrl = this.getNodeWebhookUrl("default") as string;
        console.log(`[GCalPush] create() — Registro channels su: ${webhookUrl}`);
        if (!webhookUrl.startsWith("https://")) {
          throw new NodeOperationError(
            this.getNode(),
            "❌ HTTPS is required for Google Calendar Push Notifications. " +
              "Make sure your n8n instance is accessible via HTTPS.",
          );
        }

        const rawStatic = this.getWorkflowStaticData("global");
        const staticData = ensureStaticData(rawStatic);

        // Ferma tutti i channel esistenti prima di crearne di nuovi
        if (Object.keys(staticData.channels).length > 0) {
          console.log("[GCalPush] create() — Pulizia channel esistenti...");
          for (const [channelId, entry] of Object.entries(staticData.channels)) {
            try {
              await googleApiRequest.call(
                this,
                "POST",
                "/calendar/v3/channels/stop",
                { id: channelId, resourceId: entry.resourceId },
              );
              console.log(
                `[GCalPush] create() — Fermato vecchio channel: ${channelId}`,
              );
            } catch (e: unknown) {
              console.warn(
                `[GCalPush] create() — Impossibile fermare ${channelId}: ${(e as Error).message}`,
              );
            }
          }
          staticData.channels = {};
          staticData.syncTokens = {};
        }

        // Recupera i nomi dei calendari per salvarli nell'output
        const calListResponse = await googleApiRequest.call(
          this,
          "GET",
          "/calendar/v3/users/me/calendarList",
        );
        const calItems =
          ((calListResponse as IDataObject)
            .items as IGoogleCalendarListItem[]) ?? [];
        const calNameMap: { [id: string]: string } = {};
        for (const cal of calItems) {
          calNameMap[cal.id] = cal.summary || cal.id;
        }

        const workflowId = this.getWorkflow().id as string;

        // Per ogni calendario: sync iniziale + registrazione watch channel
        for (const calId of selectedIds) {
          console.log(`[GCalPush] Configuring calendar: ${calId}`);

          // 1. Initial sync per ottenere nextSyncToken
          if (!staticData.syncTokens[calId]) {
            staticData.syncTokens[calId] = await setupInitialSync.call(
              this,
              calId,
            );
          }

          // 2. Registra watch channel
          const channelId = makeChannelId(workflowId, calId);
          const expirationMs = Date.now() + 6 * 24 * 60 * 60 * 1000; // 6 giorni

          // Prova a fermare il channel deterministico esistente (se presente)
          const existingEntry = staticData.channels[channelId];
          if (existingEntry) {
            try {
              await googleApiRequest.call(this, 'POST', '/calendar/v3/channels/stop', {
                id: channelId,
                resourceId: existingEntry.resourceId,
              });
              console.log(`[GCalPush] Stopped existing channel: ${channelId}`);
            } catch { /* ignore — channel may already be expired */ }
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

            staticData.channels[response.id as string] = {
              calendarId: calId,
              calendarName: calNameMap[calId] ?? calId,
              resourceId: response.resourceId as string,
              expiration: parseInt(response.expiration as string, 10),
              webhookUrl: webhookUrl,
            };

            console.log(
              `[GCalPush] ✅ Channel created for "${calNameMap[calId]}" → ${response.id}`,
            );
          } catch (error: unknown) {
            const msg = (error as Error).message || "";
            if (msg.includes("domainNotVerified") || msg.includes("403")) {
              throw new NodeOperationError(
                this.getNode(),
                `❌ Domain not verified in Google Search Console.\n` +
                  `Follow the setup guide: https://laoivan.com/gcal-push-setup`,
                {
                  description:
                    "Google requires domain ownership verification to receive push notifications.",
                },
              );
            }
            throw error;
          }
        }

        return true;
      },

      /** Ferma tutti i watch channel attivi */
      async delete(this: IHookFunctions): Promise<boolean> {
        const rawStatic = this.getWorkflowStaticData("global");
        const staticData = ensureStaticData(rawStatic);

        for (const [channelId, entry] of Object.entries(staticData.channels)) {
          try {
            await googleApiRequest.call(
              this,
              "POST",
              "/calendar/v3/channels/stop",
              {
                id: channelId,
                resourceId: entry.resourceId,
              },
            );
            console.log(
              `[GCalPush] ✅ Channel stopped: ${channelId} (${entry.calendarName})`,
            );
          } catch (e: unknown) {
            console.warn(
              `[GCalPush] Could not stop channel ${channelId}: ${(e as Error).message}`,
            );
          }
        }

        // Reset completo dello stato
        staticData.channels = {};
        staticData.syncTokens = {};
        return true;
      },
    },
  };

  // ── WEBHOOK HANDLER ──────────────────────────────────────────
  async webhook(this: IWebhookFunctions): Promise<IWebhookResponseData> {
    const headers = this.getHeaderData() as IDataObject;
    const rawStatic = this.getWorkflowStaticData("global");
    const staticData = ensureStaticData(rawStatic);
    const advancedOptions = this.getNodeParameter(
      "advancedOptions",
      {},
    ) as IDataObject;
    const selectedEvents = this.getNodeParameter("events") as string[];
    const maxResults = (advancedOptions.maxResults as number) ?? 10;
    const keywordFilter = ((advancedOptions.keywordFilter as string) ?? "")
      .toLowerCase()
      .trim();
    const rawResponse = (advancedOptions.rawResponse as boolean) ?? false;

    // ── 1. Sync ping iniziale — ignora ──────────────────────────
    const resourceState = headers["x-goog-resource-state"] as string;
    if (resourceState === "sync") {
      console.log("[GCalPush] Sync ping received — ignoring");
      return { webhookResponse: { status: 200 } };
    }

    // ── 2. Identifica quale calendario ha inviato il ping ────────
    const incomingChannelId = headers["x-goog-channel-id"] as string;
    if (!incomingChannelId) {
      console.warn(
        "[GCalPush] Ping received without X-Goog-Channel-ID — ignoring",
      );
      return { webhookResponse: { status: 200 } };
    }

    let channelEntry = staticData.channels[incomingChannelId];
    if (!channelEntry) {
      console.warn(`[GCalPush] Channel not in staticData: ${incomingChannelId} — attempting reconstruction`);
      const workflowId = this.getWorkflow().id as string;
      const calendarIds = this.getNodeParameter('calendarIds') as string[];
      const matchedCalId = getCalendarIdFromChannelId(incomingChannelId, workflowId, calendarIds);

      if (!matchedCalId) {
        console.warn(`[GCalPush] ⚠️ No calendar matched for channel ${incomingChannelId} — ignoring`);
        return { webhookResponse: { body: '', status: 200 } };
      }

      // Fetch calendar name
      let calName = matchedCalId;
      try {
        const listResp = await googleApiRequest.call(this, 'GET', '/calendar/v3/users/me/calendarList');
        const found = ((listResp.items ?? []) as IGoogleCalendarListItem[]).find(c => c.id === matchedCalId);
        if (found) calName = found.summary ?? matchedCalId;
      } catch { /* use calId as fallback */ }

      channelEntry = {
        calendarId: matchedCalId,
        calendarName: calName,
        resourceId: (headers['x-goog-resource-id'] as string) ?? '',
        expiration: Date.now() + 30 * 24 * 60 * 60 * 1000,
        webhookUrl: this.getNodeWebhookUrl('default') as string,
      };

      // ✅ Persist so subsequent pings reuse the same entry + syncToken
      staticData.channels[incomingChannelId] = channelEntry;

      console.log(`[GCalPush] ✅ Reconstructed and saved entry for: ${calName}`);
    }

    const { calendarId, calendarName } = channelEntry;
    console.log(`[GCalPush] Ping from "${calendarName}" (${calendarId})`);

    // ── 3. Auto-renew se il channel scade entro 48h ─────────────
    const hoursLeft = (channelEntry.expiration - Date.now()) / (1000 * 60 * 60);
    if (hoursLeft < 48) {
      console.log(
        `[GCalPush] Channel "${calendarName}" expires in ${hoursLeft.toFixed(1)}h — renewing`,
      );
      const webhookUrl = this.getNodeWebhookUrl("default") as string;
      await renewSingleChannel.call(
        this,
        incomingChannelId,
        channelEntry,
        webhookUrl,
        staticData,
      );
    }

    // ── 4. Fetch eventi cambiati tramite nextSyncToken ───────────
    let allEvents: IGoogleCalendarEvent[] = [];
    let lastResponse: IEventsListResponse = {};

    try {
      const result = await fetchChangedEvents.call(
        this,
        calendarId,
        staticData,
        maxResults,
      );
      allEvents = result.events;
      lastResponse = result.lastResponse;
    } catch (error: unknown) {
      if ((error as NodeApiError).httpCode === "410") {
        console.warn(
          `[GCalPush] 410 Gone for "${calendarName}" — full resync`,
        );
        staticData.syncTokens[calendarId] = await setupInitialSync.call(
          this,
          calendarId,
        );
        return { webhookResponse: { status: 200 } };
      }
      throw error;
    }

    if (!allEvents.length) {
      return { webhookResponse: { status: 200 } };
    }

    // --- DEDUPLICATION ---
    const processedEvents = ((staticData as IDataObject).processedEvents ?? {}) as Record<string, number>;
    const nowMs = Date.now();

    // Pulizia entries più vecchie di 5 minuti
    for (const key of Object.keys(processedEvents)) {
      if (nowMs - processedEvents[key] > 5 * 60 * 1000) delete processedEvents[key];
    }

    // Filtra solo eventi non già processati
    allEvents = allEvents.filter(event => {
      const key = `${event.id}_${event.updated}`;
      if (processedEvents[key]) return false;
      processedEvents[key] = nowMs;
      return true;
    });

    (staticData as IDataObject).processedEvents = processedEvents;
    // --- END DEDUPLICATION ---

    // ── 5. Costruisci output items ───────────────────────────────
    const outputItems = [];

    for (const event of allEvents) {
      const triggerType = determineEventStatus(event);

      if (!selectedEvents.includes(triggerType)) continue;
      if (
        keywordFilter &&
        !(event.summary ?? "").toLowerCase().includes(keywordFilter)
      )
        continue;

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
        // ── Info calendario (nuovo) ──────────────────────────────
        calendarId,
        calendarName,
        // ── Metadati sync ────────────────────────────────────────
        _sync: {
          channelId: incomingChannelId,
          channelExpiresAt: new Date(channelEntry.expiration).toISOString(),
          processedAt: new Date().toISOString(),
        },
      };

      if (rawResponse) {
        (item as IDataObject)._rawApiResponse = lastResponse as IDataObject;
      }

      outputItems.push({ json: item });
    }

    if (!outputItems.length) {
      return { webhookResponse: { status: 200 } };
    }

    return {
      workflowData: [outputItems],
      webhookResponse: { status: 200 },
    };
  }

}

// ─────────────────────────────────────────────────────────────
// FUNZIONI INTERNE
// ─────────────────────────────────────────────────────────────

/** Chiamata generica all'API Google con autenticazione OAuth2 */
type TFunctionThis =
  | IHookFunctions
  | IWebhookFunctions
  | ILoadOptionsFunctions;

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

/** Esegue una lista completa degli eventi per ottenere il primo nextSyncToken */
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

  console.log(`[GCalPush] Initial sync completed for ${calendarId}`);
  return syncToken;
}

/** Recupera solo gli eventi cambiati usando il nextSyncToken salvato */
async function fetchChangedEvents(
  this: IHookFunctions | IWebhookFunctions,
  calendarId: string,
  staticData: IStaticData,
  maxResults: number,
): Promise<{
  events: IGoogleCalendarEvent[];
  lastResponse: IEventsListResponse;
}> {
  const allEvents: IGoogleCalendarEvent[] = [];
  let pageToken: string | undefined;
  let lastResponse: IEventsListResponse = {};
  const syncToken = staticData.syncTokens[calendarId];

  do {
    const qs: IDataObject = { maxResults };
    if (pageToken) {
      qs.pageToken = pageToken;
    } else if (syncToken) {
      qs.syncToken = syncToken;
    } else {
      // No syncToken: fetch only events updated in the last 15 minutes
      qs.updatedMin = new Date(Date.now() - 2 * 60 * 1000).toISOString();
      qs.showDeleted = 'true';
      qs.singleEvents = 'true';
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
      staticData.syncTokens[calendarId] = response.nextSyncToken;
    }
  } while (pageToken);

  return { events: allEvents, lastResponse };
}

/**
 * Rinnova un singolo watch channel:
 * ferma il vecchio, registra il nuovo, aggiorna staticData.channels
 */
async function renewSingleChannel(
  this: IHookFunctions | IWebhookFunctions,
  oldChannelId: string,
  entry: IChannelEntry,
  webhookUrl: string,
  staticData: IStaticData,
): Promise<void> {
  // Ferma vecchio channel
  try {
    await googleApiRequest.call(this, "POST", "/calendar/v3/channels/stop", {
      id: oldChannelId,
      resourceId: entry.resourceId,
    });
  } catch (e: unknown) {
    console.warn(
      `[GCalPush] Renew: could not stop old channel ${oldChannelId}`,
    );
  }

  // Rimuovi dalla mappa
  delete staticData.channels[oldChannelId];

  if (!webhookUrl) {
    console.warn(
      "[GCalPush] Renew from poll: webhookUrl not available, deferring to next webhook",
    );
    return;
  }

  // Crea nuovo channel
  const workflowId = (this.getWorkflow().id as string) ?? '';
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

  staticData.channels[response.id as string] = {
    calendarId: entry.calendarId,
    calendarName: entry.calendarName,
    resourceId: response.resourceId as string,
    expiration: parseInt(response.expiration as string, 10),
    webhookUrl: webhookUrl,
  };

  console.log(
    `[GCalPush] ✅ Channel renewed for "${entry.calendarName}" → ${response.id}`,
  );
}
