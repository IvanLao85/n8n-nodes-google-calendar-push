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

import * as fs from "fs";
import * as path from "path";

// ═══════════════════════════════════════════════════════════
// FILE CACHE  (primarystorage — sopravvive a reload del modulo)
// ═══════════════════════════════════════════════════════════

interface IFileCacheChannel {
  calendarId:   string;
  calendarName: string;
  resourceId:   string;
  expiration:   number;
  webhookUrl:   string;
}

interface IFileCache {
  syncTokens:     Record<string, string>;           // calendarId → syncToken
  processedEvents:Record<string, number>;           // `${id}_${updated}` → epochMs
  channels:       Record<string, IFileCacheChannel>;// channelId → entry
  lastCleanup:    number;
}

function getCachePath(): string {
  const base =
    process.env.N8N_USER_FOLDER ??
    (process.env.HOME ? path.join(process.env.HOME, ".n8n") : "/tmp");
  return path.join(base, "gcal_push_cache.json");
}

function readCache(): IFileCache {
  try {
    return JSON.parse(fs.readFileSync(getCachePath(), "utf8")) as IFileCache;
  } catch {
    return { syncTokens: {}, processedEvents: {}, channels: {}, lastCleanup: 0 };
  }
}

function writeCache(c: IFileCache): void {
  try {
    fs.writeFileSync(getCachePath(), JSON.stringify(c), "utf8");
  } catch (e) {
    console.error("[GCalPush] Cache write error:", e);
  }
}

/** Rimuove processedEvents più vecchi di 10 minuti (al massimo ogni 5 min) */
function cleanupCache(c: IFileCache): void {
  const now = Date.now();
  if (now - c.lastCleanup < 5 * 60 * 1000) return;
  const cutoff = now - 10 * 60 * 1000;
  for (const k of Object.keys(c.processedEvents)) {
    if (c.processedEvents[k] < cutoff) delete c.processedEvents[k];
  }
  c.lastCleanup = now;
}

// ═══════════════════════════════════════════════════════════
// TYPES
// ═══════════════════════════════════════════════════════════

interface IChannelEntry {
  calendarId:   string;
  calendarName: string;
  resourceId:   string;
  expiration:   number;
  webhookUrl:   string;
}

interface IStaticData extends IDataObject {
  channels:   { [channelId: string]: IChannelEntry };
  syncTokens: { [calendarId: string]: string };
}

interface IGoogleCalendarEvent extends IDataObject {
  id:               string;
  status:           string;
  summary?:         string;
  description?:     string;
  location?:        string;
  created?:         string;
  updated?:         string;
  start?:           { dateTime?: string; date?: string; timeZone?: string };
  end?:             { dateTime?: string; date?: string; timeZone?: string };
  attendees?:       IDataObject[];
  organizer?:       IDataObject;
  recurrence?:      string[];
  recurringEventId?:string;
  originalStartTime?:IDataObject;
  htmlLink?:        string;
  conferenceData?:  IDataObject;
}

interface IGoogleCalendarListItem extends IDataObject {
  id:         string;
  summary:    string;
  accessRole: "freeBusyReader" | "reader" | "writer" | "owner";
}

interface IEventsListResponse extends IDataObject {
  items?:         IGoogleCalendarEvent[];
  nextPageToken?: string;
  nextSyncToken?: string;
}

// ═══════════════════════════════════════════════════════════
// HELPERS
// ═══════════════════════════════════════════════════════════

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
  if (!sd.channels)   sd.channels = {};
  if (!sd.syncTokens) sd.syncTokens = {};
  return sd;
}

function makeChannelId(workflowId: string, calendarId: string): string {
  const safeWf  = String(workflowId).replace(/[^a-zA-Z0-9_-]/g, "_").substring(0, 20);
  const safeCal = calendarId.replace(/[^a-zA-Z0-9_-]/g, "_").substring(0, 43);
  return `${safeWf}_${safeCal}`;
}

function getCalendarIdFromChannelId(
  channelId: string,
  workflowId: string,
  calendarIds: string[],
): string | undefined {
  const safeWf = String(workflowId).replace(/[^a-zA-Z0-9_-]/g, "_").substring(0, 20);
  for (const calId of calendarIds) {
    const safeCal = calId.replace(/[^a-zA-Z0-9_-]/g, "_").substring(0, 43);
    if (channelId === `${safeWf}_${safeCal}`) return calId;
  }
  return undefined;
}

// ═══════════════════════════════════════════════════════════
// NODE
// ═══════════════════════════════════════════════════════════

export class GoogleCalendarPushTrigger implements INodeType {
  description: INodeTypeDescription = {
    displayName: "Google Calendar Push Trigger",
    name:        "googleCalendarPushTrigger",
    icon:        "file:google-calendar-push.svg",
    group:       ["trigger"],
    version:     1,
    description:
      "🔔 Real-time push notifications from Google Calendar — zero polling, multi-calendar support. By Ivan Lao · laoivan.com",
    subtitle:
      '={{$parameter["calendarIds"].length + " calendar(s) | " + $parameter["events"].join(", ")}}',
    defaults: { name: "Google Calendar Push Trigger" },
    inputs:   [],
    outputs:  ["main"],
    credentials: [{ name: "googleCalendarOAuth2Api", required: true }],
    webhooks: [{
      name:         "default",
      httpMethod:   "POST",
      responseMode: "onReceived",
      path:         "gcal-push",
    }],
    properties: [
      {
        displayName:
          "ℹ️ This node uses Google Calendar Push Notifications (zero polling). " +
          "Your n8n domain must be verified in Google Search Console. " +
          '<a href="https://laoivan.com/gcal-push-setup" target="_blank">→ Setup guide</a> · ' +
          'Built by <a href="https://laoivan.com" target="_blank">Ivan Lao</a>',
        name:    "mainNotice",
        type:    "notice",
        default: "",
      },
      {
        displayName: "Calendars",
        name:        "calendarIds",
        type:        "multiOptions",
        typeOptions: { loadOptionsMethod: "getCalendars" },
        default:     [],
        required:    true,
        description:
          "Select one or more calendars to monitor. Each calendar registers a separate watch channel.",
        hint:
          "Only calendars you own (accessRole = owner) are shown.",
      },
      {
        displayName: "Trigger On",
        name:        "events",
        type:        "multiOptions",
        options: [
          { name: "Event Created",           value: "CREATED",  description: "Fires when a new event is created" },
          { name: "Event Updated",           value: "UPDATED",  description: "Fires when an existing event is modified" },
          { name: "Event Deleted / Cancelled", value: "DELETED", description: "Fires when an event is deleted or cancelled" },
        ],
        default:  ["CREATED", "UPDATED"],
        required: true,
      },
      {
        displayName: "Advanced Options",
        name:        "advancedOptions",
        type:        "collection",
        placeholder: "Add Option",
        default:     {},
        options: [
          {
            displayName: "Max Events Per Trigger",
            name:        "maxResults",
            type:        "number",
            default:     10,
            typeOptions: { minValue: 1, maxValue: 250 },
          },
          {
            displayName: "Keyword Filter",
            name:        "keywordFilter",
            type:        "string",
            default:     "",
            placeholder: "e.g. Meeting",
            description: "Only emit events whose title contains this keyword (case-insensitive).",
          },
          {
            displayName: "Raw Google Response",
            name:        "rawResponse",
            type:        "boolean",
            default:     false,
          },
          {
            displayName: "One Execution Per Event",
            name:        "oneExecutionPerEvent",
            type:        "boolean",
            default:     false,
            description:
              "OFF (default): if Google sends a ping containing multiple changed events, all events " +
              "are returned as items within the same workflow execution. Downstream nodes process them " +
              "sequentially in a single run. More efficient, compact execution log.\n\n" +
              "ON: each event triggers a completely separate and independent workflow execution. " +
              "The node dispatches additional events to itself via HTTP (self-invoke). " +
              "Every run has its own log, isolated error handling, and independent retry. " +
              "Requires n8n to be reachable via HTTP internally (loopback). " +
              "Do not enable if your n8n instance cannot reach its own public webhook URL.",
          },
        ],
      },
    ],
  };

  // ─── LOAD OPTIONS ────────────────────────────────────────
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

  // ─── WEBHOOK LIFECYCLE ───────────────────────────────────
  webhookMethods = {
    default: {

      async checkExists(this: IHookFunctions): Promise<boolean> {
        const cache      = readCache();
        const staticData = ensureStaticData(this.getWorkflowStaticData("global"));
        const selectedIds   = this.getNodeParameter("calendarIds") as string[];
        const currentWebhookUrl = this.getNodeWebhookUrl("default") as string;

        if (!selectedIds.length) return false;

        const now = Date.now();
        for (const calId of selectedIds) {
          // cerca prima nel file cache, poi in staticData
          const cacheEntry = Object.values(cache.channels).find(c => c.calendarId === calId);
          const sdEntry    = Object.values(staticData.channels).find(c => c.calendarId === calId);
          const entry      = cacheEntry ?? sdEntry;

          if (!entry)                          return false;
          if (entry.expiration < now)          return false;
          if (entry.webhookUrl !== currentWebhookUrl) return false;
        }
        return true;
      },

      async create(this: IHookFunctions): Promise<boolean> {
        const selectedIds = this.getNodeParameter("calendarIds") as string[];
        if (!selectedIds.length) {
          throw new NodeOperationError(this.getNode(), "Please select at least one calendar.");
        }

        const webhookUrl = this.getNodeWebhookUrl("default") as string;
        if (!webhookUrl.startsWith("https://")) {
          throw new NodeOperationError(
            this.getNode(),
            "❌ HTTPS is required. Make sure your n8n instance is accessible via HTTPS.",
          );
        }

        const staticData = ensureStaticData(this.getWorkflowStaticData("global"));
        const cache      = readCache();

        // Ferma tutti i channel precedenti
        const allEntries: Array<[string, IChannelEntry | IFileCacheChannel]> = [
          ...Object.entries(staticData.channels),
          ...Object.entries(cache.channels),
        ];
        const seen = new Set<string>();
        for (const [channelId, entry] of allEntries) {
          if (seen.has(channelId)) continue;
          seen.add(channelId);
          try {
            await googleApiRequest.call(this, "POST", "/calendar/v3/channels/stop", {
              id: channelId, resourceId: entry.resourceId,
            });
          } catch { /* ignore expired */ }
        }
        staticData.channels   = {};
        staticData.syncTokens = {};
        cache.channels        = {};
        cache.syncTokens      = {};

        // Nomi calendari
        const calListResp = await googleApiRequest.call(this, "GET", "/calendar/v3/users/me/calendarList");
        const calNameMap: Record<string, string> = {};
        for (const cal of ((calListResp as IDataObject).items as IGoogleCalendarListItem[]) ?? []) {
          calNameMap[cal.id] = cal.summary || cal.id;
        }

        const workflowId = this.getWorkflow().id as string;

        for (const calId of selectedIds) {
          // Initial sync → syncToken
          const syncToken = await setupInitialSync.call(this, calId);
          staticData.syncTokens[calId] = syncToken;
          cache.syncTokens[calId]      = syncToken;

          // Registra watch channel
          const channelId   = makeChannelId(workflowId, calId);
          const expirationMs = Date.now() + 6 * 24 * 60 * 60 * 1000;

          let watchResp: IDataObject;
          try {
            watchResp = await googleApiRequest.call(
              this, "POST",
              `/calendar/v3/calendars/${encodeURIComponent(calId)}/events/watch`,
              {
                id:         channelId,
                type:       "web_hook",
                address:    webhookUrl,
                expiration: String(expirationMs),
                token:      `ivanlao-gcalpush-${channelId.slice(0, 8)}`,
              },
            ) as IDataObject;
          } catch (error: unknown) {
            const msg = (error as Error).message || "";
            if (msg.includes("domainNotVerified") || msg.includes("403")) {
              throw new NodeOperationError(
                this.getNode(),
                "❌ Domain not verified in Google Search Console.\n" +
                "Follow the setup guide: https://laoivan.com/gcal-push-setup",
              );
            }
            throw error;
          }

          const entry: IChannelEntry = {
            calendarId:   calId,
            calendarName: calNameMap[calId] ?? calId,
            resourceId:   watchResp.resourceId as string,
            expiration:   parseInt(watchResp.expiration as string, 10),
            webhookUrl,
          };

          staticData.channels[watchResp.id as string] = entry;
          cache.channels[watchResp.id as string]      = entry;

          console.log(`[GCalPush] ✅ Channel created for "${entry.calendarName}"`);
        }

        writeCache(cache);
        return true;
      },

      async delete(this: IHookFunctions): Promise<boolean> {
        const staticData = ensureStaticData(this.getWorkflowStaticData("global"));
        const cache      = readCache();

        const allEntries: Array<[string, IChannelEntry | IFileCacheChannel]> = [
          ...Object.entries(staticData.channels),
          ...Object.entries(cache.channels),
        ];
        const seen = new Set<string>();
        for (const [channelId, entry] of allEntries) {
          if (seen.has(channelId)) continue;
          seen.add(channelId);
          try {
            await googleApiRequest.call(this, "POST", "/calendar/v3/channels/stop", {
              id: channelId, resourceId: entry.resourceId,
            });
          } catch { /* ignore */ }
        }

        staticData.channels   = {};
        staticData.syncTokens = {};
        cache.channels        = {};
        cache.syncTokens      = {};
        cache.processedEvents = {};
        writeCache(cache);
        return true;
      },
    },
  };

  // ─── WEBHOOK HANDLER ─────────────────────────────────────
  async webhook(this: IWebhookFunctions): Promise<IWebhookResponseData> {
    const headers       = this.getHeaderData() as IDataObject;

    // ── Self-dispatch: evento già processato, restituiscilo direttamente ──
    const isDispatched = (headers['x-gcalpush-dispatch'] as string) === 'true';
    if (isDispatched) {
      const body = this.getBodyData() as IDataObject;
      console.log(`[GCalPush] Self-dispatched event received: ${(body as IDataObject & { id?: string }).id ?? 'unknown'}`);
      return {
        workflowData:    [[{ json: body }]],
        webhookResponse: { status: 200 },
      };
    }

    const resourceState = headers["x-goog-resource-state"] as string;

    if (resourceState === "sync") {
      return { webhookResponse: { status: 200 } };
    }

    const incomingChannelId = headers["x-goog-channel-id"] as string;
    if (!incomingChannelId) return { webhookResponse: { status: 200 } };

    // ── Carica stato da file (primary) + staticData (fallback) ──
    const cache      = readCache();
    cleanupCache(cache);
    const staticData = ensureStaticData(this.getWorkflowStaticData("global"));

    // ── Risolvi channelEntry ─────────────────────────────────
    let channelEntry: IChannelEntry | IFileCacheChannel | undefined =
      cache.channels[incomingChannelId] ??
      staticData.channels[incomingChannelId];

    if (!channelEntry) {
      // Ultimo tentativo: reverse-engineer da channelId deterministico
      const workflowId   = this.getWorkflow().id as string;
      const calendarIds  = this.getNodeParameter("calendarIds") as string[];
      const matchedCalId = getCalendarIdFromChannelId(incomingChannelId, workflowId, calendarIds);

      if (!matchedCalId) {
        console.warn(`[GCalPush] ⚠️ Unknown channelId: ${incomingChannelId}`);
        writeCache(cache);
        return { webhookResponse: { status: 200 } };
      }

      let calName = matchedCalId;
      try {
        const listResp = await googleApiRequest.call(this, "GET", "/calendar/v3/users/me/calendarList");
        const found    = ((listResp.items ?? []) as IGoogleCalendarListItem[]).find(c => c.id === matchedCalId);
        if (found) calName = found.summary ?? matchedCalId;
      } catch { /* usa calId come fallback */ }

      channelEntry = {
        calendarId:   matchedCalId,
        calendarName: calName,
        resourceId:   (headers["x-goog-resource-id"] as string) ?? "",
        expiration:   Date.now() + 30 * 24 * 60 * 60 * 1000,
        webhookUrl:   this.getNodeWebhookUrl("default") as string,
      };

      // Persisti ricostruzione su ENTRAMBI gli storage
      cache.channels[incomingChannelId]      = channelEntry;
      staticData.channels[incomingChannelId] = channelEntry as IChannelEntry;
      console.log(`[GCalPush] ✅ Reconstructed entry for: ${calName}`);
    }

    const { calendarId, calendarName } = channelEntry;

    // ── Leggi syncToken: file cache ha priorità ──────────────
    const syncToken =
      cache.syncTokens[calendarId] ??
      staticData.syncTokens[calendarId];

    const advancedOptions = this.getNodeParameter("advancedOptions", {}) as IDataObject;
    const selectedEvents  = this.getNodeParameter("events") as string[];
    const maxResults      = (advancedOptions.maxResults  as number)  ?? 10;
    const keywordFilter   = ((advancedOptions.keywordFilter as string) ?? "").toLowerCase().trim();
    const rawResponse     = (advancedOptions.rawResponse as boolean) ?? false;

    // ── Auto-renew channel se scade entro 48h ────────────────
    const hoursLeft = (channelEntry.expiration - Date.now()) / (1000 * 60 * 60);
    if (hoursLeft < 48) {
      const webhookUrl = this.getNodeWebhookUrl("default") as string;
      await renewSingleChannel.call(this, incomingChannelId, channelEntry, webhookUrl, staticData, cache);
    }

    // ── Fetch eventi changed ─────────────────────────────────
    let allEvents: IGoogleCalendarEvent[] = [];
    let lastResponse: IEventsListResponse = {};

    try {
      const result = await fetchChangedEvents.call(this, calendarId, syncToken, maxResults);
      allEvents    = result.events;
      lastResponse = result.lastResponse;

      // Persisti nuovo syncToken su ENTRAMBI gli storage
      if (result.newSyncToken) {
        cache.syncTokens[calendarId]      = result.newSyncToken;
        staticData.syncTokens[calendarId] = result.newSyncToken;
      }
    } catch (error: unknown) {
      if ((error as NodeApiError).httpCode === "410") {
        console.warn(`[GCalPush] 410 Gone for "${calendarName}" — full resync`);
        const newToken = await setupInitialSync.call(this, calendarId);
        cache.syncTokens[calendarId]      = newToken;
        staticData.syncTokens[calendarId] = newToken;
        writeCache(cache);
        return { webhookResponse: { status: 200 } };
      }
      writeCache(cache);
      throw error;
    }

    // ── Deduplicazione (file cache) ──────────────────────────
    const now = Date.now();
    const deduped: IGoogleCalendarEvent[] = [];
    for (const ev of allEvents) {
      const key = `${ev.id}_${ev.updated ?? ""}`;
      if (cache.processedEvents[key]) continue;
      cache.processedEvents[key] = now;
      deduped.push(ev);
    }

    // Persisti cache con nuovi processedEvents e syncToken
    writeCache(cache);

    if (!deduped.length) return { webhookResponse: { status: 200 } };

    // ── Build output ─────────────────────────────────────────
    const outputItems = [];
    for (const event of deduped) {
      const triggerType = determineEventStatus(event);
      if (!selectedEvents.includes(triggerType)) continue;
      if (keywordFilter && !(event.summary ?? "").toLowerCase().includes(keywordFilter)) continue;

      const item: IDataObject = {
        triggerType,
        event: {
          id:               event.id,
          title:            event.summary        ?? "(no title)",
          description:      event.description    ?? "",
          location:         event.location       ?? "",
          status:           event.status,
          start:            event.start          ?? {},
          end:              event.end            ?? {},
          created:          event.created        ?? "",
          updated:          event.updated        ?? "",
          attendees:        event.attendees      ?? [],
          organizer:        event.organizer      ?? {},
          recurrence:       event.recurrence     ?? [],
          recurringEventId: event.recurringEventId ?? null,
          originalStartTime:event.originalStartTime ?? null,
          htmlLink:         event.htmlLink       ?? "",
          conferenceData:   event.conferenceData ?? null,
        },
        calendarId,
        calendarName,
        _sync: {
          channelId:        incomingChannelId,
          channelExpiresAt: new Date(channelEntry.expiration).toISOString(),
          processedAt:      new Date(now).toISOString(),
        },
      };

      if (rawResponse) (item as IDataObject)._rawApiResponse = lastResponse as IDataObject;
      outputItems.push({ json: item });
    }

    if (!outputItems.length) return { webhookResponse: { status: 200 } };

    // ── One Execution Per Event (self-dispatch) ──────────────────────────
    const oneExecutionPerEvent = (advancedOptions.oneExecutionPerEvent as boolean) ?? false;

    if (oneExecutionPerEvent && outputItems.length > 1) {
      const webhookUrl = this.getNodeWebhookUrl('default') as string;
      const [first, ...rest] = outputItems;

      for (const item of rest) {
        try {
          await this.helpers.httpRequest({
            method:  'POST',
            url:     webhookUrl,
            headers: {
              'x-gcalpush-dispatch': 'true',
              'Content-Type':        'application/json',
            },
            body:    item.json as IDataObject,
            json:    true,
          });
          console.log(`[GCalPush] Dispatched event: ${(item.json as IDataObject & { id?: string }).id ?? 'unknown'}`);
        } catch (e) {
          console.error('[GCalPush] Self-dispatch failed for event:', (item.json as IDataObject & { id?: string }).id, e);
        }
      }

      // Restituisce solo il primo evento — gli altri arriveranno come run separati
      return { workflowData: [[first]], webhookResponse: { status: 200 } };
    }

    // Default: tutti gli eventi nello stesso run
    return { workflowData: [outputItems], webhookResponse: { status: 200 } };
  }
}

// ═══════════════════════════════════════════════════════════
// FUNZIONI INTERNE
// ═══════════════════════════════════════════════════════════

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
    this, "googleCalendarOAuth2Api", options,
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
    const response = await googleApiRequest.call(
      this, "GET",
      `/calendar/v3/calendars/${encodeURIComponent(calendarId)}/events`,
      undefined, qs,
    ) as IEventsListResponse;
    pageToken = response.nextPageToken;
    if (response.nextSyncToken) syncToken = response.nextSyncToken;
  } while (pageToken);
  console.log(`[GCalPush] Initial sync completed for ${calendarId}`);
  return syncToken;
}

async function fetchChangedEvents(
  this: IHookFunctions | IWebhookFunctions,
  calendarId:  string,
  syncToken:   string | undefined,
  maxResults:  number,
): Promise<{
  events:       IGoogleCalendarEvent[];
  lastResponse: IEventsListResponse;
  newSyncToken: string | undefined;
}> {
  const allEvents: IGoogleCalendarEvent[] = [];
  let pageToken:    string | undefined;
  let lastResponse: IEventsListResponse = {};
  let newSyncToken: string | undefined;

  do {
    const qs: IDataObject = { maxResults };
    if (pageToken) {
      qs.pageToken = pageToken;
    } else if (syncToken) {
      qs.syncToken = syncToken;
    } else {
      // Fallback: solo ultimi 60 secondi (era 2 minuti → troppo)
      qs.updatedMin    = new Date(Date.now() - 60 * 1000).toISOString();
      qs.showDeleted   = "true";
      qs.singleEvents  = "true";
    }

    const response = await googleApiRequest.call(
      this, "GET",
      `/calendar/v3/calendars/${encodeURIComponent(calendarId)}/events`,
      undefined, qs,
    ) as IEventsListResponse;

    lastResponse = response;
    if (response.items) allEvents.push(...response.items);
    pageToken = response.nextPageToken;
    if (response.nextSyncToken) newSyncToken = response.nextSyncToken;
  } while (pageToken);

  return { events: allEvents, lastResponse, newSyncToken };
}

async function renewSingleChannel(
  this:       IHookFunctions | IWebhookFunctions,
  oldChannelId: string,
  entry:      IChannelEntry | IFileCacheChannel,
  webhookUrl: string,
  staticData: IStaticData,
  cache:      IFileCache,
): Promise<void> {
  try {
    await googleApiRequest.call(this, "POST", "/calendar/v3/channels/stop", {
      id: oldChannelId, resourceId: entry.resourceId,
    });
  } catch { /* ignore */ }

  delete staticData.channels[oldChannelId];
  delete cache.channels[oldChannelId];

  if (!webhookUrl) return;

  const workflowId   = (this.getWorkflow().id as string) ?? "";
  const newId        = makeChannelId(workflowId, entry.calendarId);
  const expirationMs = Date.now() + 6 * 24 * 60 * 60 * 1000;

  const response = await googleApiRequest.call(
    this, "POST",
    `/calendar/v3/calendars/${encodeURIComponent(entry.calendarId)}/events/watch`,
    {
      id:         newId,
      type:       "web_hook",
      address:    webhookUrl,
      expiration: String(expirationMs),
      token:      `ivanlao-gcalpush-${newId.slice(0, 8)}`,
    },
  ) as IDataObject;

  const renewed: IChannelEntry = {
    calendarId:   entry.calendarId,
    calendarName: entry.calendarName,
    resourceId:   response.resourceId as string,
    expiration:   parseInt(response.expiration as string, 10),
    webhookUrl,
  };

  staticData.channels[response.id as string] = renewed;
  cache.channels[response.id as string]      = renewed;
  console.log(`[GCalPush] ✅ Channel renewed for "${entry.calendarName}"`);
}