import {
  IHookFunctions,
  IWebhookFunctions,
  INodeType,
  INodeTypeDescription,
  IWebhookResponseData,
  IDataObject,
  NodeOperationError,
  ILoadOptionsFunctions,
  INodePropertyOptions,
} from 'n8n-workflow';

import * as fs from 'fs';
import * as path from 'path';
import * as os from 'os';

// ─── FILE CACHE ────────────────────────────────────────────────────────────
interface IFileCache {
  syncTokens:     Record<string, string>;          // calendarId → syncToken
  channels:       Record<string, string>;          // channelId  → calendarId
  processedEvents:Record<string, number>;          // eventId_updated → epochMs
  lastCleanup:    number;
}

function getCachePath(): string {
  const base =
    process.env.N8N_USER_FOLDER ??
    (process.env.HOME ? path.join(process.env.HOME, '.n8n') : '/tmp');
  return path.join(base, 'gcal_push_cache.json');
}

function readCache(): IFileCache {
  try {
    const raw = fs.readFileSync(getCachePath(), 'utf8');
    return JSON.parse(raw) as IFileCache;
  } catch {
    return { syncTokens: {}, channels: {}, processedEvents: {}, lastCleanup: 0 };
  }
}

function writeCache(c: IFileCache): void {
  try {
    fs.writeFileSync(getCachePath(), JSON.stringify(c), 'utf8');
  } catch (e) {
    console.error('[GCalPush] cache write error:', e);
  }
}

function cleanupCache(c: IFileCache): void {
  const now = Date.now();
  if (now - c.lastCleanup < 5 * 60 * 1000) return;
  const cutoff = now - 10 * 60 * 1000;
  for (const k of Object.keys(c.processedEvents)) {
    if (c.processedEvents[k] < cutoff) delete c.processedEvents[k];
  }
  c.lastCleanup = now;
}
// ───────────────────────────────────────────────────────────────────────────

// ─── INTERFACES ────────────────────────────────────────────────────────────
interface IChannelEntry {
  channelId:        string;
  resourceId:       string;
  calendarId:       string;
  expiration:       number;
  webhookUrl:       string;
}

interface IGoogleCalendarEvent {
  id:       string;
  summary?: string;
  status?:  string;
  updated?: string;
  start?:   { dateTime?: string; date?: string };
  end?:     { dateTime?: string; date?: string };
  [key: string]: unknown;
}

interface IEventsListResponse {
  items?:         IGoogleCalendarEvent[];
  nextSyncToken?: string;
  nextPageToken?: string;
}
// ───────────────────────────────────────────────────────────────────────────

// ─── HELPERS ───────────────────────────────────────────────────────────────
function determineEventStatus(event: IGoogleCalendarEvent): 'CREATED' | 'UPDATED' | 'DELETED' {
  if (event.status === 'cancelled') return 'DELETED';
  if (!event.updated || !event.start)  return 'CREATED';
  const created = new Date(event.updated).getTime();
  const updated = new Date(event.updated).getTime();
  return Math.abs(created - updated) < 2000 ? 'CREATED' : 'UPDATED';
}

function makeChannelId(workflowId: string, calendarId: string): string {
  const safeWf  = String(workflowId).replace(/[^a-zA-Z0-9_-]/g, '_').substring(0, 20);
  const safeCal = calendarId.replace(/[^a-zA-Z0-9_-]/g, '_').substring(0, 43);
  return `${safeWf}_${safeCal}`;
}
// ───────────────────────────────────────────────────────────────────────────

// ─── GOOGLE API REQUEST ────────────────────────────────────────────────────
async function googleApiRequest(
  this: IHookFunctions | IWebhookFunctions | ILoadOptionsFunctions,
  method: string,
  endpoint: string,
  body: IDataObject = {},
  qs: IDataObject = {},
): Promise<IDataObject> {
  const opts: IDataObject = {
    method,
    url: `https://www.googleapis.com${endpoint}`,
    body,
    qs,
    json: true,
  };
  if (Object.keys(body).length === 0) delete opts.body;
  return this.helpers.requestOAuth2.call(this, 'googleCalendarOAuth2Api', opts) as Promise<IDataObject>;
}
// ───────────────────────────────────────────────────────────────────────────

// ─── SYNC HELPERS ──────────────────────────────────────────────────────────
async function setupInitialSync(
  ctx: IHookFunctions | IWebhookFunctions,
  calendarId: string,
  maxResults: number,
): Promise<string> {
  let pageToken: string | undefined;
  let syncToken = '';
  do {
    const qs: IDataObject = { maxResults, showDeleted: true, singleEvents: true };
    if (pageToken) qs.pageToken = pageToken;
    const resp = await googleApiRequest.call(ctx, 'GET', `/calendar/v3/calendars/${encodeURIComponent(calendarId)}/events`, {}, qs) as IEventsListResponse;
    syncToken = resp.nextSyncToken ?? syncToken;
    pageToken = resp.nextPageToken;
  } while (pageToken);
  return syncToken;
}

async function fetchChangedEvents(
  ctx: IWebhookFunctions,
  calendarId: string,
  syncToken: string | undefined,
  maxResults: number,
): Promise<{ events: IGoogleCalendarEvent[]; newSyncToken: string | undefined }> {
  const events: IGoogleCalendarEvent[] = [];
  let pageToken: string | undefined;
  let newSyncToken: string | undefined;

  if (syncToken) {
    try {
      do {
        const qs: IDataObject = { maxResults, showDeleted: true, singleEvents: true, syncToken };
        if (pageToken) qs.pageToken = pageToken;
        const resp = await googleApiRequest.call(ctx, 'GET', `/calendar/v3/calendars/${encodeURIComponent(calendarId)}/events`, {}, qs) as IEventsListResponse;
        if (resp.items) events.push(...resp.items);
        newSyncToken = resp.nextSyncToken ?? newSyncToken;
        pageToken    = resp.nextPageToken;
      } while (pageToken);
      return { events, newSyncToken };
    } catch (err: unknown) {
      const status = (err as { statusCode?: number }).statusCode;
      if (status !== 410) throw err;
      // 410 Gone → full resync
    }
  }

  // Fallback: events from the last 60 seconds
  const updatedMin = new Date(Date.now() - 60 * 1000).toISOString();
  do {
    const qs: IDataObject = { maxResults, showDeleted: true, singleEvents: true, updatedMin };
    if (pageToken) qs.pageToken = pageToken;
    const resp = await googleApiRequest.call(ctx, 'GET', `/calendar/v3/calendars/${encodeURIComponent(calendarId)}/events`, {}, qs) as IEventsListResponse;
    if (resp.items) events.push(...resp.items);
    newSyncToken = resp.nextSyncToken ?? newSyncToken;
    pageToken    = resp.nextPageToken;
  } while (pageToken);

  return { events, newSyncToken };
}
// ───────────────────────────────────────────────────────────────────────────

export class GoogleCalendarPushTrigger implements INodeType {
  description: INodeTypeDescription = {
    displayName:  'Google Calendar Push Trigger',
    name:         'googleCalendarPushTrigger',
    icon:         'file:googleCalendar.svg',
    group:        ['trigger'],
    version:      1,
    description:  'Triggers workflow via Google Calendar push notifications (real-time, no polling).',
    defaults:     { name: 'Google Calendar Push Trigger' },
    inputs:       [],
    outputs:      ['main'],
    credentials:  [{ name: 'googleCalendarOAuth2Api', required: true }],
    webhooks: [{
      name:       'default',
      httpMethod: 'POST',
      responseMode: 'onReceived',
      path:       'gcal-push',
    }],
    properties: [
      {
        displayName: '⚙️ Setup Guide',
        name:        'setupNotice',
        type:        'notice',
        default:     '',
        description: 'Before activating, follow the <a href="https://laoivan.com/gcal-push-setup" target="_blank">setup guide</a> to verify your domain.',
      },
      {
        displayName: 'Calendar',
        name:        'calendarId',
        type:        'options',
        typeOptions: { loadOptionsMethod: 'getCalendars' },
        default:     'primary',
        required:    true,
        description: 'Select the calendar to monitor.',
      },
      {
        displayName: 'Trigger on',
        name:        'triggerOn',
        type:        'multiOptions',
        options: [
          { name: 'Event Created', value: 'CREATED' },
          { name: 'Event Updated', value: 'UPDATED' },
          { name: 'Event Deleted', value: 'DELETED' },
        ],
        default:     ['CREATED', 'UPDATED', 'DELETED'],
        required:    true,
      },
      {
        displayName: 'Max Results',
        name:        'maxResults',
        type:        'number',
        default:     10,
        displayOptions: { show: { '/advancedOptions': [true] } },
      },
      {
        displayName: 'Advanced Options',
        name:        'advancedOptions',
        type:        'boolean',
        default:     false,
      },
      {
        displayName: 'Keyword Filter',
        name:        'keywordFilter',
        type:        'string',
        default:     '',
        displayOptions: { show: { '/advancedOptions': [true] } },
        description: 'Only emit events whose title contains this keyword (case-insensitive).',
      },
      {
        displayName: 'Include Raw Response',
        name:        'rawResponse',
        type:        'boolean',
        default:     false,
        displayOptions: { show: { '/advancedOptions': [true] } },
      },
    ],
  };

  // ─── LOAD OPTIONS ──────────────────────────────────────────────────────
  methods = {
    loadOptions: {
      async getCalendars(this: ILoadOptionsFunctions): Promise<INodePropertyOptions[]> {
        const resp = await googleApiRequest.call(this, 'GET', '/calendar/v3/users/me/calendarList') as { items?: { id: string; summary: string; accessRole: string }[] };
        return (resp.items ?? [])
          .filter(c => c.accessRole === 'owner')
          .map(c => ({ name: c.summary, value: c.id }));
      },
    },
  };

  // ─── WEBHOOK LIFECYCLE ─────────────────────────────────────────────────
  webhookMethods = {
    default: {

      async checkExists(this: IHookFunctions): Promise<boolean> {
        const cache      = readCache();
        const workflowId = (this.getWorkflow().id as string) ?? 'unknown';
        const calendarId = this.getNodeParameter('calendarId') as string;
        const channelId  = makeChannelId(workflowId, calendarId);
        const webhookUrl = this.getNodeWebhookUrl('default') as string;

        const calId = cache.channels[channelId];
        if (!calId) return false;

        // check staticData fallback
        const sd = this.getWorkflowStaticData('global') as IDataObject;
        const channels = (sd.channels ?? {}) as Record<string, IChannelEntry>;
        const entry = channels[channelId];
        if (!entry) return false;
        if (Date.now() >= entry.expiration)  return false;
        if (entry.webhookUrl !== webhookUrl) return false;
        return true;
      },

      async create(this: IHookFunctions): Promise<boolean> {
        const webhookUrl = this.getNodeWebhookUrl('default') as string;
        if (!webhookUrl.startsWith('https://')) {
          throw new NodeOperationError(this.getNode(), 'Webhook URL must be HTTPS. See https://laoivan.com/gcal-push-setup');
        }

        const workflowId = (this.getWorkflow().id as string) ?? 'unknown';
        const calendarId = this.getNodeParameter('calendarId') as string;
        const maxResults = (this.getNodeParameter('maxResults') as number | undefined) ?? 10;
        const channelId  = makeChannelId(workflowId, calendarId);
        const cache      = readCache();
        const sd         = this.getWorkflowStaticData('global') as IDataObject;
        const channels   = ((sd.channels ?? {}) as Record<string, IChannelEntry>);

        // Stop existing channel if present
        const existingEntry = channels[channelId];
        if (existingEntry?.resourceId) {
          try {
            await googleApiRequest.call(this, 'POST', '/calendar/v3/channels/stop', {
              id: channelId, resourceId: existingEntry.resourceId,
            });
          } catch { /* ignore expired */ }
        }

        // Initial sync to get syncToken
        const syncToken = await setupInitialSync(this, calendarId, maxResults);

        // Register watch channel (6 days)
        const expiration = Date.now() + 6 * 24 * 60 * 60 * 1000;
        let watchResp: IDataObject;
        try {
          watchResp = await googleApiRequest.call(this, 'POST',
            `/calendar/v3/calendars/${encodeURIComponent(calendarId)}/events/watch`, {
              id:         channelId,
              type:       'web_hook',
              address:    webhookUrl,
              expiration: String(expiration),
            });
        } catch (err: unknown) {
          const msg = String((err as { message?: string }).message ?? '');
          if (msg.includes('domain') || msg.includes('verified')) {
            throw new NodeOperationError(this.getNode(),
              'Domain not verified. Follow https://laoivan.com/gcal-push-setup');
          }
          throw err;
        }

        const resourceId = watchResp.resourceId as string;

        // Persist to staticData
        channels[channelId] = { channelId, resourceId, calendarId, expiration, webhookUrl };
        sd.channels         = channels;
        sd.syncTokens       = { ...((sd.syncTokens as Record<string, string>) ?? {}), [calendarId]: syncToken };

        // Persist to file cache
        cache.channels[channelId]    = calendarId;
        cache.syncTokens[calendarId] = syncToken;
        writeCache(cache);

        return true;
      },

      async delete(this: IHookFunctions): Promise<boolean> {
        const workflowId = (this.getWorkflow().id as string) ?? 'unknown';
        const calendarId = this.getNodeParameter('calendarId') as string;
        const channelId  = makeChannelId(workflowId, calendarId);
        const sd         = this.getWorkflowStaticData('global') as IDataObject;
        const channels   = ((sd.channels ?? {}) as Record<string, IChannelEntry>);
        const cache      = readCache();

        const entry = channels[channelId];
        if (entry?.resourceId) {
          try {
            await googleApiRequest.call(this, 'POST', '/calendar/v3/channels/stop', {
              id: channelId, resourceId: entry.resourceId,
            });
          } catch { /* ignore */ }
        }

        delete channels[channelId];
        sd.channels = channels;
        delete (sd.syncTokens as Record<string, string>)[calendarId];
        delete cache.channels[channelId];
        delete cache.syncTokens[calendarId];
        writeCache(cache);
        return true;
      },
    },
  };

  // ─── WEBHOOK HANDLER ───────────────────────────────────────────────────
  async webhook(this: IWebhookFunctions): Promise<IWebhookResponseData> {
    const headers    = this.getHeaderData() as Record<string, string>;
    const resourceState = headers['x-goog-resource-state'];

    // Ignore sync pings
    if (resourceState === 'sync') return { noWebhookResponse: true };

    const incomingChannelId = headers['x-goog-channel-id'] as string;
    if (!incomingChannelId) return { noWebhookResponse: true };

    // ── Resolve calendarId ──
    const cache = readCache();
    cleanupCache(cache);

    const sd       = this.getWorkflowStaticData('global') as IDataObject;
    const channels = ((sd.channels ?? {}) as Record<string, IChannelEntry>);
    const sdTokens = ((sd.syncTokens ?? {}) as Record<string, string>);

    let calendarId = cache.channels[incomingChannelId];

    // Fallback: look in staticData
    if (!calendarId && channels[incomingChannelId]) {
      calendarId = channels[incomingChannelId].calendarId;
      cache.channels[incomingChannelId] = calendarId;
    }

    // Last resort: reverse-engineer from channelId pattern
    if (!calendarId) {
      const workflowId = (this.getWorkflow().id as string) ?? 'unknown';
      const calParam   = this.getNodeParameter('calendarId') as string;
      const expected   = makeChannelId(workflowId, calParam);
      if (incomingChannelId === expected) {
        calendarId = calParam;
        cache.channels[incomingChannelId] = calendarId;
      }
    }

    if (!calendarId) {
      this.logger.warn(`[GCalPush] Unknown channelId: ${incomingChannelId}`);
      writeCache(cache);
      return { noWebhookResponse: true };
    }

    // ── Retrieve syncToken ──
    const syncToken = cache.syncTokens[calendarId] ?? sdTokens[calendarId];

    const maxResults    = (this.getNodeParameter('maxResults')    as number | undefined) ?? 10;
    const triggerOn     = this.getNodeParameter('triggerOn')      as string[];
    const keywordFilter = (this.getNodeParameter('keywordFilter') as string | undefined) ?? '';
    const rawResponse   = (this.getNodeParameter('rawResponse')   as boolean | undefined) ?? false;

    // ── Fetch changed events ──
    let allEvents: IGoogleCalendarEvent[];
    let newSyncToken: string | undefined;
    try {
      ({ events: allEvents, newSyncToken } = await fetchChangedEvents(this, calendarId, syncToken, maxResults));
    } catch (err) {
      const errMsg = err instanceof Error ? err.message : String(err);
      this.logger.error(`[GCalPush] fetchChangedEvents error: ${errMsg}`);
      writeCache(cache);
      return { noWebhookResponse: true };
    }

    // ── Persist new syncToken ──
    if (newSyncToken) {
      cache.syncTokens[calendarId] = newSyncToken;
      sdTokens[calendarId]          = newSyncToken;
      sd.syncTokens                 = sdTokens;
    }

    // ── Deduplication ──
    const now = Date.now();
    const deduped: IGoogleCalendarEvent[] = [];
    for (const ev of allEvents) {
      const key = `${ev.id}_${ev.updated ?? ''}`;
      if (cache.processedEvents[key]) continue;
      cache.processedEvents[key] = now;
      deduped.push(ev);
    }

    // ── Persist cache ──
    writeCache(cache);

    if (deduped.length === 0) return { noWebhookResponse: true };

    // ── Build output items ──
    const channelExpiration = channels[incomingChannelId]?.expiration ?? 0;
    const items = deduped
      .map(ev => {
        const triggerType = determineEventStatus(ev);
        if (!triggerOn.includes(triggerType)) return null;
        if (keywordFilter && !String(ev.summary ?? '').toLowerCase().includes(keywordFilter.toLowerCase())) return null;

        const output: IDataObject = {
          triggerType,
          id:       ev.id,
          summary:  ev.summary ?? '(no title)',
          status:   ev.status,
          start:    ev.start,
          end:      ev.end,
          updated:  ev.updated,
          calendarId,
          _sync: {
            channelId:        incomingChannelId,
            channelExpiresAt: new Date(channelExpiration).toISOString(),
            processedAt:      new Date(now).toISOString(),
          },
        };
        if (rawResponse) output._raw = ev as unknown as IDataObject;
        return { json: output };
      })
      .filter((x): x is { json: IDataObject } => x !== null);

    if (items.length === 0) return { noWebhookResponse: true };

    return { workflowData: [items] };
  }
}
