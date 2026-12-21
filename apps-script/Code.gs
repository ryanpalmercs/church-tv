/**
 * Church TV — calendar sync
 *
 * Every 5 minutes: read the Outlook shared calendar through Microsoft Graph,
 * strip it down to what the TVs need, and commit docs/data.json (office) and
 * docs/public.json (lobby: only events in the "Public" category) to the
 * GitHub Pages repo, only when something actually changed.
 *
 * Script Properties (Project Settings → Script Properties):
 *   TENANT_ID      Entra tenant ID (GUID)
 *   CLIENT_ID      App registration "Application (client) ID"
 *   CLIENT_SECRET  App registration client secret VALUE
 *   MAILBOX        Shared calendar mailbox, e.g. calendar@parkbaptist.org
 *   GITHUB_TOKEN   Fine-grained PAT: this repo only, Contents = Read and write
 *   GITHUB_REPO    owner/repo, e.g. ryanpalmercs/church-tv
 *
 * First run: run testConnection() and check the log, then run installTrigger().
 */

const CONFIG = {
  WEEKS: 6,                                   // this week + next (top TV) + 4 more (bottom TV)
  TIMEZONE: 'America/Chicago',                // IANA name, must match appsscript.json
  GRAPH_TIMEZONE: 'Central Standard Time',    // Windows name Graph uses for the Prefer header
  HIDE_CATEGORIES: ['Hide from TV'],          // events with any of these categories never leave Microsoft
  HIDE_PRIVATE: true,                         // drop events marked Private in Outlook
  DATA_PATH: 'docs/data.json',               // everything (office TVs)
  PUBLIC_PATH: 'docs/public.json',           // lobby TV: only events with PUBLIC_CATEGORY
  PUBLIC_CATEGORY: 'Public',
  BRANCH: 'main',
  SYNC_MINUTES: 5,
};

// ---------------------------------------------------------------- entry points

function sync() {
  const props = getProps_();
  const range = windowRange_();
  const token = getGraphToken_(props);
  const raw = fetchCalendarView_(token, props.MAILBOX, range.start, range.end);
  const events = raw.filter(keepEvent_).map(normalizeEvent_)
    .sort((a, b) => a.start.localeCompare(b.start) || a.title.localeCompare(b.title));

  const publicEvents = events.filter(e => e.categories.indexOf(CONFIG.PUBLIC_CATEGORY) !== -1);

  // Hash only the events so an unchanged calendar produces no commit.
  const hash = sha256_(JSON.stringify(events));
  const store = PropertiesService.getScriptProperties();
  if (hash === store.getProperty('LAST_HASH')) {
    console.log(`No changes (${events.length} events, ${publicEvents.length} public).`);
    return;
  }

  const wrap = list => JSON.stringify({
    generatedAt: new Date().toISOString(),
    timezone: CONFIG.TIMEZONE,
    rangeStart: range.startDate,
    rangeEnd: range.endDate,
    events: list,
  }, null, 1);

  commitFile_(props, CONFIG.DATA_PATH, wrap(events), `Calendar update: ${events.length} events`);
  commitFile_(props, CONFIG.PUBLIC_PATH, wrap(publicEvents), `Public calendar update: ${publicEvents.length} events`);
  store.setProperty('LAST_HASH', hash);
  console.log(`Committed ${events.length} events (${publicEvents.length} public).`);
}

/** Run once by hand to check Graph access without touching GitHub. */
function testConnection() {
  const props = getProps_();
  const range = windowRange_();
  const token = getGraphToken_(props);
  const raw = fetchCalendarView_(token, props.MAILBOX, range.start, range.end);
  const kept = raw.filter(keepEvent_).map(normalizeEvent_);
  const pub = kept.filter(e => e.categories.indexOf(CONFIG.PUBLIC_CATEGORY) !== -1);
  console.log(`Graph returned ${raw.length} events, ${kept.length} would be shown in the office, ${pub.length} in the lobby.`);
  kept.slice(0, 15).forEach(e => console.log(`${e.start}  ${e.allDay ? '(all day) ' : ''}${e.title}  [${e.categories.join(', ')}]`));
}

/** Creates the 5-minute trigger (removes any existing sync triggers first). */
/**
 * ONE-TIME: create the Outlook categories on the shared mailbox.
 * Needs the app to have the Exchange role "Application MailboxSettings.ReadWrite"
 * (see exchange-setup.ps1 -CategorySetup). Safe to re-run: existing names are skipped.
 * Afterwards run exchange-setup.ps1 -RemoveCategorySetup to drop back to read-only.
 */
function setupCategories() {
  const props = getProps_();
  const token = getGraphToken_(props);
  const base = 'https://graph.microsoft.com/v1.0/users/' + encodeURIComponent(props.MAILBOX) + '/outlook/masterCategories';
  const wanted = {
    'Worship': 'preset4', 'Groups': 'preset6', 'Serve': 'preset15', 'Care': 'preset1',
    'Staff': 'preset7', 'Closure': 'preset3', 'AWANA': 'preset0', 'Missions': 'preset5',
    'Personal': 'preset8', 'Public': 'preset9', 'Hide from TV': 'preset14',
  };
  const headers = { Authorization: 'Bearer ' + token };
  const listRes = UrlFetchApp.fetch(base, { headers: headers, muteHttpExceptions: true });
  if (listRes.getResponseCode() !== 200) {
    throw new Error('Could not read categories (' + listRes.getResponseCode() + '): ' + listRes.getContentText().slice(0, 300) +
      '\nIf 403: the MailboxSettings.ReadWrite role is not assigned yet, or has not taken effect (wait up to 30 min).');
  }
  const have = {};
  JSON.parse(listRes.getContentText()).value.forEach(function (c) { have[c.displayName.toLowerCase()] = true; });
  Object.keys(wanted).forEach(function (name) {
    if (have[name.toLowerCase()]) { console.log('exists:  ' + name); return; }
    const r = UrlFetchApp.fetch(base, {
      method: 'post', contentType: 'application/json', headers: headers, muteHttpExceptions: true,
      payload: JSON.stringify({ displayName: name, color: wanted[name] }),
    });
    console.log((r.getResponseCode() === 201 ? 'created: ' : 'FAILED (' + r.getResponseCode() + '): ') + name);
  });
}

function installTrigger() {
  removeTriggers();
  ScriptApp.newTrigger('sync').timeBased().everyMinutes(CONFIG.SYNC_MINUTES).create();
  console.log(`sync() will run every ${CONFIG.SYNC_MINUTES} minutes.`);
}

function removeTriggers() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'sync')
    .forEach(t => ScriptApp.deleteTrigger(t));
}

/** Forces the next sync() to commit even if nothing changed. */
function forceNextCommit() {
  PropertiesService.getScriptProperties().deleteProperty('LAST_HASH');
}

// ---------------------------------------------------------------- Graph

function getGraphToken_(props) {
  const cache = CacheService.getScriptCache();
  const cached = cache.get('graph_token');
  if (cached) return cached;

  const res = UrlFetchApp.fetch(
    `https://login.microsoftonline.com/${props.TENANT_ID}/oauth2/v2.0/token`,
    {
      method: 'post',
      muteHttpExceptions: true,
      payload: {
        client_id: props.CLIENT_ID,
        client_secret: props.CLIENT_SECRET,
        grant_type: 'client_credentials',
        scope: 'https://graph.microsoft.com/.default',
      },
    });
  const body = JSON.parse(res.getContentText());
  if (res.getResponseCode() !== 200) {
    throw new Error(`Token request failed (${res.getResponseCode()}): ${body.error_description || body.error}`);
  }
  // Tokens last ~60–90 min; cache for a bit less than they live.
  cache.put('graph_token', body.access_token, Math.min(3000, Math.max(60, body.expires_in - 300)));
  return body.access_token;
}

function fetchCalendarView_(token, mailbox, start, end) {
  const select = 'subject,start,end,isAllDay,isCancelled,categories,location,sensitivity,showAs';
  let url = `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(mailbox)}/calendar/calendarView` +
    `?startDateTime=${encodeURIComponent(start)}&endDateTime=${encodeURIComponent(end)}` +
    `&$select=${select}&$orderby=start/dateTime&$top=250`;

  const all = [];
  let pages = 0;
  while (url) {
    if (++pages > 20) throw new Error('Too many pages from calendarView — check the date range.');
    const res = UrlFetchApp.fetch(url, {
      muteHttpExceptions: true,
      headers: {
        Authorization: `Bearer ${token}`,
        Prefer: `outlook.timezone="${CONFIG.GRAPH_TIMEZONE}"`,
      },
    });
    const code = res.getResponseCode();
    if (code === 401 || code === 403) {
      CacheService.getScriptCache().remove('graph_token');
      throw new Error(`Graph denied access (${code}). Check the Exchange RBAC role assignment for this app and mailbox. ${res.getContentText().slice(0, 300)}`);
    }
    if (code !== 200) throw new Error(`Graph error ${code}: ${res.getContentText().slice(0, 300)}`);
    const body = JSON.parse(res.getContentText());
    all.push(...body.value);
    url = body['@odata.nextLink'] || null;
  }
  return all;
}

function keepEvent_(ev) {
  if (ev.isCancelled) return false;
  if (CONFIG.HIDE_PRIVATE && (ev.sensitivity === 'private' || ev.sensitivity === 'confidential')) return false;
  const cats = ev.categories || [];
  return !cats.some(c => CONFIG.HIDE_CATEGORIES.indexOf(c) !== -1);
}

function normalizeEvent_(ev) {
  // Graph returns e.g. "2026-12-01T18:30:00.0000000" already in Central time
  // because of the Prefer header. Keep "YYYY-MM-DDTHH:MM" — the page reads it as local time.
  const out = {
    title: (ev.subject || '(No title)').trim(),
    start: ev.start.dateTime.slice(0, 16),
    end: ev.end.dateTime.slice(0, 16),
    allDay: !!ev.isAllDay,
    categories: ev.categories || [],
  };
  const loc = ev.location && ev.location.displayName;
  if (loc) out.location = loc;
  return out;
}

// ---------------------------------------------------------------- GitHub

function commitFile_(props, path, content, message) {
  const api = `https://api.github.com/repos/${props.GITHUB_REPO}/contents/${path}`;
  const headers = {
    Authorization: `Bearer ${props.GITHUB_TOKEN}`,
    Accept: 'application/vnd.github+json',
    'X-GitHub-Api-Version': '2022-11-28',
  };

  // Need the current file's sha to update it (404 = first commit).
  const getRes = UrlFetchApp.fetch(`${api}?ref=${CONFIG.BRANCH}`, { headers, muteHttpExceptions: true });
  let sha = null;
  if (getRes.getResponseCode() === 200) sha = JSON.parse(getRes.getContentText()).sha;
  else if (getRes.getResponseCode() !== 404) {
    throw new Error(`GitHub read failed (${getRes.getResponseCode()}): ${getRes.getContentText().slice(0, 300)}`);
  }

  const payload = {
    message: message,
    content: Utilities.base64Encode(content, Utilities.Charset.UTF_8),
    branch: CONFIG.BRANCH,
  };
  if (sha) payload.sha = sha;

  const putRes = UrlFetchApp.fetch(api, {
    method: 'put',
    headers,
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true,
  });
  const code = putRes.getResponseCode();
  if (code !== 200 && code !== 201) {
    throw new Error(`GitHub write failed (${code}): ${putRes.getContentText().slice(0, 300)}`);
  }
}

// ---------------------------------------------------------------- helpers

/** Sunday of the current week → WEEKS weeks later, in church local time. */
function windowRange_() {
  const tz = CONFIG.TIMEZONE;
  const todayStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const dow = Number(Utilities.formatDate(new Date(), tz, 'u')) % 7; // u: 1=Mon..7=Sun → 0=Sun
  const [y, m, d] = todayStr.split('-').map(Number);
  // Work in UTC noon to avoid DST edge cases when adding days.
  const sunday = new Date(Date.UTC(y, m - 1, d - dow, 12));
  const after = new Date(sunday.getTime() + CONFIG.WEEKS * 7 * 86400000);
  const ymd = dt => dt.toISOString().slice(0, 10);
  const startDate = ymd(sunday);
  const endDate = ymd(after);
  // Midnight local, expressed with the correct UTC offset for that date.
  const withOffset = s => {
    const [yy, mm, dd] = s.split('-').map(Number);
    const noon = new Date(Date.UTC(yy, mm - 1, dd, 12));
    const offset = Utilities.formatDate(noon, tz, 'XXX');
    return `${s}T00:00:00${offset}`;
  };
  return { start: withOffset(startDate), end: withOffset(endDate), startDate, endDate };
}

function sha256_(text) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8)
    .map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');
}

function getProps_() {
  const props = PropertiesService.getScriptProperties().getProperties();
  const required = ['TENANT_ID', 'CLIENT_ID', 'CLIENT_SECRET', 'MAILBOX', 'GITHUB_TOKEN', 'GITHUB_REPO'];
  const missing = required.filter(k => !props[k]);
  if (missing.length) throw new Error(`Missing Script Properties: ${missing.join(', ')}`);
  return props;
}
