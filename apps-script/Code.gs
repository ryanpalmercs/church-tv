/**
 * Church TV — calendar sync
 *
 * Every 5 minutes: read the Outlook shared calendar through Microsoft Graph,
 * strip it down to what the TVs need, and commit docs/data.json (office) and
 * docs/public.json (website and lobby: events tagged "Public" or in a public ministry category) to the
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
  // Events with any of these categories go on the website and lobby TV automatically, with no Public tag needed.
  AUTO_PUBLIC_CATEGORIES: ['Worship', 'Youth', 'Groups', 'AWANA', 'Missions', 'Serve', 'Care', 'Closure'],
  // Events with any of these stay internal unless they also carry the Public tag.
  NEVER_PUBLIC_CATEGORIES: ['Staff', 'Personal'],
  // Featured events: shown with their picture on the lobby TV, up to FEATURE_WEEKS ahead.
  // Tag an event "Featured" and attach a square image to it (one-off events only; Outlook won't attach to a repeating series).
  // Private events (a rented or reserved room). Always public, but both feeds show only
  // "Private Event" plus the time and place: the real title, description and categories never leave Microsoft.
  RESERVED_CATEGORY: 'Reserved',
  RESERVED_PUBLIC_TITLE: 'Private Event',
  // Announcements: a slide on the lobby TV (picture attached, like Featured) shown only between the event's own start and end.
  ANNOUNCE_CATEGORY: 'Announcement',
  FEATURED_CATEGORY: 'Featured',
  FEATURE_WEEKS: 13,                          // how far ahead to look for Featured events (the lobby shows them 12 weeks out)
  IMAGE_DIR: 'docs/img',
  IMAGE_URL_DIR: 'img',                       // the same folder, as the website sees it
  MAX_IMAGE_KB: 800,
  BRANCH: 'main',
  SYNC_MINUTES: 5,
};

// ---------------------------------------------------------------- entry points

function sync() {
  const props = getProps_();
  const range = windowRange_();
  const far = windowRange_(CONFIG.FEATURE_WEEKS);
  const token = getGraphToken_(props);
  const raw = fetchCalendarView_(token, props.MAILBOX, far.start, far.end).filter(keepEvent_);

  // Normal events stay inside the usual window; Featured events may reach further ahead (public feed only).
  const inWindow = ev => ev.start.dateTime.slice(0, 10) < range.endDate;
  const sortFn = (a, b) => a.start.localeCompare(b.start) || a.title.localeCompare(b.title);
  // Reserved events are redacted in both feeds: the GitHub Pages site is public, so data.json must not carry the real title either.
  const events = raw.filter(inWindow).map(ev => redactReserved_(normalizeEvent_(ev))).sort(sortFn);

  // Pictures for Featured events: copied to docs/img (only when new) and referenced by path.
  const store = PropertiesService.getScriptProperties();
  const oldMap = JSON.parse(store.getProperty('IMG_MAP') || '{}');
  const newMap = {};
  const publicEvents = raw
    .filter(ev => inWindow(ev) || isFeatured_(ev))
    .map(ev => normalizeEvent_(ev, (isFeatured_(ev) || isAnnounce_(ev)) && !hasEnded_(ev) ? resolveImage_(props, token, ev, oldMap, newMap) : null))
    .filter(isPublic_)
    .map(redactReserved_)
    .sort(sortFn);

  // Hash both lists so a changed picture or a far-off Featured event also triggers a commit.
  const hash = sha256_(JSON.stringify([events, publicEvents]));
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
  store.setProperty('IMG_MAP', JSON.stringify(newMap));
  deleteUnusedImages_(props, publicEvents);
  store.setProperty('LAST_HASH', hash);
  console.log(`Committed ${events.length} events (${publicEvents.length} public).`);
}

/** Run once by hand to check Graph access without touching GitHub. */
function testConnection() {
  const props = getProps_();
  const range = windowRange_();
  const token = getGraphToken_(props);
  const raw = fetchCalendarView_(token, props.MAILBOX, range.start, range.end);
  const kept = raw.filter(keepEvent_).map(ev => normalizeEvent_(ev));
  const pub = kept.filter(isPublic_);
  console.log(`Graph returned ${raw.length} events, ${kept.length} would be shown in the office, ${pub.length} in the lobby.`);
  kept.slice(0, 15).forEach(e => console.log(`${e.start}  ${e.allDay ? '(all day) ' : ''}${e.title}  [${e.categories.join(', ')}]`));
}

/**
 * Read-only test: do attachments on calendar events come through Graph?
 * Lists every event in the window that has an attachment (name, type, size).
 * Touches nothing: no GitHub, no commits, and it does not change the live sync.
 */
function testAttachments() {
  const props = getProps_();
  const range = windowRange_();
  const token = getGraphToken_(props);
  const headers = { Authorization: `Bearer ${token}`, Prefer: `outlook.timezone="${CONFIG.GRAPH_TIMEZONE}"` };
  const user = encodeURIComponent(props.MAILBOX);
  const url = `https://graph.microsoft.com/v1.0/users/${user}/calendar/calendarView` +
    `?startDateTime=${encodeURIComponent(range.start)}&endDateTime=${encodeURIComponent(range.end)}` +
    `&$select=subject,start,categories,hasAttachments,type,seriesMasterId&$orderby=start/dateTime&$top=250`;
  const res = UrlFetchApp.fetch(url, { headers, muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error(`calendarView ${res.getResponseCode()}: ${res.getContentText().slice(0, 300)}`);
  const events = JSON.parse(res.getContentText()).value;
  const withAtt = events.filter(e => e.hasAttachments);
  console.log(`${events.length} events in the window, ${withAtt.length} flagged as having attachments.`);

  const list = id => UrlFetchApp.fetch(
    `https://graph.microsoft.com/v1.0/users/${user}/events/${encodeURIComponent(id)}/attachments?$select=name,contentType,size,isInline`,
    { headers, muteHttpExceptions: true });

  // Recurring events: check the first few occurrences, then stop to keep the log short.
  const seen = {};
  withAtt.forEach(function (e) {
    const key = e.seriesMasterId || e.id;
    seen[key] = (seen[key] || 0) + 1;
    if (seen[key] > 2) return;
    let r = list(e.id);
    let how = 'occurrence';
    if (r.getResponseCode() !== 200 && e.seriesMasterId) { r = list(e.seriesMasterId); how = 'series master'; }
    if (r.getResponseCode() !== 200) {
      console.log(`${e.start.dateTime.slice(0, 10)}  ${e.subject}: attachment list failed (${r.getResponseCode()}) ${r.getContentText().slice(0, 200)}`);
      return;
    }
    const atts = JSON.parse(r.getContentText()).value;
    console.log(`${e.start.dateTime.slice(0, 10)}  ${e.subject}  [${e.categories.join(', ')}]  (${e.type}, read via ${how})`);
    atts.forEach(a => console.log(`    - ${a.name}  ${a.contentType}  ${Math.round(a.size / 1024)} KB${a.isInline ? '  (inline)' : ''}`));
  });
  if (!withAtt.length) console.log('No events with attachments yet. Attach an image to an AWANA event and run this again.');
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
    'Personal': 'preset8', 'Public': 'preset9', 'Hide from TV': 'preset14', 'Reserved': 'preset12', 'Announcement': 'preset10',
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
  const select = 'subject,start,end,isAllDay,isCancelled,categories,location,sensitivity,showAs,hasAttachments';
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

/**
 * Does this (already normalized) event go on the website and lobby TV?
 * 1. The Public or Featured tag always makes it public.
 * 2. Otherwise Staff or Personal keep it internal.
 * 3. Otherwise any ministry category in AUTO_PUBLIC_CATEGORIES makes it public.
 * Untagged events stay internal.
 */
function isPublic_(e) {
  const cats = e.categories || [];
  if (cats.indexOf(CONFIG.RESERVED_CATEGORY) !== -1) return true;
  if (cats.indexOf(CONFIG.ANNOUNCE_CATEGORY) !== -1) return true;
  if (cats.indexOf(CONFIG.PUBLIC_CATEGORY) !== -1 || cats.indexOf(CONFIG.FEATURED_CATEGORY) !== -1) return true;
  if (cats.some(c => CONFIG.NEVER_PUBLIC_CATEGORIES.indexOf(c) !== -1)) return false;
  return cats.some(c => CONFIG.AUTO_PUBLIC_CATEGORIES.indexOf(c) !== -1);
}

function keepEvent_(ev) {
  if (ev.isCancelled) return false;
  if (CONFIG.HIDE_PRIVATE && (ev.sensitivity === 'private' || ev.sensitivity === 'confidential')) return false;
  const cats = ev.categories || [];
  return !cats.some(c => CONFIG.HIDE_CATEGORIES.indexOf(c) !== -1);
}

/** Has this event already finished (church local time)? Graph times are already in Central. */
function hasEnded_(ev) {
  const now = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, "yyyy-MM-dd'T'HH:mm");
  return ev.end.dateTime.slice(0, 16) < now;
}

function isFeatured_(ev) {
  return (ev.categories || []).indexOf(CONFIG.FEATURED_CATEGORY) !== -1 && !isReserved_(ev);
}

function isAnnounce_(ev) {
  return (ev.categories || []).indexOf(CONFIG.ANNOUNCE_CATEGORY) !== -1 && !isReserved_(ev);
}

function isReserved_(ev) {
  return (ev.categories || []).indexOf(CONFIG.RESERVED_CATEGORY) !== -1;
}

/** Public copy of a Reserved event: generic title, same time and place, nothing else. */
function redactReserved_(e) {
  if ((e.categories || []).indexOf(CONFIG.RESERVED_CATEGORY) === -1) return e;
  const out = { title: CONFIG.RESERVED_PUBLIC_TITLE, start: e.start, end: e.end, allDay: e.allDay, categories: [CONFIG.RESERVED_CATEGORY] };
  if (e.location) out.location = e.location;
  return out;
}

function normalizeEvent_(ev, image) {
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
  if (isFeatured_(ev)) out.featured = true;
  if (isAnnounce_(ev)) out.announce = true;
  if (image) out.image = image;
  return out;
}

/**
 * First usable picture attached to a Featured event, copied into docs/img (once) and returned as a site path
 * like "img/3fa9c1d2e4b7.jpg". Returns null when there is none. The picture is public, so only Featured events are looked at.
 * oldMap / newMap remember attachment id → path so an unchanged picture is never downloaded or committed twice.
 */
function resolveImage_(props, token, ev, oldMap, newMap) {
  if (!ev.hasAttachments) return null;
  const base = `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(props.MAILBOX)}/events/${encodeURIComponent(ev.id)}/attachments`;
  const headers = { Authorization: `Bearer ${token}` };
  const list = UrlFetchApp.fetch(`${base}?$select=id,name,contentType,size,isInline`, { headers, muteHttpExceptions: true });
  if (list.getResponseCode() !== 200) {
    console.warn(`Attachment list failed for "${ev.subject}" (${list.getResponseCode()})`);
    return null;
  }
  const att = JSON.parse(list.getContentText()).value.filter(a =>
    !a.isInline && /^image\/(jpeg|png|webp)$/.test(a.contentType) && a.size <= CONFIG.MAX_IMAGE_KB * 1024)[0];
  if (!att) {
    console.warn(`"${ev.subject}" has attachments but none is a JPG, PNG or WebP under ${CONFIG.MAX_IMAGE_KB} KB.`);
    return null;
  }
  if (oldMap[att.id]) { newMap[att.id] = oldMap[att.id]; return oldMap[att.id]; }

  const full = UrlFetchApp.fetch(`${base}/${encodeURIComponent(att.id)}`, { headers, muteHttpExceptions: true });
  if (full.getResponseCode() !== 200) {
    console.warn(`Attachment download failed for "${ev.subject}" (${full.getResponseCode()})`);
    return null;
  }
  const bytes = Utilities.base64Decode(JSON.parse(full.getContentText()).contentBytes);
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, bytes)
    .map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('').slice(0, 12);
  const ext = att.contentType === 'image/png' ? 'png' : att.contentType === 'image/webp' ? 'webp' : 'jpg';
  const file = `${digest}.${ext}`;
  commitFile_(props, `${CONFIG.IMAGE_DIR}/${file}`, Utilities.base64Encode(bytes), `Featured image for ${ev.subject}`, true);
  const path = `${CONFIG.IMAGE_URL_DIR}/${file}`;
  newMap[att.id] = path;
  return path;
}

// ---------------------------------------------------------------- GitHub

/**
 * Delete pictures in docs/img that no current event uses (the event passed, or its picture was replaced or removed).
 * Runs after each commit. It only touches files named like the ones this script creates (12 hex characters + .jpg/.png/.webp).
 */
function deleteUnusedImages_(props, publicEvents) {
  const used = {};
  publicEvents.forEach(e => { if (e.image) used[e.image.split('/').pop()] = true; });
  const api = `https://api.github.com/repos/${props.GITHUB_REPO}/contents/${CONFIG.IMAGE_DIR}`;
  const headers = {
    Authorization: `Bearer ${props.GITHUB_TOKEN}`,
    Accept: 'application/vnd.github+json',
    'X-GitHub-Api-Version': '2022-11-28',
  };
  const res = UrlFetchApp.fetch(`${api}?ref=${CONFIG.BRANCH}`, { headers, muteHttpExceptions: true });
  if (res.getResponseCode() === 404) return;                    // no images yet
  if (res.getResponseCode() !== 200) { console.warn(`Could not list ${CONFIG.IMAGE_DIR} (${res.getResponseCode()}); skipping cleanup.`); return; }
  JSON.parse(res.getContentText()).forEach(f => {
    if (f.type !== 'file' || used[f.name] || !/^[0-9a-f]{12}\.(jpg|png|webp)$/.test(f.name)) return;
    const del = UrlFetchApp.fetch(`${api}/${f.name}`, {
      method: 'delete',
      headers,
      contentType: 'application/json',
      payload: JSON.stringify({ message: `Remove unused featured image ${f.name}`, sha: f.sha, branch: CONFIG.BRANCH }),
      muteHttpExceptions: true,
    });
    if (del.getResponseCode() !== 200) console.warn(`Could not delete ${f.name} (${del.getResponseCode()}).`);
    else console.log(`Deleted unused image ${f.name}.`);
  });
}

function commitFile_(props, path, content, message, isBase64) {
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
    content: isBase64 ? content : Utilities.base64Encode(content, Utilities.Charset.UTF_8),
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
function windowRange_(weeks) {
  const tz = CONFIG.TIMEZONE;
  const todayStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const dow = Number(Utilities.formatDate(new Date(), tz, 'u')) % 7; // u: 1=Mon..7=Sun → 0=Sun
  const [y, m, d] = todayStr.split('-').map(Number);
  // Work in UTC noon to avoid DST edge cases when adding days.
  const sunday = new Date(Date.UTC(y, m - 1, d - dow, 12));
  const after = new Date(sunday.getTime() + (weeks || CONFIG.WEEKS) * 7 * 86400000);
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
