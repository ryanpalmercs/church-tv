# Church TV

Two office TVs showing everything on the church calendar.

```
Outlook shared calendar ──(Graph, every 5 min)──► Google Apps Script ──(commit if changed)──► GitHub repo /docs/data.json
                                                                                                        │
                                                         GitHub Pages ◄─────────────────────────────────┘
                                                              │
                    Office TV 1: ?view=week   Office TV 2: ?view=upcoming   Lobby TV: ?view=lobby
```

The sync writes two files:
- `docs/data.json`: everything (office TVs)
- `docs/public.json`: only events in the **`Public`** category (lobby TV). The lobby view never reads `data.json`.

| Folder | What it is |
|---|---|
| `apps-script/` | The sync job. Paste into a new Apps Script project. |
| `docs/` | The website GitHub Pages serves. `config.js` is the only file you'll normally edit. |
| `exchange-setup.ps1` | Limits the app to reading the one calendar mailbox. |

**Preview right now:** open `docs/index.html?demo=1` (top TV), `?view=upcoming&demo=1` (bottom TV) or `?view=lobby&demo=1` (lobby). Serve the folder (`python3 -m http.server` in `docs/`) or use the Pages URL. Demo mode uses fake events built around today's date.

---

## 1. The calendar (Microsoft 365 admin)

1. Exchange admin center → **Recipients → Mailboxes → Add a shared mailbox**, e.g. `calendar@yourchurch.org`. Shared mailboxes don't need a license.
2. Give staff edit access to its calendar (Full Access on the mailbox, or `Add-MailboxFolderPermission … -AccessRights Editor`). The calendar then appears in their Outlook.
3. Open the shared mailbox in Outlook on the web and create these **categories**, matching the names in `docs/config.js`:
   - `Worship`, `Groups`, `Serve`, `Care`, `Staff`, `Closure`, `AWANA`, `Missions`, `Personal` set the chip colors, matching the church style guide. Uncategorized events use the primary green. Rename or add your own in `config.js`.
   - **`Public`**: also shows the event on the lobby screen. This is opt-in, so anything not tagged Public stays off the lobby. An event can have several categories (e.g. `Groups` + `Public`).
   - **`Hide from TV`**: events with this category are never sent to the website at all.

   Events marked **Private** are also skipped.

## 2. App registration (Entra)

1. **Entra admin center → App registrations → New registration.** Name it `Church TV Calendar`, single tenant, no redirect URI.
2. Copy the **Application (client) ID** and **Directory (tenant) ID**.
3. **Certificates & secrets → New client secret.** Copy the **Value** right away. Put a reminder on your calendar a few weeks before it expires; the sync stops working when it does.
4. **API permissions:** don't add any Graph application permissions. A tenant-wide `Calendars.Read` grant would let the app read every mailbox. Access is granted by Exchange in the next step instead.
5. **Enterprise applications →** find the same app → copy its **Object ID**. This is a different ID from the one on the app registration page.

## 3. Scope it to the one mailbox (Exchange PowerShell)

```powershell
./exchange-setup.ps1 -AppId <client id> -SpObjectId <enterprise app object id> -Mailbox calendar@yourchurch.org
```

`Test-ServicePrincipalAuthorization` at the end should show `InScope: True`. Permissions can take up to about 30 minutes to take effect.

## 4. GitHub

1. Create a repo (e.g. `church-tv`) and push this whole folder.
2. **Settings → Pages →** Deploy from branch → `main` / `/docs`.
3. **Settings (your account) → Developer settings → Fine-grained tokens → Generate.**
   - Repository access: *only* `church-tv`
   - Permissions → Contents: **Read and write**
   - Note its expiration date too.

> **The Pages site is public.** Anyone who has the URL can see what's in `data.json`. The `noindex` tag keeps it out of search engines, but that isn't security. Use `Hide from TV` / Private for anything sensitive. If even that isn't enough, host `docs/` somewhere private instead (Cloudflare Pages + Access, or a Pi on the church network).

## 5. Apps Script

1. <https://script.google.com> → **New project**, named `Church TV Sync`.
2. Replace `Code.gs` with `apps-script/Code.gs`. Turn on **Project Settings → Show "appsscript.json"** and paste `apps-script/appsscript.json` (it sets the timezone to Central).
3. **Project Settings → Script Properties**, add:

   | Property | Value |
   |---|---|
   | `TENANT_ID` | Directory (tenant) ID |
   | `CLIENT_ID` | Application (client) ID |
   | `CLIENT_SECRET` | Secret value |
   | `MAILBOX` | `calendar@yourchurch.org` |
   | `GITHUB_TOKEN` | Fine-grained token |
   | `GITHUB_REPO` | `yourname/church-tv` |

4. Run **`testConnection`**, approve the Google permission prompt, and check the execution log for your events.
5. Run **`sync`** once and confirm `docs/data.json` got a commit.
6. Run **`installTrigger`**. It now runs every 5 minutes and only commits when the calendar actually changed.

If a run fails, Google emails you a failure summary (by default, daily). The usual causes are an expired secret, an expired GitHub token, or the RBAC role not having taken effect yet.

Settings at the top of `Code.gs`: `WEEKS` (how far ahead to pull), `HIDE_CATEGORIES`, `HIDE_PRIVATE`.

## 6. The TVs (onn 4K Pro)

The easiest route is **Fully Kiosk Browser** instead of building an app:

1. On the onn box: enable Developer options (Settings → System → About → click Build 7 times), then allow installs from unknown sources for the **Downloader** app.
2. Install **Downloader** from the Play Store and use it to fetch Fully Kiosk's APK from fully-kiosk.com.
3. In Fully Kiosk settings:
   - **Start URL:** `https://<you>.github.io/church-tv/?view=week` (office TV 1), `…/?view=upcoming` (office TV 2), `…/?view=lobby` (lobby)
   - Web Auto Reload → **Reload on network reconnect: on**
   - Device Management → **Keep screen on: on**
   - Device Management → **Launch on boot: on**. Some boot/screen options need the Plus license, which is a one-time fee per device.
4. Turn off the box's screensaver/ambient mode (Settings → System → Ambient mode), and disable CEC "auto-off" if the TV keeps sleeping.

The page also takes care of itself: it re-reads `data.json` every 2 minutes and weather every 20 minutes, does a full reload at 3 AM, keeps showing the last good data if the network drops, and shows a small orange "not updated since…" tag after 30 minutes without fresh data.

**Set the onn box's time zone to Central.** The clock and the "today" highlight use the device's clock.

## Customizing

Everything visual is in `docs/config.js`:
- `theme` (`'dark'` / `'light'`) for the office screens and `lobbyTheme` for the lobby (light by default). Any TV can override it with `&theme=light` or `&theme=dark` in its URL.
- `lobbyFooter`: the welcome line along the bottom of the lobby screen
- `lobbySize: 'large'` (or `&size=large` in the URL): about 1.4× bigger text, today-only weather, and no room names under Coming Up. Use it for a TV mounted high or read from across a room. Fewer events fit, and the overflow line points people to the website.
- `title`, `logo` (drop a PNG/SVG in `docs/`)
- `weather.lat` / `weather.lon`: currently Brookfield, MO; change it if the church is elsewhere
- `footer` text
- `categories`: category → color, and `icon: 'flag'` for a flag marker

Layout tweaks go in `docs/styles.css`. Everything is drawn on a fixed 1920×1080 canvas and scaled to the screen, so it looks the same on any TV.

## Public events page (events.parkbaptist.com)

`docs/events.html` is the public events page: wordmark header, events grouped by month, repeats collapsed to the next occurrence, refreshed every 5 minutes. It reads `public.json` only (events tagged **Public**). Add `?embed=1` for a compact list you could put in an iframe, `&limit=` / `&days=` to size it, `?all=1` to show every repeat, and `?demo=1` for sample data.

**Custom domain setup**
1. Add a **CNAME** record in your DNS for `parkbaptist.com`: name `events`, value `<your-github-username>.github.io`. (`docs/CNAME` already says `events.parkbaptist.com`; change both if you pick another name.)
2. In the GitHub repo: **Settings → Pages → Custom domain**, enter `events.parkbaptist.com`, save, then tick **Enforce HTTPS** once it's available (can take up to an hour).
3. On parkbaptist.com, replace the empty Upcoming Events section with a button or link to `https://events.parkbaptist.com`.

At that address the root loads the events page automatically. The TVs keep using their `?view=` URLs, which are not affected.

## Importing events (`calendar-import/`)

`closures-and-vbs.ics` and `weekly-services.ics` can be imported into the shared calendar: Outlook on the web → Calendar → **Add calendar → Upload from file**, then pick the shared calendar as the destination. Check categories afterward; some Outlook versions drop them on import.
