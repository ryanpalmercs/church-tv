// Everything you'd normally want to tweak lives here.
window.TV_CONFIG = {
  title: 'Park Baptist',
  subtitle: 'This Week at Church',
  // 'dark' (green background) or 'light' (off-white). A TV can override it with ?theme=light in its URL.
  theme: 'dark',
  logo: 'wordmark.png',             // used on the dark theme (white wordmark)
  logoLight: 'wordmark-color.png',  // used on the light theme (full-color wordmark)
  logoIsWordmark: true,             // true = the image already contains the name, so don't print `title` next to it

  // Weather (Open-Meteo, free, no key). Set to the church's location.
  weather: { lat: 39.7845, lon: -93.0735 },

  footer: { label: '', text: 'Loving Christ. Transforming Our Community.' },

  // Lobby / public screen (?view=lobby). It only ever reads public.json: events with the "Public" category.
  lobbyTheme: 'light',
  lobbySize: 'normal',              // 'large' for a TV mounted high or viewed from across the room (or ?size=large)
  lobbyFooter: { label: '', text: 'Welcome! We\u2019re glad you\u2019re here.' },

  // Outlook category name → chip color. First matching category wins.
  // icon: 'flag' adds a little flag before the title.
  // Colors from the church style guide. Ministry categories use the secondary
  // colors; 'Worship' (and anything uncategorized) uses a lifted primary green
  // so it still stands out against the green background.
  defaultColor: '#3e7d41',
  defaultColorLight: '#2b592d',
  categories: {
    // Private events (room reserved). The public screens show these as "Private Event" in neutral gray.
    'Reserved': { color: '#8d939b', lightColor: '#7b8189' },
    'Worship':  { color: '#3e7d41', lightColor: '#2b592d' },  // lifted primary on dark, true primary on light
    // Listed first so an event tagged both Youth and Groups shows as Youth (config order decides, not the order Outlook lists them).
    'Youth':    { color: '#7a5aa6' },                         // purple — Youth
    'Groups':   { color: '#86a586', textColor: '#12290f' },   // secondary — Groups
    'Serve':    { color: '#4b4b4b' },                         // secondary — Serve
    'Care':     { color: '#d87b29', textColor: '#2a1405' },   // secondary — Care/Support
    'Staff':    { color: '#3984c5' },                         // complementary blue
    'Closure':  { color: '#a88347' },                         // complementary gold
    // External ministries may use their own colors (per the style guide):
    'AWANA':    { color: '#c23b3b' },
    'Missions': { color: '#2f8f8a' },
    'Personal': { color: '#f4efe3', textColor: '#2b592d', border: true, icon: 'flag' },
  },

  // Regular events that never appear in "Coming Up" on the lobby TV, even when they are on a break.
  // Match the event title exactly (capitals don't matter). Add or remove titles here.
  regularTitles: ['AWANA', 'Middle School Youth', 'High School Youth'],

  dataRefreshSeconds: 120,          // how often the TV re-reads data.json
  weatherRefreshMinutes: 20,
  staleAfterMinutes: 30,            // show a small warning if data.json can't be loaded for this long
  nightlyReloadHour: 3,             // full page reload at 3 AM keeps cheap TV browsers healthy
};
