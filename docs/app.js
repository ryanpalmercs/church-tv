(function () {
  'use strict';

  const C = window.TV_CONFIG;
  const params = new URLSearchParams(location.search);
  // ?view=week | upcoming | lobby, or a comma list to take turns on one screen: ?view=week,upcoming&rotate=90
  const VIEWS = (params.get('view') || 'week').split(',').map(v => v.trim()).filter(v => ['week', 'upcoming', 'lobby'].includes(v));
  if (!VIEWS.length) VIEWS.push('week');
  const VIEW = VIEWS[0];                                   // the first view decides feed, theme and size
  const ROTATE_SECONDS = Math.max(10, Number(params.get('rotate')) || 90);
  let viewIdx = 0, fadeNext = false, spotIdx = 0;
  // The lobby TV takes turns between the lobby screen and full-screen slides (Featured events with a picture,
  // plus Announcements that are inside their dates). Settings live in config.js under "slides"; ?slides=0 turns it off.
  const SL = C.slides || {};
  const SLIDES_ON = VIEWS.length === 1 && VIEW === 'lobby' && params.get('slides') !== '0' && SL.enabled !== false;
  const LOBBY_SECONDS = Math.max(10, Number(params.get('lobbyseconds')) || SL.lobbySeconds || 45);
  const SLIDE_SECONDS = Math.max(5, Number(params.get('slideseconds')) || SL.slideSeconds || 12);
  let screenIdx = 0;
  const FEATURE_DAYS = (C.featured && C.featured.weeks || 12) * 7;     // how far ahead a Featured event is shown
  const SPOT_SECONDS = Math.max(5, (C.featured && C.featured.seconds) || 12);
  const DEMO = params.has('demo');
  // The lobby always reads the public feed unless explicitly told otherwise.
  const FEED = VIEW === 'lobby' ? (params.get('feed') === 'all' ? 'all' : 'public') : (params.get('feed') === 'public' ? 'public' : 'all');
  const THEME = (params.get('theme') || (VIEW === 'lobby' ? C.lobbyTheme : C.theme) || 'dark') === 'light' ? 'light' : 'dark';
  document.body.classList.add(`theme-${THEME}`);
  document.documentElement.style.colorScheme = 'only light';      // tells the browser the page already handles its own colors, so it doesn't auto-darken
  // Large type for screens viewed from far away / mounted high (?size=large).
  const SIZE = (params.get('size') || (VIEW === 'lobby' ? C.lobbySize : null) || 'normal') === 'large' ? 'large' : 'normal';
  document.body.classList.add(`size-${SIZE}`);
  const DAY_MS = 86400000;
  const DOW = ['SUN', 'MON', 'TUE', 'WED', 'THU', 'FRI', 'SAT'];
  const MON = ['JAN', 'FEB', 'MAR', 'APR', 'MAY', 'JUN', 'JUL', 'AUG', 'SEP', 'OCT', 'NOV', 'DEC'];
  const MONTH_LONG = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
  const DAY_LONG = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];

  const state = { events: [], weather: null, lastDataOk: Date.now(), dayKey: null };
  const stage = document.getElementById('stage');

  // ------------------------------------------------------------------ utils

  const el = (tag, cls, text) => {
    const n = document.createElement(tag);
    if (cls) n.className = cls;
    if (text != null) n.textContent = text;
    return n;
  };
  const startOfDay = d => new Date(d.getFullYear(), d.getMonth(), d.getDate());
  const addDays = (d, n) => new Date(d.getFullYear(), d.getMonth(), d.getDate() + n);
  const sameDay = (a, b) => a.getFullYear() === b.getFullYear() && a.getMonth() === b.getMonth() && a.getDate() === b.getDate();
  const dayIndex = (from, d) => Math.round((startOfDay(d) - startOfDay(from)) / DAY_MS);
  const keyOf = d => `${d.getFullYear()}-${d.getMonth()}-${d.getDate()}`;

  function parseLocal(s) {
    // "YYYY-MM-DDTHH:MM" → local Date (no timezone shifting)
    const [date, time = '00:00'] = s.split('T');
    const [y, m, d] = date.split('-').map(Number);
    const [hh, mm] = time.split(':').map(Number);
    return new Date(y, m - 1, d, hh, mm);
  }

  // An event that ends at 11:45 PM or later the same day has no real end time ("starts at 11 AM, rest of the day").
  // In Outlook, set the end to 11:59 PM; the displays then say "from 11 AM" instead of showing the end.
  function openEnded(e) {
    return !e.allDay && !e.multiDay && e.end > e.start &&
      e.end.toDateString() === e.start.toDateString() &&
      (e.end.getHours() * 60 + e.end.getMinutes()) >= 23 * 60 + 45;
  }

  function timeLabel(d, compact, alwaysMinutes) {
    let h = d.getHours();
    const m = d.getMinutes();
    const ap = h < 12 ? (compact ? 'a' : ' AM') : (compact ? 'p' : ' PM');
    h = h % 12 || 12;
    return (m || alwaysMinutes) ? `${h}:${String(m).padStart(2, '0')}${ap}` : `${h}${ap}`;   // listed times drop :00 (7 PM); the clock keeps it (2:00 PM)
  }

  function styleFor(ev) {
    const light = THEME === 'light';
    // The order in config.js decides which category wins when an event has several.
    for (const c of Object.keys(C.categories)) {
      if (!ev.categories.includes(c)) continue;
      const s = C.categories[c];
      return light && s.lightColor ? { ...s, color: s.lightColor } : s;
    }
    return { color: light && C.defaultColorLight ? C.defaultColorLight : C.defaultColor };
  }

  function applyStyle(node, ev) {
    const s = styleFor(ev);
    node.style.setProperty('--chip', s.color);
    if (s.textColor) node.style.setProperty('--chip-text', s.textColor);
    if (s.border) node.classList.add('light');
    return s;
  }

  function titleNode(ev, cls) {
    const s = styleFor(ev);
    const t = el('span', cls);
    if (s.icon === 'flag') t.appendChild(el('span', 'flag', '⚑ '));
    t.appendChild(document.createTextNode(ev.title));
    return t;
  }

  // ------------------------------------------------------------------ data

  function normalize(raw) {
    return (raw.events || []).map(e => {
      const start = parseLocal(e.start);
      let end = parseLocal(e.end || e.start);
      if (end < start) end = start;
      // Last calendar day the event touches (all-day ends are exclusive midnight).
      const lastDay = e.allDay
        ? addDays(startOfDay(end), sameDay(start, end) ? 0 : -1)
        : startOfDay(new Date(Math.max(start.getTime(), end.getTime() - 1)));
      const ev = { title: e.title, start, end, allDay: !!e.allDay, categories: e.categories || [], location: e.location, firstDay: startOfDay(start), lastDay, featured: !!e.featured, announce: !!e.announce, image: e.image || null };
      ev.key = `${e.title}|${e.start}`;
      ev.multiDay = lastDay > ev.firstDay;
      return ev;
    }).sort((a, b) => (b.allDay - a.allDay) || (a.start - b.start) || a.title.localeCompare(b.title));
  }

  async function loadData() {
    if (DEMO) {
      const demo = window.makeDemoData();
      if (FEED === 'public') demo.events = demo.events.filter(e => e.categories.includes('Public') || e.categories.includes('Featured'));
      state.events = normalize(demo);
      state.lastDataOk = Date.now();
      return;
    }
    try {
      const file = FEED === 'public' ? 'public.json' : 'data.json';
      const res = await fetch(`${file}?t=${Date.now()}`, { cache: 'no-store' });
      if (!res.ok) throw new Error(res.status);
      state.events = normalize(await res.json());
      state.lastDataOk = Date.now();
    } catch (err) {
      console.warn('data.json load failed, keeping last good data', err);
    }
  }

  async function loadWeather() {
    if (!C.weather) return;
    const q = new URLSearchParams({
      latitude: C.weather.lat, longitude: C.weather.lon,
      current: 'temperature_2m,weather_code',
      daily: 'weather_code,temperature_2m_max,temperature_2m_min',
      temperature_unit: 'fahrenheit', timezone: 'auto', forecast_days: '5',
    });
    try {
      const res = await fetch(`https://api.open-meteo.com/v1/forecast?${q}`);
      if (!res.ok) throw new Error(res.status);
      state.weather = await res.json();
    } catch (err) {
      console.warn('weather failed, keeping last', err);
    }
  }

  // Announcements are slides, not calendar entries, so they never appear in the lists.
  const eventsOn = d => state.events.filter(e => !e.announce && e.firstDay <= d && e.lastDay >= d);

  // ------------------------------------------------------------------ weather icons

  function wxKind(code) {
    if (code === 0) return 'sun';
    if (code <= 2) return 'partly';
    if (code === 3) return 'cloud';
    if (code === 45 || code === 48) return 'fog';
    if ((code >= 71 && code <= 77) || code === 85 || code === 86) return 'snow';
    if (code >= 95) return 'storm';
    return 'rain';
  }

  const ICONS = {
    cloud: '<path d="M18 44h28a10 10 0 0 0 0-20 14 14 0 0 0-27-3A11 11 0 0 0 18 44z"/>',
    sun: '<circle cx="32" cy="32" r="11"/><path d="M32 8v7M32 49v7M8 32h7M49 32h7M15 15l5 5M44 44l5 5M15 49l5-5M44 20l5-5"/>',
    partly: '<circle cx="24" cy="22" r="8"/><path d="M24 6v4M8 22h4M12.7 10.7l2.8 2.8M35.3 10.7l-2.8 2.8"/><path d="M22 50h24a9 9 0 0 0 0-18 12 12 0 0 0-23-2 10 10 0 0 0-1 20z"/>',
    fog: '<path d="M12 24h40M8 34h48M14 44h36"/>',
    rain: '<path d="M18 36h28a9 9 0 0 0 0-18 13 13 0 0 0-25-3A10 10 0 0 0 18 36z"/><path d="M22 44l-3 8M32 44l-3 8M42 44l-3 8"/>',
    snow: '<path d="M18 36h28a9 9 0 0 0 0-18 13 13 0 0 0-25-3A10 10 0 0 0 18 36z"/><path d="M22 46v6M19 49h6M32 46v6M29 49h6M42 46v6M39 49h6"/>',
    storm: '<path d="M18 34h28a9 9 0 0 0 0-18 13 13 0 0 0-25-3A10 10 0 0 0 18 34z"/><path d="M33 38l-6 10h8l-5 10"/>',
  };
  const icon = code => `<svg viewBox="0 0 64 64" class="wx-icon"><g fill="none" stroke="currentColor" stroke-width="4" stroke-linecap="round" stroke-linejoin="round">${ICONS[wxKind(code)]}</g></svg>`;

  // ------------------------------------------------------------------ rendering: shared

  function renderHeader(today, opts) {
    const h = el('header', 'top');
    const brand = el('div', 'brand');
    const img = el('img', C.logoIsWordmark ? 'wordmark' : 'logo-mark'); img.src = THEME === 'light' && C.logoLight ? C.logoLight : C.logo; img.alt = C.title;
    brand.append(img);
    if (!C.logoIsWordmark) brand.append(el('div', 'brand-title', C.title));
    if (opts.subtitle) {
      const sub = el('div', 'brand-sub');
      sub.innerHTML = opts.subtitle;
      brand.append(sub);
    }
    const clock = el('div', 'clock');
    clock.append(el('div', 'clock-time'), el('div', 'clock-date', opts.showDate === false ? '' : `${DAY_LONG[today.getDay()]}, ${MONTH_LONG[today.getMonth()]} ${today.getDate()}, ${today.getFullYear()}`));
    h.append(brand, clock);
    if (opts.weather) h.append(renderWeather());
    return h;
  }

  function renderWeather() {
    const wrap = el('div', 'weather');
    const w = state.weather;
    if (!w || !w.daily) return wrap;
    w.daily.time.forEach((iso, i) => {
      const d = parseLocal(iso);
      const box = el('div', 'wx' + (i === 0 ? ' wx-today' : ''));
      box.append(el('div', 'wx-day', i === 0 ? 'TODAY' : DOW[d.getDay()]));
      const ic = el('div', 'wx-ic'); ic.innerHTML = icon(w.daily.weather_code[i]); box.append(ic);
      box.append(el('div', 'wx-temp', `${Math.round(w.daily.temperature_2m_max[i])}° ${Math.round(w.daily.temperature_2m_min[i])}°`));
      if (i === 0 && w.current) box.append(el('div', 'wx-now', `${Math.round(w.current.temperature_2m)}° NOW`));
      wrap.append(box);
    });
    return wrap;
  }

  /**
   * One 7-day row. Multi-day events become bars across the top lanes;
   * everything else is listed inside its day.
   */
  function renderWeekRow(rowStart, today, opts) {
    const row = el('div', 'week-row ' + (opts.compact ? 'compact' : 'roomy'));
    const rowEnd = addDays(rowStart, 6);

    // Lanes for multi-day bars (greedy packing).
    const multi = state.events.filter(e => e.multiDay && e.lastDay >= rowStart && e.firstDay <= rowEnd)
      .sort((a, b) => a.firstDay - b.firstDay || b.lastDay - a.lastDay);
    const lanes = [];
    const bars = multi.map(e => {
      const from = Math.max(0, dayIndex(rowStart, e.firstDay));
      const to = Math.min(6, dayIndex(rowStart, e.lastDay));
      let lane = lanes.findIndex(end => end < from);
      if (lane === -1) { lane = lanes.length; lanes.push(to); } else lanes[lane] = to;
      return { e, from, to, lane };
    });

    row.style.gridTemplateRows = `auto ${'auto '.repeat(lanes.length)}minmax(0, 1fr)`;

    for (let i = 0; i < 7; i++) {
      const d = addDays(rowStart, i);
      const cell = el('div', 'day-bg');
      if (sameDay(d, today)) cell.classList.add('today');
      if (d < today) cell.classList.add('past');
      cell.style.gridColumn = `${i + 1}`;
      cell.style.gridRow = '1 / -1';
      row.append(cell);

      const label = el('div', 'day-label');
      label.style.gridColumn = `${i + 1}`;
      label.style.gridRow = '1';
      if (sameDay(d, today)) label.classList.add('is-today');
      if (opts.showDow) label.append(el('span', 'dow', DOW[d.getDay()]));
      const showMonth = d.getDate() === 1 || (i === 0 && opts.firstRow);
      if (showMonth) label.append(el('span', 'mon', MON[d.getMonth()]));
      label.append(el('span', 'num', String(d.getDate())));
      row.append(label);

      const list = el('div', 'events');
      list.style.gridColumn = `${i + 1}`;
      list.style.gridRow = `${lanes.length + 2}`;
      eventsOn(d).filter(e => !e.multiDay).forEach(e => list.append(chip(e, opts.compact)));
      row.append(list);
    }

    bars.forEach(({ e, from, to, lane }) => {
      const bar = el('div', 'bar');
      applyStyle(bar, e);
      bar.style.gridColumn = `${from + 1} / ${to + 2}`;
      bar.style.gridRow = `${lane + 2}`;
      if (e.firstDay < rowStart) bar.classList.add('cont-left');
      if (e.lastDay > rowEnd) bar.classList.add('cont-right');
      bar.append(titleNode(e, 'bar-title'));
      row.append(bar);
    });
    return row;
  }

  function chip(e, compact) {
    const c = el('div', 'chip');
    applyStyle(c, e);
    if (compact) {
      if (!e.allDay) c.append(el('span', 'chip-time', timeLabel(e.start, true)));
      c.append(titleNode(e, 'chip-title'));
    } else {
      if (!e.allDay) c.append(el('div', 'chip-time', timeLabel(e.start)));
      c.append(titleNode(e, 'chip-title'));
    }
    return c;
  }

  /** Hide chips that don't fit and add a "+N more" line. */
  function fitLists() {
    stage.querySelectorAll('.events, .agenda-list, .lobby-list').forEach(list => {
      const items = Array.from(list.children);
      items.forEach(i => (i.style.display = ''));
      list.querySelectorAll('.more').forEach(m => m.remove());
      if (list.scrollHeight <= list.clientHeight + 1) return;
      const more = el('div', 'more');
      list.append(more);
      let hidden = 0;
      const isHead = n => n.classList.contains('lobby-day');
      // Hide a day heading when none of its events are showing.
      const fixHeads = () => {
        let head = null, any = false;
        const close = () => { if (head) head.style.display = any ? '' : 'none'; };
        items.forEach(n => {
          if (isHead(n)) { close(); head = n; any = false; }
          else if (n.style.display !== 'none') any = true;
        });
        close();
      };
      // Cut from the end, but never cut events marked data-keep (closures).
      for (let i = items.length - 1; i >= 0 && list.scrollHeight > list.clientHeight + 1; i--) {
        const n = items[i];
        if (isHead(n) || n.dataset.keep) continue;
        n.style.display = 'none';
        hidden++;
        more.textContent = list.dataset.more || `+${hidden} more`;
        fixHeads();
      }
      if (!hidden) more.remove();
    });
  }

  // ------------------------------------------------------------------ rendering: views

  function renderAgenda(label, d) {
    const box = el('section', 'agenda' + (label === 'Today' ? ' agenda-today' : ''));
    const head = el('div', 'agenda-head');
    head.append(el('span', 'agenda-label', label), el('span', 'agenda-date', `${DAY_LONG[d.getDay()]}, ${MONTH_LONG[d.getMonth()].slice(0, 3)} ${d.getDate()}`));
    box.append(head);
    const list = el('div', 'agenda-list');
    const evs = eventsOn(d);
    if (!evs.length) list.append(el('div', 'agenda-empty', 'Nothing on the calendar'));
    evs.forEach(e => {
      const item = el('div', 'agenda-item');
      applyStyle(item, e);
      const startsToday = sameDay(e.start, d);
      item.append(el('div', 'agenda-time', e.allDay || !startsToday ? 'All day' : timeLabel(e.start)));
      const body = el('div', 'agenda-body');
      body.append(titleNode(e, 'agenda-title'));
      const sub = [];
      if (!e.allDay && startsToday && e.end > e.start && !openEnded(e)) sub.push(`until ${timeLabel(e.end)}`);
      if (e.location) sub.push(e.location);
      if (e.multiDay) sub.push(`through ${DAY_LONG[e.lastDay.getDay()]}, ${MONTH_LONG[e.lastDay.getMonth()].slice(0, 3)} ${e.lastDay.getDate()}`);
      if (sub.length) body.append(el('div', 'agenda-sub', sub.join(' · ')));
      item.append(body);
      list.append(item);
    });
    box.append(list);
    return box;
  }

  function renderWeekView(today) {
    const sunday = addDays(today, -today.getDay());
    const root = el('div', 'view view-week');
    root.append(renderHeader(today, { weather: true }));
    const main = el('main', 'week-main');
    const cal = el('div', 'cal');
    cal.append(renderWeekRow(sunday, today, { showDow: true, firstRow: true }));
    cal.append(renderWeekRow(addDays(sunday, 7), today, { showDow: true }));
    const side = el('aside', 'side');
    side.append(renderAgenda('Today', today), renderAgenda('Tomorrow', addDays(today, 1)));
    main.append(cal, side);
    root.append(main);
    return root;
  }

  function renderUpcomingView(today) {
    const first = addDays(today, 14 - today.getDay());
    const last = addDays(first, 27);
    const root = el('div', 'view view-upcoming');
    const range = `${MONTH_LONG[first.getMonth()].slice(0, 3)} ${first.getDate()} to ${MONTH_LONG[last.getMonth()].slice(0, 3)} ${last.getDate()}`;
    root.append(renderHeader(today, { subtitle: `<b>Coming up</b> ${range}`, showDate: false }));
    const dowRow = el('div', 'dow-row');
    DOW.forEach(d => dowRow.append(el('div', null, d)));
    const cal = el('div', 'cal cal-upcoming');
    for (let w = 0; w < 4; w++) cal.append(renderWeekRow(addDays(first, w * 7), today, { compact: true, firstRow: w === 0 }));
    const foot = el('footer', 'foot');
    foot.append(el('span', 'foot-label', C.footer.label), el('span', 'foot-text', C.footer.text));
    root.append(dowRow, cal, foot);
    return root;
  }

  // ------------------------------------------------------------------ lobby view

  const shortDate = d => `${MONTH_LONG[d.getMonth()].slice(0, 3)} ${d.getDate()}`;

  function lobbyWhen(e) {
    if (e.multiDay) return `${shortDate(e.firstDay)} – ${shortDate(e.lastDay)}`;
    if (e.allDay) return 'All day';
    if (openEnded(e)) return `From ${timeLabel(e.start)}`;
    return e.end > e.start ? `${timeLabel(e.start)} – ${timeLabel(e.end)}` : timeLabel(e.start);
  }

  // Featured events (tagged Featured, with a picture) that are still ahead and within FEATURE_DAYS.
  function featuredEvents(today) {
    const now = new Date();
    return state.events
      .filter(e => e.featured && e.image && e.end >= now && dayIndex(today, e.firstDay) <= FEATURE_DAYS)
      .sort((a, b) => a.start - b.start);
  }

  function featuredWhen(e, today) {
    const n = dayIndex(today, e.firstDay);
    const away = n <= 0 ? 'Happening now' : n === 1 ? 'Tomorrow' : n < 14 ? `In ${n} days` : n < 70 ? `In ${Math.round(n / 7)} weeks` : `In ${Math.round(n / 30)} months`;
    const date = e.multiDay ? `${shortDate(e.firstDay)} – ${shortDate(e.lastDay)}` : `${DAY_LONG[e.firstDay.getDay()]}, ${shortDate(e.firstDay)}`;
    return { away, date, time: e.multiDay ? '' : lobbyWhen(e) };
  }

  // Fill the spotlight card with one featured event and highlight its row(s) in the lists.
  function showSpot(spot, list, today) {
    if (!list.length) return;
    const e = list[spotIdx % list.length];
    const w = featuredWhen(e, today);
    const img = el('img', 'spot-img');
    img.alt = '';
    img.src = e.image;
    img.onerror = () => { img.style.visibility = 'hidden'; };
    const body = el('div', 'spot-body');
    body.append(el('div', 'spot-tag', `Featured  ·  ${w.away}`), el('div', 'spot-title', e.title), el('div', 'spot-date', w.date));
    if (w.time) body.append(el('div', 'spot-time', w.time));
    if (e.location && SIZE !== 'large') body.append(el('div', 'spot-time', e.location));
    spot.replaceChildren(img, body);
    stage.querySelectorAll('.is-spot').forEach(n => n.classList.remove('is-spot'));
    stage.querySelectorAll('[data-key]').forEach(n => { if (n.dataset.key === e.key) n.classList.add('is-spot'); });
  }

  function advanceSpot() {
    const spot = stage.querySelector('.spot');
    if (!spot) return;
    const today = startOfDay(new Date());
    const list = featuredEvents(today);
    if (list.length < 2) return;
    spotIdx = (spotIdx + 1) % list.length;
    spot.classList.remove('view-fade');
    void spot.offsetWidth;
    spot.classList.add('view-fade');
    showSpot(spot, list, today);
  }

  function renderLobbyView(today) {
    const root = el('div', 'view view-lobby');
    root.append(renderHeader(today, { weather: true }));
    const main = el('main', 'lobby-main');

    // This week: today + 6 days, grouped by day.
    const week = el('section', 'lobby-panel lobby-week');
    week.append(el('h2', 'lobby-h', 'This Week'));
    const wl = el('div', 'lobby-list');
    wl.dataset.more = 'More this week — see our website';
    const seen = new Set();
    for (let i = 0; i < 7; i++) {
      const d = addDays(today, i);
      // Multi-day events appear once, on the first day they're shown.
      const now = new Date();
      // Today's timed events drop off once they have ended (all-day and multi-day events stay).
      const evs = eventsOn(d).filter(e => !(e.multiDay && seen.has(e)) && !(i === 0 && !e.allDay && !e.multiDay && e.end < now));
      evs.forEach(e => seen.add(e));
      if (!evs.length) continue;
      const label = i === 0 ? 'Today' : i === 1 ? 'Tomorrow' : DAY_LONG[d.getDay()];
      const head = el('div', 'lobby-day');
      head.append(el('span', 'lobby-day-name', label), el('span', 'lobby-day-date', shortDate(d)));
      wl.append(head);
      evs.forEach(e => {
        const row = el('div', 'lobby-item'); row.dataset.key = e.key;
        if (e.categories.includes('Closure')) row.dataset.keep = '1';
        const dot = el('span', 'lobby-dot'); applyStyle(dot, e);
        const body = el('div', 'lobby-body');
        body.append(el('div', 'lobby-title', e.title));
        const sub = [lobbyWhen(e)];
        if (e.location) sub.push(e.location);
        body.append(el('div', 'lobby-sub', sub.join('  ·  ')));
        row.append(dot, body);
        wl.append(row);
      });
    }
    if (!wl.children.length) wl.append(el('div', 'agenda-empty', 'Check back soon for upcoming events.'));
    week.append(wl);

    // Coming up: the following five weeks, one line per event, weekly repeats skipped.
    const up = el('section', 'lobby-panel lobby-up');
    up.append(el('h2', 'lobby-h', 'Coming Up'));
    const feat = featuredEvents(today);
    if (feat.length) {
      const spot = el('div', 'spot');
      up.append(spot);
    }
    const ul = el('div', 'lobby-list');
    ul.dataset.more = 'More on our website';
    const titles = new Set(Array.from(seen).map(e => e.title.toLowerCase()));
    // A title that repeats in the calendar is a regular event (AWANA, Youth...), even when it is on a break this week.
    const regular = new Set(((C.regularTitles) || []).map(t => String(t).toLowerCase()));
    const repeats = {};
    state.events.forEach(e => { const k = e.title.toLowerCase(); repeats[k] = (repeats[k] || 0) + 1; });
    const from = addDays(today, 7);
    state.events
      .filter(e => !e.announce && !e.categories.includes('Reserved'))   // private events only show in This Week
      .filter(e => e.firstDay >= from && (e.firstDay <= addDays(today, 41) || (e.featured && e.image && dayIndex(today, e.firstDay) <= FEATURE_DAYS)))
      .sort((a, b) => a.start - b.start)
      .forEach(e => {
        const key = e.title.toLowerCase();
        if (titles.has(key)) return;
        if (!e.featured && (repeats[key] > 1 || regular.has(key))) return;
        titles.add(key);
        const row = el('div', 'lobby-up-item'); row.dataset.key = e.key;
        const tile = el('div', 'date-tile'); applyStyle(tile, e);
        tile.append(el('div', 'dt-dow', DOW[e.firstDay.getDay()]), el('div', 'dt-num', String(e.firstDay.getDate())), el('div', 'dt-mon', MON[e.firstDay.getMonth()]));
        const body = el('div', 'lobby-body');
        body.append(el('div', 'lobby-title', e.title), el('div', 'lobby-sub', lobbyWhen(e) + (e.location && SIZE !== 'large' ? `  ·  ${e.location}` : '')));
        row.append(tile, body);
        ul.append(row);
      });
    if (!ul.children.length) ul.append(el('div', 'agenda-empty', 'More events coming soon.'));
    up.append(ul);

    main.append(week, up);
    const foot = el('footer', 'foot');
    const f = C.lobbyFooter || C.footer;
    if (f.label) foot.append(el('span', 'foot-label', f.label));
    foot.append(el('span', 'foot-text', f.text));
    root.append(main, foot);
    return root;
  }

  /** The screens the lobby TV takes turns on: the lobby view, then one slide per active announcement / featured event. */
  function screens(today) {
    const now = new Date();
    const ann = state.events.filter(e => e.announce && e.image && e.start <= now && e.end >= now).sort((x, y) => x.start - y.start);
    const feat = featuredEvents(today);
    return [{ seconds: LOBBY_SECONDS }]
      .concat(ann.map(e => ({ seconds: SLIDE_SECONDS, slide: e, kind: 'announce' })))
      .concat(feat.map(e => ({ seconds: SLIDE_SECONDS, slide: e, kind: 'featured' })));
  }

  function renderSlide(scr, today) {
    const e = scr.slide;
    const root = el('div', 'view view-slide ' + (scr.kind === 'announce' ? 'slide-announce' : 'slide-featured'));
    const img = el('img', 'slide-img');
    img.alt = ''; img.src = e.image;
    img.onerror = () => { img.style.visibility = 'hidden'; };
    root.append(img);
    if (scr.kind === 'featured') {
      const w = featuredWhen(e, today);
      const body = el('div', 'slide-body');
      const logo = el('img', 'slide-logo'); logo.src = THEME === 'light' && C.logoLight ? C.logoLight : C.logo; logo.alt = C.title;
      body.append(el('div', 'slide-tag', w.away), el('div', 'slide-title', e.title), el('div', 'slide-date', w.date));
      if (w.time) body.append(el('div', 'slide-time', w.time));
      if (e.location) body.append(el('div', 'slide-time', e.location));
      body.append(logo);
      root.append(body);
    }
    return root;
  }

  function render() {
    const today = startOfDay(new Date());
    state.dayKey = keyOf(today);
    const views = { week: renderWeekView, upcoming: renderUpcomingView, lobby: renderLobbyView };
    let node;
    if (SLIDES_ON) {
      const list = screens(today);
      const scr = list[screenIdx % list.length];
      node = scr.slide ? renderSlide(scr, today) : renderLobbyView(today);
    } else {
      node = views[VIEWS[viewIdx % VIEWS.length]](today);
    }
    if (fadeNext) { node.classList.add('view-fade'); fadeNext = false; }
    stage.replaceChildren(node);
    const spotBox = stage.querySelector('.spot');
    if (spotBox) showSpot(spotBox, featuredEvents(today), today);
    const stale = Date.now() - state.lastDataOk > C.staleAfterMinutes * 60000;
    if (stale) stage.append(el('div', 'stale', `Calendar not updated since ${timeLabel(new Date(state.lastDataOk))}`));
    tick();
    requestAnimationFrame(fitLists);
  }

  function tick() {
    const now = new Date();
    if (keyOf(now) !== state.dayKey) return render();
    const t = stage.querySelector('.clock-time');
    if (t) t.textContent = timeLabel(now, false, true);
  }

  // ------------------------------------------------------------------ scaling + loop

  // Fit the 1920x1080 stage to the screen. Some TV browsers report the wrong size while the page is still
  // loading (the picture is then too big until it settles), so re-measure on every signal and every few seconds.
  function scale() {
    const de = document.documentElement;
    const vv = window.visualViewport;
    const w = Math.min(window.innerWidth, de.clientWidth || Infinity, vv ? vv.width : Infinity);
    const h = Math.min(window.innerHeight, de.clientHeight || Infinity, vv ? vv.height : Infinity);
    const s = Math.min(w / 1920, h / 1080);
    if (s > 0 && isFinite(s)) stage.style.transform = `translate(-50%, -50%) scale(${s})`;
  }

  async function boot() {
    scale();
    window.addEventListener('resize', scale);
    window.addEventListener('load', scale);
    window.addEventListener('orientationchange', scale);
    if (window.visualViewport) window.visualViewport.addEventListener('resize', scale);
    // Re-measure often for the first minute (some TV browsers report a wrong size for a while), then every 5 s.
    // The stage stays hidden for the first 2 seconds so a wrong first reading is never seen.
    const fast = setInterval(scale, 500);
    setTimeout(() => clearInterval(fast), 60000);
    setInterval(scale, 5000);
    setTimeout(() => document.body.classList.add('ready'), 2000);
    await Promise.all([loadData(), loadWeather()]);
    render();
    setInterval(tick, 1000);
    setInterval(advanceSpot, SPOT_SECONDS * 1000);
    if (VIEWS.length > 1) setInterval(() => { viewIdx = (viewIdx + 1) % VIEWS.length; fadeNext = true; render(); }, ROTATE_SECONDS * 1000);
    if (SLIDES_ON) {
      // Each screen stays up for its own number of seconds, then the next one fades in. With no slides, nothing rotates.
      const nextScreen = () => {
        const list = screens(startOfDay(new Date()));
        const cur = list[screenIdx % list.length];
        setTimeout(() => {
          const l2 = screens(startOfDay(new Date()));
          if (l2.length > 1) { screenIdx = (screenIdx + 1) % l2.length; fadeNext = true; render(); }
          else if (screenIdx !== 0) { screenIdx = 0; render(); }
          nextScreen();
        }, cur.seconds * 1000);
      };
      nextScreen();
    }
    setInterval(async () => { await loadData(); render(); }, C.dataRefreshSeconds * 1000);
    setInterval(async () => { await loadWeather(); render(); }, C.weatherRefreshMinutes * 60000);
    // Nightly full reload (also picks up any code changes pushed to the site).
    setInterval(() => {
      const n = new Date();
      if (n.getHours() === C.nightlyReloadHour && n.getMinutes() === 0) location.reload();
    }, 60000);
  }

  boot();
})();
