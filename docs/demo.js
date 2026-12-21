// Sample events for previewing with ?demo=1 — generated relative to today
// so the screens always look populated. Not used on the real TVs.
window.makeDemoData = function () {
  const now = new Date();
  const sunday = new Date(now.getFullYear(), now.getMonth(), now.getDate() - now.getDay());
  const day = (week, dow) => new Date(sunday.getFullYear(), sunday.getMonth(), sunday.getDate() + week * 7 + dow);
  const pad = n => String(n).padStart(2, '0');
  const fmt = (d, hhmm) => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}T${hhmm}`;
  const events = [];
  const timed = (w, dow, start, end, title, categories = []) =>
    events.push({ title, start: fmt(day(w, dow), start), end: fmt(day(w, dow), end), allDay: false, categories });
  const allDay = (w, dow, days, title, categories = []) =>
    events.push({ title, start: fmt(day(w, dow), '00:00'), end: fmt(day(w, dow + days), '00:00'), allDay: true, categories });

  for (let w = 0; w < 6; w++) {
    timed(w, 0, '10:30', '12:00', 'Sunday Worship', ['Worship', 'Public']);
    timed(w, 3, '18:30', '20:00', 'Wednesday Night Bible Study', ['Groups', 'Public']);
    if (w % 2 === 0) allDay(w, 2, 1, 'Staff Chapel/Worship', ['Staff']);
  }
  timed(0, 2, '18:30', '20:30', 'Staff/Elder Christmas Party', ['Staff']);
  timed(0, 5, '18:00', '20:00', 'Youth Game Night', ['Youth']);
  timed(0, 5, '19:00', '21:00', 'Youth Leader Meeting', ['Youth']);
  timed(0, 6, '09:00', '11:00', "Men's Breakfast");
  timed(1, 0, '12:15', '13:30', 'Baby Dedication Lunch', ['Care']);
  timed(1, 0, '13:30', '14:30', 'Parking Lot Team Meeting', ['Serve']);
  timed(1, 0, '18:00', '20:00', 'Ladies Christmas Tea', ['Care', 'Public']);
  events.push({ title: 'Blessing Bags Packing', start: fmt(day(1, 5), '13:00'), end: fmt(day(1, 5), '15:00'), allDay: false, categories: ['Serve', 'Public', 'Featured'], featured: true, image: 'img/demo-easter.png' });
  timed(1, 6, '09:00', '12:00', 'Safety Team Training', ['Serve']);
  timed(1, 6, '11:30', '13:00', 'Birthday Party (Fellowship Hall)', ['Personal']);
  timed(1, 6, '14:00', '15:30', 'Kids Christmas Program', ['AWANA', 'Public']);
  timed(1, 6, '17:30', '19:00', 'Family Graduation Dinner');
  timed(2, 0, '12:00', '13:00', 'Usher Lunch');
  timed(2, 0, '17:00', '18:30', 'Kids Christmas Program', ['AWANA', 'Public']);
  timed(2, 3, '18:00', '20:00', 'Youth Christmas Party', ['Youth', 'Public']);
  timed(2, 6, '10:30', '12:00', 'Birthday Party', ['Personal']);
  allDay(3, 1, 4, 'Office Closed', ['Closure', 'Public']);
  allDay(3, 3, 1, 'Winter Break Week 1', ['Closure']);
  timed(3, 4, '17:00', '18:00', 'Christmas Eve Candlelight Service', ['Worship', 'Public']);
  allDay(4, 3, 1, 'Winter Break Week 2', ['Closure']);
  allDay(4, 4, 1, 'Church Office Closed', ['Closure']);
  timed(5, 0, '11:00', '12:30', 'Membership & More', ['Public']);
  allDay(5, 5, 4, '21 Days of Prayer and Fasting', ['Public']);
  // Featured events with a picture (the sync adds `image` for real ones).
  events.push({ title: 'Take Flight VBS', start: fmt(day(10, 0), '17:30'), end: fmt(day(10, 4), '20:00'), allDay: false, categories: ['Groups', 'Featured'], featured: true, image: 'img/demo-vbs.png' });
  events.push({ title: 'Easter Night of Worship', start: fmt(day(14, 6), '18:00'), end: fmt(day(14, 6), '20:00'), allDay: false, categories: ['Worship', 'Featured'], featured: true, image: 'img/demo-easter.png', location: 'Sanctuary' });
  events.push({ title: 'Church Family Cookout', start: fmt(day(4, 6), '17:00'), end: fmt(day(4, 6), '19:00'), allDay: false, categories: ['Care', 'Featured'], featured: true, image: 'img/demo-cookout.png' });
  const rooms = { 'Sunday Worship': 'Sanctuary', 'Wednesday Night Bible Study': 'Fellowship Hall',
    'Ladies Christmas Tea': 'Fellowship Hall', 'Kids Christmas Program': 'Sanctuary',
    'Youth Christmas Party': 'Youth Room', 'Blessing Bags Packing': 'Fellowship Hall',
    'Christmas Eve Candlelight Service': 'Sanctuary', 'Membership & More': 'Room 104' };
  events.forEach(e => { if (rooms[e.title]) e.location = rooms[e.title]; });
  return { generatedAt: new Date().toISOString(), events };
};
