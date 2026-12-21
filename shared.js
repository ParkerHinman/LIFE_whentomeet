/* Shared by index.html (members mark their times) and plan.html (pick a group, find a time). */

// Where answers come from: your Google script, or made-up people until config.js has its address.
const live = typeof API_URL === 'string' && API_URL.startsWith('https://');
const WEEK = 7;

const $ = s => document.querySelector(s);
const clock = m => { m %= 1440; const h = Math.floor(m / 60); return (h % 12 || 12) + ':' + String(m % 60).padStart(2, '0') + (h < 12 ? ' AM' : ' PM'); };
const span = n => n < 60 ? n + ' minutes' : n === 60 ? '1 hour' : n / 60 + ' hours';
const same = (a, b) => a.trim().toLowerCase() === b.trim().toLowerCase();
const tidy = s => s.replace(/\s+/g, ' ').trim();
const plural = n => `${n} ${n === 1 ? 'person' : 'people'}`;
const el = (tag, cls, text) => { const e = document.createElement(tag); if (cls) e.className = cls; if (text != null) e.textContent = text; return e; };

/* ---------- the Google Sheet ---------- */
async function call(fn, ...args) {
  if (live) {
    const [name, slots, replace] = args;
    let res;
    try {
      // Sent as plain text: Apps Script can't answer the extra check browsers make for JSON.
      const r = await fetch(API_URL, { method: 'POST', body: JSON.stringify({ action: fn, code: decodeURIComponent(location.hash.slice(1)), name, slots, replace }) });
      res = await r.json();
    } catch (e) { throw new Error("can't reach the schedule right now. Check your connection and try again"); }
    if (res.error) throw new Error(res.error);
    return res.ok;
  }
  if (fn === 'saveAnswer') {
    const [name, slots, replace] = args, i = demo.people.findIndex(p => same(p.name, name));
    if (i >= 0 && !replace) return { conflict: true, state: demo };
    const people = demo.people.slice(); people.splice(i < 0 ? people.length : i, 1, { name, slots });
    demo = { ...demo, people };
    return { conflict: false, name, state: demo };
  }
  return demo;
}
let demo = live ? null : makeDemo();
function makeDemo() {
  const days = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday'].map(d => ({ key: d.slice(0, 3), short: d.slice(0, 3), sub: '', long: d }));
  let x = 11; const rnd = () => (x = x * 16807 % 2147483647) / 2147483647;
  const people = Array.from({ length: 40 }, (_, i) => {
    const slots = [];
    days.forEach((d, j) => {
      const a = 480 + 30 * Math.floor(rnd() * 8), b = a + 30 * Math.floor(2 + rnd() * 6);
      const c = 1020 + 30 * Math.floor(rnd() * 5), e = c + 30 * Math.floor(2 + rnd() * 6), p = [.6, .82, .7, .9, .4, .5, .55][j];
      const eve = ((i * 37 + j * 61) % 100) / 100 < p;
      for (let m = 480; m < 1320; m += 30) if ((m >= a && m < b) || (eve && m >= c && m < e)) slots.push(d.key + '|' + m);
    });
    return { name: 'Member ' + (i + 1), slots };
  });
  return { zone: 'Central Time', days, start: 480, end: 1320, step: 30, length: 60, people };
}

/* ---------- finding the best time ---------- */
// For every possible start, take the people free for the WHOLE minimum length,
// then stretch the end for as long as none of them drops out.
// Ranking: most people, then longest, then earliest. S.people can be any group.
function bestTimes(S, minutes, want) {
  const n = Math.max(1, Math.ceil(minutes / S.step)), rows = Math.floor((S.end - S.start) / S.step);
  const sets = S.people.map(p => new Set(p.slots)), all = [];
  S.days.forEach((day, d) => {
    const free = (p, r) => sets[p].has(day.key + '|' + (S.start + r * S.step));
    for (let a = 0; a + n <= rows; a++) {
      const who = [];
      sets.forEach((_, p) => { for (let r = a; r < a + n; r++) if (!free(p, r)) return; who.push(p); });
      if (!who.length) continue;
      let b = a + n;
      while (b < rows && who.every(p => free(p, b))) b++;
      all.push({ d, a, b, who });
    }
  });
  all.sort((x, y) => y.who.length - x.who.length || (y.b - y.a) - (x.b - x.a) || x.d - y.d || x.a - y.a);
  const out = [];
  for (const w of all) {
    if (out.length === want) break;
    if (!out.some(o => o.d === w.d && w.a < o.b && o.a < w.b)) out.push(w);
  }
  return out;
}

/* ---------- the time grids ---------- */
const rowsOf = S => Math.floor((S.end - S.start) / S.step);
const keyOf = (S, d, r) => S.days[d].key + '|' + (S.start + r * S.step);
const at = (S, r) => clock(S.start + r * S.step);

// Draws one week of a grid. Day names are buttons when dayButtons is true.
function drawGrid(g, S, page, dayButtons, focusAt) {
  const first = page * WEEK, days = S.days.slice(first, first + WEEK);
  g.textContent = '';
  g.style.setProperty('--h', { 15: 14, 30: 21, 60: 32 }[S.step] + 'px');
  g.style.gridTemplateColumns = `62px repeat(${days.length},minmax(0,1fr))`;
  g.append(el('span'));
  days.forEach((d, i) => {
    const h = el(dayButtons ? 'button' : 'div', 'day', d.short);
    if (d.sub) h.append(el('small', '', d.sub));
    if (dayButtons) { h.dataset.day = first + i; h.setAttribute('aria-label', 'Fill or clear ' + d.long); }
    g.append(h);
  });
  for (let r = 0; r < rowsOf(S); r++) {
    const m = S.start + r * S.step, next = m + S.step;
    g.append(el('span', 't', m % 60 === 0 || r === 0 ? clock(m).replace(':00', '') : ''));
    days.forEach((d, i) => {
      const c = el('div', 'c ' + (next % 60 === 0 ? 'hour' : next % 30 === 0 ? 'half' : ''));
      c.dataset.at = first + i + ',' + r; c.tabIndex = -1;
      c.setAttribute('role', dayButtons ? 'checkbox' : 'button');
      g.append(c);
    });
  }
  const f = g.querySelector(`[data-at="${focusAt}"]`) || g.querySelector('.c');
  f.tabIndex = 0;
  return f.dataset.at;
}
const eachCell = (g, fn) => g.querySelectorAll('.c').forEach(c => { const [d, r] = c.dataset.at.split(',').map(Number); fn(c, d, r); });

// Colors a grid by how many of `people` are free, charcoal to green to gold,
// and outlines `win` if given. Returns the highest count.
function paintHeat(g, S, people, win) {
  const tally = new Map();
  people.forEach(p => new Set(p.slots).forEach(k => tally.set(k, (tally.get(k) || 0) + 1)));
  let max = 0;
  S.days.forEach((_, d) => { for (let r = 0; r < rowsOf(S); r++) max = Math.max(max, tally.get(keyOf(S, d, r)) || 0); });
  eachCell(g, (c, d, r) => {
    const n = tally.get(keyOf(S, d, r)) || 0, inside = win && win.d === d && r >= win.a && r < win.b;
    const heat = max ? Math.round(n / max * 200) : 0;
    c.style.background = heat <= 100 ? `color-mix(in srgb, var(--mid) ${heat}%, var(--cell))` : `color-mix(in srgb, var(--accent) ${heat - 100}%, var(--mid))`;
    c.classList.toggle('win', !!inside);
    c.classList.toggle('top', !!inside && r === win.a);
    c.classList.toggle('bot', !!inside && r === win.b - 1);
    c.setAttribute('aria-label', `${S.days[d].long} ${at(S, r)}, ${n} free`);
  });
  return max;
}

// Who is and isn't free in one slot.
function slotInfo(box, S, people, shown, empty) {
  if (!shown) { box.replaceChildren(el('p', 'soft', empty)); return; }
  const [d, r] = shown, k = keyOf(S, d, r), yes = [], no = [];
  people.forEach(p => (p.slots.includes(k) ? yes : no).push(p.name));
  box.replaceChildren(el('p', '', `${S.days[d].long}, ${at(S, r)} to ${at(S, r + 1)}`),
    el('p', '', `Free (${yes.length}): ${yes.join(', ') || 'nobody'}`),
    el('p', 'soft', `Not free (${no.length}): ${no.join(', ') || 'nobody'}`));
}

// Arrow keys move between cells; Space or Enter calls onPick.
function gridKeys(g, onMove, onPick) {
  g.addEventListener('keydown', e => {
    const c = e.target.closest('.c'); if (!c) return;
    const [d, r] = c.dataset.at.split(',').map(Number), mv = { ArrowUp: [0, -1], ArrowDown: [0, 1], ArrowLeft: [-1, 0], ArrowRight: [1, 0] }[e.key];
    if (mv) {
      e.preventDefault();
      const n = g.querySelector(`[data-at="${d + mv[0]},${r + mv[1]}"]`);
      if (n) { c.tabIndex = -1; n.tabIndex = 0; onMove(n.dataset.at); n.focus(); }
    } else if (e.key === ' ' || e.key === 'Enter') { e.preventDefault(); onPick(c, d, r); }
  });
}

// Meeting length choices that fit the day.
function lengthOptions(select, S) {
  const total = S.end - S.start, opts = new Set([30, 60, 90, 120, 150, 180, 240].filter(m => m % S.step === 0 && m <= total));
  const len = Math.min(total, Math.ceil(S.length / S.step) * S.step); opts.add(len);
  select.replaceChildren(...[...opts].sort((a, b) => a - b).map(m => new Option(span(m), m, m === len, m === len)));
  return len;
}

// Links between the two pages keep the link code after the #.
function keepCode() { document.querySelectorAll('a[data-keep]').forEach(a => { a.href = a.getAttribute('data-keep') + location.hash; }); }
