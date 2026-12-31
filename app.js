'use strict';
const $ = id => document.getElementById(id);
const el = (tag, props, ...kids) => { const e = Object.assign(document.createElement(tag), props); e.append(...kids); return e; };
const KEY = 'tiesheet-v1', ALL = '*all*';
let book = null, table = null, built = null;
let draws = [], current = 'all', mode = 'sheet', query = '';
const past = [];

function go(view) {
  document.body.dataset.view = view;
  document.querySelectorAll('.steps button').forEach(b => {
    b.disabled = b.dataset.go === 'setup' ? !table : b.dataset.go === 'sheets' && !draws.length;
    if (b.dataset.go === view) b.setAttribute('aria-current', 'step'); else b.removeAttribute('aria-current');
  });
  $('backup').disabled = !draws.length;
  scrollTo(0, 0);
}
document.querySelectorAll('.steps button').forEach(b => { b.onclick = () => { go(b.dataset.go); fit(); }; });
document.addEventListener('click', e => document.querySelectorAll('.menu[open]').forEach(m => {
  if (!m.contains(e.target) || e.target.closest('.menu div button')) m.open = false;
}));
document.addEventListener('keydown', e => {
  const m = e.key === 'Escape' && document.querySelector('.menu[open]');
  if (m) { m.open = false; m.querySelector('summary').focus(); }
});
function addBy(paste) {
  $('byFile').hidden = paste; $('byPaste').hidden = !paste;
  $('tabFile').setAttribute('aria-pressed', !paste); $('tabPaste').setAttribute('aria-pressed', paste);
}
$('tabFile').onclick = () => addBy(false);
$('tabPaste').onclick = () => { addBy(true); $('paste').focus(); };
$('usePaste').onclick = () => {
  $('error').textContent = '';
  if (!$('paste').value.trim()) { $('error').textContent = 'Type or paste at least one player first.'; return; }
  const wb = XLSX.read($('paste').value.trim(), { type: 'string', raw: true }), first = wb.SheetNames[0];
  const grid = XLSX.utils.sheet_to_json(wb.Sheets[first], { header: 1, raw: false, defval: '' });
  if (Draw.findHeader(grid) < 0) grid.unshift(['Player name', 'Club', 'Category', 'Seed'].slice(0, Math.max(...grid.map(r => r.length))));
  wb.Sheets[first] = XLSX.utils.aoa_to_sheet(grid);
  openBook(wb, 'Pasted list');
};

$('file').onchange = e => { if (e.target.files[0]) load(e.target.files[0]); e.target.value = ''; };
for (const t of ['dragover', 'drop', 'dragleave']) $('drop').addEventListener(t, e => {
  e.preventDefault();
  $('drop').classList.toggle('over', t === 'dragover');
  if (t === 'drop' && e.dataTransfer.files[0]) load(e.dataTransfer.files[0]);
});
for (const t of ['dragover', 'drop']) window.addEventListener(t, e => e.preventDefault());

function gridOf(name) {
  const ws = book.Sheets[name];
  const grid = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: '', blankrows: true });
  // A category cell merged down several rows applies to all of them.
  const top = ws['!ref'] ? XLSX.utils.decode_range(ws['!ref']).s : { r: 0, c: 0 };
  for (const m of ws['!merges'] || []) if (m.s.c === m.e.c)
    for (let r = m.s.r + 1; r <= m.e.r; r++) if (grid[r - top.r]) grid[r - top.r][m.s.c - top.c] = grid[m.s.r - top.r][m.s.c - top.c];
  return grid;
}

async function load(file) {
  $('error').textContent = '';
  try {
    const csv = /\.csv$/i.test(file.name);
    const wb = csv ? XLSX.read(await file.text(), { type: 'string', raw: true }) : XLSX.read(await file.arrayBuffer());
    openBook(wb, file.name);
  } catch (err) {
    $('error').textContent = 'Could not read “' + file.name + '”. ' + err.message;
  }
}

function openBook(wb, label) {
  const hidden = i => wb.Workbook && wb.Workbook.Sheets && wb.Workbook.Sheets[i] && wb.Workbook.Sheets[i].Hidden;
  const names = wb.SheetNames.filter((n, i) => !hidden(i) && wb.Sheets[n]['!ref']);
  if (!names.length) throw new Error('This file has no data in it.');
  book = wb;
  $('fileinfo').textContent = 'Players from: ' + label;
  $('sheet').replaceChildren(...names.map(n => new Option(n, n)));
  if (names.length > 1) $('sheet').append(new Option('All sheets together', ALL));
  $('sheetField').hidden = names.length < 2;
  readSheet();
  go('setup');
}

function readSheet(headerRow) {
  const pick = $('sheet').value;
  if (pick === ALL) {
    const headers = [], records = [];
    for (const o of $('sheet').options) if (o.value !== ALL) {
      const g = gridOf(o.value), t = Draw.toRecords(g, Draw.findHeader(g)), c = Draw.guessColumns(t.headers, t.records);
      // Sheets may word their headings differently ("Name", "Player Name"), so line them up.
      const rest = t.headers.filter(h => !c.name.includes(h) && h !== c.club);
      ['Player name', 'Club', ...rest].forEach(h => headers.includes(h) || headers.push(h));
      for (const r of t.records) {
        const out = Object.create(null);
        rest.forEach(h => { out[h] = r[h]; });
        out['Player name'] = c.name.map(h => r[h]).filter(Boolean).join(' ');
        out.Club = c.club ? r[c.club] : '';
        out.Sheet = o.value;
        records.push(out);
      }
    }
    records.forEach(r => headers.forEach(h => { r[h] = r[h] || ''; }));
    if (!headers.includes('Sheet')) headers.push('Sheet');
    table = { headers, records };
  } else {
    const g = gridOf(pick);
    if (headerRow === undefined) headerRow = Draw.findHeader(g);
    table = Draw.toRecords(g, headerRow);
    $('headerRow').replaceChildren(new Option('No heading row', -1),
      ...g.slice(0, 15).map((r, i) => [r, i]).filter(([r]) => r.some(Draw.clean))
        .map(([r, i]) => new Option('Row ' + (i + 1) + ': ' + r.map(Draw.clean).filter(Boolean).join(', ').slice(0, 45), i)));
    $('headerRow').value = headerRow;
  }
  $('headerRow').parentElement.hidden = pick === ALL;

  const { headers, records } = table, g = Draw.guessColumns(headers, records);
  $('nameCol').replaceChildren(...headers.map((h, i) => new Option(h, JSON.stringify([h]))));
  if (g.name.length > 1) $('nameCol').prepend(new Option(g.name.join(' + '), JSON.stringify(g.name)));
  $('nameCol').value = JSON.stringify(g.name);
  $('clubCol').replaceChildren(new Option('None', ''), ...headers.map(h => new Option(h, h)));
  $('clubCol').value = g.club;
  $('seedCol').replaceChildren(new Option('None', ''), ...headers.map(h => new Option(h, h)));
  $('seedCol').value = g.seed;
  $('cats').replaceChildren(...headers.map(h => el('label', {}, el('input', { type: 'checkbox', value: h, checked: g.cats.includes(h) }), h)));
  summarise();
}

const chosenFormat = () => document.querySelector('[name=format]:checked').value;
function summarise() {
  const league = chosenFormat() === 'league';
  document.querySelectorAll('.league').forEach(e => { e.hidden = !league; });
  $('separateField').hidden = league || !$('clubCol').value;
  $('seedCol').parentElement.hidden = league;
  $('preview').replaceChildren();
  if (!table.records.length || !$('nameCol').value) {
    built = null; $('summary').textContent = 'No players found on this sheet.'; $('warn').textContent = '';
    $('generate').disabled = true; return;
  }
  built = Draw.buildEntries(table.records, {
    name: JSON.parse($('nameCol').value), club: $('clubCol').value, seed: league ? '' : $('seedCol').value,
    cats: [...$('cats').querySelectorAll('input:checked')].map(i => i.value)
  });
  const cs = built.categories, total = cs.reduce((s, c) => s + c.players.length, 0);
  $('summary').textContent = plural(total, 'player', 'players') + ', ' + plural(cs.length, 'tie sheet', 'tie sheets');
  $('preview').replaceChildren(...cs.map(c => {
    const n = c.players.length, matches = league ? n * (n - 1) / 2 * $('legs').value : n - 1;
    return el('details', {}, el('summary', {}, c.name, el('small', { textContent: plural(n, 'player', 'players') + ', ' + plural(matches, 'match', 'matches') })),
      el('ol', {}, ...c.players.map(p => el('li', {}, ...playerLabel(p)))));
  }));
  const w = [], ones = cs.filter(c => c.players.length === 1);
  if (built.skipped) w.push(built.skipped + ' row(s) have no player name and will be left out.');
  if (built.duplicates.length) w.push('Entered more than once in the same category: ' + built.duplicates.slice(0, 8).join(', ') + (built.duplicates.length > 8 ? '…' : '') + '. They will be drawn each time they appear.');
  if (ones.length) w.push('Only one player, so no matches: ' + ones.slice(0, 8).map(c => c.name).join(', ') + (ones.length > 8 ? '…' : '') + '.');
  const big = league ? cs.filter(c => c.players.length > 20) : [];
  if (big.length) w.push('A league this big needs a lot of matches: ' + big.slice(0, 8).map(c => c.name + ' (' + c.players.length * (c.players.length - 1) / 2 * $('legs').value + ' matches)').join(', ') + (big.length > 8 ? '…' : '') + '.');
  $('warn').textContent = w.join('\n');
  $('generate').disabled = !total;
}
$('sheet').onchange = () => readSheet();
$('headerRow').onchange = e => readSheet(+e.target.value);
for (const id of ['nameCol', 'clubCol', 'seedCol', 'cats', 'legs']) $(id).onchange = summarise;
document.querySelectorAll('[name=format]').forEach(r => { r.onchange = summarise; });

const newDraw = (name, players, separate) => ({ name, players, separate, slots: Draw.makeDraw(players, separate), winners: {} });
const newLeague = (name, players, o) => ({
  name, players, format: 'league', legs: o.legs, winPoints: o.winPoints, drawPoints: o.drawPoints,
  rounds: Draw.makeLeague(players, o.legs), scores: {}
});
const isLeague = d => d.format === 'league';
const hasResults = d => Object.keys(isLeague(d) ? d.scores : d.winners).length > 0;
const points = (id, fallback) => { const v = $(id).valueAsNumber; return v >= 0 ? v : fallback; };
const okToReplace = list => !list.some(hasResults) || confirm('This replaces the current draw and the results you entered. Continue?');

function remember() {
  past.push(JSON.stringify(draws));
  if (past.length > 30) past.shift();
  $('undo').disabled = false;
}
$('undo').onclick = () => {
  if (!past.length) return;
  draws = JSON.parse(past.pop()); draws.forEach(relink);
  if (!draws.length) { save(); go(table ? 'setup' : 'start'); return; }
  if (typeof current === 'number' && current >= draws.length) current = 0;
  render(); save();
};
// Saved draws hold copies of the players; point the slots back at the player list so a name edit reaches both.
function relink(d) {
  if (isLeague(d)) return;
  const pool = d.players.slice();
  d.slots = d.slots.map(s => {
    const i = s ? pool.findIndex(p => p.name === s.name && p.club === s.club && p.seed === s.seed) : -1;
    return i < 0 ? s : pool.splice(i, 1)[0];
  });
}

$('generate').onclick = () => {
  if (!okToReplace(draws)) return;
  if (draws.length) remember();
  const o = { legs: +$('legs').value, winPoints: points('winPoints', 3), drawPoints: points('drawPoints', 1) };
  draws = built.categories.map(c => chosenFormat() === 'league'
    ? newLeague(c.name, c.players, o) : newDraw(c.name, c.players, $('separate').checked));
  showDraws(); save();
};
$('reshuffle').onclick = () => {
  const idx = visible();
  if (!okToReplace(idx.map(i => draws[i]))) return;
  remember();
  idx.forEach(i => {
    const d = draws[i];
    draws[i] = isLeague(d) ? newLeague(d.name, d.players, d) : newDraw(d.name, d.players, d.separate);
  });
  render(); save();
};
function showDraws() { current = 0; mode = 'sheet'; query = $('find').value = ''; go('sheets'); render(); }

const hits = p => !!query && p.name.toLowerCase().includes(query);
function renderList() {
  const button = (key, name, note, share) => {
    const b = el('button', { type: 'button' }, el('span', { textContent: name }), el('small', { textContent: note }));
    if (share !== undefined) { const bar = el('i', {}); bar.style.backgroundSize = share * 100 + '% 100%'; b.append(bar); }
    if (key === current) b.setAttribute('aria-current', 'true');
    b.onclick = () => { current = key; render(); };
    return b;
  };
  const rows = draws.map((d, i) => [d, i]).filter(([d]) => !query || d.name.toLowerCase().includes(query) || d.players.some(hits));
  $('list').replaceChildren(
    ...(query ? [] : [button('results', 'Results', ''), ...(draws.length > 1 ? [button('all', 'All tie sheets', draws.length + '')] : [])]),
    ...rows.map(([d, i]) => { const { done, total } = Draw.progress(d); return button(i, d.name, total ? done + '/' + total : 'No match', total ? done / total : 1); }),
    ...(rows.length ? [] : [el('p', { textContent: 'No player or category matches.' })]));
}
$('find').oninput = () => {
  query = $('find').value.trim().toLowerCase();
  const found = draws.map((d, i) => d.players.some(hits) || (query && d.name.toLowerCase().includes(query)) ? i : -1).filter(i => i >= 0);
  if (query && found.length && current !== 'all' && !found.includes(current)) current = found[0];
  render();
};
document.querySelectorAll('#modes button').forEach(b => { b.onclick = () => { mode = b.dataset.mode; render(); }; });
$('title').oninput = $('sub').oninput = () => { if (draws.length) { render(); save(); } };

const snapshot = () => ({ title: $('title').value, sub: $('sub').value, draws });
function save() {
  try { localStorage.setItem(KEY, JSON.stringify(snapshot())); $('notice').textContent = ''; }
  catch (e) { $('notice').textContent = 'This browser could not save your work. Use Tournament, then Save backup file, before you close this page.'; }
}
// Throws if the data is not a tournament this page can show.
function restore(s) {
  if (!s || !Array.isArray(s.draws) || !s.draws.length) throw new Error('It has no tie sheets in it.');
  for (const d of s.draws) {
    const n = Array.isArray(d.players) ? d.players.length : 0, whole = i => Number.isInteger(i) && i >= 0 && i < n;
    const ok = n && typeof d.name === 'string' && d.players.every(p => p && typeof p.name === 'string') && (isLeague(d)
      ? d.scores && Array.isArray(d.rounds) && d.rounds.every(r => (r.rest === null || whole(r.rest)) && r.matches.every(m => m.length === 2 && m.every(whole)))
      : d.winners && Array.isArray(d.slots) && Number.isInteger(Math.log2(d.slots.length)) && d.slots.filter(Boolean).length === n);
    if (!ok) throw new Error('Its tie sheets are damaged.');
    Draw.podium(d); relink(d);
  }
  draws = s.draws; $('title').value = s.title || ''; $('sub').value = s.sub || '';
  past.length = 0; $('undo').disabled = true;
  showDraws();
}
$('backup').onclick = () => download(JSON.stringify(snapshot()), fileName() + ' backup.json', 'application/json');
$('restore').onclick = () => $('restoreFile').click();
$('restoreFile').onchange = async e => {
  const f = e.target.files[0]; e.target.value = '';
  if (!f) return;
  try {
    const s = JSON.parse(await f.text());
    if (draws.length && !confirm('This replaces the tournament that is open now. Continue?')) return;
    restore(s); save();
  } catch (err) { alert('Could not open “' + f.name + '”. ' + (err instanceof SyntaxError ? 'It is not a backup file.' : err.message)); }
};
$('clear').onclick = () => {
  if (draws.length && !confirm('This removes the current tournament from this browser. Save a backup file first if you may need it. Continue?')) return;
  draws = []; table = book = built = null; past.length = 0;
  for (const id of ['title', 'sub', 'paste']) $(id).value = '';
  try { localStorage.removeItem(KEY); } catch (e) { /* storage unavailable */ }
  go('start');
};

const seedTag = p => p.seed ? ' [' + p.seed + ']' : '';
const pen = document.createElement('canvas').getContext('2d');
function slotWidth(d) {
  pen.font = '700 13px system-ui, sans-serif';
  const w = Math.max(...d.players.map(p => pen.measureText(p.name + seedTag(p) + (p.club ? '  ' + p.club : '')).width));
  return Math.min(340, Math.max(160, Math.ceil(w) + 24));
}

const STANDINGS = [['Played', 'played'], ['Won', 'won'], ['Drawn', 'drawn'], ['Lost', 'lost'], ['For', 'scored'], ['Against', 'conceded'], ['Diff', 'diff'], ['Points', 'points']];
const plural = (n, one, many) => n + ' ' + (n === 1 ? one : many);
const tidy = n => Math.round(n * 1000) / 1000;
const playerLabel = p => [p.name + seedTag(p), ...(p.club ? [' ', el('small', { textContent: p.club })] : [])];

function standingsTable(d) {
  const row = (tag, cells) => el('tr', {}, ...cells.map(c => el(tag, {}, ...[].concat(c))));
  return el('table', { className: 'standings' },
    el('thead', {}, row('th', ['#', 'Player', ...STANDINGS.map(([h]) => h)])),
    el('tbody', {}, ...Draw.standings(d).map((s, i) => row('td', [i + 1 + '', playerLabel(s.player), ...STANDINGS.map(([, k]) => tidy(s[k]) + '')]))));
}
function leagueInto(box, d) {
  const total = d.rounds.reduce((s, r) => s + r.matches.length, 0);
  let table = standingsTable(d), no = 0;
  box.append(
    el('p', { className: 'meta', textContent: [plural(d.players.length, 'player', 'players'), plural(total, 'match', 'matches'), plural(d.rounds.length, 'round', 'rounds')].join(', ') }),
    table,
    el('p', { className: 'meta', textContent: 'Win ' + d.winPoints + ', draw ' + d.drawPoints + '. Level on points: difference, then scored.' }));
  const list = el('div', { className: 'fixtures' });
  d.rounds.forEach((round, r) => {
    const card = el('div', { className: 'fixture-round' }, el('h3', { textContent: 'Round ' + (r + 1) }));
    round.matches.forEach((pair, m) => {
      const key = r + '-' + m, [a, b] = pair.map(p => d.players[p]), saved = d.scores[key] || ['', ''];
      const inputs = [a, b].map((p, side) => el('input', { type: 'number', min: 0, step: 'any', value: saved[side], ariaLabel: 'Match ' + (no + 1) + ', score for ' + p.name }));
      let fresh = true;
      inputs.forEach(input => { input.onfocus = () => { fresh = true; }; });
      inputs.forEach(input => {
        input.oninput = () => {
          if (fresh) { remember(); fresh = false; }
          const v = inputs.map(x => x.value);
          if (v.some(Boolean)) d.scores[key] = v; else delete d.scores[key];
          save();
          const next = standingsTable(d); table.replaceWith(next); table = next;
          renderList();
        };
      });
      card.append(el('div', { className: 'fixture' }, el('span', { className: 'no', textContent: ++no }),
        el('span', { className: 'home' + (hits(a) ? ' found' : '') }, ...playerLabel(a)), inputs[0], '–', inputs[1], el('span', { className: hits(b) ? 'found' : '' }, ...playerLabel(b))));
    });
    if (round.rest !== null) card.append(el('p', { className: 'meta', textContent: 'Rests: ' + d.players[round.rest].name }));
    list.append(card);
  });
  box.append(list);
}

function playersInto(box, d) {
  box.append(el('p', { className: 'meta', textContent: plural(d.players.length, 'player', 'players') }));
  const body = el('tbody', {}, ...d.players.map((p, n) => {
    const cell = (key, label) => {
      const input = el('input', { value: p[key] || '', ariaLabel: label + ' of player ' + (n + 1), className: key === 'name' && hits(p) ? 'found' : '' });
      input.onchange = () => {
        const v = Draw.clean(input.value);
        if (v === (p[key] || '') || (key === 'name' && !v)) { input.value = p[key] || ''; return; }
        remember(); p[key] = input.value = v; save();
      };
      return el('td', {}, input);
    };
    return el('tr', {}, el('td', { textContent: n + 1 }), cell('name', 'Name'), cell('club', 'Club'));
  }));
  box.append(el('table', { className: 'players' }, el('thead', {}, el('tr', {}, ...['#', 'Name', 'Club'].map(t => el('th', { textContent: t })))), body));
}

function pickWinner(i, box, d, r, m, side, key) {
  remember(); Draw.setWinner(d, r, m, side); save(); renderList();
  const pos = box.scrollLeft, fresh = sheetFor(i);
  box.replaceWith(fresh); fit(); fresh.scrollLeft = pos;
  const again = fresh.querySelector('[data-k="' + key + '"]'); if (again) again.focus({ preventScroll: true });
}
function slotButton(i, box, d, rounds, r, k) {
  const slots = rounds[r], s = slots[k], m = k >> 1, side = k & 1, other = slots[k ^ 1];
  const b = el('button', { className: 'slot', type: 'button', disabled: true });
  if (s.bye) { b.classList.add('bye'); b.textContent = 'BYE'; }
  else if (!s.player) { b.classList.add('empty'); b.textContent = 'Winner of match ' + s.from; }
  else {
    b.append(...playerLabel(s.player)); b.title = s.player.name + (s.player.club ? ', ' + s.player.club : '');
    if (hits(s.player)) b.classList.add('found');
    const w = d.winners[r + '-' + m];
    if (slots.length === 1) b.classList.add('won', 'champion');
    else {
      if (w !== undefined) b.classList.add(w === side ? 'won' : 'lost');
      if (other.player) {
        b.disabled = false;
        b.setAttribute('aria-pressed', w === side);
        b.dataset.k = i + '/' + r + '/' + k;
        b.onclick = () => pickWinner(i, box, d, r, m, side, b.dataset.k);
      }
    }
  }
  return b;
}
function matchesInto(i, box, d, rounds, matches) {
  rounds.slice(0, -1).forEach((slots, r) => {
    const here = matches.filter(m => m.round === r);
    if (here.length) box.append(el('div', { className: 'fixture-round' }, el('h3', { textContent: Draw.roundName(slots.length) }),
      ...here.map(m => el('div', { className: 'match' }, el('span', { className: 'no', textContent: m.no }),
        slotButton(i, box, d, rounds, r, 2 * m.index), el('span', { textContent: 'v' }), slotButton(i, box, d, rounds, r, 2 * m.index + 1)))));
  });
}
function resultsSheet() {
  const names = list => list.flatMap((p, i) => [...(i ? [el('br')] : []), ...playerLabel(p)]);
  const waiting = d => { const { done, total } = Draw.progress(d); return total ? done + ' of ' + plural(total, 'match', 'matches') + ' played' : 'Only one player, no match'; };
  const rows = draws.map(d => {
    const places = Draw.podium(d);
    return el('tr', {}, el('td', { textContent: d.name }), ...(places ? places.map(p => el('td', {}, ...names(p))) : [el('td', { colSpan: 3 }, el('small', { textContent: waiting(d) }))]));
  });
  return el('section', { className: 'sheet' },
    el('p', { className: 'event', textContent: $('title').value }), el('p', { className: 'where', textContent: $('sub').value }),
    el('h2', { textContent: 'Results' }),
    el('table', { className: 'results' }, el('thead', {}, el('tr', {}, ...['Category', '1st', '2nd', '3rd'].map(t => el('th', { textContent: t })))), el('tbody', {}, ...rows)),
    ...(draws.some(d => !isLeague(d)) ? [el('p', { className: 'meta', textContent: 'In a knockout, both losing semi-finalists are listed third.' })] : []));
}

function sheetFor(i) {
  const d = draws[i], n = d.players.length;
  const box = el('section', { className: 'sheet' },
    el('p', { className: 'event', textContent: $('title').value }),
    el('p', { className: 'where', textContent: $('sub').value }),
    el('h2', { textContent: d.name }));
  if (mode === 'players') { playersInto(box, d); return box; }
  if (n < 2) {
    box.append(el('p', { className: 'meta', textContent: '1 player, no match needed' }),
      el('p', { textContent: d.players[0].name + (d.players[0].club ? ' (' + d.players[0].club + ')' : '') }));
    return box;
  }
  if (isLeague(d)) { leagueInto(box, d); return box; }
  const { rounds, matches } = Draw.resolve(d), byes = d.slots.length - n;
  box.append(el('p', { className: 'meta', textContent: n + ' players, ' + matches.length + (matches.length === 1 ? ' match' : ' matches') + (byes ? ', ' + byes + (byes === 1 ? ' bye' : ' byes') : '') }));
  if (mode === 'matches') { matchesInto(i, box, d, rounds, matches); return box; }
  const W = slotWidth(d), GAP = 34, H = 26, TOP = 26, STEP = 32;
  const mid = (r, k) => TOP + STEP * ((k + 0.5) * 2 ** r) , left = r => r * (W + GAP);
  const br = el('div', { className: 'bracket' });
  br.style.width = left(rounds.length - 1) + W + 'px';
  br.style.height = TOP + STEP * d.slots.length + 'px';
  const place = (e, x, y, w, h) => { Object.assign(e.style, { left: x + 'px', top: y + 'px', width: w + 'px' }, h === undefined ? {} : { height: h + 'px' }); br.append(e); };

  rounds.forEach((slots, r) => {
    place(el('div', { className: 'round', textContent: Draw.roundName(slots.length) }), left(r), 0, W);
    slots.forEach((s, k) => {
      const side = k & 1;
      place(slotButton(i, box, d, rounds, r, k), left(r), mid(r, k) - H / 2, W);
      if (slots.length > 1 && !side) {
        const y1 = mid(r, k), y2 = mid(r, k + 1), x = left(r) + W;
        place(el('div', { className: 'wire' }), x, y1, GAP / 2, y2 - y1);
        place(el('div', { className: 'wire out' }), x + GAP / 2, (y1 + y2) / 2, GAP / 2, 0);
        const from = rounds[r + 1][k >> 1].from;
        if (from) place(el('span', { className: 'no', textContent: from }), x + GAP / 2 + 3, (y1 + y2) / 2 - 15, GAP / 2);
      }
    });
  });
  box.append(br);
  return box;
}
const visible = () => current === 'all' ? draws.map((_, i) => i) : current === 'results' ? [] : [current];
function render() {
  const shown = visible().map(i => draws[i]), knockout = shown.some(d => !isLeague(d)), results = current === 'results';
  if (mode === 'matches' && !knockout && !results) mode = 'sheet';
  $('modes').style.visibility = results ? 'hidden' : '';
  document.querySelectorAll('#modes button').forEach(b => {
    b.setAttribute('aria-pressed', b.dataset.mode === mode);
    if (b.dataset.mode === 'matches') b.hidden = !knockout;
  });
  $('reshuffle').hidden = results;
  $('reshuffle').textContent = current === 'all' ? 'Draw all again' : 'Draw again';
  $('undo').disabled = !past.length;
  $('hint').textContent = results ? 'Places appear when every match in a category is decided.'
    : mode === 'players' ? 'Fix a name or club here. The draw stays the same.'
    : knockout ? 'Click a player to mark them as the winner. Click again to undo.'
    : 'Type both scores and the standings update.';
  renderList();
  $('sheets').replaceChildren(...(results ? [resultsSheet()] : visible().map(sheetFor)));
  fit();
}

// On screen, shrink a bracket a little if that saves scrolling sideways.
function fit() {
  document.querySelectorAll('.bracket').forEach(b => {
    const z = (b.parentElement.clientWidth - 42) / parseFloat(b.style.width);
    b.style.zoom = z < 1 && z >= 0.75 ? z : '';
  });
}
window.addEventListener('resize', fit);

// Shrink each bracket to fit one A4 page; very big draws run on.
window.addEventListener('beforeprint', () => document.querySelectorAll('.bracket').forEach(b => {
  b.style.zoom = Math.max(0.5, Math.min(1, 710 / parseFloat(b.style.width), 940 / parseFloat(b.style.height)));
  if (parseFloat(b.style.width) * b.style.zoom > 710) b.style.zoom = 710 / parseFloat(b.style.width);
}));
window.addEventListener('afterprint', fit);
$('print').onclick = () => window.print();
$('printAll').onclick = () => {
  const was = [current, mode];
  current = 'all'; mode = 'sheet'; render();
  window.addEventListener('afterprint', () => { [current, mode] = was; render(); }, { once: true });
  window.print();
};

function sheetName(name, used) {
  const base = name.replace(/[\[\]:*?\/\\]/g, '-').replace(/^'+|'+$/g, '').trim() || 'Draw';
  for (let i = 1; ; i++) {
    const tail = i > 1 ? ' ' + i : '', s = base.slice(0, 31 - tail.length).replace(/'+$/, '').trim() + tail;
    if (!used.has(s.toLowerCase()) && s.toLowerCase() !== 'history') { used.add(s.toLowerCase()); return s; }
  }
}
function leagueWorksheet(ws, d, line) {
  const border = { top: line, bottom: line, left: line, right: line };
  const write = (row, values, bold) => values.forEach((v, i) => {
    const c = ws.getCell(row, i + 1);
    c.value = v; c.border = border; c.font = { bold }; c.alignment = { shrinkToFit: true };
  });
  const width = Math.min(45, Math.max(16, ...d.players.map(p => label(p).length + 3)));
  [7, width, 10, 10, width, 9, 9, 9, 9, 9].forEach((w, i) => { ws.getColumn(i + 1).width = w; });
  let y = 4;
  write(y++, ['#', 'Player', ...STANDINGS.map(([h]) => h)], true);
  Draw.standings(d).forEach((s, i) => write(y++, [i + 1, label(s.player), ...STANDINGS.map(([, k]) => tidy(s[k]))], false));
  y++;
  let no = 0;
  d.rounds.forEach((round, r) => {
    ws.getCell(y, 1).value = 'Round ' + (r + 1) + (round.rest === null ? '' : ' (rests: ' + d.players[round.rest].name + ')');
    ws.getCell(y++, 1).font = { bold: true };
    write(y++, ['Match', 'Player', 'Score', 'Score', 'Player'], true);
    round.matches.forEach(([a, b], m) => {
      const s = Draw.readScore(d.scores[r + '-' + m]) || [null, null];
      write(y++, [++no, label(d.players[a]), s[0], s[1], label(d.players[b])], false);
    });
    y++;
  });
}
const label = p => p.name + seedTag(p) + (p.club ? ' (' + p.club + ')' : '');
function buildWorkbook() {
  const wb = new ExcelJS.Workbook(), used = new Set(), line = { style: 'thin', color: { argb: 'FF444444' } };
  for (const d of draws) {
    const ws = wb.addWorksheet(sheetName(d.name, used), {
      views: [{ showGridLines: false }],
      pageSetup: { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: isLeague(d) || d.slots.length > 64 ? 0 : 1, horizontalCentered: true }
    });
    ws.getCell(1, 1).value = $('title').value || (isLeague(d) ? 'League' : 'Tie sheet'); ws.getCell(1, 1).font = { bold: true, size: 16 };
    ws.getCell(2, 1).value = d.name + ' (' + d.players.length + (d.players.length === 1 ? ' player)' : ' players)'); ws.getCell(2, 1).font = { bold: true, size: 12 };
    ws.getCell(3, 1).value = $('sub').value || null;
    if (isLeague(d) && d.players.length > 1) { leagueWorksheet(ws, d, line); continue; }
    const width = Math.min(45, Math.max(16, ...d.players.map(p => label(p).length + 3)));
    const rounds = d.players.length > 1 ? Draw.resolve(d).rounds : [[{ player: d.players[0] }]];
    const rowOf = (r, k) => 6 + 2 ** (r + 1) * k + 2 ** r - 1;
    rounds.forEach((slots, r) => {
      ws.getColumn(r + 1).width = width;
      const h = ws.getCell(4, r + 1); h.value = d.players.length > 1 ? Draw.roundName(slots.length) : 'No match needed'; h.font = { bold: true, color: { argb: 'FF555555' } };
      slots.forEach((s, k) => {
        const c = ws.getCell(rowOf(r, k), r + 1), upper = slots.length > 1 && !(k & 1);
        c.value = s.bye ? 'BYE' : s.player ? label(s.player) : 'M' + s.from;
        c.alignment = { vertical: 'bottom', shrinkToFit: true };
        c.font = { size: 11, bold: !!s.player && (r > 0 || slots.length === 1 || d.winners[r + '-' + (k >> 1)] === (k & 1)), color: { argb: s.player ? 'FF000000' : 'FF888888' } };
        c.border = Object.assign({ bottom: line }, slots.length > 1 && (k & 1) ? { right: line } : {});
        if (upper) for (let y = rowOf(r, k) + 1; y < rowOf(r, k + 1); y++) ws.getCell(y, r + 1).border = { right: line };
      });
    });
  }
  const decided = draws.map(d => [d.name, Draw.podium(d)]).filter(([, places]) => places);
  if (decided.length) {
    const ws = wb.addWorksheet(sheetName('Results', used), { pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 } });
    ws.addRow(['Category', '1st', '2nd', '3rd']).font = { bold: true };
    decided.forEach(([name, places]) => ws.addRow([name, ...places.map(p => p.map(label).join(', '))]));
    ws.columns.forEach(c => { c.width = 34; });
  }
  return wb;
}
const fileName = () => $('title').value.replace(/[^\p{L}\p{N} _-]/gu, '').trim() || 'tie-sheets';
function download(data, name, type = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet') {
  const url = URL.createObjectURL(new Blob([data], { type }));
  el('a', { href: url, download: name }).click();
  setTimeout(() => URL.revokeObjectURL(url), 10000);
}
$('excel').onclick = async () => {
  try { download(await buildWorkbook().xlsx.writeBuffer(), fileName() + '.xlsx'); }
  catch (err) { alert('Could not make the Excel file: ' + err.message); }
};
function sampleBook() {
  const rows = [['Player Name', 'Club', 'Gender', 'Weight Category', 'Seed']], clubs = ['Everest Club', 'Valley Club', 'Lakeside Club', 'Sunrise Club'];
  for (let i = 1; i <= 24; i++) rows.push(['Player ' + i, clubs[i % 4], i <= 13 ? 'Male' : 'Female', i <= 13 ? '-54 kg' : i <= 19 ? '-46 kg' : '-49 kg', { 1: 1, 2: 2, 14: 1, 15: 2 }[i] || '']);
  const ws = XLSX.utils.aoa_to_sheet(rows); ws['!cols'] = [22, 18, 10, 18, 8].map(wch => ({ wch }));
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'Players');
  return wb;
}
$('template').onclick = () => download(XLSX.write(sampleBook(), { type: 'array', bookType: 'xlsx' }), 'sample-players.xlsx');
$('sample').onclick = () => openBook(sampleBook(), 'sample list');

go('start');
try {
  const s = JSON.parse(localStorage.getItem(KEY));
  if (s && s.draws && s.draws.length) restore(s);
} catch (e) { draws = []; go('start'); $('notice').textContent = 'The tournament saved in this browser could not be opened.'; }
