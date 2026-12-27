'use strict';
const $ = id => document.getElementById(id);
const el = (tag, props, ...kids) => { const e = Object.assign(document.createElement(tag), props); e.append(...kids); return e; };
const KEY = 'tiesheet-v1', ALL = '*all*';
let book = null, table = null, built = null;
let draws = [];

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
    const hidden = i => wb.Workbook && wb.Workbook.Sheets && wb.Workbook.Sheets[i] && wb.Workbook.Sheets[i].Hidden;
    const names = wb.SheetNames.filter((n, i) => !hidden(i) && wb.Sheets[n]['!ref']);
    if (!names.length) throw new Error('This file has no data in it.');
    book = wb;
    $('fileinfo').textContent = 'File: ' + file.name;
    $('sheet').replaceChildren(...names.map(n => new Option(n, n)));
    if (names.length > 1) $('sheet').append(new Option('All sheets together', ALL));
    $('sheetField').hidden = names.length < 2;
    $('setup').hidden = false;
    readSheet();
  } catch (err) {
    $('setup').hidden = true;
    $('error').textContent = 'Could not read “' + file.name + '”. ' + err.message;
  }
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
  $('cats').replaceChildren(...headers.map(h => el('label', {}, el('input', { type: 'checkbox', value: h, checked: g.cats.includes(h) }), ' ' + h)));
  summarise();
}

function summarise() {
  const league = $('format').value === 'league';
  document.querySelectorAll('.league').forEach(e => { e.hidden = !league; });
  $('separateField').hidden = league;
  if (!table.records.length || !$('nameCol').value) {
    built = null; $('summary').textContent = 'No players found on this sheet.'; $('warn').textContent = '';
    $('generate').disabled = true; return;
  }
  built = Draw.buildEntries(table.records, {
    name: JSON.parse($('nameCol').value), club: $('clubCol').value,
    cats: [...$('cats').querySelectorAll('input:checked')].map(i => i.value)
  });
  const cs = built.categories, total = cs.reduce((s, c) => s + c.players.length, 0);
  const list = cs.slice(0, 12).map(c => c.name + ' (' + c.players.length + ')').join(', ');
  $('summary').textContent = total + ' players, ' + cs.length + (cs.length === 1 ? ' tie sheet' : ' tie sheets') +
    (cs.length > 1 ? ': ' + list + (cs.length > 12 ? ', and ' + (cs.length - 12) + ' more' : '') : '');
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
$('nameCol').onchange = $('clubCol').onchange = $('cats').onchange = $('format').onchange = $('legs').onchange = summarise;

const newDraw = (name, players, separate) => ({ name, players, separate, slots: Draw.makeDraw(players, separate), winners: {} });
const newLeague = (name, players, o) => ({
  name, players, format: 'league', legs: o.legs, winPoints: o.winPoints, drawPoints: o.drawPoints,
  rounds: Draw.makeLeague(players, o.legs), scores: {}
});
const isLeague = d => d.format === 'league';
const hasResults = d => Object.keys(isLeague(d) ? d.scores : d.winners).length > 0;
const points = (id, fallback) => { const v = $(id).valueAsNumber; return v >= 0 ? v : fallback; };
const okToReplace = list => !list.some(hasResults) || confirm('This replaces the current draw and the results you entered. Continue?');

$('generate').onclick = () => {
  if (!okToReplace(draws)) return;
  const o = { legs: +$('legs').value, winPoints: points('winPoints', 3), drawPoints: points('drawPoints', 1) };
  draws = built.categories.map(c => $('format').value === 'league'
    ? newLeague(c.name, c.players, o) : newDraw(c.name, c.players, $('separate').checked));
  showResult('all'); save();
  $('result').scrollIntoView({ behavior: 'smooth' });
};
$('reshuffle').onclick = () => {
  const v = $('show').value, idx = v === 'all' ? draws.map((_, i) => i) : [+v];
  if (!okToReplace(idx.map(i => draws[i]))) return;
  idx.forEach(i => {
    const d = draws[i];
    draws[i] = isLeague(d) ? newLeague(d.name, d.players, d) : newDraw(d.name, d.players, d.separate);
  });
  render(); save();
};
function showResult(v) {
  $('result').hidden = !draws.length;
  $('show').replaceChildren(new Option('All tie sheets (' + draws.length + ')', 'all'), ...draws.map((d, i) => new Option(d.name + ' (' + d.players.length + ')', i)));
  $('hint').textContent = draws.some(isLeague)
    ? 'Type both scores and the standings update.'
    : 'Click a player to mark them as the winner. Click again to undo.';
  $('show').value = v; render();
}
$('show').onchange = () => render();
$('title').oninput = () => { document.querySelectorAll('.event').forEach(e => { e.textContent = $('title').value; }); save(); };

function save() {
  try { localStorage.setItem(KEY, JSON.stringify({ title: $('title').value, draws })); } catch (e) { /* storage unavailable */ }
}

const pen = document.createElement('canvas').getContext('2d');
function slotWidth(d) {
  pen.font = '700 13px system-ui, sans-serif';
  const w = Math.max(...d.players.map(p => pen.measureText(p.name + (p.club ? '  ' + p.club : '')).width));
  return Math.min(340, Math.max(160, Math.ceil(w) + 24));
}

const STANDINGS = [['Played', 'played'], ['Won', 'won'], ['Drawn', 'drawn'], ['Lost', 'lost'], ['For', 'scored'], ['Against', 'conceded'], ['Diff', 'diff'], ['Points', 'points']];
const plural = (n, one, many) => n + ' ' + (n === 1 ? one : many);
const tidy = n => Math.round(n * 1000) / 1000;
const playerLabel = p => [p.name, ...(p.club ? [' ', el('small', { textContent: p.club })] : [])];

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
      inputs.forEach(input => {
        input.oninput = () => {
          const v = inputs.map(x => x.value);
          if (v.some(Boolean)) d.scores[key] = v; else delete d.scores[key];
          save();
          const fresh = standingsTable(d); table.replaceWith(fresh); table = fresh;
        };
      });
      card.append(el('div', { className: 'fixture' }, el('span', { className: 'no', textContent: ++no }),
        el('span', { className: 'home' }, ...playerLabel(a)), inputs[0], '–', inputs[1], el('span', {}, ...playerLabel(b))));
    });
    if (round.rest !== null) card.append(el('p', { className: 'meta', textContent: 'Rests: ' + d.players[round.rest].name }));
    list.append(card);
  });
  box.append(list);
}

function sheetFor(i) {
  const d = draws[i], n = d.players.length;
  const box = el('section', { className: 'sheet' },
    el('p', { className: 'event', textContent: $('title').value }),
    el('h2', { textContent: d.name }));
  if (n < 2) {
    box.append(el('p', { className: 'meta', textContent: '1 player, no match needed' }),
      el('p', { textContent: d.players[0].name + (d.players[0].club ? ' (' + d.players[0].club + ')' : '') }));
    return box;
  }
  if (isLeague(d)) { leagueInto(box, d); return box; }
  const { rounds, matches } = Draw.resolve(d), byes = d.slots.length - n;
  box.append(el('p', { className: 'meta', textContent: n + ' players, ' + matches.length + (matches.length === 1 ? ' match' : ' matches') + (byes ? ', ' + byes + (byes === 1 ? ' bye' : ' byes') : '') }));
  const W = slotWidth(d), GAP = 28, H = 24, TOP = 26, STEP = 30;
  const mid = (r, k) => TOP + STEP * ((k + 0.5) * 2 ** r) , left = r => r * (W + GAP);
  const br = el('div', { className: 'bracket' });
  br.style.width = left(rounds.length - 1) + W + 'px';
  br.style.height = TOP + STEP * d.slots.length + 'px';
  const place = (e, x, y, w, h) => { Object.assign(e.style, { left: x + 'px', top: y + 'px', width: w + 'px' }, h === undefined ? {} : { height: h + 'px' }); br.append(e); };

  rounds.forEach((slots, r) => {
    place(el('div', { className: 'round', textContent: Draw.roundName(slots.length) }), left(r), 0, W);
    slots.forEach((s, k) => {
      const b = el('button', { className: 'slot', type: 'button', disabled: true });
      const m = k >> 1, side = k & 1, other = slots[k ^ 1];
      if (s.bye) { b.classList.add('bye'); b.textContent = 'BYE'; }
      else if (!s.player) { b.classList.add('empty'); b.textContent = 'Winner of match ' + s.from; }
      else {
        b.append(s.player.name); b.title = s.player.name;
        if (s.player.club) { b.append(' ', el('small', { textContent: s.player.club })); b.title += ', ' + s.player.club; }
        const w = d.winners[r + '-' + m];
        if (w !== undefined) b.classList.add(w === side ? 'won' : 'lost');
        if (slots.length === 1) b.classList.add('won');
        else if (other.player) {
          b.disabled = false;
          b.setAttribute('aria-pressed', w === side);
          b.dataset.k = i + '/' + r + '/' + k;
          b.onclick = () => {
            Draw.setWinner(d, r, m, side); save();
            const pos = box.scrollLeft, fresh = sheetFor(i);
            box.replaceWith(fresh); fresh.scrollLeft = pos;
            const again = fresh.querySelector('[data-k="' + b.dataset.k + '"]'); if (again) again.focus({ preventScroll: true });
          };
        }
      }
      place(b, left(r), mid(r, k) - H / 2, W);
      if (slots.length > 1 && !side) {
        const y1 = mid(r, k), y2 = mid(r, k + 1), x = left(r) + W;
        place(el('div', { className: 'wire' }), x, y1, GAP / 2, y2 - y1);
        place(el('div', { className: 'wire out' }), x + GAP / 2, (y1 + y2) / 2, GAP / 2, 0);
      }
    });
  });
  box.append(br);
  return box;
}
const visible = () => $('show').value === 'all' ? draws.map((_, i) => i) : [+$('show').value];
function render() { $('sheets').replaceChildren(...visible().map(sheetFor)); }

// Shrink each bracket to fit one A4 page; very big draws run on.
window.addEventListener('beforeprint', () => document.querySelectorAll('.bracket').forEach(b => {
  b.style.zoom = Math.max(0.5, Math.min(1, 710 / parseFloat(b.style.width), 940 / parseFloat(b.style.height)));
  if (parseFloat(b.style.width) * b.style.zoom > 710) b.style.zoom = 710 / parseFloat(b.style.width);
}));
window.addEventListener('afterprint', () => document.querySelectorAll('.bracket').forEach(b => { b.style.zoom = ''; }));
$('print').onclick = () => window.print();

function sheetName(name, used) {
  const base = name.replace(/[\[\]:*?\/\\]/g, '-').replace(/^'+|'+$/g, '').trim() || 'Draw';
  for (let i = 1; ; i++) {
    const tail = i > 1 ? ' ' + i : '', s = base.slice(0, 31 - tail.length).replace(/'+$/, '').trim() + tail;
    if (!used.has(s.toLowerCase()) && s.toLowerCase() !== 'history') { used.add(s.toLowerCase()); return s; }
  }
}
function leagueWorksheet(ws, d, label, line) {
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
function buildWorkbook() {
  const wb = new ExcelJS.Workbook(), used = new Set(), line = { style: 'thin', color: { argb: 'FF444444' } };
  for (const d of draws) {
    const ws = wb.addWorksheet(sheetName(d.name, used), {
      views: [{ showGridLines: false }],
      pageSetup: { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: isLeague(d) || d.slots.length > 64 ? 0 : 1, horizontalCentered: true }
    });
    ws.getCell(1, 1).value = $('title').value || (isLeague(d) ? 'League' : 'Tie sheet'); ws.getCell(1, 1).font = { bold: true, size: 16 };
    ws.getCell(2, 1).value = d.name + ' (' + d.players.length + (d.players.length === 1 ? ' player)' : ' players)'); ws.getCell(2, 1).font = { bold: true, size: 12 };
    const label = p => p.name + (p.club ? ' (' + p.club + ')' : '');
    if (isLeague(d) && d.players.length > 1) { leagueWorksheet(ws, d, label, line); continue; }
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
  return wb;
}
function download(data, name) {
  const url = URL.createObjectURL(new Blob([data], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
  el('a', { href: url, download: name }).click();
  setTimeout(() => URL.revokeObjectURL(url), 10000);
}
$('excel').onclick = async () => {
  try { download(await buildWorkbook().xlsx.writeBuffer(), ($('title').value.replace(/[^\p{L}\p{N} _-]/gu, '').trim() || 'tie-sheets') + '.xlsx'); }
  catch (err) { alert('Could not make the Excel file: ' + err.message); }
};
$('template').onclick = () => {
  const rows = [['Player Name', 'Club', 'Gender', 'Weight Category']], clubs = ['Everest Club', 'Valley Club', 'Lakeside Club', 'Sunrise Club'];
  for (let i = 1; i <= 24; i++) rows.push(['Player ' + i, clubs[i % 4], i <= 13 ? 'Male' : 'Female', i <= 13 ? '-54 kg' : i <= 19 ? '-46 kg' : '-49 kg']);
  const ws = XLSX.utils.aoa_to_sheet(rows); ws['!cols'] = [22, 18, 10, 18].map(wch => ({ wch }));
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'Players');
  download(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }), 'sample-players.xlsx');
};

try {
  const s = JSON.parse(localStorage.getItem(KEY));
  if (s && s.draws.length) { $('title').value = s.title; draws = s.draws; showResult('all'); }
} catch (e) { draws = []; }
