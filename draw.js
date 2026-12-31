(function (root) {
  'use strict';

  function randInt(n) { // unbiased 0..n-1
    const limit = Math.floor(0x100000000 / n) * n, buf = new Uint32Array(1);
    do crypto.getRandomValues(buf); while (buf[0] >= limit);
    return buf[0] % n;
  }
  function shuffle(list) {
    const a = list.slice();
    for (let i = a.length - 1; i > 0; i--) {
      const j = randInt(i + 1);
      [a[i], a[j]] = [a[j], a[i]];
    }
    return a;
  }

  /* Returns first-round slots (length = power of two); null = BYE.
     Players are dealt alternately into the two halves, then quarters, and so on.
     Dealing club by club puts clubmates as far apart as the numbers allow, and
     the same halving spreads byes evenly, so there is never a BYE v BYE. */
  function makeDraw(players, separateClubs) {
    if (players.length < 2) return players.slice();
    let size = 2;
    while (size < players.length) size *= 2;
    if (players.some(p => p.seed)) return seededDraw(players, separateClubs, size);

    let order = shuffle(players);
    if (separateClubs) {
      const groups = new Map();
      order.forEach((p, i) => {
        const key = p.club ? 'c:' + p.club.toLowerCase() : 'none:' + i;
        if (!groups.has(key)) groups.set(key, []);
        groups.get(key).push(p);
      });
      order = shuffle([...groups.values()]).flat();
    }
    const fill = (list, slots) => {
      if (slots === 1) return [list.length ? list[0] : null];
      const a = list.filter((_, i) => i % 2 === 0), b = list.filter((_, i) => i % 2 === 1);
      // A bye goes on the lower line; otherwise the sides are random.
      const swap = slots === 2 && !b.length ? false : randInt(2) === 1;
      const x = fill(a, slots / 2), y = fill(b, slots / 2);
      return swap ? y.concat(x) : x.concat(y);
    };
    return fill(order, size);
  }

  /* Standard seeding: 1 and 2 can only meet in the final, 1-4 in the semi-finals, and so on,
     and byes go to the highest places first. Everyone else is drawn at random into the rest. */
  function seededDraw(players, separateClubs, size) {
    let lines = [1];
    while (lines.length < size) lines = lines.flatMap((l, i) => i % 2 ? [lines.length * 2 + 1 - l, l] : [l, lines.length * 2 + 1 - l]);
    const seeds = shuffle(players.filter(p => p.seed)).sort((a, b) => a.seed - b.seed);
    const slots = lines.map(l => seeds[l - 1] || null);
    const open = lines.map((l, i) => i).filter(i => lines[i] > seeds.length && lines[i] <= players.length);
    const rest = shuffle(players.filter(p => !p.seed)), club = p => p && p.club ? p.club.toLowerCase() : '';
    if (!separateClubs) { shuffle(open).forEach((at, i) => { slots[at] = rest[i]; }); return slots; }

    // Biggest clubs first, each player going as far from clubmates as possible.
    const count = {}, homes = {};
    players.forEach(p => { const c = club(p); if (c) count[c] = (count[c] || 0) + 1; });
    slots.forEach((p, i) => { if (club(p)) (homes[club(p)] = homes[club(p)] || []).push(i); });
    const order = shuffle(Object.keys(count)).sort((a, b) => count[b] - count[a]);
    const clash = (a, b) => { let meet = 0; while (a !== b) { a >>= 1; b >>= 1; meet++; } return size ** 2 / 4 ** meet; };
    for (const p of [...order.flatMap(c => rest.filter(q => club(q) === c)), ...rest.filter(q => !club(q))]) {
      const mates = homes[club(p)] || [];
      let best = Infinity, pick = 0;
      shuffle(open.map((_, i) => i)).forEach(i => {
        const cost = mates.reduce((s, m) => s + clash(m, open[i]), 0);
        if (cost < best) { best = cost; pick = i; }
      });
      const at = open.splice(pick, 1)[0];
      slots[at] = p;
      if (club(p)) (homes[club(p)] = mates).push(at);
    }
    // Swap away any first-round clubmate match that is left, where a swap exists.
    const same = (a, b) => !!club(a) && club(a) === club(b);
    for (let i = 0; i < size; i++) {
      if (!slots[i] || slots[i].seed || !same(slots[i], slots[i ^ 1])) continue;
      const j = shuffle(slots.map((_, k) => k)).find(k => slots[k] && !slots[k].seed && (k >> 1) !== (i >> 1) &&
        !same(slots[k], slots[i ^ 1]) && !same(slots[i], slots[k ^ 1]));
      if (j !== undefined) [slots[i], slots[j]] = [slots[j], slots[i]];
    }
    return slots;
  }

  /* rounds[r][i] = {player, bye, from}; from = number of the match feeding it.
     winners: {"round-match": 0|1} as clicked by the user. */
  function resolve(draw) {
    const rounds = [draw.slots.map(p => ({ player: p, bye: !p }))], matches = [];
    let no = 0;
    while (rounds[rounds.length - 1].length > 1) {
      const r = rounds.length - 1, cur = rounds[r], next = [];
      for (let m = 0; m < cur.length / 2; m++) {
        const a = cur[2 * m], b = cur[2 * m + 1];
        if (a.bye || b.bye) { next.push({ player: (a.bye ? b : a).player }); continue; }
        const w = draw.winners[r + '-' + m];
        matches.push({ no: ++no, round: r, index: m });
        next.push({ player: w === undefined ? null : [a, b][w].player, from: no });
      }
      rounds.push(next);
    }
    return { rounds, matches };
  }

  // Set, change or (same side again) undo a winner; later results it affects are cleared.
  function setWinner(draw, r, m, side) {
    const key = r + '-' + m, undo = draw.winners[key] === side;
    const last = Math.log2(draw.slots.length);
    for (let rr = r + 1, mm = m >> 1; rr < last; rr++, mm >>= 1) delete draw.winners[rr + '-' + mm];
    if (undo) delete draw.winners[key]; else draw.winners[key] = side;
  }

  /* Everyone plays everyone, using the circle method: the first place stays put and the rest rotate.
     Matches hold indexes into players; rest = the player sitting out when the number is odd. */
  function makeLeague(players, legs) {
    const ring = shuffle(players.map((_, i) => i)), rounds = [];
    if (ring.length < 2) return rounds;
    if (ring.length % 2) ring.push(null);
    const n = ring.length;
    for (let r = 0; r < n - 1; r++) {
      const round = { matches: [], rest: null };
      for (let i = 0; i < n / 2; i++) {
        const a = ring[i], b = ring[n - 1 - i];
        if (a === null || b === null) round.rest = a === null ? b : a;
        else round.matches.push((i ? i : r) % 2 ? [b, a] : [a, b]);
      }
      rounds.push(round);
      ring.splice(1, 0, ring.pop());
    }
    if (legs === 2) rounds.push(...rounds.map(r => ({ rest: r.rest, matches: r.matches.map(([a, b]) => [b, a]) })));
    return rounds;
  }

  // scores: {"round-match": [text, text]} as typed; null until both sides are valid.
  function readScore(pair) {
    if (!pair || pair.some(v => String(v).trim() === '')) return null;
    const s = pair.map(Number);
    return s.every(v => Number.isFinite(v) && v >= 0) ? s : null;
  }
  function standings(league) {
    const rows = league.players.map(player => ({ player, played: 0, won: 0, drawn: 0, lost: 0, scored: 0, conceded: 0, diff: 0, points: 0 }));
    league.rounds.forEach((round, r) => round.matches.forEach((pair, m) => {
      const s = readScore(league.scores[r + '-' + m]);
      if (!s) return;
      pair.forEach((p, side) => {
        const row = rows[p], us = s[side], them = s[1 - side];
        row.played++; row.scored += us; row.conceded += them;
        if (us > them) { row.won++; row.points += league.winPoints; }
        else if (us === them) { row.drawn++; row.points += league.drawPoints; }
        else row.lost++;
      });
    }));
    rows.forEach(r => { r.diff = r.scored - r.conceded; });
    return rows.sort((a, b) => b.points - a.points || b.diff - a.diff || b.scored - a.scored ||
      a.player.name.localeCompare(b.player.name, undefined, { numeric: true }));
  }

  function progress(d) {
    if (d.format === 'league') return {
      total: d.rounds.reduce((s, r) => s + r.matches.length, 0),
      done: d.rounds.reduce((s, r, i) => s + r.matches.filter((_, m) => readScore(d.scores[i + '-' + m])).length, 0)
    };
    if (d.slots.length < 2) return { total: 0, done: 0 };
    const { matches } = resolve(d);
    return { total: matches.length, done: matches.filter(m => d.winners[m.round + '-' + m.index] !== undefined).length };
  }
  // [[first], [second], [third, ...]] once every match is decided, otherwise null.
  function podium(d) {
    const { total, done } = progress(d);
    if (!total || done < total) return null;
    if (d.format === 'league') {
      const rows = standings(d), places = [[], [], []];
      const level = (a, b) => a.points === b.points && a.diff === b.diff && a.scored === b.scored;
      rows.forEach(r => { const place = rows.findIndex(x => level(x, r)); if (place < 3) places[place].push(r.player); });
      return places;
    }
    const { rounds } = resolve(d), last = rounds.length - 1;
    const losers = r => r < 0 ? [] : rounds[r].filter((s, k) => !s.bye && !rounds[r][k ^ 1].bye && d.winners[r + '-' + (k >> 1)] !== (k & 1)).map(s => s.player);
    return [[rounds[last][0].player], losers(last - 1), losers(last - 2)];
  }

  function roundName(slotsInRound) {
    return { 1: 'Winner', 2: 'Final', 4: 'Semi-final', 8: 'Quarter-final' }[slotsInRound] || 'Round of ' + slotsInRound;
  }

  const clean = v => String(v == null ? '' : v).replace(/\s+/g, ' ').trim();
  const PERSON = /^(full ?|player'?s? ?|athlete'?s? ?|participant'?s? ?|competitor'?s? ?|student'?s? ?|fighter'?s? ?)?name\b|^(player|athlete|participant|competitor|student|fighter)s?\b/i;
  const NOT_PERSON = /father|mother|guardian|coach|club|team|school|\b(id|no|number|age|weight)\b/i;
  const CLUB = /club|team|school|academy|dojo|dojang|district|state|province|country|college|institut|organi[sz]ation|affiliation/i;

  function isHeader(row) {
    const c = row.map(clean);
    return c.filter(Boolean).length > 0 &&
      c.some(x => x.length < 40 && ((PERSON.test(x) && !NOT_PERSON.test(x)) || /^(first|last|sur) ?name|^(club|team|school)( name)?$/i.test(x)));
  }
  function findHeader(grid) { // -1 = no header row
    for (let i = 0; i < Math.min(15, grid.length); i++) if (isHeader(grid[i])) return i;
    return -1;
  }
  function toRecords(grid, headerRow) {
    const width = grid.reduce((w, r) => Math.max(w, r.length), 0), headers = [], seen = {};
    for (let c = 0; c < width; c++) {
      let h = headerRow >= 0 ? clean(grid[headerRow][c]) : '';
      if (!h) {
        if (!grid.slice(headerRow + 1).some(r => clean(r[c]))) { headers.push(null); continue; }
        h = 'Column ' + (c + 1);
      }
      seen[h] = (seen[h] || 0) + 1;
      headers.push(seen[h] > 1 ? h + ' (' + seen[h] + ')' : h);
    }
    const records = grid.slice(headerRow + 1).map(r => {
      const o = Object.create(null);
      headers.forEach((h, c) => { if (h) o[h] = clean(r[c]); });
      return o;
    }).filter(o => Object.values(o).some(Boolean));
    return { headers: headers.filter(Boolean), records };
  }
  function guessColumns(headers, records) {
    const first = headers.find(h => /^first ?name/i.test(h)), last = headers.find(h => /^(last ?|sur ?)name/i.test(h));
    let name = first && last ? [first, last]
      : [headers.find(h => PERSON.test(h) && !NOT_PERSON.test(h))].filter(Boolean);
    let club = headers.find(h => CLUB.test(h)) || '';
    if (!name.length && club) { name = [club]; club = ''; }
    if (!name.length) { // no usable headings: first column that is mostly text
      const h = headers.find(h => records.filter(r => /\p{L}/u.test(r[h])).length > records.length / 2) || headers[0];
      if (h) name = [h];
    }
    const seed = headers.find(h => /^seed(ing|ed)?( ?(no|number|#))?\.?$/i.test(h)) || '';
    const few = h => new Set(records.map(r => r[h])).size <= records.length / 3;
    const cats = headers.filter(h => !name.includes(h) && h !== club && h !== seed &&
      (/categor|division|event|gender|^sex$|class|age ?group|weight ?group|^group$|^sheet$/i.test(h) || (/weight|age|belt/i.test(h) && few(h))));
    return { name, club, seed, cats };
  }
  function buildEntries(records, cols) {
    const byCat = new Map(), seen = new Set(), duplicates = [];
    let skipped = 0;
    for (const r of records) {
      const name = cols.name.map(h => r[h]).filter(Boolean).join(' ');
      if (!name) { skipped++; continue; }
      const club = cols.club ? r[cols.club] || '' : '';
      const seed = cols.seed && /^\d+$/.test(r[cols.seed]) ? +r[cols.seed] : 0;
      const cat = cols.cats.map(h => r[h]).filter(Boolean).join(' · ') || (cols.cats.length ? 'No category' : 'Draw');
      const key = cat.toLowerCase();
      if (!byCat.has(key)) byCat.set(key, { name: cat, players: [] });
      byCat.get(key).players.push(seed ? { name, club, seed } : { name, club });
      const id = JSON.stringify([key, name.toLowerCase(), club.toLowerCase()]);
      if (seen.has(id)) duplicates.push(name + ' (' + cat + ')');
      seen.add(id);
    }
    const categories = [...byCat.values()].sort((a, b) => a.name.localeCompare(b.name, undefined, { numeric: true }));
    return { categories, skipped, duplicates };
  }

  const api = { makeDraw, resolve, setWinner, makeLeague, readScore, standings, progress, podium, roundName, findHeader, toRecords, guessColumns, buildEntries, clean };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.Draw = api;
})(this);
