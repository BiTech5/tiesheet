const assert = require('assert'), D = require('./draw.js');
for (let n = 2; n <= 130; n++) for (let t = 0; t < 30; t++) {
  const clubs = 1 + (t % 9);
  const ps = Array.from({ length: n }, (_, i) => ({ name: 'P' + i, club: 'C' + Math.floor(Math.random() ** 2 * clubs) }));
  const s = D.makeDraw(ps, true), M = s.length / 2;
  assert.equal(new Set(s.filter(Boolean)).size, n);
  assert.equal(s.filter(Boolean).length, n);
  const count = {}; ps.forEach(p => count[p.club] = (count[p.club] || 0) + 1);
  for (let m = 0; m < M; m++) {
    const a = s[2 * m], b = s[2 * m + 1];
    assert(a, 'bye v bye / bye on top');
    if (b && a.club === b.club) assert(count[a.club] > M, 'avoidable clubmate match');
  }
  assert.equal(D.resolve({ slots: s, winners: {} }).matches.length, n - 1);
}
// Opponents are uniform when club separation is off, and also when all clubs differ.
for (const sep of [false, true]) {
  const c = {}, N = 30000, ps = [0, 1, 2, 3, 4].map(i => ({ name: '' + i, club: 'k' + i }));
  for (let t = 0; t < N; t++) { const s = D.makeDraw(ps, sep); for (let m = 0; m < 8; m += 2) if (!s[m + 1]) c[s[m].name] = (c[s[m].name] || 0) + 1; }
  for (const k in c) assert(Math.abs(c[k] / N - 0.6) < 0.02, 'bye odds uneven ' + JSON.stringify(c));
}
// League: every pair meets once per leg, nobody plays twice in a round, rests are shared evenly.
for (let n = 2; n <= 25; n++) for (const legs of [1, 2]) {
  const ps = Array.from({ length: n }, (_, i) => ({ name: 'P' + i })), rounds = D.makeLeague(ps, legs), met = {}, rests = {};
  assert.equal(rounds.length, (n % 2 ? n : n - 1) * legs);
  for (const r of rounds) {
    const busy = r.matches.flat().concat(r.rest === null ? [] : [r.rest]);
    assert.equal(busy.length, n); assert.equal(new Set(busy).size, n);
    if (r.rest !== null) rests[r.rest] = (rests[r.rest] || 0) + 1;
    r.matches.forEach(p => { const k = p.join('v'); met[k] = (met[k] || 0) + 1; });
  }
  for (let a = 0; a < n; a++) for (let b = a + 1; b < n; b++) {
    const ab = met[a + 'v' + b] || 0, ba = met[b + 'v' + a] || 0;
    assert.equal(ab + ba, legs); if (legs === 2) assert.equal(ab, 1);
  }
  if (n % 2) for (let i = 0; i < n; i++) assert.equal(rests[i], legs);
}
assert.deepEqual(D.makeLeague([{ name: 'A' }], 1), []);
{
  const l = { players: ['A', 'B', 'C'].map(name => ({ name })), winPoints: 3, drawPoints: 1,
    rounds: [{ matches: [[0, 1]], rest: 2 }, { matches: [[1, 2]], rest: 0 }, { matches: [[2, 0]], rest: 1 }],
    scores: { '0-0': ['0', '2'], '1-0': ['1', '1'], '2-0': ['3', ''] } };
  assert.deepEqual(D.standings(l).map(s => [s.player.name, s.played, s.points, s.diff]), [['B', 2, 4, 2], ['C', 1, 1, 0], ['A', 1, 0, -2]]);
  assert.equal(D.readScore(['-1', '2']), null);
}
// Changing a result clears the later ones that depended on it.
const d = { slots: [1, 2, 3, 4].map(i => ({ name: 'P' + i })), winners: {} };
D.setWinner(d, 0, 0, 0); D.setWinner(d, 0, 1, 1); D.setWinner(d, 1, 0, 0);
assert.equal(D.resolve(d).rounds[2][0].player.name, 'P1');
D.setWinner(d, 0, 0, 1);
assert.equal(D.resolve(d).rounds[2][0].player, null);
let g = [['City Open 2026'], [], ['S.N.', 'Player Name', 'Club', 'Gender', 'Weight'], [1, ' Asha  Rai', 'A', 'F', '-46'], [], [2, '', 'B', 'F', '-46'], [3, 'Asha Rai', 'a', 'F', '-46'], [4, 'Bo', 'B', 'M', '-50'], [5, 'Cy', 'B', 'M', '-50'], [6, 'Di', 'B', 'M', '-50']];
assert.equal(D.findHeader(g), 2);
let t = D.toRecords(g, 2), c = D.guessColumns(t.headers, t.records);
assert.deepEqual(c, { name: ['Player Name'], club: 'Club', seed: '', cats: ['Gender', 'Weight'] });
let e = D.buildEntries(t.records, c);
assert.deepEqual([e.categories.length, e.skipped, e.duplicates.length], [2, 1, 1]);
g = [['Ram'], ['Sita'], ['Hari']]; assert.equal(D.findHeader(g), -1);
t = D.toRecords(g, -1); assert.equal(D.buildEntries(t.records, D.guessColumns(t.headers, t.records)).categories[0].players.length, 3);
t = D.toRecords([['First Name', 'Last Name', 'Team Name'], ['A', 'B', 'X']], 0);
assert.deepEqual(D.guessColumns(t.headers, t.records).name, ['First Name', 'Last Name']);
t = D.toRecords([['Team Name'], ['X'], ['Y']], 0); assert.deepEqual(D.guessColumns(t.headers, t.records).name, ['Team Name']);
// Seeded draws: everyone placed once, seeds kept apart, byes to the top seeds, clubmates apart in round one.
for (let n = 2; n <= 70; n++) for (let t = 0; t < 30; t++) {
  const k = 1 + t % Math.min(n, 8);
  const ps = Array.from({ length: n }, (_, i) => Object.assign({ name: 'P' + i, club: 'C' + (t % 2 ? i % 5 : Math.floor(Math.random() ** 2 * 6)) }, i < k ? { seed: (i + 1) * 2 } : {}));
  const s = D.makeDraw(ps, t % 3 !== 0), M = s.length / 2, at = ps.map(p => s.indexOf(p));
  assert.equal(new Set(s.filter(Boolean)).size, n); assert.equal(s.filter(Boolean).length, n);
  for (let m = 0; m < M; m++) assert(s[2 * m] || s[2 * m + 1], 'bye v bye');
  for (let group = 2; group <= k; group *= 2) {
    const part = s.length / group;
    assert.equal(new Set(at.slice(0, group).map(x => Math.floor(x / part))).size, group, 'seeds meet too early');
  }
  for (let i = 0; i < Math.min(k, s.length - n); i++) assert.equal(s[at[i] ^ 1], null, 'seed ' + (i + 1) + ' should have a bye');
  if (t % 3 !== 0 && t % 2 && n >= 10) for (let m = 0; m < M; m++) { const a = s[2 * m], b = s[2 * m + 1]; assert(!a || !b || a.club !== b.club, 'clubmates meet'); }
}
{ // Progress and final places.
  const [A, B, C] = ['A', 'B', 'C'].map(name => ({ name }));
  const k = { players: [A, B, C], slots: [A, null, B, C], winners: { '0-1': 0 } };
  assert.deepEqual(D.progress(k), { total: 2, done: 1 }); assert.equal(D.podium(k), null);
  D.setWinner(k, 1, 0, 1); assert.deepEqual(D.podium(k), [[B], [A], [C]]);
  const l = { format: 'league', players: [A, B, C], winPoints: 3, drawPoints: 1, rounds: [{ matches: [[0, 1]] }, { matches: [[1, 2]] }, { matches: [[0, 2]] }], scores: { '0-0': ['1', '1'], '1-0': ['2', '0'] } };
  assert.equal(D.podium(l), null); l.scores['2-0'] = ['2', '0'];
  assert.deepEqual(D.podium(l), [[A, B], [], [C]]);
  const g = D.guessColumns(['Name', 'Club', 'Seed', 'Gender'], [{ Name: 'A', Club: 'X', Seed: '1', Gender: 'M' }]);
  assert.equal(g.seed, 'Seed'); assert.deepEqual(g.cats, ['Gender']);
  const e = D.buildEntries([{ n: 'A', s: '2' }, { n: 'B', s: 'x' }], { name: ['n'], club: '', seed: 's', cats: [] });
  assert.deepEqual(e.categories[0].players, [{ name: 'A', club: '', seed: 2 }, { name: 'B', club: '' }]);
}
console.log('all tests passed');
