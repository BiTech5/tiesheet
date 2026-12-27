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
// Changing a result clears the later ones that depended on it.
const d = { slots: [1, 2, 3, 4].map(i => ({ name: 'P' + i })), winners: {} };
D.setWinner(d, 0, 0, 0); D.setWinner(d, 0, 1, 1); D.setWinner(d, 1, 0, 0);
assert.equal(D.resolve(d).rounds[2][0].player.name, 'P1');
D.setWinner(d, 0, 0, 1);
assert.equal(D.resolve(d).rounds[2][0].player, null);
let g = [['City Open 2026'], [], ['S.N.', 'Player Name', 'Club', 'Gender', 'Weight'], [1, ' Asha  Rai', 'A', 'F', '-46'], [], [2, '', 'B', 'F', '-46'], [3, 'Asha Rai', 'a', 'F', '-46'], [4, 'Bo', 'B', 'M', '-50'], [5, 'Cy', 'B', 'M', '-50'], [6, 'Di', 'B', 'M', '-50']];
assert.equal(D.findHeader(g), 2);
let t = D.toRecords(g, 2), c = D.guessColumns(t.headers, t.records);
assert.deepEqual(c, { name: ['Player Name'], club: 'Club', cats: ['Gender', 'Weight'] });
let e = D.buildEntries(t.records, c);
assert.deepEqual([e.categories.length, e.skipped, e.duplicates.length], [2, 1, 1]);
g = [['Ram'], ['Sita'], ['Hari']]; assert.equal(D.findHeader(g), -1);
t = D.toRecords(g, -1); assert.equal(D.buildEntries(t.records, D.guessColumns(t.headers, t.records)).categories[0].players.length, 3);
t = D.toRecords([['First Name', 'Last Name', 'Team Name'], ['A', 'B', 'X']], 0);
assert.deepEqual(D.guessColumns(t.headers, t.records).name, ['First Name', 'Last Name']);
t = D.toRecords([['Team Name'], ['X'], ['Y']], 0); assert.deepEqual(D.guessColumns(t.headers, t.records).name, ['Team Name']);
console.log('all tests passed');
