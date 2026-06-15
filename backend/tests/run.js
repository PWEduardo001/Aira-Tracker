// Zero-dependency integration tests. Boots the real app handler against an
// in-memory database and exercises the HTTP API with the built-in fetch.
//
// Run: npm test   (from the backend directory)

// Configure the environment BEFORE importing app modules (config reads env at
// import time), so we use a throwaway in-memory database.
process.env.DB_PATH = ':memory:';
process.env.NODE_ENV = 'test';
process.env.LOG_REQUESTS = 'false';
process.env.REQUIRE_AUTH = 'false';
process.env.DEMO_TOKEN = 'test-token';

import http from 'node:http';

// ---- tiny test framework -------------------------------------------------
let passed = 0;
let failed = 0;
const failures = [];

function assert(cond, msg) {
  if (cond) {
    passed += 1;
  } else {
    failed += 1;
    failures.push(msg);
    // eslint-disable-next-line no-console
    console.error('  ✗ ' + msg);
  }
}
const eq = (a, b, msg) => assert(JSON.stringify(a) === JSON.stringify(b), `${msg} (expected ${JSON.stringify(b)}, got ${JSON.stringify(a)})`);

async function section(name, fn) {
  // eslint-disable-next-line no-console
  console.log('\n• ' + name);
  await fn();
}

// ---- boot --------------------------------------------------------------
const { seed } = await import('../src/db/seed.js');
const { createHandler } = await import('../src/app.js');

seed();
const server = http.createServer(createHandler());
await new Promise((res) => server.listen(0, '127.0.0.1', res));
const PORT = server.address().port;
const BASE = `http://127.0.0.1:${PORT}`;

async function api(method, path, body, headers = {}) {
  const res = await fetch(BASE + path, {
    method,
    headers: { ...(body !== undefined ? { 'Content-Type': 'application/json' } : {}), ...headers },
    body: body !== undefined ? JSON.stringify(body) : undefined,
  });
  const text = await res.text();
  let json = null;
  try { json = text ? JSON.parse(text) : null; } catch { json = text; }
  return { status: res.status, json };
}

// ---- tests -------------------------------------------------------------
try {
  await section('meta', async () => {
    const h = await api('GET', '/api/health');
    eq(h.status, 200, 'health status');
    eq(h.json.status, 'ok', 'health body');

    const me = await api('GET', '/api/me');
    eq(me.status, 200, 'me status');
    eq(me.json.data.name, 'Justin', 'me name');
  });

  await section('seeded resources', async () => {
    const goals = await api('GET', '/api/goals');
    eq(goals.json.data.length, 3, 'goal count');
    const g1 = goals.json.data.find((g) => g.id === 'g-1');
    assert(g1 && g1.fear && g1.fear.replacement.includes('appointment'), 'goal fear assembled');
    assert(g1.deadlinePretty && /\d{4}/.test(g1.deadlinePretty), 'goal deadlinePretty');

    const identities = await api('GET', '/api/identities');
    eq(identities.json.data.length, 3, 'identity count');
    assert(identities.json.data[0].color && identities.json.data[0].color.name, 'identity color json parsed');

    const victories = await api('GET', '/api/victories');
    eq(victories.json.data.length, 12, 'victory count');
  });

  await section('cycle progress (relative dates)', async () => {
    const cycles = await api('GET', '/api/cycles');
    const c = cycles.json.data[0];
    eq(c.daysIn, 61, 'cycle daysIn');
    eq(c.daysLeft, 26, 'cycle daysLeft');
    eq(c.progress, 70, 'cycle progress');
  });

  await section('bootstrap (legacy shape)', async () => {
    const b = await api('GET', '/api/bootstrap');
    const d = b.json;
    eq(d.GOALS.length, 3, 'bootstrap GOALS');
    eq(d.IDENTITIES.length, 3, 'bootstrap IDENTITIES');
    eq(d.TOP_PASSIONS, [0, 4, 5], 'bootstrap TOP_PASSIONS');
    eq(d.ACTIONS.map((a) => a.date), ['Today', 'Today', 'Today', 'Tomorrow'], 'bootstrap action date words');
    assert(d.GOALS[0].deadline.includes(','), 'bootstrap pretty deadline');
    assert(d.IDENTITY_COLOR['id-2'].name === 'cinnabar', 'bootstrap identity color map');
    assert(d.STRATEGIES[0].desc, 'bootstrap strategy desc key');
    assert(d.HABITS[0].min, 'bootstrap habit min key');
  });

  await section('today dashboard', async () => {
    const t = await api('GET', '/api/today');
    const d = t.json.data;
    eq(d.user.name, 'Justin', 'today user');
    eq(d.actions.length, 3, 'today actions (today only)');
    assert(d.identityOfDay && d.identityOfDay.id, 'today identityOfDay');
    assert(d.habits.total === 4, 'today active habit count');
    assert(typeof d.affirmation === 'string' && d.affirmation.length > 0, 'today affirmation');
  });

  await section('victory stats', async () => {
    const s = await api('GET', '/api/stats/victories');
    eq(s.json.data.total, 12, 'stats total');
    assert(s.json.data.strongestIdentity && s.json.data.strongestIdentity.title === 'Intentional Husband', 'strongest identity');
  });

  await section('CRUD lifecycle', async () => {
    const create = await api('POST', '/api/goals', { title: 'Test goal', identityId: 'id-1', cycleId: 'cy-spring-2026', progress: 20, deadline: '2099-01-01' });
    eq(create.status, 201, 'create status');
    const id = create.json.data.id;
    assert(create.json.data.daysRemaining > 0, 'create computed daysRemaining');

    const upd = await api('PATCH', `/api/goals/${id}`, { progress: 80 });
    eq(upd.json.data.progress, 80, 'update progress');

    const del = await api('DELETE', `/api/goals/${id}`);
    eq(del.status, 204, 'delete status');

    const after = await api('GET', `/api/goals/${id}`);
    eq(after.status, 404, 'get after delete');
  });

  await section('validation & integrity', async () => {
    const bad = await api('POST', '/api/goals', { progress: 250, status: 'Nope' });
    eq(bad.status, 422, 'missing required -> 422');
    const fields = bad.json.error.details.map((d) => d.field);
    assert(fields.includes('title'), 'reports missing title');
    assert(fields.includes('progress'), 'reports out-of-range progress');
    assert(fields.includes('status'), 'reports bad enum status');

    const badRef = await api('POST', '/api/goals', { title: 'x', identityId: 'id-does-not-exist' });
    eq(badRef.status, 400, 'bad reference -> 400');
  });

  await section('habit toggle + streak', async () => {
    const before = await api('GET', '/api/habits/h-1');
    const baseStreak = before.json.data.streak;
    const on = await api('POST', '/api/habits/h-1/toggle', {});
    eq(on.json.data.completedToday, true, 'toggle marks today done');
    eq(on.json.data.streak, baseStreak + 1, 'streak increments with today');
    const off = await api('POST', '/api/habits/h-1/toggle', {});
    eq(off.json.data.completedToday, false, 'toggle unmarks today');
    eq(off.json.data.streak, baseStreak, 'streak returns to base');
  });

  await section('auth', async () => {
    const wrong = await api('GET', '/api/goals', undefined, { Authorization: 'Bearer nope' });
    eq(wrong.status, 401, 'wrong token -> 401');
    const right = await api('GET', '/api/goals', undefined, { Authorization: 'Bearer test-token' });
    eq(right.status, 200, 'correct token -> 200');
  });

  await section('routing edge cases', async () => {
    const notFound = await api('GET', '/api/nonexistent');
    eq(notFound.status, 404, 'unknown route -> 404');
    const methodNA = await api('PATCH', '/api/goals');
    eq(methodNA.status, 405, 'method not allowed -> 405');
  });

  await section('nested collections', async () => {
    const strategies = await api('GET', '/api/goals/g-1/strategies');
    eq(strategies.json.data.length, 4, 'g-1 strategies');
    const challenges = await api('GET', '/api/goals/g-1/challenges');
    eq(challenges.json.data.length, 3, 'g-1 challenges');
  });
} finally {
  server.close();
}

// ---- report ------------------------------------------------------------
// eslint-disable-next-line no-console
console.log(`\n${failed === 0 ? '✓' : '✗'} ${passed} passed, ${failed} failed`);
if (failed > 0) {
  // eslint-disable-next-line no-console
  console.error('\nFailures:\n  - ' + failures.join('\n  - '));
  process.exit(1);
}
process.exit(0);
