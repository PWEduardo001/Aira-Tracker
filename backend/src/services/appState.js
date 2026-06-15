// Read-side aggregation services: compose the normalised resources into the
// shapes the UI actually renders (Today dashboard, Cycle overview, Victory
// stats, grouped profile) and the legacy `data.jsx` bootstrap payload.

import {
  Cycles, Identities, ProfileItems, Goals, Strategies, Challenges,
  Habits, Actions, Tasks, Victories, DailyLogs, WeeklyReviews,
} from '../repositories/resources.js';
import { Users } from '../repositories/users.js';
import { all, get } from '../db/index.js';
import { todayIso, prettyDate, daysBetween } from '../lib/time.js';

const SHORT_MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
function shortDate(iso) {
  if (!iso) return '';
  const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(String(iso));
  if (!m) return String(iso);
  return `${SHORT_MONTHS[Number(m[2]) - 1]} ${Number(m[3])}`;
}

const WEEKDAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
function todayLabel() {
  const d = new Date();
  return `${WEEKDAYS[d.getUTCDay()]}, ${prettyDate(todayIso())}`;
}

// The "current" cycle: an explicitly active one, else the most recent.
export function getActiveCycle(ctx) {
  const active = Cycles.list(ctx, { status: 'active' });
  if (active.length) return active[0];
  const allCycles = Cycles.list(ctx, {});
  return allCycles[0] || null;
}

function relativeDateWord(iso) {
  if (!iso) return '';
  const diff = daysBetween(todayIso(), iso);
  if (diff === 0) return 'Today';
  if (diff === 1) return 'Tomorrow';
  if (diff === -1) return 'Yesterday';
  return prettyDate(iso);
}

// ───────────────────────── Today dashboard ─────────────────────────
export function buildToday(ctx) {
  const user = Users.findById(ctx.userId);
  const cycle = getActiveCycle(ctx);
  const cycleId = cycle ? cycle.id : null;

  const identities = Identities.list(ctx, cycleId ? { cycleId } : {});
  const goals = Goals.list(ctx, cycleId ? { cycleId } : {});
  const today = todayIso();

  // Identity "of the day" rotates deterministically by day-of-cycle.
  let identityOfDay = null;
  if (identities.length) {
    const seed = cycle && cycle.daysIn != null ? cycle.daysIn : new Date().getUTCDate();
    identityOfDay = identities[seed % identities.length];
  }
  const activeGoal =
    (identityOfDay && goals.find((g) => g.identityId === identityOfDay.id)) || goals[0] || null;

  const habits = Habits.list(ctx, {}).filter((h) => h.active);
  const habitsCompleted = habits.filter((h) => h.completedToday).length;

  const actions = Actions.list(ctx, {})
    .filter((a) => a.scheduledDate === today)
    .map((a) => ({ ...a, dateWord: relativeDateWord(a.scheduledDate) }));

  const tasks = Tasks.list(ctx, { done: 0 });

  const dailyLog = DailyLogs.list(ctx, { date: today })[0] || null;

  return {
    user,
    date: today,
    dateLabel: todayLabel(),
    cycle,
    identityOfDay,
    activeGoal,
    affirmation: activeGoal && activeGoal.affirmation
      ? activeGoal.affirmation
      : identityOfDay
        ? `I am ${identityOfDay.title.toLowerCase()}, and I feel so grateful to be becoming.`
        : '',
    habits: { items: habits, completed: habitsCompleted, total: habits.length },
    actions,
    tasks,
    dailyLog,
  };
}

// ───────────────────────── Cycle overview ─────────────────────────
function pct(part, whole) {
  if (!whole) return 0;
  return Math.max(0, Math.min(100, Math.round((part / whole) * 100)));
}

export function buildCycleOverview(ctx, cycleId) {
  const cycle = cycleId ? Cycles.findOrThrow(ctx, cycleId) : getActiveCycle(ctx);
  if (!cycle) return null;

  const identities = Identities.list(ctx, { cycleId: cycle.id });
  const goals = Goals.list(ctx, { cycleId: cycle.id });
  const goalIds = goals.map((g) => g.id);

  const strategies = all(
    `SELECT goal_id FROM strategies WHERE user_id = ?`, [ctx.userId],
  ).filter((r) => goalIds.includes(r.goal_id));
  const challenges = all(
    `SELECT goal_id FROM challenges WHERE user_id = ?`, [ctx.userId],
  ).filter((r) => goalIds.includes(r.goal_id));
  const habits = all(
    `SELECT goal_id, active FROM habits WHERE user_id = ?`, [ctx.userId],
  );
  const actions = all(`SELECT goal_id FROM actions WHERE user_id = ?`, [ctx.userId]);

  const victories = Victories.list(ctx, { cycleId: cycle.id });
  const logs = DailyLogs.list(ctx, { cycleId: cycle.id });
  const reviews = WeeklyReviews.list(ctx, { cycleId: cycle.id });

  // Stage completion heuristics (0..100).
  const wPct = pct(identities.filter((i) => i.statement && i.statement.trim()).length, identities.length || 1);
  const goalsWithStrategy = new Set(strategies.map((s) => s.goal_id));
  const goalsWithHabitOrAction = new Set([...habits.map((h) => h.goal_id), ...actions.map((a) => a.goal_id)]);
  const identitiesWithGoal = new Set(goals.map((g) => g.identityId));

  const expectedReviews = cycle.durationDays ? Math.max(1, Math.round(cycle.durationDays / 7)) : 1;
  const expectedLogs = cycle.daysIn != null ? Math.max(1, cycle.daysIn) : 1;

  const stages = [
    { stage: 'w', label: 'Who', desc: 'Identity statements declared, gifts and gratitudes named.',
      pct: wPct },
    { stage: 'i', label: 'Inspiration', desc: 'Goals defined and tied to identities. Affirmations live.',
      pct: pct(identities.filter((i) => identitiesWithGoal.has(i.id)).length, identities.length || 1) },
    { stage: 's', label: 'Strategy', desc: 'Strategies and challenges mapped for each goal.',
      pct: pct(goals.filter((g) => goalsWithStrategy.has(g.id)).length, goals.length || 1) },
    { stage: 'e', label: 'Execution', desc: 'Habits running, actions scheduled, tasks clearing.',
      pct: pct(goals.filter((g) => goalsWithHabitOrAction.has(g.id)).length, goals.length || 1) },
    { stage: 'r', label: 'Review', desc: 'Weekly reviews kept. Victories archived as you go.',
      pct: pct(reviews.length, expectedReviews) },
  ];

  return {
    cycle,
    stages,
    stats: {
      daysIn: cycle.daysIn,
      daysLeft: cycle.daysLeft,
      victories: victories.length,
      logsKept: logs.length,
      logsExpected: expectedLogs,
      reviews: reviews.length,
      goals: goals.length,
      identities: identities.length,
    },
    identities: identities.map((id) => ({
      ...id,
      tiedGoal: goals.find((g) => g.identityId === id.id) || null,
    })),
  };
}

// ───────────────────────── Victory stats ─────────────────────────
export function buildVictoryStats(ctx) {
  const victories = Victories.list(ctx, {});
  const total = victories.length;

  // last claimed (days ago)
  let lastClaimedDays = null;
  if (total) {
    const newest = victories.reduce((a, b) => (a.date > b.date ? a : b));
    lastClaimedDays = newest.date ? Math.max(0, daysBetween(newest.date, todayIso())) : null;
  }

  // strongest identity by victory count
  const byIdentity = {};
  for (const v of victories) {
    if (!v.identityId) continue;
    byIdentity[v.identityId] = (byIdentity[v.identityId] || 0) + 1;
  }
  let strongestIdentity = null;
  let strongestCount = 0;
  for (const [idId, count] of Object.entries(byIdentity)) {
    if (count > strongestCount) {
      strongestCount = count;
      strongestIdentity = idId;
    }
  }
  const strongest = strongestIdentity ? Identities.find(ctx, strongestIdentity) : null;

  // longest streak of consecutive days with at least one victory
  const dates = [...new Set(victories.map((v) => v.date).filter(Boolean))].sort();
  let longest = 0;
  let run = 0;
  let prev = null;
  for (const d of dates) {
    if (prev && daysBetween(prev, d) === 1) run += 1;
    else run = 1;
    longest = Math.max(longest, run);
    prev = d;
  }

  return {
    total,
    lastClaimedDays,
    strongestIdentity: strongest,
    strongestIdentityCount: strongestCount,
    longestStreak: longest,
    byType: countBy(victories, 'type'),
  };
}

function countBy(items, key) {
  const out = {};
  for (const it of items) out[it[key]] = (out[it[key]] || 0) + 1;
  return out;
}

// ───────────────────────── Grouped profile ─────────────────────────
export function buildProfile(ctx) {
  const items = ProfileItems.list(ctx, {});
  const gratitudes = items.filter((i) => i.kind === 'gratitude');
  const gifts = items.filter((i) => i.kind === 'gift');
  const passions = items.filter((i) => i.kind === 'passion');
  return {
    gratitudes,
    gifts,
    passions,
    topPassions: passions.filter((p) => p.isTop).sort((a, b) => (a.rank || 0) - (b.rank || 0)),
  };
}

// ───────────────────────── Legacy bootstrap ─────────────────────────
// Produces the exact window-global shape the original data.jsx exposed, so
// the existing React prototype renders straight from the API.
export function buildBootstrap(ctx) {
  const user = Users.findById(ctx.userId);
  const cycle = getActiveCycle(ctx);
  const cycleId = cycle ? cycle.id : null;

  const identities = Identities.list(ctx, cycleId ? { cycleId } : {});
  const goals = Goals.list(ctx, cycleId ? { cycleId } : {});
  const goalIds = goals.map((g) => g.id);
  const inScope = (gid) => gid == null || goalIds.includes(gid);

  const strategies = Strategies.list(ctx, {}).filter((s) => inScope(s.goalId));
  const challenges = Challenges.list(ctx, {}).filter((c) => inScope(c.goalId));
  const habits = Habits.list(ctx, {});
  const actions = Actions.list(ctx, {});
  const tasks = Tasks.list(ctx, {});
  const victories = Victories.list(ctx, cycleId ? { cycleId } : {});
  const dailyLogs = DailyLogs.list(ctx, cycleId ? { cycleId } : {});
  const weeklyReviews = WeeklyReviews.list(ctx, cycleId ? { cycleId } : {});
  const profile = buildProfile(ctx);

  const IDENTITY_COLOR = {};
  for (const id of identities) {
    IDENTITY_COLOR[id.id] = id.color || { hue: 255, name: 'mirage', soft: '#eee', deep: '#1C2537', solid: '#1C2537' };
  }

  const passions = profile.passions;
  const topPassionsIdx = passions
    .map((p, i) => (p.isTop ? { i, rank: p.rank } : null))
    .filter(Boolean)
    .sort((a, b) => (a.rank || 0) - (b.rank || 0))
    .map((x) => x.i);

  return {
    USER: { name: user ? user.name : '', today: todayLabel() },
    CYCLE: cycle
      ? { name: cycle.name, start: shortDate(cycle.startDate), end: shortDate(cycle.endDate), progress: cycle.progress }
      : { name: '', start: '', end: '', progress: 0 },
    IDENTITIES: identities.map((id) => ({
      id: id.id,
      title: id.title,
      statement: id.statement,
      strength: id.strength,
      stage: 'w',
      hue: id.color && id.color.hue != null ? id.color.hue : 255,
    })),
    IDENTITY_COLOR,
    GOALS: goals.map((g) => ({
      id: g.id,
      identityId: g.identityId,
      title: g.title,
      measurable: g.measurable,
      deadline: g.deadlinePretty || prettyDate(g.deadline),
      progress: g.progress,
      why: g.why,
      visualization: g.visualization,
      status: g.status,
      emotion: g.emotion,
      affirmation: g.affirmation,
      fear: g.fear,
    })),
    STRATEGIES: strategies.map((s) => ({
      id: s.id, goalId: s.goalId, title: s.title, desc: s.description, priority: s.priority, status: s.status,
    })),
    CHALLENGES: challenges.map((c) => ({
      id: c.id, goalId: c.goalId, text: c.text, type: c.type, solution: c.solution, backup: c.backup,
    })),
    HABITS: habits.map((h) => ({
      id: h.id, title: h.title, frequency: h.frequency, min: h.minimum, goalId: h.goalId, active: h.active,
    })),
    ACTIONS: actions.map((a) => ({
      id: a.id, title: a.title, time: a.time, date: relativeDateWord(a.scheduledDate),
      goalId: a.goalId, status: a.status, notes: a.notes,
    })),
    TASKS: tasks.map((t) => ({
      id: t.id, title: t.title, goalId: t.goalId, due: t.due, done: t.done,
    })),
    VICTORIES: victories.map((v) => ({
      id: v.id, text: v.text, date: v.datePretty || prettyDate(v.date), identityId: v.identityId, type: v.type,
    })),
    DAILY_LOGS: dailyLogs.map((d) => ({
      id: d.id, date: d.datePretty || prettyDate(d.date), energy: d.energy, victory: d.victory, lesson: d.lesson,
    })),
    WEEKLY_REVIEWS: weeklyReviews.map((w) => ({
      id: w.id, week: w.weekLabel, wins: w.wins, misses: w.misses, lessons: w.lessons,
      adjustment: w.adjustment, share: w.share,
    })),
    PASSIONS: passions.map((p) => p.text),
    TOP_PASSIONS: topPassionsIdx,
    GIFTS: profile.gifts.map((g) => g.text),
    GRATITUDES: profile.gratitudes.map((g) => g.text),
  };
}
