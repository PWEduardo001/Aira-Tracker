// Declarative definitions for every WISER entity. Each becomes a fully
// validated, user-scoped CRUD repository via defineResource().

import { defineResource } from './resource.js';
import { all } from '../db/index.js';
import { daysBetween, dateProgress, prettyDate, todayIso } from '../lib/time.js';

// ─────────────────────────── Cycles ───────────────────────────
export const Cycles = defineResource({
  table: 'cycles',
  idPrefix: 'cy',
  orderBy: 'created_at DESC',
  filterable: ['status'],
  fields: {
    name: { type: 'string', required: true, maxLength: 200 },
    startDate: { type: 'date', nullable: true },
    endDate: { type: 'date', nullable: true },
    status: { type: 'string', enum: ['active', 'completed', 'planned'], default: 'active' },
    vision: { type: 'text' },
  },
  present(row) {
    const progress = dateProgress(row.startDate, row.endDate);
    const daysIn = row.startDate ? Math.max(0, daysBetween(row.startDate, todayIso())) : null;
    const total = daysBetween(row.startDate, row.endDate);
    const daysLeft = row.endDate ? Math.max(0, daysBetween(todayIso(), row.endDate)) : null;
    return {
      ...row,
      progress,
      daysIn,
      daysLeft,
      durationDays: total,
      startPretty: prettyDate(row.startDate),
      endPretty: prettyDate(row.endDate),
    };
  },
});

// ───────────────────── W · Identities ──────────────────────────
export const Identities = defineResource({
  table: 'identities',
  idPrefix: 'id',
  orderBy: 'position ASC, created_at ASC',
  filterable: ['cycleId'],
  fields: {
    cycleId: { type: 'ref', ref: { table: 'cycles' }, nullable: true },
    title: { type: 'string', required: true, maxLength: 200 },
    statement: { type: 'text' },
    strength: { type: 'int', min: 1, max: 10, default: 5 },
    color: { type: 'json', nullable: true },
    position: { type: 'int', min: 0, default: 0 },
  },
});

// ───────────────────── W · Profile items ───────────────────────
export const ProfileItems = defineResource({
  table: 'profile_items',
  idPrefix: 'pf',
  orderBy: 'position ASC, created_at ASC',
  filterable: ['kind', 'cycleId'],
  fields: {
    cycleId: { type: 'ref', ref: { table: 'cycles' }, nullable: true },
    kind: { type: 'string', required: true, enum: ['gratitude', 'gift', 'passion'] },
    text: { type: 'text' },
    rank: { type: 'int', min: 1, nullable: true },
    position: { type: 'int', min: 0, default: 0 },
  },
  present(row) {
    return { ...row, isTop: row.rank != null };
  },
});

// ───────────────────── I · Goals ───────────────────────────────
export const Goals = defineResource({
  table: 'goals',
  idPrefix: 'g',
  orderBy: 'position ASC, created_at ASC',
  filterable: ['cycleId', 'identityId', 'status'],
  fields: {
    cycleId: { type: 'ref', ref: { table: 'cycles' }, nullable: true },
    identityId: { type: 'ref', ref: { table: 'identities' }, nullable: true },
    title: { type: 'string', required: true, maxLength: 300 },
    measurable: { type: 'text' },
    deadline: { type: 'date', nullable: true },
    progress: { type: 'int', min: 0, max: 100, default: 0 },
    why: { type: 'text' },
    visualization: { type: 'text' },
    status: {
      type: 'string',
      enum: ['Active', 'Completed', 'Paused', 'Draft', 'Not Started'],
      default: 'Active',
    },
    emotion: { type: 'string', maxLength: 60 },
    affirmation: { type: 'text' },
    fearText: { type: 'text', col: 'fear_text' },
    fearWhere: { type: 'text', col: 'fear_where' },
    fearCost: { type: 'text', col: 'fear_cost' },
    fearReplacement: { type: 'text', col: 'fear_replacement' },
    fearStrategy: { type: 'text', col: 'fear_strategy' },
    position: { type: 'int', min: 0, default: 0 },
  },
  beforeWrite(input) {
    // Accept a nested { fear: { text, where, cost, replacement, strategy } }
    // in addition to the flat fearText/... keys.
    if (input.fear && typeof input.fear === 'object') {
      const f = input.fear;
      if (f.text != null) input.fearText = f.text;
      if (f.where != null) input.fearWhere = f.where;
      if (f.cost != null) input.fearCost = f.cost;
      if (f.replacement != null) input.fearReplacement = f.replacement;
      if (f.strategy != null) input.fearStrategy = f.strategy;
      delete input.fear;
    }
  },
  present(row) {
    const fear = {
      text: row.fearText,
      where: row.fearWhere,
      cost: row.fearCost,
      replacement: row.fearReplacement,
      strategy: row.fearStrategy,
    };
    const out = { ...row, fear };
    delete out.fearText;
    delete out.fearWhere;
    delete out.fearCost;
    delete out.fearReplacement;
    delete out.fearStrategy;
    out.deadlinePretty = prettyDate(row.deadline);
    out.daysRemaining = row.deadline ? daysBetween(todayIso(), row.deadline) : null;
    return out;
  },
});

// ───────────────────── S · Strategies ──────────────────────────
export const Strategies = defineResource({
  table: 'strategies',
  idPrefix: 'st',
  orderBy: 'priority ASC, position ASC, created_at ASC',
  filterable: ['goalId', 'status'],
  fields: {
    goalId: { type: 'ref', ref: { table: 'goals' }, nullable: true },
    title: { type: 'string', required: true, maxLength: 300 },
    description: { type: 'text' },
    priority: { type: 'int', min: 1, default: 1 },
    status: { type: 'string', enum: ['Active', 'Draft', 'Completed', 'Paused'], default: 'Active' },
    position: { type: 'int', min: 0, default: 0 },
  },
});

// ───────────────────── S · Challenges ──────────────────────────
export const Challenges = defineResource({
  table: 'challenges',
  idPrefix: 'ch',
  orderBy: 'position ASC, created_at ASC',
  filterable: ['goalId', 'type'],
  fields: {
    goalId: { type: 'ref', ref: { table: 'goals' }, nullable: true },
    text: { type: 'text', required: true },
    type: { type: 'string', enum: ['Internal', 'External'], default: 'External' },
    solution: { type: 'text' },
    backup: { type: 'text' },
    position: { type: 'int', min: 0, default: 0 },
  },
});

// ───────────────────── E · Habits ──────────────────────────────
export const Habits = defineResource({
  table: 'habits',
  idPrefix: 'h',
  orderBy: 'position ASC, created_at ASC',
  filterable: ['goalId', 'active'],
  fields: {
    goalId: { type: 'ref', ref: { table: 'goals' }, nullable: true },
    title: { type: 'string', required: true, maxLength: 300 },
    frequency: { type: 'string', default: 'Daily', maxLength: 60 },
    minimum: { type: 'text' },
    active: { type: 'bool', default: true },
    position: { type: 'int', min: 0, default: 0 },
  },
  present(row) {
    const streak = computeStreak(row.id);
    const today = todayIso();
    const todayLog = all(
      'SELECT completed FROM habit_logs WHERE habit_id = ? AND date = ?',
      [row.id, today],
    )[0];
    return {
      ...row,
      streak,
      completedToday: todayLog ? !!todayLog.completed : false,
    };
  },
});

// current consecutive-day streak ending today or yesterday
function computeStreak(habitId) {
  const logs = all(
    'SELECT date, completed FROM habit_logs WHERE habit_id = ? AND completed = 1 ORDER BY date DESC LIMIT 400',
    [habitId],
  );
  if (logs.length === 0) return 0;
  const done = new Set(logs.map((l) => l.date));
  let streak = 0;
  const cursor = new Date(`${todayIso()}T00:00:00Z`);
  // allow the streak to count from today or yesterday
  if (!done.has(cursor.toISOString().slice(0, 10))) {
    cursor.setUTCDate(cursor.getUTCDate() - 1);
  }
  while (done.has(cursor.toISOString().slice(0, 10))) {
    streak += 1;
    cursor.setUTCDate(cursor.getUTCDate() - 1);
  }
  return streak;
}

// ───────────────────── E · Habit logs ──────────────────────────
export const HabitLogs = defineResource({
  table: 'habit_logs',
  idPrefix: 'hl',
  orderBy: 'date DESC',
  filterable: ['habitId', 'date'],
  fields: {
    habitId: { type: 'ref', ref: { table: 'habits' }, required: true },
    date: { type: 'date', required: true, default: () => todayIso() },
    completed: { type: 'bool', default: true },
  },
});

// ───────────────────── E · Key actions ─────────────────────────
export const Actions = defineResource({
  table: 'actions',
  idPrefix: 'a',
  orderBy: 'scheduled_date ASC, time ASC, position ASC',
  filterable: ['goalId', 'status', 'scheduledDate'],
  fields: {
    goalId: { type: 'ref', ref: { table: 'goals' }, nullable: true },
    title: { type: 'string', required: true, maxLength: 300 },
    scheduledDate: { type: 'date', nullable: true },
    time: { type: 'string', maxLength: 40 },
    status: { type: 'string', enum: ['Planned', 'Done', 'Missed'], default: 'Planned' },
    notes: { type: 'text' },
    position: { type: 'int', min: 0, default: 0 },
  },
  present(row) {
    return { ...row, datePretty: prettyDate(row.scheduledDate) };
  },
});

// ───────────────────── E · Tasks ───────────────────────────────
export const Tasks = defineResource({
  table: 'tasks',
  idPrefix: 't',
  orderBy: 'done ASC, position ASC, created_at ASC',
  filterable: ['goalId', 'done'],
  fields: {
    goalId: { type: 'ref', ref: { table: 'goals' }, nullable: true },
    title: { type: 'string', required: true, maxLength: 300 },
    due: { type: 'string', maxLength: 60 },
    done: { type: 'bool', default: false },
    position: { type: 'int', min: 0, default: 0 },
  },
});

// ───────────────────── R · Victories ───────────────────────────
export const Victories = defineResource({
  table: 'victories',
  idPrefix: 'v',
  orderBy: 'date DESC, created_at DESC',
  filterable: ['cycleId', 'identityId', 'type', 'favorite'],
  fields: {
    cycleId: { type: 'ref', ref: { table: 'cycles' }, nullable: true },
    identityId: { type: 'ref', ref: { table: 'identities' }, nullable: true },
    text: { type: 'text', required: true },
    date: { type: 'date', nullable: true, default: () => todayIso() },
    type: {
      type: 'string',
      enum: ['Habit', 'Action', 'Breakthrough', 'Spiritual', 'Relational'],
      default: 'Action',
    },
    favorite: { type: 'bool', default: false },
  },
  present(row) {
    return { ...row, datePretty: prettyDate(row.date) };
  },
});

// ───────────────────── R · Daily logs ──────────────────────────
export const DailyLogs = defineResource({
  table: 'daily_logs',
  idPrefix: 'dl',
  orderBy: 'date DESC',
  filterable: ['cycleId', 'date'],
  fields: {
    cycleId: { type: 'ref', ref: { table: 'cycles' }, nullable: true },
    date: { type: 'date', required: true, default: () => todayIso() },
    energy: { type: 'int', min: 1, max: 7, default: 4 },
    affirmationSaid: { type: 'bool', default: false },
    victory: { type: 'text' },
    lesson: { type: 'text' },
    tomorrowFocus: { type: 'text' },
  },
  present(row) {
    return { ...row, datePretty: prettyDate(row.date) };
  },
});

// ───────────────────── R · Weekly reviews ──────────────────────
export const WeeklyReviews = defineResource({
  table: 'weekly_reviews',
  idPrefix: 'wr',
  orderBy: 'week_start DESC, created_at DESC',
  filterable: ['cycleId', 'complete'],
  fields: {
    cycleId: { type: 'ref', ref: { table: 'cycles' }, nullable: true },
    weekLabel: { type: 'string', required: true, maxLength: 120 },
    weekStart: { type: 'date', nullable: true },
    wins: { type: 'text' },
    misses: { type: 'text' },
    lessons: { type: 'text' },
    adjustment: { type: 'text' },
    share: { type: 'text' },
    complete: { type: 'bool', default: false },
  },
});

// Registry used by the generic router and aggregate endpoints.
export const resources = {
  cycles: Cycles,
  identities: Identities,
  profileItems: ProfileItems,
  goals: Goals,
  strategies: Strategies,
  challenges: Challenges,
  habits: Habits,
  habitLogs: HabitLogs,
  actions: Actions,
  tasks: Tasks,
  victories: Victories,
  dailyLogs: DailyLogs,
  weeklyReviews: WeeklyReviews,
};
