// Registers standard REST routes (list / create / read / update / delete) for
// every resource, plus a few nested convenience collections.

import { created, noContent } from '../router.js';
import { resources, Strategies, Challenges, Habits, HabitLogs } from '../repositories/resources.js';
import { todayIso } from '../lib/time.js';

// path segment -> repository
const SEGMENTS = {
  'cycles': resources.cycles,
  'identities': resources.identities,
  'profile-items': resources.profileItems,
  'goals': resources.goals,
  'strategies': resources.strategies,
  'challenges': resources.challenges,
  'habits': resources.habits,
  'habit-logs': resources.habitLogs,
  'actions': resources.actions,
  'tasks': resources.tasks,
  'victories': resources.victories,
  'daily-logs': resources.dailyLogs,
  'weekly-reviews': resources.weeklyReviews,
};

export function registerResourceRoutes(router) {
  for (const [segment, repo] of Object.entries(SEGMENTS)) {
    const base = `/api/${segment}`;

    router.get(base, (ctx) => ({ data: repo.list(ctx, ctx.query) }));
    router.post(base, (ctx) => created({ data: repo.create(ctx, ctx.body || {}) }));
    router.get(`${base}/:id`, (ctx) => ({ data: repo.findOrThrow(ctx, ctx.params.id) }));
    router.patch(`${base}/:id`, (ctx) => ({ data: repo.update(ctx, ctx.params.id, ctx.body || {}) }));
    router.put(`${base}/:id`, (ctx) => ({ data: repo.update(ctx, ctx.params.id, ctx.body || {}) }));
    router.delete(`${base}/:id`, (ctx) => {
      repo.remove(ctx, ctx.params.id);
      return noContent();
    });
  }

  // ---- nested convenience collections -----------------------------------
  router.get('/api/goals/:goalId/strategies', (ctx) => ({
    data: Strategies.list(ctx, { goalId: ctx.params.goalId }),
  }));
  router.post('/api/goals/:goalId/strategies', (ctx) =>
    created({ data: Strategies.create(ctx, { ...ctx.body, goalId: ctx.params.goalId }) }),
  );

  router.get('/api/goals/:goalId/challenges', (ctx) => ({
    data: Challenges.list(ctx, { goalId: ctx.params.goalId }),
  }));
  router.post('/api/goals/:goalId/challenges', (ctx) =>
    created({ data: Challenges.create(ctx, { ...ctx.body, goalId: ctx.params.goalId }) }),
  );

  // ---- habit logging ----------------------------------------------------
  router.get('/api/habits/:habitId/logs', (ctx) => ({
    data: HabitLogs.list(ctx, { habitId: ctx.params.habitId }),
  }));
  router.post('/api/habits/:habitId/logs', (ctx) =>
    created({ data: HabitLogs.create(ctx, { ...ctx.body, habitId: ctx.params.habitId }) }),
  );

  // Toggle today's completion for a habit (idempotent upsert by date).
  router.post('/api/habits/:habitId/toggle', (ctx) => {
    const habit = Habits.findOrThrow(ctx, ctx.params.habitId);
    const date = (ctx.body && ctx.body.date) || todayIso();
    const completed = ctx.body && ctx.body.completed != null ? !!ctx.body.completed : null;
    const existing = HabitLogs._get(
      'SELECT * FROM habit_logs WHERE habit_id = ? AND date = ?',
      [habit.id, date],
    );
    if (existing) {
      const next = completed == null ? !existing.completed : completed;
      HabitLogs.update(ctx, existing.id, { completed: next });
    } else {
      HabitLogs.create(ctx, { habitId: habit.id, date, completed: completed == null ? true : completed });
    }
    return { data: Habits.findOrThrow(ctx, habit.id) };
  });
}
