// Read-only aggregate endpoints that power whole screens in one request.

import {
  buildToday, buildCycleOverview, buildVictoryStats, buildProfile, buildBootstrap,
} from '../services/appState.js';
import { notFound } from '../lib/errors.js';

export function registerAggregateRoutes(router) {
  // Full Today dashboard payload.
  router.get('/api/today', (ctx) => ({ data: buildToday(ctx) }));

  // Cycle overview (stage progress + stats). Defaults to the active cycle.
  router.get('/api/cycle-overview', (ctx) => {
    const data = buildCycleOverview(ctx, null);
    if (!data) throw notFound('No cycle found');
    return { data };
  });
  router.get('/api/cycles/:id/overview', (ctx) => {
    const data = buildCycleOverview(ctx, ctx.params.id);
    if (!data) throw notFound('No cycle found');
    return { data };
  });

  // Victory archive statistics.
  router.get('/api/stats/victories', (ctx) => ({ data: buildVictoryStats(ctx) }));

  // Grouped profile (gratitudes / gifts / passions + top picks).
  router.get('/api/profile', (ctx) => ({ data: buildProfile(ctx) }));

  // Legacy bootstrap: the entire app state in the original data.jsx shape.
  router.get('/api/bootstrap', (ctx) => buildBootstrap(ctx));
}
