// Assembles the application router from all route modules.

import { Router } from '../router.js';
import { registerMetaRoutes } from './meta.js';
import { registerResourceRoutes } from './resourceRoutes.js';
import { registerAggregateRoutes } from './aggregate.js';

export function buildRouter() {
  const router = new Router();
  registerMetaRoutes(router);
  registerAggregateRoutes(router);
  registerResourceRoutes(router);
  return router;
}
