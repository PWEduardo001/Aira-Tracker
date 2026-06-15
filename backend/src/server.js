// Entry point. Applies migrations, ensures the demo user exists, then starts
// the HTTP server.

import http from 'node:http';
import config from './config.js';
import { migrate } from './db/migrate.js';
import { Users } from './repositories/users.js';
import { createHandler } from './app.js';

export function bootstrap() {
  migrate();
  // Ensure a demo user with a stable token exists so the app is usable
  // immediately, even before seeding sample data.
  Users.ensure({
    email: config.demoUser.email,
    name: config.demoUser.name,
    apiToken: config.demoToken,
  });
}

export function startServer() {
  bootstrap();
  const server = http.createServer(createHandler());
  server.listen(config.port, config.host, () => {
    // eslint-disable-next-line no-console
    console.log(
      `\n  WISER backend listening on http://${config.host}:${config.port}` +
        `\n  • API     : http://localhost:${config.port}/api/health` +
        `\n  • App     : http://localhost:${config.port}/` +
        `\n  • Auth    : ${config.requireAuth ? 'token required' : 'open (demo user fallback)'}` +
        `\n  • DB      : ${config.dbPath}\n`,
    );
  });
  return server;
}

// Start only when run directly (not when imported by tests).
if (import.meta.url === `file://${process.argv[1]}`) {
  startServer();
}
