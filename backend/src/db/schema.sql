-- WISER Goals — relational schema.
-- Everything is scoped to a user. Planning entities live inside a cycle.
-- The W·I·S·E·R chain:
--   W (Who)        -> identities, profile_items (gratitudes/gifts/passions)
--   I (Inspiration)-> goals
--   S (Strategy)   -> strategies, challenges
--   E (Execution)  -> habits (+ habit_logs), actions, tasks
--   R (Review)     -> victories, daily_logs, weekly_reviews

PRAGMA foreign_keys = ON;

-- ─────────────────────────── Users ───────────────────────────
CREATE TABLE IF NOT EXISTS users (
  id          TEXT PRIMARY KEY,
  email       TEXT UNIQUE NOT NULL,
  name        TEXT NOT NULL DEFAULT '',
  api_token   TEXT UNIQUE,
  created_at  TEXT NOT NULL,
  updated_at  TEXT NOT NULL
);

-- ─────────────────────────── Cycles ──────────────────────────
CREATE TABLE IF NOT EXISTS cycles (
  id          TEXT PRIMARY KEY,
  user_id     TEXT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
  name        TEXT NOT NULL,
  start_date  TEXT,            -- ISO yyyy-mm-dd
  end_date    TEXT,            -- ISO yyyy-mm-dd
  status      TEXT NOT NULL DEFAULT 'active',  -- active | completed | planned
  vision      TEXT NOT NULL DEFAULT '',
  created_at  TEXT NOT NULL,
  updated_at  TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_cycles_user ON cycles(user_id);

-- ───────────────────── W · Identities ────────────────────────
CREATE TABLE IF NOT EXISTS identities (
  id          TEXT PRIMARY KEY,
  user_id     TEXT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
  cycle_id    TEXT REFERENCES cycles(id) ON DELETE CASCADE,
  title       TEXT NOT NULL,
  statement   TEXT NOT NULL DEFAULT '',
  strength    INTEGER NOT NULL DEFAULT 5,   -- 1..10
  color       TEXT,                          -- JSON { name, hue, soft, deep, solid }
  position    INTEGER NOT NULL DEFAULT 0,
  created_at  TEXT NOT NULL,
  updated_at  TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_identities_user ON identities(user_id);
CREATE INDEX IF NOT EXISTS idx_identities_cycle ON identities(cycle_id);

-- ───────────────────── W · Profile items ─────────────────────
-- gratitudes, gifts, and passions live here, discriminated by `kind`.
CREATE TABLE IF NOT EXISTS profile_items (
  id          TEXT PRIMARY KEY,
  user_id     TEXT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
  cycle_id    TEXT REFERENCES cycles(id) ON DELETE CASCADE,
  kind        TEXT NOT NULL,                 -- gratitude | gift | passion
  text        TEXT NOT NULL DEFAULT '',
  rank        INTEGER,                       -- for passions: 1..3 marks top picks
  position    INTEGER NOT NULL DEFAULT 0,
  created_at  TEXT NOT NULL,
  updated_at  TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_profile_user_kind ON profile_items(user_id, kind);

-- ───────────────────── I · Goals ─────────────────────────────
CREATE TABLE IF NOT EXISTS goals (
  id               TEXT PRIMARY KEY,
  user_id          TEXT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
  cycle_id         TEXT REFERENCES cycles(id) ON DELETE CASCADE,
  identity_id      TEXT REFERENCES identities(id) ON DELETE SET NULL,
  title            TEXT NOT NULL,
  measurable       TEXT NOT NULL DEFAULT '',
  deadline         TEXT,                      -- ISO yyyy-mm-dd
  progress         INTEGER NOT NULL DEFAULT 0,-- 0..100
  why              TEXT NOT NULL DEFAULT '',
  visualization    TEXT NOT NULL DEFAULT '',
  status           TEXT NOT NULL DEFAULT 'Active',
  emotion          TEXT NOT NULL DEFAULT '',
  affirmation      TEXT NOT NULL DEFAULT '',
  fear_text        TEXT NOT NULL DEFAULT '',
  fear_where       TEXT NOT NULL DEFAULT '',
  fear_cost        TEXT NOT NULL DEFAULT '',
  fear_replacement TEXT NOT NULL DEFAULT '',
  fear_strategy    TEXT NOT NULL DEFAULT '',
  position         INTEGER NOT NULL DEFAULT 0,
  created_at       TEXT NOT NULL,
  updated_at       TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_goals_user ON goals(user_id);
CREATE INDEX IF NOT EXISTS idx_goals_cycle ON goals(cycle_id);
CREATE INDEX IF NOT EXISTS idx_goals_identity ON goals(identity_id);

-- ───────────────────── S · Strategies ────────────────────────
CREATE TABLE IF NOT EXISTS strategies (
  id          TEXT PRIMARY KEY,
  user_id     TEXT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
  goal_id     TEXT REFERENCES goals(id) ON DELETE CASCADE,
  title       TEXT NOT NULL,
  description TEXT NOT NULL DEFAULT '',
  priority    INTEGER NOT NULL DEFAULT 1,
  status      TEXT NOT NULL DEFAULT 'Active',
  position    INTEGER NOT NULL DEFAULT 0,
  created_at  TEXT NOT NULL,
  updated_at  TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_strategies_goal ON strategies(goal_id);

-- ───────────────────── S · Challenges ────────────────────────
CREATE TABLE IF NOT EXISTS challenges (
  id          TEXT PRIMARY KEY,
  user_id     TEXT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
  goal_id     TEXT REFERENCES goals(id) ON DELETE CASCADE,
  text        TEXT NOT NULL,
  type        TEXT NOT NULL DEFAULT 'External',  -- Internal | External
  solution    TEXT NOT NULL DEFAULT '',
  backup      TEXT NOT NULL DEFAULT '',
  position    INTEGER NOT NULL DEFAULT 0,
  created_at  TEXT NOT NULL,
  updated_at  TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_challenges_goal ON challenges(goal_id);

-- ───────────────────── E · Habits ────────────────────────────
CREATE TABLE IF NOT EXISTS habits (
  id          TEXT PRIMARY KEY,
  user_id     TEXT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
  goal_id     TEXT REFERENCES goals(id) ON DELETE SET NULL,
  title       TEXT NOT NULL,
  frequency   TEXT NOT NULL DEFAULT 'Daily',
  minimum     TEXT NOT NULL DEFAULT '',     -- the "even if just..." minimum
  active      INTEGER NOT NULL DEFAULT 1,
  position    INTEGER NOT NULL DEFAULT 0,
  created_at  TEXT NOT NULL,
  updated_at  TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_habits_user ON habits(user_id);
CREATE INDEX IF NOT EXISTS idx_habits_goal ON habits(goal_id);

-- ───────────────────── E · Habit logs ────────────────────────
CREATE TABLE IF NOT EXISTS habit_logs (
  id          TEXT PRIMARY KEY,
  user_id     TEXT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
  habit_id    TEXT NOT NULL REFERENCES habits(id) ON DELETE CASCADE,
  date        TEXT NOT NULL,                 -- ISO yyyy-mm-dd
  completed   INTEGER NOT NULL DEFAULT 1,
  created_at  TEXT NOT NULL,
  updated_at  TEXT NOT NULL,
  UNIQUE(habit_id, date)
);
CREATE INDEX IF NOT EXISTS idx_habitlogs_habit ON habit_logs(habit_id);

-- ───────────────────── E · Key actions ───────────────────────
CREATE TABLE IF NOT EXISTS actions (
  id             TEXT PRIMARY KEY,
  user_id        TEXT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
  goal_id        TEXT REFERENCES goals(id) ON DELETE SET NULL,
  title          TEXT NOT NULL,
  scheduled_date TEXT,                       -- ISO yyyy-mm-dd
  time           TEXT NOT NULL DEFAULT '',
  status         TEXT NOT NULL DEFAULT 'Planned', -- Planned | Done | Missed
  notes          TEXT NOT NULL DEFAULT '',
  position       INTEGER NOT NULL DEFAULT 0,
  created_at     TEXT NOT NULL,
  updated_at     TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_actions_user ON actions(user_id);
CREATE INDEX IF NOT EXISTS idx_actions_date ON actions(scheduled_date);

-- ───────────────────── E · Tasks ─────────────────────────────
CREATE TABLE IF NOT EXISTS tasks (
  id          TEXT PRIMARY KEY,
  user_id     TEXT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
  goal_id     TEXT REFERENCES goals(id) ON DELETE SET NULL,
  title       TEXT NOT NULL,
  due         TEXT NOT NULL DEFAULT '',      -- free text or ISO date
  done        INTEGER NOT NULL DEFAULT 0,
  position    INTEGER NOT NULL DEFAULT 0,
  created_at  TEXT NOT NULL,
  updated_at  TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_tasks_user ON tasks(user_id);

-- ───────────────────── R · Victories ─────────────────────────
CREATE TABLE IF NOT EXISTS victories (
  id          TEXT PRIMARY KEY,
  user_id     TEXT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
  cycle_id    TEXT REFERENCES cycles(id) ON DELETE CASCADE,
  identity_id TEXT REFERENCES identities(id) ON DELETE SET NULL,
  text        TEXT NOT NULL,
  date        TEXT,                          -- ISO yyyy-mm-dd
  type        TEXT NOT NULL DEFAULT 'Action',-- Habit|Action|Breakthrough|Spiritual|Relational
  favorite    INTEGER NOT NULL DEFAULT 0,
  created_at  TEXT NOT NULL,
  updated_at  TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_victories_user ON victories(user_id);
CREATE INDEX IF NOT EXISTS idx_victories_identity ON victories(identity_id);

-- ───────────────────── R · Daily logs ────────────────────────
CREATE TABLE IF NOT EXISTS daily_logs (
  id                TEXT PRIMARY KEY,
  user_id           TEXT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
  cycle_id          TEXT REFERENCES cycles(id) ON DELETE CASCADE,
  date              TEXT NOT NULL,           -- ISO yyyy-mm-dd
  energy            INTEGER NOT NULL DEFAULT 4, -- 1..7
  affirmation_said  INTEGER NOT NULL DEFAULT 0,
  victory           TEXT NOT NULL DEFAULT '',
  lesson            TEXT NOT NULL DEFAULT '',
  tomorrow_focus    TEXT NOT NULL DEFAULT '',
  created_at        TEXT NOT NULL,
  updated_at        TEXT NOT NULL,
  UNIQUE(user_id, date)
);
CREATE INDEX IF NOT EXISTS idx_dailylogs_user ON daily_logs(user_id);

-- ───────────────────── R · Weekly reviews ────────────────────
CREATE TABLE IF NOT EXISTS weekly_reviews (
  id          TEXT PRIMARY KEY,
  user_id     TEXT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
  cycle_id    TEXT REFERENCES cycles(id) ON DELETE CASCADE,
  week_label  TEXT NOT NULL DEFAULT '',
  week_start  TEXT,                          -- ISO yyyy-mm-dd
  wins        TEXT NOT NULL DEFAULT '',
  misses      TEXT NOT NULL DEFAULT '',
  lessons     TEXT NOT NULL DEFAULT '',
  adjustment  TEXT NOT NULL DEFAULT '',
  share       TEXT NOT NULL DEFAULT '',
  complete    INTEGER NOT NULL DEFAULT 0,
  created_at  TEXT NOT NULL,
  updated_at  TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_weeklyreviews_user ON weekly_reviews(user_id);
