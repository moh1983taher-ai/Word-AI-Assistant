CREATE TABLE IF NOT EXISTS chatgpt_handoff_jobs (
  id TEXT PRIMARY KEY,
  prompt TEXT NOT NULL,
  state TEXT NOT NULL,
  created_at INTEGER NOT NULL,
  updated_at INTEGER NOT NULL,
  error TEXT
);

CREATE TABLE IF NOT EXISTS chatgpt_handoff_extension (
  id INTEGER PRIMARY KEY CHECK (id = 1),
  last_seen INTEGER NOT NULL
);