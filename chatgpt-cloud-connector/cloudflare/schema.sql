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

CREATE TABLE IF NOT EXISTS chatgpt_handoff_presence (
  id INTEGER PRIMARY KEY CHECK (id = 1),
  last_seen INTEGER NOT NULL,
  composer_ready INTEGER NOT NULL DEFAULT 0
);

CREATE TABLE IF NOT EXISTS chatgpt_handoff_job_context (
  job_id TEXT PRIMARY KEY,
  word_chat_id TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS chatgpt_handoff_sessions (
  word_chat_id TEXT PRIMARY KEY,
  conversation_url TEXT NOT NULL,
  updated_at INTEGER NOT NULL
);
