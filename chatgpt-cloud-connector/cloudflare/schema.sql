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

CREATE TABLE IF NOT EXISTS chatgpt_handoff_attachment_meta (
  job_id TEXT PRIMARY KEY,
  file_name TEXT NOT NULL,
  mime_type TEXT NOT NULL,
  chunk_count INTEGER NOT NULL,
  char_count INTEGER NOT NULL,
  created_at INTEGER NOT NULL
);

CREATE TABLE IF NOT EXISTS chatgpt_handoff_attachment_chunks (
  job_id TEXT NOT NULL,
  chunk_index INTEGER NOT NULL,
  chunk_text TEXT NOT NULL,
  PRIMARY KEY (job_id, chunk_index)
);

CREATE TABLE IF NOT EXISTS chatgpt_handoff_readiness (
  id TEXT PRIMARY KEY,
  word_chat_id TEXT NOT NULL,
  created_at INTEGER NOT NULL,
  expires_at INTEGER NOT NULL,
  confirmed_at INTEGER NOT NULL DEFAULT 0,
  consumed_at INTEGER NOT NULL DEFAULT 0
);
