"use strict";

const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");

const root = path.resolve(__dirname, "..");
const read = file => fs.readFileSync(path.join(root, file), "utf8");
const manifest = JSON.parse(read("chatgpt-cloud-connector/extension/manifest.json"));
const content = read("chatgpt-cloud-connector/extension/content.js");
const background = read("chatgpt-cloud-connector/extension/background.js");
const bridge = read("src/taskpane/chatgpt-word-bridge.js");
const routing = read("src/taskpane/mcp-research-assistant.js");
const worker = read("chatgpt-cloud-connector/cloudflare/chatgpt-handoff-worker.js");
const webpack = read("webpack.config.js");
const readme = read("chatgpt-cloud-connector/README-AR.md");

assert.deepEqual(manifest.content_scripts[0].matches, [
  "https://chatgpt.com/*",
  "https://chat.openai.com/*"
]);
assert.match(manifest.background.service_worker, /background\.js/);
assert.match(manifest.optional_host_permissions[0], /https:\/\//);

assert.match(routing, /id: "chatgpt_handoff"/);
assert.match(routing, /window\.ChatGPTWordBridge\.preparePrompt/);
assert.match(routing, /اختر التطبيق المتصل من @/);
assert.match(webpack, /chatgpt-word-bridge\.js/);

assert.match(bridge, /CHATGPT_HANDOFF_RELAY_TOKEN_V1/);
assert.match(bridge, /credentials:\s*"omit"/);
assert.match(bridge, /\/v1\/jobs/);
assert.match(background, /CHATGPT_HANDOFF_NEXT/);
assert.match(background, /CHATGPT_HANDOFF_HEARTBEAT/);
assert.match(background, /CHATGPT_HANDOFF_RELEASE/);
assert.match(content, /CHATGPT_HANDOFF_HEARTBEAT/);
assert.match(content, /composerReady: Boolean\(composer\)/);
assert.match(content, /fillComposer\(composer, String\(response\.job\.prompt/);
assert.match(content, /لم يُعثر على مربع كتابة صالح/);
assert.match(content, /response\.error/);
assert.match(content, /اضغط إرسال بنفسك/);
assert.match(worker, /\/v1\/heartbeat/);
assert.match(worker, /chatgpt_handoff_presence/);
assert.match(worker, /composer_ready/);
assert.match(worker, /\/release/);
assert.match(bridge, /composerReady: status\.composerReady === true/);
assert.match(routing, /لم يُعثر على مربع الكتابة في ChatGPT/);
assert.doesNotMatch(content, /\.click\(\)|prompt-textarea.*send|assistant-message/i);

assert.match(worker, /state='queued'/);
assert.match(worker, /state='prompt_ready'/);
assert.doesNotMatch(worker, /assistant|responseText|answerText|chatgpt-output/i);
assert.match(readme, /لا تقرأ إجابات ChatGPT أو تستخرجها آليًا/);
assert.match(readme, /انسخ الإجابة والصقها/);

console.log("ChatGPT handoff integration tests passed.");
