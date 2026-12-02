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
assert.match(manifest.background.service_worker, /background\\.js/);
assert.match(manifest.optional_host_permissions[0], /https:\\/\\//);

assert.match(routing, /id: "chatgpt_handoff"/);
assert.match(routing, /window\\.ChatGPTWordBridge\\.preparePrompt/);
assert.match(routing, /### إجابة ChatGPT/);
assert.match(webpack, /chatgpt-word-bridge\\.js/);

assert.match(bridge, /CHATGPT_HANDOFF_RELAY_TOKEN_V1/);
assert.match(bridge, /credentials:\\s*"omit"/);
assert.match(bridge, /\\/v1\\/jobs/);
assert.match(bridge, /job\\.state === "completed"/);
assert.match(bridge, /job\\.answer/);

assert.match(background, /CHATGPT_HANDOFF_NEXT/);
assert.match(background, /CHATGPT_HANDOFF_HEARTBEAT/);
assert.match(background, /CHATGPT_HANDOFF_FAIL/);
assert.match(background, /CHATGPT_HANDOFF_RESULT/);
assert.match(background, /\\/result/);

assert.match(content, /CHATGPT_HANDOFF_HEARTBEAT/);
assert.match(content, /composerReady: Boolean\\(composer\\)/);
assert.match(content, /fillComposer\\(composer, prompt\\)/);
assert.match(content, /sendButton\\.click\\(\\)/);
assert.match(content, /waitForAssistantResponse\\(before\\)/);
assert.match(content, /data-message-author-role/);
assert.match(content, /CHATGPT_HANDOFF_RESULT/);
assert.match(content, /لم يُعثر على مربع كتابة صالح/);
assert.doesNotMatch(content, /اضغط إرسال بنفسك/);

assert.match(worker, /\\/v1\\/heartbeat/);
assert.match(worker, /chatgpt_handoff_presence/);
assert.match(worker, /composer_ready/);
assert.match(worker, /\\/fail/);
assert.match(worker, /\\/result/);
assert.match(worker, /chatgpt_handoff_results/);
assert.match(worker, /state='completed'/);
assert.match(worker, /answer: String\\(result && result\\.answer/);

assert.match(readme, /يرسل السؤال تلقائيًا/);
assert.match(readme, /يعيد الإجابة إلى محادثة أدوات الباحث/);
assert.doesNotMatch(readme, /لا يقرأ إجابات ChatGPT أو يستخرجها آليًا/);
assert.doesNotMatch(readme, /انسخ الإجابة والصقها/);

console.log("ChatGPT automatic send-and-reply integration tests passed.");
