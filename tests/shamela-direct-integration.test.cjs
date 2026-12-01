"use strict";

const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");

const root = path.resolve(__dirname, "..");
const adapter = fs.readFileSync(path.join(root, "src/taskpane/shamela-word-bridge.js"), "utf8");
const routing = fs.readFileSync(path.join(root, "src/taskpane/mcp-research-assistant.js"), "utf8");
const app = fs.readFileSync(path.join(root, "src/taskpane/taskpane.js"), "utf8");
const webpack = fs.readFileSync(path.join(root, "webpack.config.js"), "utf8");

assert.match(adapter, /shamela-relay\.moh1983taher\.workers\.dev/);
assert.match(adapter, /SHAMELA_RELAY_TOKEN_V1/);
assert.match(adapter, /\/v1\/extension\/status/);
assert.match(adapter, /\/v1\/jobs/);
assert.match(adapter, /credentials:\s*"omit"/);
assert.match(adapter, /onProgress\(/);
assert.match(adapter, /job\.state === "completed"/);
assert.match(adapter, /job\.state === "failed"/);
assert.doesNotMatch(adapter, /127\.0\.0\.1|document\.cookie|readCsrfToken|X-CSRFToken/i);

assert.match(routing, /id: "shamela_direct"/);
assert.match(routing, /transport: "local"/);
assert.match(routing, /getSelectedMcpServers\(serverIds\)[\s\S]*?server\.transport !== "local"/);
assert.match(routing, /directBridge\.askShamela/);
assert.match(routing, /تعذر الاتصال بوسيط الشاملة السحابي/);
assert.match(routing, /SHAMELA_THREAD_MAP_KEY/);
assert.match(routing, /CHAT_SOURCE_MAP_KEY/);
assert.match(routing, /setChatSourceIds\(getCurrentWordChatId\(\), getSelectedServerIds\(state\.sourceTokens\)\)/);
assert.match(routing, /getShamelaThreadRecord\(chatId\)/);
assert.match(routing, /persistShamelaThreadRecord\(chatId, shamelaThreadPlan/);
assert.match(app, /function updateMcpPendingMessage\(pending, text\)/);
assert.match(app, /updatePendingMessage: updateMcpPendingMessage/);
assert.match(app, /getCurrentChatId: function \(\)/);
assert.match(webpack, /\.\/src\/taskpane\/shamela-word-bridge\.js/);

console.log("Shamela cloud relay Word integration tests passed.");
