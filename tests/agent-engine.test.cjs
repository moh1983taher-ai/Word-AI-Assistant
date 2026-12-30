"use strict";
const assert = require("node:assert/strict");
const { AgentEngine } = require("../src/taskpane/agent-engine");

(async () => {
    let calls = 0;
    const direct = new AgentEngine({ decide: async () => ({ type: "answer", text: "hello" }) });
    assert.equal((await direct.run({ request: "hello" })).text, "hello");

    const reader = new AgentEngine({
        decide: async ({ transcript }) => transcript.length
            ? { type: "answer", text: transcript[0].result }
            : { type: "tool", name: "read", args: {} },
        tools: { read: { writes: false, validate: () => true, execute: async () => "document" } }
    });
    assert.equal((await reader.run({ request: "read" })).text, "document");

    const writer = new AgentEngine({
        decide: async ({ transcript }) => transcript.length
            ? { type: "answer", text: transcript[0].result.error }
            : { type: "tool", name: "write", args: {} },
        tools: { write: { validate: () => true, execute: async () => { calls++; } } }
    });
    assert.equal((await writer.run({ request: "answer only" })).text, "Write permission denied");
    assert.equal(calls, 0);

    const loop = new AgentEngine({ maxSteps: 2, decide: async () => ({ type: "tool", name: "missing", args: {} }) });
    assert.equal((await loop.run({ request: "test" })).status, "limit");
    console.log("Agent engine tests passed");
})().catch(error => { console.error(error); process.exitCode = 1; });
