"use strict";
const assert = require("node:assert/strict");
const { ContextEngine } = require("../src/taskpane/context-engine");
const { AgentEngine } = require("../src/taskpane/agent-engine");

(async () => {
    const engine = new ContextEngine({ maxChars: 2000, recentFraction: 0.6 });
    const messages = [
        { role: "user", text: "اعتمد ضوابط الإجماع" },
        ...Array.from({ length: 10 }, (_, i) => ({ role: "ai", text: "حديث مختلف " + i + " ".repeat(1) + "س".repeat(160) })),
        { role: "user", text: "راجع الإجماع" }
    ];
    const result = engine.build({ request: "راجع الإجماع", messages,
        currentMessageIndex: messages.length - 1, selection: { length: 500, text: "PRIVATE_SELECTION" } });
    assert(result.history.some(m => m.content === "اعتمد ضوابط الإجماع"));
    assert(!result.history.some(m => m.content === "راجع الإجماع"));
    assert(!JSON.stringify(result).includes("PRIVATE_SELECTION"));
    assert(result.context.selection.available);
    assert(result.context.historyChars <= 2000);
    const long = engine.build({ request: "تابع", messages: [{ role: "ai", text: "a".repeat(5000) }] });
    assert(long.context.historyChars <= 2000);
    assert(long.history[0].content.includes("omitted for budget"));
    const agent = new AgentEngine({ decide: async input => {
        assert.equal(input.request, "راجع الإجماع");
        assert(input.context.selection.available);
        return { type: "answer", text: "ok" };
    } });
    assert.equal((await agent.run(result)).text, "ok");
    console.log("Context engine tests passed");
})().catch(error => { console.error(error); process.exitCode = 1; });
