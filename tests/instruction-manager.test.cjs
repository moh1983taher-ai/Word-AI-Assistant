"use strict";
const assert = require("node:assert/strict");
const { InstructionManager } = require("../src/taskpane/instruction-manager");
const { AgentEngine } = require("../src/taskpane/agent-engine");

(async () => {
    const manager = new InstructionManager({ preferences: "حافظ على أصالة البحث", overrides: { formulation: "لا تزد عدد الكلمات" } });
    assert(manager.initial().includes("حافظ على أصالة البحث"));
    assert(!manager.initial().includes("لا تزد عدد الكلمات"));
    assert(manager.getProfile("formulation").includes("لا تزد عدد الكلمات"));
    assert.throws(() => manager.getProfile("constructor"));
    const tool = manager.asTool();
    assert.equal(tool.writes, false);
    assert(!tool.validate({ profile: "unknown" }));
    assert(!tool.validate({ profile: "analysis", extra: true }));
    assert(tool.validate({ profile: "analysis" }));
    let calls = 0;
    const agent = new AgentEngine({
        tools: { instructions: tool },
        decide: async ({ transcript }) => {
            calls++;
            return transcript.length
                ? { type: "answer", text: transcript[0].result.instructions }
                : { type: "tool", name: "instructions", args: { profile: "analysis" } };
        }
    });
    const result = await agent.run({ request: "هل تحتاج الفقرة إلى إعادة صياغة؟ أجب فقط" });
    assert.equal(calls, 2);
    assert(result.text.includes("تتيح أدوات القراءة الوصول إلى النص المحدد والمستند"));
    assert(!result.text.includes("لا تحول التحليل إلى إعادة صياغة"));
    assert(manager.initial().includes("يتولى المضيف الموافقة والتطبيق"));
    assert(manager.getProfile("execution").includes("selectionId"));
    assert(manager.getProfile("execution").includes("علامات الحواشي"));
    assert(!result.text.includes("لا تزد عدد الكلمات"));
    console.log("Instruction manager tests passed");
})().catch(error => { console.error(error); process.exitCode = 1; });
