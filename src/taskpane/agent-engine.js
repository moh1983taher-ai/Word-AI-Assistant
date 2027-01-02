"use strict";

// Provider-independent orchestration. Tools are registered by the host;
// model output is data, never executable code or permission to write.
class AgentEngine {
    constructor({ decide, tools = {}, authorize = async () => false, maxSteps = 8 }) {
        if (typeof decide !== "function") throw new TypeError("decide is required");
        this.decide = decide;
        this.tools = new Map(Object.entries(tools));
        this.authorize = authorize;
        this.maxSteps = maxSteps;
    }

    async run({ request, history = [], context = {}, signal, onActivity = () => {}, onStep = () => {}, isHostPreview = () => false }) {
        const transcript = [];
        const catalog = Array.from(this.tools, ([name, tool]) => ({
            name, description: tool.description, schema: tool.schema,
            writes: tool.writes !== false
        }));
        for (let step = 0; step < this.maxSteps; step++) {
            if (signal && signal.aborted) throw new Error("Agent cancelled");
            const decision = await this.decide({
                request, history, context, catalog, transcript: transcript.slice(), signal
            });
            if (signal && signal.aborted) throw new Error("Agent cancelled");
            if (decision && decision.type === "answer" && typeof decision.text === "string")
                return { status: "answered", text: decision.text, transcript };
            if (decision && decision.type === "clarify" && typeof decision.text === "string")
                return { status: "clarify", text: decision.text, transcript };
            if (!decision || decision.type !== "tool" || typeof decision.name !== "string")
                throw new Error("Invalid agent decision");
            const tool = this.tools.get(decision.name);
            const name=tool?decision.name:"unknown";
            onActivity(name,"running");
            let result;
            if (!tool || typeof tool.execute !== "function" || typeof tool.validate !== "function") {
                result = { error: "Unknown or unavailable tool" };
            } else if (!tool.validate(decision.args)) {
                result = { error: decision.name==="propose_edit" ?
                    "Use target selection, current selectionId and full replacement without original, or exact original for a partial edit." : "Invalid tool arguments" };
            } else if (tool.writes !== false && !(await this.authorize({ request, decision, context }))) {
                result = { error: "Write permission denied" };
            } else {
                if (signal && signal.aborted) throw new Error("Agent cancelled");
                try { result = await tool.execute(decision.args, { signal, context }); }
                catch (error) { result = { error: String(error.message || error) }; }
            }
            onActivity(name,result?.error?"failed":"done");
            onStep(name,result);
            if((name==="propose_edit" && result?.hostApprovalPending===true) || isHostPreview(result))
                return {status:"preview",preview:result,transcript};
            transcript.push({ name: decision.name, args: decision.args, result });
        }
        return { status: "limit", transcript };
    }
}

module.exports = { AgentEngine };
