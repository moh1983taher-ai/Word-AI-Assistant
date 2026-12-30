"use strict";
const assert = require("node:assert/strict");
const { ToolRegistry, registerResearchTools } = require("../src/taskpane/tool-registry");
const { AgentEngine } = require("../src/taskpane/agent-engine");
const { InstructionManager } = require("../src/taskpane/instruction-manager");

(async () => {
    let writes = 0;
    const registry = registerResearchTools(new ToolRegistry(), {
        read_selection: async () => "selected text",
        search_document: async ({query}) => query,
        propose_edit: async args => args,
        apply_edit: async () => { writes++; }
    });
    registry.register("instructions", new InstructionManager().asTool());
    const tools = registry.toAgentTools();
    assert(!tools.search_library);
    assert(tools.propose_edit.validate({target:"selection",original:"a",replacement:"b"}));
    assert(tools.propose_edit.validate({target:"document",original:"a",replacement:"b"}));
    assert(!tools.propose_edit.validate({target:"paragraph 1",original:"a",replacement:"b"}));
    assert(tools.search_document.validate({query:"test",limit:2}));
    assert(!tools.search_document.validate({query:"test",limit:31}));
    assert(!tools.read_selection.validate({unexpected:true}));
    assert.throws(() => registry.register("instructions",new InstructionManager().asTool()));
    const agent = new AgentEngine({tools, decide: async ({transcript}) => {
        if (!transcript.length) return {type:"tool",name:"read_selection",args:{}};
        if (transcript.length === 1) return {type:"tool",name:"apply_edit",args:{previewId:"p1"}};
        return {type:"answer",text:transcript[1].result.error};
    }});
    const result = await agent.run({request:"Analyze only"});
    assert.equal(result.transcript[0].result,"selected text");
    assert.equal(result.text,"Write permission denied");
    assert.equal(writes,0);
    console.log("Tool registry tests passed");
})().catch(error => { console.error(error); process.exitCode = 1; });
