"use strict";
const assert = require("node:assert/strict");
const {createProviderAdapter,parseDecision}=require("../src/taskpane/provider-adapter");
const {AgentEngine}=require("../src/taskpane/agent-engine");
(async()=>{
    assert.throws(()=>parseDecision("not JSON"));
    assert.deepEqual(parseDecision('Here is the decision: {"type":"answer","text":"ok"}'),{type:"answer",text:"ok"});
    assert.throws(()=>parseDecision('prefix {"type":"answer","text":"a"} {"type":"answer","text":"b"}'));
    assert.throws(()=>parseDecision('prefix {"type":"answer","text":"a"'));
    assert.throws(()=>parseDecision('{"type":"tool","name":"read","args":[]}'));
    for(const provider of ["gemini","duckai"]){
        let count=0;
        const decide=createProviderAdapter({provider,model:"test",endpoint:"https://example.invalid/chat",instructions:"Understand first",fetchImpl:async(url,options)=>{
            const body=JSON.parse(options.body);
            const payload=provider==="gemini"?body.contents.at(-1).parts[0].text:body.messages.at(-1).content;
            const input=JSON.parse(payload);
            assert.equal(input.request,"ما رأيك؟");
            const d=count++===0?{type:"tool",name:"read",args:{}}:{type:"answer",text:input.toolResults[0].result};
            const text=JSON.stringify(d);
            return {ok:true,json:async()=>provider==="gemini"?{candidates:[{finishReason:"STOP",content:{parts:[{text}]}}]}:{choices:[{finish_reason:"stop",message:{content:text}}]}};
        }});
        const agent=new AgentEngine({decide,tools:{read:{writes:false,validate:()=>true,execute:async()=>"analysis"}}});
        assert.equal((await agent.run({request:"ما رأيك؟"})).text,"analysis");
        assert.equal(count,2);
    }
    console.log("Provider adapter tests passed");
})().catch(e=>{console.error(e);process.exitCode=1;});
