"use strict";
const assert=require("node:assert/strict");
const {runAgentChat}=require("../src/taskpane/agent-chat-runtime");
(async()=>{
 const secret="selected passage";
 const word={run:async fn=>fn({document:{getSelection:()=>({text:secret,load(){}})},sync:async()=>{}})};
 let calls=0;
 const answer=await runAgentChat({request:"ما رأيك؟",messages:[{role:"user",text:"ما رأيك؟"}],settings:{provider:"duckai",model:"test"},endpoint:"https://example.invalid",word,fetchImpl:async(url,opts)=>{
 const body=JSON.parse(opts.body);
 const input=JSON.parse(body.messages.at(-1).content);
 if(calls===0)assert(!opts.body.includes(secret));
 const d=calls++===0?{type:"tool",name:"read_selection",args:{}}:{type:"answer",text:input.toolResults[0].result.text};
 return {ok:true,json:async()=>({choices:[{message:{content:JSON.stringify(d)}}]})};
 }});
 assert.equal(answer,secret);assert.equal(calls,2);
 for(const provider of ["gemini","duckai"]){
    const original="النص الأول\rنقل(\u0002) ونقل(\u0002)\r";
    let captures=0, preflight=0, approvals=0, writes=0;
    const revision={
        capture:async({scope})=>({id:"snapshot-"+(++captures),targetType:scope,originalText:original}),
        release:async()=>{},
        apply:async r=>{
            assert.equal(r.originalText,original);
            assert.equal(r.text,original.replace("الأول","الجديد"));
            assert.equal(r.requireTrackedTarget,true);
            if(r.preflightOnly){preflight++;return {preflight:true};}
            assert.equal(approvals,1);
            writes++;return {applied:true};
        }
    };
    const result=await runAgentChat({request:"عدل التحديد",messages:[],word,revision,
        approveEdit:async p=>{assert.equal(p.original,"النص الأول\rنقل([[NOTE:1]]) ونقل([[NOTE:2]])\r");approvals++;return true;},
        settings:{provider,model:"test"},endpoint:"https://example.invalid",fetchImpl:async(url,opts)=>{
            const body=JSON.parse(opts.body);
            const {toolResults:steps}=JSON.parse(body.contents?.at(-1).parts[0].text??body.messages.at(-1).content);
            const last=steps.at(-1)?.result;
            assert.equal(last?.error,undefined);
            assert(steps.length<2,"Host must apply without another provider decision");
            const decision=[
                ()=>({type:"tool",name:"read_selection",args:{}}),
                ()=>({type:"tool",name:"propose_edit",args:{target:"selection",selectionId:last.selectionId,
                    replacement:"النص الجديد\nنقل([[NOTE:1]]) ونقل([[NOTE:2]])"}}),
                ()=>({type:"tool",name:"apply_edit",args:{previewId:last.previewId}}),
                ()=>({type:"answer",text:String(last.applied)})
            ][steps.length]();
            const text=JSON.stringify(decision);
            return {ok:true,json:async()=>provider==="gemini"?{candidates:[{content:{parts:[{text}]}}]}:
                {choices:[{message:{content:text}}]}};
        }});
    assert.equal(result,"تم تطبيق التعديل داخل المستند.");
    assert.deepEqual([captures,preflight,approvals,writes],[1,1,1,1]);
 }
 console.log("Agent chat runtime tests passed");
})().catch(e=>{console.error(e);process.exitCode=1;});
