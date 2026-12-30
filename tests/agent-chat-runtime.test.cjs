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
 console.log("Agent chat runtime tests passed");
})().catch(e=>{console.error(e);process.exitCode=1;});
