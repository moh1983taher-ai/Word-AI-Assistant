"use strict";
const assert=require("node:assert/strict");
const {DocumentExecutionEngine}=require("../src/taskpane/document-execution-engine");
(async()=>{
 let source="first paragraph\rsecond paragraph\u0002", writes=0, allowed=false;
 const revision={
 capture:async({scope})=>({id:"capture",targetType:scope,originalText:source}),
 apply:async r=>{assert.equal(r.originalText,source);if(r.preflightOnly)return {applied:false};writes++;source=r.text;return {applied:true,changedParts:1};},
 release:async()=>{}
 };
 const engine=new DocumentExecutionEngine({revision,approve:async()=>allowed});
 const p=await engine.propose({target:"selection",original:"first",replacement:"new"});
 assert.equal(writes,0);
 assert.equal((await engine.apply({previewId:p.previewId})).applied,false);
 allowed=true;
 assert.equal((await engine.apply({previewId:p.previewId})).applied,true);
 assert.equal(source,"new paragraph\rsecond paragraph\u0002");
 await assert.rejects(engine.apply({previewId:p.previewId}));
 await assert.rejects(engine.propose({target:"document",original:"\u0002",replacement:"x"}));
 await assert.rejects(engine.propose({target:"document",original:"paragraph",replacement:"x"}));
 const p2=await engine.propose({target:"document",original:"new",replacement:"old"});
 source="changed "+source;
 await assert.rejects(engine.apply({previewId:p2.previewId}));
 assert.equal(writes,1);
 await engine.dispose();
 source="first paragraph\rsecond\u0002 text\u0002";
 const original=source, replacement="revised first\rrevised second\u0002 wording\u0002";
 const p3=await engine.propose({target:"selection",original,replacement});
 assert.equal(writes,1);
 await assert.rejects(engine.propose({target:"selection",original,replacement:"merged\u0002\u0002"}));
 await assert.rejects(engine.propose({target:"selection",original,replacement:"first\u0002\rsecond\u0002"}));
 await assert.rejects(engine.propose({target:"selection",original,replacement:"first\rsecond\u0002"}));
 assert.equal((await engine.apply({previewId:p3.previewId})).applied,true);
 assert.equal(source,replacement);
 assert.equal(writes,2);
 console.log("Document execution engine tests passed");
})().catch(e=>{console.error(e);process.exitCode=1;});
