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
 // Exercise the same registry through each wire format, with no ChatGPT bridge.
 const wordTools=require("../src/taskpane/chatgpt-word-tools");
 const ws=require("../src/taskpane/chatgpt-word-workspace");
 const captured={engine:ws.engine,id:"current",targetType:"document",originalText:"فقرة",
    targetStartIndex:0,targetCount:1,paragraphs:[{id:"p1",targetIndex:0,text:"فقرة"}]};
 captured.documentParagraphs=captured.paragraphs;
 const range={load(){},text:"فقرة",font:{},getRange(){return this;},
    expandTo(){return this;},getOoxml(){return {value:"private-xml"};}};
 const body={...range,paragraphs:{items:[range],load(){}}};
 global.Word={run:fn=>fn({document:{body,getSelection:()=>range},sync:async()=>{}})};
 global.ChatGPTWordWorkspace={...ws,capture:async()=>captured};
 for(const [provider,host] of Object.entries({duckai:"example.invalid",gemini:"generativelanguage.googleapis.com",
    groq:"api.groq.com",openai:"api.openai.com",openrouter:"openrouter.ai"})){
    let approvals=0,applied=0,approved=false,queue=[];
    const opts={messages:[],chatId:"chat",revision:{},word:global.Word,wordTools,settings:{provider,model:"test"},
        endpoint:"https://example.invalid",wordWorkspace:{applyRevision:async change=>{
            assert(approved);applied++; assert(change.wordChatId.includes(provider));
            return {applied:true,changedParts:1};
        }},
        approveEdit:async p=>{approvals++;assert(p.replacement.length);return approved;},
        fetchImpl:async(url,opts)=>{
            assert.equal(new URL(url).hostname,host);
            assert(!opts.body.includes("private-xml"));
            const payload=JSON.parse(opts.body);
            const system=payload.systemInstruction?.parts[0].text??payload.messages[0].content;
            const catalog=JSON.parse(system.split("Available tools:\n")[1]);
            for(const tool of wordTools.tools) assert.equal(catalog.filter(x=>x.name===tool.name).length,1,tool.name);
            const input=JSON.parse(payload.contents?.at(-1).parts[0].text??payload.messages.at(-1).content);
            const last=input.toolResults.at(-1)?.result;
            assert.equal(last?.error,undefined);
            assert(queue.length,"No extra provider call after preview");
            const [name,args]=queue.shift();
            const text=JSON.stringify({type:"tool",name,args:typeof args==="function"?args(last):args});
            return {ok:true,json:async()=>provider==="gemini"?{candidates:[{content:{parts:[{text}]}}]}:
                {choices:[{message:{content:text}}]}};
        }};
    const ask=request=>runAgentChat({...opts,request});
    queue=[["read_paragraphs",{}],["insert_text",r=>({text:"«"+r.items[0].value+"» [مرجع]"})]];
    assert.equal(await ask("أدرج النص"),"لم يُطبّق التعديل.");
    assert.equal(applied,0);
    approved=true;
    queue=[["format_text",{bold:true}]];
    assert.match(await ask("معاينة فقط"),/لم تُطبّق/);
    assert.equal(approvals,1);
    assert.match(await ask("اعتمد التعديل"),/تم تطبيق/);
    queue=[["inspect_structure",{}],["prepare_document_revision",r=>({
        versionId:r.versionId,paragraphs:[{paragraphId:r.paragraphs[0].paragraphId,text:"جديد"}],deletedParagraphIds:[]})]];
    assert.match(await ask("تحرير الفقرات"),/تم تطبيق/);
    assert.deepEqual([approvals,applied],[3,2]);
 }
 delete global.Word;
 console.log("Agent chat runtime tests passed");
})().catch(e=>{console.error(e);process.exitCode=1;});
