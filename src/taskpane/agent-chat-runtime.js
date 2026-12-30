"use strict";
const {AgentEngine}=require("./agent-engine");
const {ContextEngine}=require("./context-engine");
const {InstructionManager}=require("./instruction-manager");
const {ToolRegistry,registerResearchTools}=require("./tool-registry");
const {DocumentExecutionEngine}=require("./document-execution-engine");
const {createProviderAdapter}=require("./provider-adapter");

// Approval belongs to the host, not to the provider.

async function runAgentChat({request,messages,settings,endpoint,word,preferences="",document,project,signal,fetchImpl,onProgress,librarySearch,memorySearch,revision,approveEdit}) {
    const manager=new InstructionManager({preferences});
    const registry=new ToolRegistry();
    registry.register("instructions",manager.asTool());
    const handlers={};
    let selection=null;
    if(word && typeof word.run==="function"){
        const read=async(scope)=>word.run(async ctx=>{
            const range=scope==="selection"?ctx.document.getSelection():ctx.document.body.getRange();
            range.load("text");await ctx.sync();return String(range.text||"");
        });
        // Only length leaves the host before the model chooses a read tool.
        try { const length=(await read("selection")).length; if(length)selection={length}; } catch {}
        handlers.read_selection=async()=>{const text=await read("selection");return {text:text.slice(0,24000),truncated:text.length>24000};};
        handlers.read_document=async({offset,length})=>{const text=await read("document");return {text:text.slice(offset,offset+length),totalLength:text.length,offset};};
        handlers.search_document=async({query,limit=10})=>{
            const text=await read("document"), matches=[];
            let at=0;const needle=query.toLowerCase(), hay=text.toLowerCase();
            while(matches.length<limit && (at=hay.indexOf(needle,at))>=0){matches.push({offset:at,text:text.slice(Math.max(0,at-300),at+query.length+300)});at+=needle.length;}
            return matches;
        };
    }
    if(typeof librarySearch==="function") handlers.search_library=async({query,provider,limit=10})=>{
        if(!["all","shamela","aljam3"].includes(provider))throw new Error("Unsupported library provider");
        const data=await librarySearch(query,provider,100,limit);
        return {results:(Array.isArray(data?.results)?data.results:[]).slice(0,limit).map(r=>({
            title:r.title,book:r.book,author:r.author,source:r.source,part:r.part,page:r.page,
            text:String(r.text||r.snippet||r.content||"").slice(0,2000)
        }))};
    };
    if(typeof memorySearch==="function")handlers.search_memory=async({query})=>({text:String(await memorySearch(query)||"").slice(0,12000)});
    const editor=revision && typeof approveEdit==="function" ? new DocumentExecutionEngine({revision,approve:approveEdit}) : null;
    if(editor) {
        handlers.propose_edit=async args=>{
            const preview=await editor.propose(args);
            if(!preview.previewId)return preview;
            // A successful proposal is the terminal model step. Host confirmation
            // displays the original and replacement, including for preview-only requests.
            return {...preview,hostApprovalPending:true};
        };
        const readOnly=handlers.read_selection;
        if(readOnly) handlers.read_selection=()=>editor.readSelection(readOnly);
    }
    if(word && typeof word.run==="function") handlers.read_footnotes=async({offset,limit})=>word.run(async ctx=>{
        const notes=ctx.document.body.getRange().footnotes;
        if(!notes)throw new Error("Footnotes unavailable");
        notes.load("items");await ctx.sync();
        const items=notes.items.slice(offset,offset+limit).map(n=>n.body.getRange());
        items.forEach(range=>range.load("text"));await ctx.sync();
        return {total:notes.items.length,offset,notes:items.map((range,i)=>({index:offset+i+1,text:String(range.text||"").slice(0,4000)}))};
    });
    registerResearchTools(registry,handlers);
    const input=new ContextEngine().build({request,messages,currentMessageIndex:messages.length-1,selection,document,project});
    const decide=createProviderAdapter({...settings,endpoint,fetchImpl,instructions:manager.initial()+"\nFor document edits, propose only when requested. For selection edits call read_selection first, then propose_edit with target selection, selectionId and the complete replacement only. Keep numbered note placeholders in order. If editError is returned explain it. Never switch to document scope to retry a selection edit. The host displays and manages approval immediately after a successful proposal. Do not call an apply tool or claim that a proposal is already applied. If editing tools are unavailable, explain the limitation."});
    const agent=new AgentEngine({tools:registry.toAgentTools(),authorize:async({decision})=>!!editor && decision.name==="apply_edit",decide:async args=>{if(onProgress)onProgress(args.transcript.length);if(editor?.pending)return {type:"answer",text:""};return decide(args);}});
    try {
        const result=await agent.run({...input,signal});
        if(result.status==="limit")throw new Error("بلغت المهمة الحد الأقصى لدورات الأدوات دون إجابة مكتملة.");
        if(editor?.pending) {
            if(signal?.aborted)throw new Error("Agent cancelled");
            const applied=await editor.apply({previewId:editor.pending.previewId});
            return applied?.applied===true ? "تم تطبيق التعديل داخل المستند." : "لم يُطبّق التعديل: "+(applied?.error||"لم يؤكد محرك التحرير نجاح التطبيق.");
        }
        return result.text;
    } finally { if(editor)await editor.dispose(); }
}
module.exports={runAgentChat};
