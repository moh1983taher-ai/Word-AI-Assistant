"use strict";

// Only keep identifiers and progress returned in this task pane, never parse
// executable tool arguments from a previous assistant answer.
const sessions=new Map();
const resumeRequest=s=>/^(?:تابع|واصل|أكمل|اكمل|استكمل)(?: البحث)?[.،!؟]*$/u.test(s.trim());
function session(chat,request,scope){
    if(!chat)return;
    if(resumeRequest(request)&&sessions.has(chat))return sessions.get(chat);
    sessions.delete(chat);
    if(!scope?.book)return;
    const state={scope:{...scope,variants:scope.variants||[scope.query]}};
    if(sessions.size>=12)sessions.delete(sessions.keys().next().value);
    sessions.set(chat,state);
    return state;
}
const fold=s=>String(s).normalize("NFD").replace(/[\p{M}ـ\s\-]/gu,"").replace(/ى/g,"ي");
async function scanArchive(state,call,has,warn,record){
    const {scope,identifier}=state;
    const terms=scope.variants||[scope.query];
    const started=Date.now();
    let remaining=16;
    const room=()=>remaining>0 && Date.now()-started<145000;
    const read=async(name,args)=>{remaining--;return call(name,{identifier,...args});};
    const visual=has("ia_search_book");
    function accept(result){
        let verified=0;
        for(const m of result.matches||[])for(const p of m.pages||[]){
            if(!p.visual_text || !p.visual_page_number || !p.page_url?.startsWith("https://archive.org/details/"+identifier+"/"))continue;
            if(record)record(p.visual_text,"["+scope.book+" "+m.document+" ص "+p.visual_page_number+"]("+p.page_url+")","internet_archive",true);
            verified++;
        }
        return verified;
    }
    if(state.edition && has.archiveRead && (!state.started || state.additional || state.localPending?.length)){
        const candidates=state.localPending||await require("./archive-corpus").scan(state,has.archiveRead,warn);
        delete state.localPending;
        if(visual && has("ia_search_book","doc")){
            while(candidates.length){
                if(remaining<=5 || Date.now()-started>85000){
                    state.localPending=candidates;
                    state.finished=false;
                    warn("بقيت صور للتحقق. اكتب «تابع» لاستكمالها في المحادثة نفسها.");
                    return;
                }
                const hit=candidates.shift();
                const queries=[...new Set(hit.matches.map(m=>m.term))].filter(t=>t.length<=150);
                if(!queries.length)continue;
                try{
                    accept(await read("ia_search_book",{doc:hit.file,query:queries[0],max_matches:10,
                        ...(has("ia_search_book","alternate_queries") && queries.length>1?{alternate_queries:queries.slice(1,4)}:{})}));
                }catch(e){warn("تعذر التحقق من صورة موضع مرشح. "+e.message);}
            }
        }
        if(state.localComplete && visual && has("ia_search_book","doc")){
            state.finished=true;
            state.started=true;
            delete state.additional;
            return;
        }
    }
    if((!state.started || state.additional) && visual && scope.routes?.internet_archive!=="ia_get_text"){
        const alternatives=has("ia_search_book","alternate_queries");
        try{
            const pending=[...(state.additional||terms)],batches=[];
            delete state.additional;
            while(pending.length)batches.push(pending.splice(0,alternatives?4:1));
            let found=0,incomplete=false;
            for(const batch of batches){
                if(!room() || Date.now()-started>65000){incomplete=true;break;}
                const result=await read("ia_search_book",{query:batch[0],max_documents:30,max_matches:record?10:4,
                    ...(batch.length>1?{alternate_queries:batch.slice(1)}:{})});
                found+=accept(result);
                incomplete ||= [true,"نعم","yes"].includes(result.search_incomplete)||[true,"نعم","yes"].includes(result.truncated);
                if(found && !record && !incomplete)break;
            }
            if(found && !incomplete && (alternatives||!scope.wantMeaning)){
                state.finished=true;
                return;
            }
            if(incomplete)warn("لم يكتمل البحث في الصور، فانتقل البحث إلى ملفات النص.");
        }catch(e){warn("تعذر البحث المصوّر. "+e.message);}
    }
    state.started=true;
    state.files ||= [];
    state.done ||= new Set();
    state.checked ||= new Set();
    state.verify ||= new Map();
    state.candidates ||= new Set();
    state.offset ||= 0;
    while(!state.listed && room()){
        const item=await read("ia_get_item",{format:"DjVuTXT",max_files:100,...(state.offset?{file_offset:state.offset}:{})});
        if(item.identifier && item.identifier!==identifier)throw Error("اختلف معرّف الكتاب في الفهرس.");
        const batch=item.files||[];
        for(const f of batch)if(f.format==="DjVuTXT" && typeof f.name==="string" && !state.files.includes(f.name))state.files.push(f.name);
        state.offset+=batch.length;
        state.listed=Number.isInteger(item.totalCount)?state.offset>=item.totalCount:batch.length<100;
        if(!state.listed && (!batch.length || !has("ia_get_item","file_offset"))){
            warn("لم يتوفر استكمال فهرس الملفات.");
            break;
        }
    }
    if(!state.listed && !room()){warn("بقيت ملفات للفحص في الجولة التالية.");return;}
    if(!state.files.length){warn("لم تتوفر ملفات DjVuTXT قابلة للفحص.");return;}
    // Sweep each term across volumes first, so an early hit never hides later volumes.
    const failures=[];
    async function verify(){
        for(const [key,args] of state.verify){
            if(!room() || Date.now()-started>120000)break;
            try{
                const result=await read("ia_search_book",{doc:args.doc,query:args.query,max_matches:3});
                if(accept(result))state.candidates.delete(args.doc);
                state.verify.delete(key);
            }catch(e){
                failures.push(e.message);
                if(++args.attempts>=2)state.verify.delete(key);
            }
        }
    }
    await verify();
    outer:for(const term of terms)for(const file of state.files){
        const key=JSON.stringify([file,term]);
        if(state.done.has(key))continue;
        if(!room())break outer;
        try{
            const result=await read("ia_get_text",{file,find:term,max_chars:1800});
            if(result.source_file && result.source_file!==file)throw Error("اختلف اسم الملف المسترجع.");
            state.done.add(key);
            state.checked.add(file);
            if(!result.text?.trim() || !fold(result.text).includes(fold(term)))continue;
            state.candidates.add(file);
            if(visual && has("ia_search_book","doc"))state.verify.set(key,{doc:file,query:term,attempts:0});
        }catch(e){failures.push(e.message);}
    }
    await verify();
    if(failures.length)warn("تعذّر إتمام بعض طلبات الأرشيف. "+failures[0]);
    const total=terms.length*state.files.length;
    state.finished=state.listed && state.done.size===total && !state.verify.size;
    warn("فحص الأرشيف "+state.checked.size+" من "+state.files.length+" ملفًا مفهرسًا. اكتمل "+state.done.size+" من "+total+" طلبًا نصيًا. النتائج النصية استكشافية ولا تثبت رقم الصفحة.");
    if(state.candidates.size)warn("ملفات فيها تطابق آلي يحتاج إلى مراجعة الصورة: "+[...state.candidates].slice(0,10).join("، "));
    if(!state.finished)warn("لم يكتمل الفحص. اكتب «تابع» في المحادثة نفسها لاستكمال الطلبات المتبقية.");
}
module.exports={session,resumeRequest,scanArchive};
