"use strict";
const {namedBook,archiveId}=require("./book-research");
const norm=s=>String(s||"").normalize("NFD").replace(/[\p{M}ـ]/gu,"").replace(/\s+/g," ").trim();
const intent=s=>/^(?:تابع|واصل|اكمل|استكمل)[.،!؟]*$|او معناها?|بمعناها?|استقص|استقر[اء]|استوعب|جميع (?:ال)?مواضع|كل (?:ال)?مواضع|تتبع|صيغ(?:ها|ة اخرى|ة بديلة| مختلفة| بديلة| اخرى)|الصيغ|الفاظها|عبارات اخرى|اظهر النص|انقل النص|هات النص|النص الكامل|تحقق من النص|استكمل البحث|تابع البحث/.test(norm(s));
const key=p=>p.book_id+":"+p.page_id;
const positive=n=>Number.isSafeInteger(n)&&n>0;
const textOf=m=>String(m.text||m.content||"");

async function planSurvey(messages,decide,signal,explicit,parse,approved){
    const request=textOf(messages.at(-1));
    if(!intent(request)) return null;
    const previous=approved?[]:messages.slice(-13,-1).filter(m=>m.role==="user").map(textOf);
    const prior=previous.slice().reverse().map(s=>{
        const exact=explicit(s);
        if(exact)return exact;
        const phrase=s.match(/[«“"]([^»”"]+)[»”"]/u)?.[1];
        if(!phrase)return null;
        const parsed=parse(s,s,true);
        return parsed.book!==phrase?{...parsed,query:phrase}:null;
    }).find(Boolean);
    const follow=/صيغها|صيغ اخرى|استقصائها|استقصها|الفاظها|مواضعها|هذا الكتاب|تابع|واصل|اكمل|استكمل|ذلك|النص الذي/.test(norm(request));
    const direct=explicit(request);
    const quoted=request.match(/[«“"]([^»”"]+)[»”"]/u)?.[1];
    let plan={};
    if(!approved){
        try{
            const result=await decide({request:"استخرج موضوع البحث من السؤال وسياقه. أعد في text سلسلة JSON بمفاتيح query للعبارة الأصلية وbook وauthor وvariants مصفوفة من أربع صيغ عربية بديلة لغوية ودلالية دون عكس الحكم. لا تخلط عبارة البحث باسم الكتاب. لا تستعمل بيانات شخصية أو عبارات خارج الموضوع.\n"+request,
                context:{previous:previous.slice(-5).map(s=>s.slice(0,500)),prior:follow?prior:undefined},signal});
            try{plan=JSON.parse(result.text)||{};}catch{plan={query:result.text};}
        }catch(error){if(signal.aborted || !(direct||quoted||follow&&prior))throw error;}
    }
    const source=follow?[...previous,request].join("\n"):request;
    const scope=parse(source,JSON.stringify(plan),false);
    const current=parse(request,JSON.stringify(plan),false);
    const mentioned=request.match(/كتاب\s+([^\s،.؟]+)/u)?.[1];
    const book=direct?.book||current.book||(follow && prior?.book && request.includes(prior.book)?prior.book:"")||
        (mentioned && !/[«"]/.test(mentioned)?mentioned:"")||scope.book||(follow?prior?.book:"");
    const author=direct?.author||current.author||(follow && book===prior?.book?prior?.author||scope.author:"");
    const raw=direct?.query||(quoted!==book && quoted)|| (follow && prior?.query) ||
        (typeof plan.query==="string" && source.includes(plan.query.trim())?plan.query.trim():"") ||
        (approved?current.query:"");
    const wantMeaning=/(?:او معناها?|بمعناها?)/.test(norm(request+" "+raw));
    const query=raw.replace(/\s+(?:[أا]و\s+معناها?|بمعناها?)\s*$/u,"").trim();
    if(!norm(query) || (follow && !prior && /^(صيغها|استقصائها|هذه القاعدة|صيغها الاخرى)$/.test(norm(query))) || query.length>500 || query===book) throw Error("اذكر العبارة المراد استقصاؤها أو ضعها بين علامتي اقتباس.");
    const variants=[query];
    if(wantMeaning || /صيغ|استقص|تتبع|استقر|الفاظ|مواضع|عبارات اخرى/.test(norm(request))){
        const words=norm(query).split(" ");
        const anchors=words.map(w=>w.replace(/^ال/,"")).filter(w=>w.length>=3&&!["على","الى","الذي","هذا"].includes(w));
        const add=v=>{
            if(typeof v!=="string"||v.length>150||!/^([\u0621-\u064a\u064b-\u0652 ]+)$/u.test(v))return;
            if(norm(v).length>=3 && !variants.some(q=>norm(q)===norm(v))&&variants.length<7)variants.push(v.trim());
        };
        if(!approved && Array.isArray(plan.variants)){
            for(const v of plan.variants.slice(0,5)){
                if(anchors.some(w=>norm(v).includes(w)))add(v);
            }
        }
        if(words.length>=3){
            add(words.slice(0,2).join(" "));
            add(words.slice(-Math.min(3,words.length-1)).join(" "));
        }
    }
    return {book,author,query,variants,wantMeaning,difficulty:"hard",wantVariants:/صيغ|الفاظ|عبارات اخرى/.test(norm(request))};
}

// Keep source offsets despite Arabic diacritics. Overlapping search terms in one
// passage describe one occurrence, not several independent attestations.
function passages(text,terms){
    const offsets=[],parts=[];
    for(let i=0;i<text.length;i++){
        const c=norm(text[i])||(/\s/.test(text[i])?" ":"");
        if(!c || (c===" " && parts.at(-1)===" "))continue;
        parts.push(c);offsets.push(i);
    }
    const clean=parts.join(""),hits=[];
    for(const term of terms){
        const q=norm(term);
        if(!q)continue;
        for(let i=clean.indexOf(q);i>=0 && hits.length<20;i=clean.indexOf(q,i+q.length)){
            if(hits.some(h=>i<h.end && i+q.length>h.start))continue;
            hits.push({start:i,end:i+q.length,term,text:text.slice(Math.max(0,offsets[i]-130),
                offsets[i+q.length-1]+190)});
        }
    }
    return hits;
}

async function scanShamela(scope,call,has,record,warn){
    const {book,author,query,variants}=scope;
    const initial=await call("shamela_find",{keywords:[query],difficulty:"hard",
        ...(book?{book_queries:[book]}:{}),...(author?{author_queries:[author]}:{})});
    const pages=new Map(),pending=new Map();
    function collect(data){
        for(const p of data.evidence?.sources||data.sources||[]){
            if(positive(p.book_id)&&positive(p.page_id)&&p.text)pages.set(key(p),p);
        }
        for(const p of data.results||data.layers?.flatMap(l=>l.results)||[]){
            if(positive(p.book_id)&&positive(p.page_id))pending.set(key(p),p);
        }
        if(data.partial||data.errors?.length||data.skipped?.length)warn("أعادت الشاملة بيانات جزئية.");
    }
    if(book||author){
        const args={difficulty:"hard",...(book?{book_names:[book]}:{}),...(author?{author_names:[author]}:{})};
        const multi=variants.length>1&&has("shamela_find_scoped","queries");
        const batches=multi?[{queries:variants}]:variants.map(query=>({query}));
        for(const batch of batches){
            let cursor;
            for(let i=0;i<3;i++){
                let result;
                try{result=await call("shamela_find_scoped",{...args,...batch,...(cursor?{cursor}:{})});}
                catch(error){
                    warn("توقفت متابعة بعض نتائج الشاملة. "+error.message);
                    if(batch.queries && !cursor){
                        for(const query of variants.slice(0,4)){
                            try{collect(await call("shamela_find_scoped",{...args,query}));}
                            catch(e){warn(e.message);break;}
                        }
                    }
                    break;
                }
                collect(result);
                if(!result.next_cursor)break;
                if(i===2 || pending.size>=32 || cursor===result.next_cursor || !has("shamela_find_scoped","cursor")){
                    warn("بقيت نتائج في الشاملة لم تُستعرض.");break;
                }
                cursor=result.next_cursor;
            }
        }
    }else{
        collect(initial);
        if(variants.length>1)collect(await call("shamela_find",{keywords:variants.slice(1,6),difficulty:"hard"}));
        if(initial.next_cursor)warn("نتائج البحث العام محدودة. حدّد كتابًا لاستقصاء مواضعه.");
    }
    const missing=[...pending.values()].filter(p=>!pages.has(key(p)));
    const take=Math.max(0,32-pages.size);
    if(missing.length>take)warn("تجاوزت النتائج حد القراءة في هذه الجولة.");
    const queue=missing.slice(0,take).map(({book_id,page_id})=>({book_id,page_id}));
    while(queue.length){
        if(has("shamela_open_many")){
            const batch=queue.splice(0,8);
            try{
                const opened=await call("shamela_open_many",{pages:batch,context:0,max_total_chars:60000});
                for(const p of opened.sources||[])if(batch.some(b=>key(b)===key(p))&&p.text)pages.set(key(p),p);
            }catch(e){warn(e.message);}
        }else if(has("shamela_open")){
            const p=queue.shift();
            try{
                const opened=await call("shamela_open",p);
                if(key(p)===key(opened)&&opened.text)pages.set(key(p),opened);
            }catch(e){warn(e.message);break;}
        }else break;
    }
    if(missing.some(p=>!pages.has(key(p))))warn("تعذّرت قراءة بعض صفحات الشاملة.");
    let continued=0;
    for(const p of pages.values()){
        let text=p.text,cursor=p.next_cursor;
        while(cursor && continued<6 && has("shamela_open","cursor")){
            continued++;
            try{
                const next=await call("shamela_open",{book_id:p.book_id,page_id:p.page_id,cursor});
                if(key(next)!==key(p)||!next.text)break;
                text+=next.text;
                cursor=next.next_cursor;
            }catch(e){warn(e.message);break;}
        }
        if(cursor)warn("بعض صفحات الشاملة لم تُقرأ إلى نهايتها.");
        if(p.citation?.markdown?.includes("https://shamela.ws/book/"+p.book_id+"/"+p.page_id+")"))
            record(text,p.citation.markdown,"shamela");
        else warn("تعذر التحقق من رابط إحدى صفحات الشاملة.");
    }
}

async function survey({scope,request,progress,servers,connect,read,send,signal,decide,settings}){
    const hits=[],seen=new Set(),calls=[],notes=new Set(),pages=new Set();
    const warn=s=>notes.add(s);
    function record(text,citation,server,visual=false){
        if(!text||typeof citation!=="string"||typeof text!=="string")return;
        const url=citation.match(/https:\/\/(?:shamela\.ws\/book\/|aljam3\.com\/|archive\.org\/details\/)[^)\s]+/)?.[0];
        if(!url)return;
        pages.add(url);
        const matches=passages(text,scope.variants);
        if(visual && !matches.length)matches.push({start:0,term:"مرشح دلالي يحتاج إلى تقييم",text:text.slice(0,480)});
        for(const hit of matches){
            const id=url+"|"+hit.start;
            if(seen.has(id))continue;
            seen.add(id);
            hits.push({server,citation,term:hit.term,text:hit.text,url});
        }
    }
    const deadline=Date.now()+155000;
    await Promise.all(servers.map(async server=>{
        try{
            const c=await connect(server,send);
            c.query=scope.query;
            const has=(n,k)=>c.catalog.some(t=>t.name===n&&(!k||Object.hasOwn(t.schema.properties,k)));
            let count=0;
            const call=async(name,args)=>{
                if(signal.aborted||Date.now()>deadline||++count>18)throw Error("بلغ البحث حد الوقت أو عدد الطلبات.");
                const e=await read(c,name,args,send);
                calls.push({server:server.id,label:server.label,tool:name});
                return e.data;
            };
            if(server.id==="shamela")return await scanShamela(scope,call,has,record,warn);
            if(!scope.book && server.id==="aljam3"){
                const opened=new Set();
                for(const q of scope.variants){
                    const hits=await call("search",{q,per_page:5});
                    for(const r of hits.results||[]){
                        const id=r.file_id+":"+r.page_number;
                        if(!positive(r.file_id)||!positive(r.page_number)||opened.has(id)||opened.size>=8)continue;
                        opened.add(id);
                        const data=await call("get_page",{file_id:r.file_id,page_number:r.page_number,max_chars:10000});
                        const p=data.page;
                        if(p?.file_id===r.file_id && p.page_number===r.page_number)
                            record(data.text?.content,"["+p.book?.title+" "+p.file_name+" ص "+p.page_number+"]("+p.url+")",server.id);
                    }
                }
                warn("اقتصر البحث العام في الجامع على عينة من الصفحات.");
                return;
            }
            if(!scope.book){
                const found=await call("ia_search_items",{query:scope.query,mediatype:"texts",rows:5});
                if(has("ia_search_book"))for(const item of (found.items||[]).slice(0,2)){
                    if(!archiveId(item.identifier))continue;
                    const result=await call("ia_search_book",{identifier:item.identifier,query:scope.query,max_documents:5,max_matches:4});
                    for(const m of result.matches||[])for(const p of m.pages||[]){
                        if(p.visual_text && p.visual_page_number && p.page_url)
                            record(p.visual_text,"["+item.title+" ص "+p.visual_page_number+"]("+p.page_url+")",server.id);
                    }
                }
                warn("بحث الأرشيف العام محدود بالفهرس وأول مادتين. حدّد عنوان الكتاب لتوسيع البحث داخله.");
                return;
            }
            await namedBook(server.id,scope,call,has,warn,record,progress);
        }catch(e){warn(server.label+" — "+e.message);}
    }));
    if(signal.aborted)throw Error("انتهت مهلة الاستقصاء.");
    if(!calls.length)throw Error([...notes].join("\n")||"لم يكتمل البحث.");
    const other=h=>norm(h.term)!==norm(scope.query)&&!norm(h.text).includes(norm(scope.query));
    if(scope.wantVariants)hits.sort((a,b)=>Number(other(b))-Number(other(a)));
    const evidence=hits.slice(0,32);
    if(hits.length>32)warn("اقتصر عرض الشواهد على ٣٢ موضعًا.");
    if(scope.wantVariants && scope.variants.length===1)warn("لم تتوفر صيغ بحث بديلة موثوقة.");
    const output=[];
    if(scope.wantVariants && !hits.some(other))warn("لم أعثر على تطابق مستقل لصيغة بديلة في النصوص المقروءة. لا تُعدّ إعادة اللفظ الأصلي صيغة أخرى.");
    for(let i=0;i<evidence.length;i+=6){
        const batch=evidence.slice(i,i+6);
        const window=n=>batch.map(({text,citation,term},j)=>({number:i+j+1,citation,term,text:text.slice(0,[500,340,270][n])}));
        try{
            const answer=await decide({request,context:{scope,task:"حلّل الشواهد المرقمة في هذه الدفعة فقط وأحل إلى أرقامها. ميّز اللفظ الأصلي عن البدائل وعن عكس الحكم وعن التشابه العارض. عبارات البحث ليست شواهد. لا تدّع الحصر ولا تضف اقتباسات أو روابط. ستلحق النصوص الأصلية آليًا."},
                transcript:window(0),retryTranscript:window,signal});
            if(answer.type==="answer")output.push(answer.text);
        }catch(e){warn("تعذر تحليل بعض الشواهد. أُبقيت النصوص المسترجعة.");break;}
    }
    if(!hits.length)output.push("لم أتحقق من نص مطابق في الصفحات المتاحة. لا يثبت ذلك غياب العبارة عن الكتاب.");
    if(evidence.length)output.push("**شواهد نصية من الصفحات، وقد تشمل تشابهًا لفظيًا**\n\n"+
        evidence.map((h,i)=>(i+1)+". «…"+h.text.trim()+"…» "+h.citation).join("\n\n"));
    output.push("عبارات البحث المقترحة: "+scope.variants.join("، ")+"، وعدد الصفحات ذات الروابط المقروءة: "+pages.size+". النتائج في حدود البحث المنفّذ.");
    return {provider:"duckai",model:settings.model,toolCalls:calls,answer:[...output,...notes].join("\n\n")};
}
module.exports={planSurvey,survey};
