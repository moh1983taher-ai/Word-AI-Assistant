"use strict";
const {namedBook,archiveId}=require("./book-research");
const norm=s=>String(s||"").normalize("NFD").replace(/[\p{M}ـ]/gu,"").replace(/\s+/g," ").trim();
const intent=s=>/^(?:تابع|واصل|اكمل|استكمل)[.،!؟]*$|او معناها?|بمعناها?|احصر|^عدّ? |كم (?:مرة|مرات|موضع)|عدد (?:مرات|مواضع)|استقص|جميع صيغ|كل صيغ|استقر[اء]|استوعب|جميع (?:ال)?مواضع|كل (?:ال)?مواضع|تتبع|صيغ(?:ها|ة اخرى|ة بديلة| مختلفة| بديلة| اخرى)|الصيغ|الفاظها|عبارات اخرى|اظهر النص|انقل النص|هات النص|النص الكامل|تحقق من النص|استكمل البحث|تابع البحث/.test(norm(s));
const key=p=>p.book_id+":"+p.page_id;
const positive=n=>Number.isSafeInteger(n)&&n>0;
const textOf=m=>String(m.text||m.content||"");

// A self-contained book lookup needs no provider round trip to plan the query.
function explicitBookSearch(request){
    const match=request.match(/^(?:@?(?:(?:المكتبة\s+)?الشاملة|الجامع|أرشيف الإنترنت)\s+)?(?:(?:ابحث|بحث)\s+عن|(?:استقص[يِ]?|تتبع|احصر|عدّ?|كم مرة وردت?)(?:\s+(?:جميع|كل))?(?:\s+(?:ال)?(?:صيغ|ضيع|مواضع|الفاظ|ألفاظ))?)\s+(?:(?:قاعدة|عبارة|نص)\s+)?(.{2,300}?)\s+في\s+كتاب\s+(.{2,100}?)\s+ل(ل[\u0621-\u064a]+)[.؟!]?$/u);
    if(!match) return null;
    const clean=value=>value.trim().replace(/^[«"“]|[»"”]$/gu,"").trim();
    const query=clean(match[1]),book=clean(match[2]);
    if(/^(?:صيغها|مواضعها|هذه القاعدة|ها|ها كلها)$/.test(norm(query)))return null;
    return query && book ? {query,book,author:"ا"+match[3],difficulty:"hard"} : null;
}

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
    const query=String(raw||"").replace(/\s+(?:[أا]و\s+معناها?|بمعناها?)\s*$/u,"").trim();
    if(!norm(query) || (follow && !prior && /^(صيغها|استقصائها|هذه القاعدة|صيغها الاخرى)$/.test(norm(query))) || query.length>500 || query===book) throw Error("اذكر العبارة المراد استقصاؤها أو ضعها بين علامتي اقتباس.");
    const variants=[query];
    if(wantMeaning || /احصر|كم |عدد |صيغ|استقص|تتبع|استقر|الفاظ|مواضع|عبارات اخرى/.test(norm(request))){
        const words=norm(query).split(" ");
        const anchors=words.map(w=>w.replace(/^ال/,"")).filter(w=>w.length>=3&&!["على","الى","الذي","هذا"].includes(w));
        const add=v=>{
            if(typeof v!=="string"||v.length>150||!/^([\u0621-\u064a\u064b-\u0652 ]+)$/u.test(v))return;
            if(norm(v).length>=3 && !variants.some(q=>norm(q)===norm(v))&&variants.length<7)variants.push(v.trim());
        };
        if(words.length>=3){
            // Searching without the first word also finds attached prefixes and verb forms.
            add(words.slice(-Math.min(3,words.length-1)).join(" "));
            add(words.slice(0,2).join(" "));
        }
        if(!approved && Array.isArray(plan.variants)){
            for(const v of plan.variants.slice(0,5)){
                if(anchors.some(w=>norm(v).includes(w)))add(v);
            }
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
        for(let i=clean.indexOf(q);i>=0;i=clean.indexOf(q,i+1)){
            const prefix=clean.slice(Math.max(0,i-4),i).match(/[\p{L}\p{N}]+$/u)?.[0]||"";
            if(!/^[وف]?[بكل]?$/u.test(prefix) || /[\p{L}\p{N}]/u.test(clean[i+q.length]||""))continue;
            if(hits.some(h=>i<h.end && i+q.length>h.start))continue;
            hits.push({start:i,end:i+q.length,exact:term===terms[0],term,text:text.slice(Math.max(0,offsets[i]-130),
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
            if(!positive(p.book_id)||!positive(p.page_id)||!p.text)continue;
            const prev=pages.get(key(p));
            if(!prev || p.text.length>prev.text.length)pages.set(key(p),{...p});
        }
        for(const p of [...(data.results||[]),...(data.layers||[]).flatMap(l=>l.results||[])]){
            if(positive(p.book_id)&&positive(p.page_id))pending.set(key(p),p);
        }
        if(data.partial||data.errors?.length||data.skipped?.length)warn("أعادت الشاملة بيانات جزئية.");
    }
    if(book||author){
        const args={difficulty:"hard",...(has("shamela_find_scoped","limit")?{limit:20}:{}),...(book?{book_names:[book]}:{}),...(author?{author_names:[author]}:{})};
        const multi=variants.length>1&&has("shamela_find_scoped","queries");
        const batches=multi?[{queries:variants}]:variants.map(query=>({query}));
        for(const batch of batches){
            let cursor;
            for(let i=0;i<5;i++){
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
                if(i===4 || pending.size>=64 || cursor===result.next_cursor || !has("shamela_find_scoped","cursor")){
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
    const queue=[];
    const queued=new Set();
    function enqueue(p){
        const {book_id,page_id,next_cursor:cursor}=p;
        const id=key(p)+"|"+(cursor||"");
        if(queued.has(id)){warn("تكرر مؤشر القراءة لإحدى الصفحات.");return;}
        queued.add(id);
        queue.push({book_id,page_id,...(cursor?{cursor}:{})});
    }
    for(const p of pages.values())if(p.next_cursor)enqueue(p);
    for(const [id,p] of pending){
        if(pages.has(id))continue;
        if(queued.size>=72){warn("تجاوزت النتائج حد القراءة في هذه الجولة.");break;}
        enqueue({book_id:p.book_id,page_id:p.page_id});
    }
    let many=has("shamela_open_many");
    for(let round=0;queue.length && round<12;round++){
        const batch=queue.splice(0,many?8:1);
        try{
            let sources;
            if(many){
                const opened=await call("shamela_open_many",{pages:batch,context:0,max_total_chars:60000});
                sources=opened.sources||[];
            }else if(has("shamela_open")){
                sources=[await call("shamela_open",batch[0])];
            }else break;
            for(const req of batch){
                const id=key(req),prev=pages.get(id);
                const next=sources.find(p=>key(p)===id && p.text);
                if(!next){warn("تعذّرت قراءة بعض صفحات الشاملة.");continue;}
                const page={...next,citation:next.citation||prev?.citation};
                if(req.cursor){
                    if(next.offset!=null && next.offset!==Array.from(prev.text).length){
                        warn("تعذر وصل مقطعين من الصفحة.");continue;
                    }
                    page.text=prev.text+next.text;
                }
                pages.set(id,page);
                if(page.next_cursor)enqueue(page);
            }
        }catch(e){
            if(many && has("shamela_open")){many=false;queue.unshift(...batch);continue;}
            warn(e.message);break;
        }
    }
    if(queue.length || [...pending.keys()].some(id=>!pages.has(id)))warn("لم تكتمل قراءة جميع الصفحات المرشحة.");
    for(const p of pages.values()){
        const text=p.text;
        if(p.next_cursor)warn("بعض صفحات الشاملة لم تُقرأ إلى نهايتها.");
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
            hits.push({exact:!!hit.exact,server,citation,term:hit.term,text:hit.text,url});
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
    const other=h=>!h.exact;
    if(scope.wantVariants)hits.sort((a,b)=>Number(other(b))-Number(other(a)));
    else hits.sort((a,b)=>Number(b.exact)-Number(a.exact));
    const evidence=hits.slice(0,32);
    if(hits.length>32)warn("اقتصر عرض الشواهد على ٣٢ موضعًا.");
    if(scope.wantVariants && scope.variants.length===1)warn("لم تتوفر صيغ بحث بديلة موثوقة.");
    const exact=hits.filter(h=>h.exact);
    const output=["**حصيلة النصوص المقروءة** — عدد مرات ورود «"+scope.query+"» مع احتساب اللواصق "+exact.length+
        "، وعدد الصفحات المطابقة "+new Set(exact.map(h=>h.url)).size+". عدد الشواهد الأخرى المرشحة للمراجعة "+(hits.length-exact.length)+
        ". العدّ بحسب الصفحات في كل مصدر، وقد تتكرر الطبعات."];
    for(const server of servers){
        const found=exact.filter(h=>h.server===server.id);
        if(found.length && servers.length>1)output.push(server.label+" — "+found.length+" من المطابقات اللفظية.");
    }
    if(scope.wantVariants && !hits.some(other))warn("لم أعثر على تطابق مستقل لصيغة بديلة في النصوص المقروءة. لا تُعدّ إعادة اللفظ الأصلي صيغة أخرى.");
    for(let i=0;i<evidence.length;i+=6){
        const batch=evidence.slice(i,i+6);
        const window=n=>batch.map(({text,citation,term,exact},j)=>({exact,number:i+j+1,citation,term,text:text.slice(0,[500,340,270][n])}));
        try{
            const answer=await decide({request,context:{scope,task:"لا تذكر عددًا إجماليًا. حلّل الشواهد المرقمة في هذه الدفعة فقط وأحل إلى أرقامها. ميّز اللفظ الأصلي عن البدائل وعن عكس الحكم وعن التشابه العارض. عبارات البحث ليست شواهد. لا تدّع الحصر ولا تضف اقتباسات أو روابط. ستلحق النصوص الأصلية آليًا."},
                transcript:window(0),retryTranscript:window,signal});
            if(answer.type==="answer")output.push(answer.text);
        }catch(e){warn("تعذر تحليل بعض الشواهد. أُبقيت النصوص المسترجعة.");break;}
    }
    if(!hits.length)output.push("لم أتحقق من نص مطابق في الصفحات المتاحة. لا يثبت ذلك غياب العبارة عن الكتاب.");
    if(evidence.length)output.push("**شواهد نصية من الصفحات، وقد تشمل تشابهًا لفظيًا**\n\n"+
        evidence.map((h,i)=>(i+1)+". "+(h.exact?"مطابق":"مرشّح")+" «…"+h.text.trim()+"…» "+h.citation).join("\n\n"));
    output.push("عبارات البحث المقترحة: "+scope.variants.join("، ")+"، وعدد الصفحات ذات الروابط المقروءة: "+pages.size+". النتائج في حدود البحث المنفّذ.");
    if(notes.size)output.splice(1,0,...notes);
    return {provider:"duckai",model:settings.model,toolCalls:calls,answer:[...output].join("\n\n")};
}
module.exports={planSurvey,survey,explicitBookSearch,intent};
