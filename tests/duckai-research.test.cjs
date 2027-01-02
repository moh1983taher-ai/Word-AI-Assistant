const {test}=require("node:test");
const assert=require("node:assert/strict");
const {decode,research}=require("../src/taskpane/duckai-research");
const servers=[
    {id:"aljam3",tools:["search","get_page"],label:"الجامع"},
    {id:"shamela",tools:["shamela_find"],label:"الشاملة"},
    {id:"internet_archive",tools:["ia_search_items"],label:"الأرشيف"}
];
const settings={model:"luna",key:"unused-secret",approvedQuery:true};
const messages=[{text:"العادة محكمة"}];
test("SSE ignores notifications before response",()=>{
    assert.deepEqual(decode('event: message\ndata: {"method":"notifications/message"}\n\ndata: {"id":1,"result":{"ok":true}}\n\n'),{ok:true});
    assert.throws(()=>decode('{"id":1,"error":{"message":"offline"}}'),/offline/);
});
function stub(calls,failed){
    return async(s,method,name,args)=>{
        if(s.id===failed)throw Error("offline");
        if(method==="initialize")return {protocolVersion:"2025-06-18"};
        if(method==="tools/list")return {tools:s.tools.map(name=>({name,inputSchema:{properties:
            Object.fromEntries(["q","per_page","keywords","difficulty","query","mediatype","rows","page","file_id","page_number"].map(k=>[k,{}]))}}))};
        if(method==="tools/call"){
            calls.push([name,args]);
            return {content:[{type:"text",text:'{"file_id":42,"page_number":3}'}]};
        }
    };
}
const plan=data=>({type:"answer",text:JSON.stringify({mode:"lookup",...data})});
const reply=decision=>({ok:true,json:async()=>({choices:[{message:{content:JSON.stringify(decision)}}]})});
const simple=plan({query:"العادة محكمة"});
const book={query:"بناء القوي على الضعيف",book:"المبسوط",author:"السرخسي",variants:["القوي على الضعيف","بناء القوي"]};
const bookPlan=plan(book),surveyPlan=plan({...book,mode:"survey"});
const archivePlan=plan({...book,book:"الغاية",author:"السروجي",mode:"meaning"});
function mockModel(t,decisions){
    t.mock.method(global,"fetch",async(url,options)=>{
        assert.equal(url,"http://127.0.0.1:18080/v1/chat/completions");
        assert(!JSON.stringify(options).includes("unused-secret"));
        const content=JSON.stringify(decisions.shift());
        return {ok:true,json:async()=>({choices:[{message:{content}}]})};
    });
}
test("three sources and page lookup using DuckAI without cloud keys",async t=>{
    const calls=[];
    mockModel(t,[simple,{type:"tool",name:"get_page",args:{file_id:42,page_number:3}},{type:"answer",text:"نتيجة"}]);
    const result=await research(messages,settings,servers,stub(calls));
    assert.equal(result.answer,"نتيجة");
    assert.deepEqual(calls.map(c=>c[0]),["search","shamela_find","ia_search_items","get_page"]);
    assert.deepEqual(calls[1][1].keywords,[messages[0].text]);
    assert.equal(result.toolCalls.length,4);
});
test("manual multi-source search preserves partial results",async t=>{
    const calls=[];
    mockModel(t,[plan({query:"العادة"}),{type:"answer",text:"نتيجة"}]);
    const result=await research(messages,{...settings,approvedQuery:false},servers,stub(calls,"shamela"));
    assert.match(result.answer,/نتيجة.*الشاملة.*offline/s);
    assert.equal(calls[0][1].q,"العادة");
    assert.equal(result.toolCalls.length,2);
});
test("no model answer on total outage",async()=>{
    await assert.rejects(research(messages,settings,servers,async()=>{throw Error("offline");}),/offline/);
});
test("a partial identifier cannot open another record",async t=>{
    const calls=[];
    mockModel(t,[simple,{type:"tool",name:"get_page",args:{file_id:4,page_number:3}}]);
    const result=await research(messages,settings,servers.slice(0,1),stub(calls));
    assert.equal(calls.length,1);
    assert.match(result.answer,/معرّف/);
});

const library={...servers[1],tools:["shamela_find","shamela_find_scoped","shamela_open","shamela_open_many"]};
function libraryStub(calls){
    return async(s,method,name,args)=>{
        if(method==="tools/list")return {tools:s.tools.map(name=>({name,inputSchema:{properties:
            Object.fromEntries("keywords difficulty book_queries author_queries query book_names author_names pages context book_id page_id".split(" ").map(k=>[k,{}]))}}))};
        if(method!=="tools/call")return stub(calls)(s,method);
        calls.push([name,args]);
        if(name==="shamela_find")return {structuredContent:{evidence:{sources:[{book_id:1125,page_id:231,text:"شرح الوقاية"}]}}};
        return {structuredContent:{evidence:{sources:[{book_id:5423,page_id:250,text:"س".repeat(8000)+"بناء القوي على الضعيف"}]},
            results:[{book_id:5423,page_id:217}]}};
    };
}
const question=[{text:"ابحث عن «بناء القوي على الضعيف» في المبسوط للسرخسي"}];
test("named book requires scoped follow-up before answering, even with approved query",async t=>{
    const calls=[];
    mockModel(t,[bookPlan,{type:"answer",text:"نتيجة"}]);
    await research(question,settings,[library],libraryStub(calls));
    assert.deepEqual(calls,[
        ["shamela_find",{keywords:["بناء القوي على الضعيف"],difficulty:"hard",book_queries:["المبسوط"],author_queries:["السرخسي"]}],
        ["shamela_find_scoped",{query:"بناء القوي على الضعيف",difficulty:"hard",book_names:["المبسوط"],author_names:["السرخسي"]}]
    ]);
    const input=JSON.parse(global.fetch.mock.calls.at(-1).arguments[1].body);
    assert.match(input.messages.at(-1).content,/س+بناء القوي على الضعيف/);
});
test("manual plan and batch open keep page pairs outside initial evidence",async t=>{
    const calls=[];
    const pages=[{book_id:5423,page_id:250},{book_id:5423,page_id:217}];
    mockModel(t,[bookPlan,
        {type:"tool",name:"shamela_open_many",args:{pages,context:1}},{type:"answer",text:"نتيجة"}]);
    await research(question,{...settings,approvedQuery:false},[library],libraryStub(calls));
    assert.deepEqual(calls[2],["shamela_open_many",{pages,context:1}]);
});
test("reject page from a different book and unapproved follow-up text",async t=>{
    for(const [name,args] of [["shamela_open",{book_id:5423,page_id:231}],["shamela_find_scoped",{query:"بيانات خارج السؤال"}]]){
        const calls=[];
        mockModel(t,[bookPlan,{type:"tool",name,args}]);
        await research(question,settings,[library],libraryStub(calls));
        assert.equal(calls.length,2);
        t.mock.restoreAll();
    }
});
test("repeat searches can page through both other sources without adding new text",async t=>{
    const calls=[];
    mockModel(t,[simple,{type:"tool",name:"search",args:{q:"العادة",page:2}},
        {type:"tool",name:"ia_search_items",args:{query:"العادة",page:2}},
        {type:"answer",text:"نتيجة"}]);
    await research(messages,settings,[servers[0],servers[2]],stub(calls));
    assert.deepEqual(calls.map(([name])=>name),["search","ia_search_items","search","ia_search_items"]);
});

test("DuckAI 502 retries with smaller evidence without rerunning library calls",async t=>{
    const calls=[],sizes=[];
    t.mock.method(global,"fetch",async(_,options)=>{
        if(!sizes.length && global.fetch.mock.calls.length===0)return reply(simple);
        const body=JSON.parse(options.body);
        sizes.push(body.messages.at(-1).content.length);
        if(sizes.length===1)return {ok:false,status:502};
        return {ok:true,json:async()=>({choices:[{message:{content:'{"type":"answer","text":"ok"}'}}]})};
    });
    const send=stub(calls);
    const result=await research(messages,settings,[servers[0]],async(...args)=>{
        const response=await send(...args);
        return args[1]==="tools/call"?{structuredContent:{text:"س".repeat(25000)}}:response;
    });
    assert.equal(result.answer,"ok");
    assert.equal(calls.length,1);
    assert.ok(sizes[0]>sizes[1]);
});
test("persistent gateway error retains only returned Shamela page links",async t=>{
    const calls=[];
    t.mock.method(global,"fetch",async()=>global.fetch.mock.calls.length===0?reply(simple):({ok:false,status:502}));
    const send=stub(calls);
    const result=await research(messages,settings,[servers[1]],async(...args)=>{
        const response=await send(...args);
        return args[1]==="tools/call"?{structuredContent:{book_id:5423,page_id:250,
            citation:"https://shamela.ws/book/5423/250 https://shamela.ws/book/5423/251"}}:response;
    });
    assert.equal(global.fetch.mock.calls.length,4);
    assert.equal(calls.length,1);
    assert.match(result.answer,/502.*5423\/250/s);
    assert.doesNotMatch(result.answer,/5423\/251/);
});
test("DuckAI does not retry an invalid request",async t=>{
    t.mock.method(global,"fetch",async()=>({ok:false,status:400}));
    await assert.rejects(research(messages,settings,[servers[0]],stub([])),/400/);
    assert.equal(global.fetch.mock.calls.length,1);
});

test("explicit Shamela book request uses planning and avoids duplicate broad evidence",async t=>{
    const calls=[];
    const send=libraryStub(calls);
    mockModel(t,[bookPlan,{type:"answer",text:"نتيجة"}]);
    const question="ابحث عن قاعدة بناء القوي على الضعيف في كتاب المبسوط للسرخسي";
    for(const prefix of ["الشاملة ",""]){
        await research([{text:prefix+question}],{...settings,approvedQuery:false},[library],send);
        const input=JSON.parse(global.fetch.mock.calls.at(-1).arguments[1].body);
        const results=JSON.parse(input.messages.at(-1).content).toolResults;
        assert.deepEqual(results.map(e=>e.tool),["shamela_find_scoped"]);
        assert.match(results[0].text,/بناء القوي على الضعيف/);
        assert.deepEqual(calls.at(-1)[1],{query:"بناء القوي على الضعيف",book_names:["المبسوط"],author_names:["السرخسي"],difficulty:"hard"});
        t.mock.restoreAll();
        mockModel(t,[bookPlan,{type:"answer",text:"نتيجة"}]);
    }
});

const bookServers=[
    {...servers[0],tools:["list_books","search","get_page"]},
    {...servers[2],tools:["ia_search_items","ia_get_item","ia_get_text"]}
];
const bookRequest=[{text:"ابحث عن قاعدة بناء القوي على الضعيف في كتاب المبسوط للسرخسي"}];
function bookStub(calls,data){
    return async(s,m,n,args)=>{
        if(m==="tools/list"){
            const names=s.id==="internet_archive"?[...s.tools,"ia_search_book"]:s.tools;
            return {tools:names.map(name=>({name,inputSchema:{properties:Object.fromEntries(
                "q per_page file_id book_id page_number max_chars offset identifier query mediatype rows max_documents max_matches format max_files file find".split(" ").map(k=>[k,{}]))}}))};
        }
        if(m!=="tools/call")return stub(calls)(s,m);
        calls.push([n,args]);
        if(!data[n])throw Error("MCP HTTP 400");
        return {structuredContent:data[n]};
    };
}
const records={
    list_books:{books:[{id:2,title:"المبسوط",author:{name:"آخر"}},{id:9932,title:"المبسوط",author:{name:"السرخسي شمس الدين"}}]},
    search:{results:[{file_id:23982,page_number:125,book:{id:9932}}]},
    get_page:{page:{page_number:125,file_id:23982},text:{content:"نص من الجامع"}},
    ia_search_items:{items:[{identifier:"other",title:"المبسوط"},{identifier:"hanafi_07",title:"المبسوط - شمس الدين السرخسي"}]},
    ia_search_book:{matches:[{pages:[{visual_text:"نص مصور",visual_page_number:"218",page_url:"https://archive.org/details/hanafi_07/01/page/n217/mode/1up"}]}]}
};
test("named search resolves author, opens Aljam3 page and searches Archive volumes",async t=>{
    const calls=[];
    mockModel(t,[bookPlan,{type:"answer",text:"نتيجة"}]);
    await research(bookRequest,{...settings,approvedQuery:false},bookServers,bookStub(calls,records));
    const args=Object.fromEntries(calls);
    assert.equal(args.search.book_id,9932);
    assert.equal(args.get_page.file_id,23982);
    assert.equal(args.get_page.page_number,125);
    assert.equal(args.ia_search_items.query,"المبسوط السرخسي");
    assert.equal(args.ia_search_book.identifier,"hanafi_07");
    assert.equal(args.ia_search_book.query,"بناء القوي على الضعيف");
    const payload=global.fetch.mock.calls.at(-1).arguments[1].body;
    assert.match(payload,/نص مصور/);
    assert.match(payload,/نص من الجامع/);
});
test("older reader falls back to actual DjVuTXT file and flags OCR",async t=>{
    const calls=[];
    mockModel(t,[bookPlan,{type:"answer",text:"نتيجة"}]);
    const data={...records,ia_search_book:null,ia_get_item:{files:[{name:"02_djvu.txt",format:"DjVuTXT"}]},ia_get_text:{text:"نص"}};
    const result=await research(bookRequest,settings,[bookServers[1]],bookStub(calls,data));
    assert.equal(calls.at(-1)[1].file,"02_djvu.txt");
    assert.equal(calls.find(([n])=>n==="ia_get_text")[1].find,"بناء القوي على الضعيف");
    assert.ok(calls.some(([,a])=>a.find==="القوي على الضعيف"));
    assert.match(result.answer,/استكشافية/);
});
test("do not select an identically titled book by the wrong author",async t=>{
    const calls=[];
    mockModel(t,[bookPlan,{type:"answer",text:"نتيجة"}]);
    const result=await research(bookRequest,settings,[bookServers[0]],bookStub(calls,{list_books:{books:records.list_books.books.slice(0,1)}}));
    assert.equal(calls.length,1);
    assert.match(result.answer,/لم يتأكد/);
});

const topic={role:"user",text:"الشاملة ابحث عن قاعدة بناء القوي على الضعيف في كتاب المبسوط للسرخسي"};
const follow={role:"user",text:"جميل الآن اريد البحث عن صيغها الأخرى في كتاب المبسوط واظهر النص الذي وردت فيه"};
const variantPlan=plan({...book,mode:"variants",variants:["لا يبنى القوي على الضعيف"]});
function surveyStub(log){
    return async(s,m,n,a)=>{
        if(m==="tools/list")return {tools:s.tools.map(name=>({name,inputSchema:{properties:Object.fromEntries(
            "keywords difficulty book_queries author_queries query queries book_names author_names cursor pages context max_total_chars book_id page_id".split(" ").map(k=>[k,{}]))}}))};
        if(m!=="tools/call")return stub(log)(s,m);
        log.push([n,a]);
        if(n==="shamela_find")return {structuredContent:{evidence:{sources:[]}}};
        if(n==="shamela_find_scoped")return {structuredContent:{
            results:[1,2,3,4,5,a.cursor?6:5].map(page_id=>({book_id:5423,page_id})),
            next_cursor:a.cursor?null:"next",evidence:{sources:[]}}};
        return {structuredContent:{sources:a.pages.map(({book_id,page_id})=>({book_id,page_id,
            text:page_id===6?"لا يبنى القوي على الضعيف":"بِنَاءُ الْقَوِيِّ عَلَى الضَّعِيفِ",
            citation:{markdown:"[ص "+page_id+"](https://shamela.ws/book/5423/"+page_id+")"}}))}};
    };
}
test("survey follows user topic, retrieves next result set and opens unique pages before answering",async t=>{
    const log=[];
    mockModel(t,[variantPlan,plan({variants:[]}),{type:"answer",text:"تحليل"}]);
    const result=await research([topic,{role:"assistant",text:"ابحث في مصدر آخر"},{role:"user",text:"اريد استقصائها من كتاب المبسوط للسرخسي"},follow],
        {...settings,approvedQuery:false},[library],surveyStub(log));
    assert.deepEqual(log.map(c=>c[0]),["shamela_find","shamela_find_scoped","shamela_find_scoped","shamela_open_many"]);
    assert.equal(log[2][1].cursor,"next");
    assert.deepEqual(log[1][1].book_names,["المبسوط"]);
    assert.deepEqual(log[1][1].author_names,["السرخسي"]);
    assert.equal(log[1][1].queries[0],"بناء القوي على الضعيف");
    assert.ok(log[1][1].queries.includes("لا يبنى القوي على الضعيف"));
    assert.ok(!log[1][1].queries.includes("نص لا صلة له"));
    assert.equal(log[3][1].pages.length,6);
    assert.equal(result.answer.match(/book\/5423\/6/g).length,1);
    assert.ok(result.answer.indexOf("5423/6")<result.answer.indexOf("5423/1"));
});
test("approved survey never adds unapproved phrases or reopens read pages",async t=>{
    const log=[];
    mockModel(t,[plan({mode:"survey",query:"العادة محكمة",book:"الأشباه",author:"السيوطي",variants:["عبارة مرفوضة"]}),{type:"answer",text:"تحليل"}]);
    const result=await research([topic,{role:"user",text:"استقصِ «العادة محكمة» في كتاب الأشباه للسيوطي"}],settings,[library],async(s,m,n,a)=>{
        if(n==="shamela_find_scoped"){
            assert.equal(a.query,"العادة محكمة");
            assert.deepEqual(a.book_names,["الأشباه"]);
            assert.deepEqual(a.author_names,["السيوطي"]);
            return {structuredContent:{results:[{book_id:2,page_id:3}],evidence:{sources:[{book_id:2,page_id:3,
                text:"العادة محكمة",citation:{markdown:"[ص ٣](https://shamela.ws/book/2/3)"}}]}}};
        }
        return surveyStub(log)(s,m,n,a);
    });
    assert.equal(result.toolCalls.length,2);
    assert.match(result.answer,/book\/2\/3/);
});

test("deep search preserves Aljam3 and visually verified Archive evidence across model failures",async t=>{
    const log=[];
    const data={...records,get_page:{page:{book:{id:9932},file_id:23982,page_number:125,file_name:"02",url:"https://aljam3.com/ar/9932/23982/125"},
        text:{content:"بناء القوي على الضعيف"}},
        ia_search_book:{matches:[{document:"01",pages:[{visual_text:"بناء القوي على الضعيف",visual_page_number:"218",
            page_url:"https://archive.org/details/hanafi_07/01/page/n217/mode/1up"}]}]}};
    t.mock.method(global,"fetch",async()=>global.fetch.mock.calls.length===0?reply(surveyPlan):({ok:false,status:400}));
    const result=await research([{role:"user",text:"استقصِ «بناء القوي على الضعيف» في كتاب المبسوط للسرخسي"}],
        settings,bookServers,bookStub(log,data));
    assert.match(result.answer,/aljam3.com\/ar\/9932/);
    assert.match(result.answer,/archive.org\/details\/hanafi_07/);
    assert.match(result.answer,/تعذر تحليل/);
    assert.equal(result.answer.match(/23982\/125/g).length,1);
});

const archiveQuestion={role:"user",text:"أرشيف الإنترنت ابحث عن قاعدة: بناء القوي على الضعيف أو ما في معناها في كتاب الغاية للسروجي"};
function archiveStub(log,count){
    const files=Array.from({length:count},(_,i)=>({name:"part"+(i+1)+"_djvu.txt",format:"DjVuTXT"}));
    const data={ia_search_items:{items:[{identifier:"1_20200905_20200905_2102",title:"أحمد ابن إبراهيم السروجي الغاية شرح الهداية"}]},
        ia_get_item:{files,totalCount:count},ia_get_text:{text:""},ia_search_book:{matches:[]}};
    return async(s,m,n,args)=>{
        const result=await bookStub(log,data)(s,m,n,args);
        if(m==="tools/list")result.tools.find(t=>t.name==="ia_search_book").inputSchema.properties.alternate_queries={};
        if(n==="ia_get_text" && args.file==="part1_djvu.txt")return {structuredContent:{text:"نص غير مطابق"}};
        if(n==="ia_get_text" && args.file==="part3_djvu.txt" && args.find==="القوي على الضعيف")return {structuredContent:{text:"القوي على الضعيف"}};
        return result;
    };
}
test("Archive meaning search strips instructions, splits alternate queries and checks volume three",async t=>{
    const log=[];
    mockModel(t,[archivePlan,plan({variants:[]})]);
    const result=await research([archiveQuestion],{model:"luna",chatId:"archive-a"},[bookServers[1]],archiveStub(log,3));
    const scans=log.filter(([n])=>n==="ia_search_book");
    assert.equal(scans[0][1].query,"بناء القوي على الضعيف");
    assert.ok(scans.every(([,a])=>(a.alternate_queries||[]).length<=3));
    assert.deepEqual(log.filter(([n])=>n==="ia_get_text").slice(0,3).map(([,a])=>a.file),["part1_djvu.txt","part2_djvu.txt","part3_djvu.txt"]);
    assert.match(result.answer,/part3_djvu/);
    assert.doesNotMatch(result.answer,/part1_djvu/);
});
test("Archive continuation resumes pending volume in same chat without catalog lookup",async t=>{
    const log=[],send=archiveStub(log,25),opts={model:"luna",chatId:"archive-b"};
    mockModel(t,[archivePlan,plan({variants:[]})]);
    const first=await research([archiveQuestion],opts,[bookServers[1]],send);
    assert.match(first.answer,/تابع/);
    const previous=log.filter(([n])=>n==="ia_get_text").length;
    log.length=0;
    await research([archiveQuestion,{role:"user",text:"تابع"}],opts,[bookServers[1]],send);
    assert.equal(log[0][0],"ia_get_text");
    assert.equal(log[0][1].file,"part"+(previous+1)+"_djvu.txt");
    assert.equal(log[0][1].identifier,"1_20200905_20200905_2102");
    assert.ok(!log.some(([n])=>n==="ia_search_items"));
});

test("Arabic survey completes split pages, counts repeated occurrences and rejects embedded strings",async t=>{
    const log=[];
    mockModel(t,[surveyPlan,{type:"answer",text:"تحليل"},{type:"answer",text:"تحليل"}]);
    const text="وَبِنَاءُ القوي على الضعيف، فبناء القوي على الضعيف، ومبناء القوي على الضعيف، بناء القوي على الضعيفة.";
    const result=await research([{role:"user",text:"الشاملة استقصي جميع ضيع قاعدة بناء القوي على الضعيف في كتاب المبسوط للسرخسي"}],
        settings,[library],async(s,m,n,a)=>{
            if(n==="shamela_find_scoped"){
                assert.deepEqual(a.queries,["بناء القوي على الضعيف","القوي على الضعيف","بناء القوي"]);
                const sources=Array.from({length:8},(_,i)=>({book_id:5423,page_id:i+1,text:text.slice(0,14),next_cursor:"next",
                    citation:{markdown:"[ص](https://shamela.ws/book/5423/"+(i+1)+")"}}));
                return {structuredContent:{results:[...sources,...sources],evidence:{sources}}};
            }
            if(n==="shamela_open_many"){
                assert.equal(a.pages.length,8);
                assert.ok(a.pages.every(p=>p.cursor==="next"));
                return {structuredContent:{sources:a.pages.map(p=>({...p,offset:14,text:text.slice(14)}))}};
            }
            return surveyStub(log)(s,m,n,a);
        });
    assert.match(result.answer,/16، وعدد الصفحات المطابقة 8/);
    assert.equal(result.toolCalls.length,3);
});
test("frequency request separates a shorter discovery phrase from exact occurrences",async t=>{
    mockModel(t,[surveyPlan,{type:"answer",text:"تحليل"}]);
    const result=await research([{role:"user",text:"كم مرة وردت قاعدة بناء القوي على الضعيف في كتاب المبسوط للسرخسي؟"}],settings,[library],surveyStub([]));
    assert.match(result.answer,/5، وعدد الصفحات المطابقة 5/);
    assert.match(result.answer,/للمراجعة 1/);
});

test("original question and live tools reach the planner; empty OCR triggers new terms without resending the instructions",async t=>{
    const log=[];
    mockModel(t,[plan({...book,book:"الغاية",author:"السروجي",mode:"meaning",variants:[],routes:{internet_archive:"ia_get_text"}}),
        plan({variants:["بناء الأقوى على الأضعف","بناء الأقوى على الأضعف",book.query]})]);
    await research([archiveQuestion],{model:"luna"},[bookServers[1]],archiveStub(log,3));
    const input=JSON.parse(JSON.parse(global.fetch.mock.calls[0].arguments[1].body).messages.at(-1).content);
    assert.equal(input.request,archiveQuestion.text);
    assert.ok(input.context.tools.internet_archive.includes("ia_get_text"));
    const terms=log.filter(([n])=>n==="ia_get_text").map(([,a])=>a.find);
    assert.deepEqual(terms,[book.query,book.query,book.query,...Array(3).fill("بناء الأقوى على الأضعف")]);
    assert.equal(log.filter(([n])=>n==="ia_search_items").length,1);
    assert.ok(!log.some(([n])=>n==="ia_search_book"));
});
test("invalid plans cannot leak unapproved context or fall back to raw instructions",async t=>{
    const log=[];
    mockModel(t,[plan({query:"بيانات خاصة"}),{type:"answer",text:"invalid"}]);
    await assert.rejects(research(messages,{...settings,originalRequest:"بيانات خاصة"},[library],libraryStub(log)),/خطة البحث/);
    assert.equal(log.length,0);
});

test("Archive local corpus compares editions, checks images and reuses indexed volumes",async()=>{
    const {namedBook}=require("../src/taskpane/book-research");
    const scope={book:"الغاية",author:"السروجي",query:book.query,variants:[book.query]};
    const items=["short","full","wrong"].map(identifier=>({identifier,title:"الغاية فی شرح الهداية"}));
    let downloads=0,images=0;
    const raw="وَبِنَاءُ القَوِىّ على الضعيف";
    const has=()=>true;
    has.archiveRead=async({identifier,file})=>{
        if(file){downloads++;return raw;}
        return JSON.stringify({metadata:{identifier,description:identifier==="wrong"?"آخر":"السروجي"},
            files:Array.from({length:identifier==="short"?3:identifier==="full"?15:20},(_,i)=>({
                name:i+"_djvu.txt",format:"DjVuTXT",size:Buffer.byteLength(raw)}))});
    };
    const call=async(n,a)=>{
        if(n==="ia_search_items")return {items};
        assert.equal(n,"ia_search_book");assert.equal(a.identifier,"full");images++;
        return {matches:[]};
    };
    for(let i=0;i<2;i++){
        const state={scope};
        await namedBook("internet_archive",scope,call,has,()=>{},()=>{},state);
        assert.equal(state.identifier,"full");
        assert.equal(state.localPending.length,4);
        await namedBook("internet_archive",scope,call,has,()=>{},()=>{},state);
        assert.ok(state.finished);
    }
    assert.equal(downloads,15);
    assert.equal(images,30);
});
test("Arabic OCR tolerates a typo and intervening words without reversing anchors",()=>{
    const {fold,locate}=require("../src/taskpane/archive-corpus");
    assert.ok(locate(fold("بناء حكم القوي على الضعيفف"),[book.query])[0].approx);
    assert.equal(locate(fold("بناء الضعيف على القوي"),[book.query]).length,0);
});
