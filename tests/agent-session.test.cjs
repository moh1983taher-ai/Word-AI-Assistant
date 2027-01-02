"use strict";
const assert=require("node:assert/strict");
const {runAgentChat}=require("../src/taskpane/agent-chat-runtime");
const {parseDecision,createProviderAdapter}=require("../src/taskpane/provider-adapter");
const {confirmEdit}=require("../src/taskpane/agent-session");
const test=require("node:test");
const tool=(name,args={})=>({type:"tool",name,args});
const answer=text=>({type:"answer",text});
function fixture(provider="duckai"){
    const store=new Map(),events=[],queue=[];
    let source="نص قديم",writes=0,reads=0;
    const options={messages:[],settings:{provider,model:"test"},endpoint:"https://example.invalid",chatId:1,project:{id:3},
        storage:{getItem:k=>store.get(k),setItem:(k,v)=>store.set(k,v),removeItem:k=>store.delete(k)},
        onActivity:(...event)=>events.push(event),
        word:{run:fn=>fn({document:{getSelection:()=>({text:source,load(){}})},sync:async()=>{}})},
        approveEdit:async()=>true,
        revision:{capture:async()=>({id:"s"+(++reads),targetType:"selection",originalText:source}),
            apply:async r=>{
                assert.equal(source,r.originalText);
                if(r.preflightOnly)return {preflight:true};
                writes++;source=r.text;return {applied:true};
            },release:async()=>{}},
        fetchImpl:async(url,{body})=>{
            const b=JSON.parse(body);
            const input=JSON.parse(b.messages?.at(-1).content??b.contents.at(-1).parts[0].text);
            assert(queue.length,"Unexpected model request");
            const next=queue.shift();
            const value=typeof next==="function"?next(input):next;
            const text=typeof value==="string"?value:JSON.stringify(value);
            return {ok:true,json:async()=>provider==="gemini"?{candidates:[{content:{parts:[{text}]}}]}:
                {choices:[{message:{content:text}}]}};
        }};
    return {options,queue,store,events,run:request=>runAgentChat({...options,request}),state:()=>[source,reads,writes]};
}
const proposal=tool("propose_edit",{target:"selection",selectionId:"s1",replacement:"نص جديد\n"});
for(const provider of ["gemini","duckai"]){
    test(provider+" deferred preview, rejection and chat isolation",async()=>{
        const f=fixture(provider);
        f.queue.push(tool("read_selection"),proposal);
        assert.match(await f.run("اقترح تعديلا"),/نص جديد/);
        assert.deepEqual(f.state(),["نص قديم",1,0]);
        f.options.chatId=2;f.queue.push(answer("لا معاينة"));
        assert.equal(await f.run("اعتمد التعديل"),"لا معاينة");
        f.options.chatId=1;f.options.approveEdit=async()=>false;
        assert.match(await f.run("اعتمد التعديل"),/لم/);
        assert.deepEqual(f.state(),["نص قديم",1,0]);
    });
    test(provider+" retries invalid JSON and missing partial match then applies once",async()=>{
        const f=fixture(provider);
        f.queue.push(tool("read_selection"),"broken",tool("propose_edit",{target:"selection",original:"غائب",replacement:"جديد"}),proposal);
        assert.match(await f.run("عدل النص"),/تم تطبيق/);
        assert.deepEqual(f.state(),["نص جديد",1,1]);
        assert(f.events.some(e=>e[1]==="failed"));
    });
    test(provider+" last step and partial edit",async()=>{
        const f=fixture(provider);
        f.queue.push(tool("read_selection"),...Array(22).fill(tool("instructions",{profile:"execution"})),
            tool("propose_edit",{target:"selection",original:"قديم",replacement:"جديد"}));
        await f.run("عدل التحديد");
        assert.deepEqual(f.state(),["نص جديد",1,1]);
    });
    test(provider+" single native call",async()=>{
        const decide=createProviderAdapter({provider,model:"test",endpoint:"test",fetchImpl:async()=>({ok:true,
            json:async()=>provider==="gemini"?{candidates:[{content:{parts:[{functionCall:{name:"read_selection",args:{}}}]}}]}:
            {choices:[{finish_reason:"tool_calls",message:{tool_calls:[{function:{name:"read_selection",arguments:"{}"}}]}}]}})});
        assert.deepEqual(await decide({request:"اقرأ"}),tool("read_selection"));
    });
}
test("literal paragraph breaks and competing decisions",()=>{
    assert.equal(parseDecision('{"type":"answer","text":"أ\rب\nج\tد"}').text,"أ\rب\nج\tد");
    assert.throws(()=>parseDecision(JSON.stringify(proposal)+JSON.stringify(proposal)));
    assert.throws(()=>parseDecision("ignore "+JSON.stringify(tool("read_document"))));
});
test("research progress survives interruption and respects memory scopes",async()=>{
    const f=fixture("gemini");
    await f.run("احفظ مشروع مصطلح");
    await f.run("احفظ محادثة خاص");
    f.options.searchSource=async()=>({answer:"بحث",sources:[]});
    f.options.approveSearch=async()=>true;
    f.queue.push(tool("plan_task",{steps:[{goal:"قراءة",tool:"read_selection"},{goal:"توثيق",tool:"research_source"}]}),
        tool("read_selection"),()=>{throw Error("offline");});
    await assert.rejects(f.run("ابحث"),/offline/);
    f.queue.push(({context})=>{
        assert.equal(context.task.next,1);
        assert.equal(context.memory.length,2);
        return tool("research_source",{server:"aljam3",query:"بحث"});
    },answer("اكتمل"));
    assert.equal(await f.run("استأنف"),"اكتمل");
    assert.deepEqual(f.state(),["نص قديم",1,0]);
    f.options.chatId=2;
    f.queue.push(({context})=>{assert.equal(context.memory.length,1);return answer("ok");});
    await f.run("سؤال");
    assert.match(await f.run("استأنف"),/لا توجد/);
});
test("dialog renders text and checks current chat before acceptance",async()=>{
    const nodes=[];
    const doc={createElement:()=>({style:{},appendChild:n=>nodes.push(n),remove(){},showModal(){},focus(){}}),body:{appendChild(){}}};
    let active=true;
    const result=confirmEdit(doc,{original:"قديم",replacement:"<b>نص</b>"},()=>active);
    assert(nodes.some(n=>n.textContent==="<b>نص</b>"));
    active=false;nodes.at(-1).onclick();
    assert.equal(await result,false);
});
test("premature answer retries against existing tracked selection",async()=>{
    const f=fixture();
    f.queue.push(tool("read_selection"),answer("تم"),proposal);
    await f.run("عدل التحديد");
    assert.deepEqual(f.state(),["نص جديد",1,1]);
});
test("deferred approval needs no model round trip",async()=>{
    const f=fixture();
    f.queue.push(tool("read_selection"),proposal);
    await f.run("معاينة فقط");
    await f.run("اعتمد التعديل");
    assert.deepEqual(f.state(),["نص جديد",1,1]);
});
test("no external request without approval",async()=>{
    const f=fixture("gemini");
    let calls=0;
    f.options.searchSource=()=>{calls++;};
    f.options.approveSearch=async()=>false;
    f.queue.push(tool("research_source",{server:"shamela",query:"بحث"}),answer("توقف"));
    await f.run("بحث");
    assert.equal(calls,0);
});
test("Gemini MCP source, scoped evidence and task cleanup",async()=>{
        const f=fixture("gemini");
        f.options.approveSearch=async()=>true;
        f.options.searchSource=async()=>({answer:"مرجع خاص"});
        f.queue.push(tool("plan_task",{steps:[{tool:"research_source",goal:"توثيق"}]}),
            tool("research_source",{server:"shamela",query:"دليل"}),()=>{throw Error("offline");});
        await assert.rejects(f.run("ابحث"),/offline/);
        assert(!JSON.stringify([...f.store]).includes("مرجع خاص"));
        f.queue.push(({context})=>{
            assert.match(context.task.recentEvidence[0].excerpt,/مرجع خاص/);
            return answer("تم");
        });
        await f.run("استأنف");
        assert.equal(f.store.size,0);
});

test("MCP evidence appears once in the active request",async()=>{
    const f=fixture("gemini");
    f.options.approveSearch=async()=>true;
    f.options.searchSource=async()=>({answer:"نص الدليل"});
    f.queue.push(tool("plan_task",{steps:[{tool:"research_source",goal:"المراجعة"}]}),
        tool("research_source",{server:"aljam3",query:"دليل"}),input=>{
            assert.equal(input.toolResults.at(-1).result.answer,"نص الدليل");
            assert.deepEqual(input.context.task.recentEvidence,[]);
            return answer("تم");
        });
    await f.run("راجع النص");
});

test("DuckAI offers MCP and waits for approval",async()=>{
    const f=fixture("duckai");
    const calls=[];
    f.options.approveSearch=async(server,q)=>{calls.push([server,q]);return false;};
    f.options.searchSource=async()=>calls.push("unexpected");
    f.queue.push(tool("research_source",{server:"shamela",query:"العادة محكمة"}),answer("أُلغي"));
    await f.run("ابحث");
    assert.deepEqual(calls,[["shamela","العادة محكمة"]]);
});

test("DuckAI preserves original intent locally and keeps approved search separate",async()=>{
    const f=fixture(),calls=[];
    const request="استقص جميع مواضع العادة محكمة في كتاب الأشباه للسيوطي";
    f.options.approveSearch=async(server,q)=>{calls.push(q);return true;};
    f.options.searchSource=async(server,q,original)=>{calls.push(q,original);return {answer:"تم"};};
    f.queue.push(tool("research_source",{server:"shamela",query:"العادة محكمة"}),answer("تم"));
    await f.run(request);
    assert.deepEqual(calls,["العادة محكمة","العادة محكمة",request]);
});
