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
            Object.fromEntries(["q","per_page","keywords","difficulty","query","mediatype","rows","file_id","page_number"].map(k=>[k,{}]))}}))};
        if(method==="tools/call"){
            calls.push([name,args]);
            return {content:[{type:"text",text:'{"file_id":42,"page_number":3}'}]};
        }
    };
}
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
    mockModel(t,[{type:"tool",name:"get_page",args:{file_id:42,page_number:3}},{type:"answer",text:"نتيجة"}]);
    const result=await research(messages,settings,servers,stub(calls));
    assert.equal(result.answer,"نتيجة");
    assert.deepEqual(calls.map(c=>c[0]),["search","shamela_find","ia_search_items","get_page"]);
    assert.deepEqual(calls[1][1].keywords,[messages[0].text]);
    assert.equal(result.toolCalls.length,4);
});
test("manual multi-source search preserves partial results",async t=>{
    const calls=[];
    mockModel(t,[{type:"answer",text:"العادة"},{type:"answer",text:"نتيجة"}]);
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
    mockModel(t,[{type:"tool",name:"get_page",args:{file_id:4,page_number:3}}]);
    const result=await research(messages,settings,servers.slice(0,1),stub(calls));
    assert.equal(calls.length,1);
    assert.match(result.answer,/معرّف/);
});
