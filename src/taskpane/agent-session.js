"use strict";

const labels={
    read_selection:"قراءة التحديد",read_document:"قراءة المستند",read_footnotes:"قراءة الحواشي",
    search_document:"البحث في المستند",search_library:"البحث في المكتبة",search_memory:"استرجاع الذاكرة",
    research_source:"البحث في المصدر الخارجي",instructions:"تحميل التعليمات",propose_edit:"فحص التعديل",
    plan_task:"تخطيط المهمة",approval:"مراجعة التعديل",apply:"التطبيق والتحقق"
};

// Retain bounded research results in this pane only. Word reads must be refreshed.
const evidence=new WeakMap();
// Persist only an explicit plan and its read-only milestones. Never replay a write.
function session({storage,chatId,project,document,settings,request,onActivity}){
    const active=storage && chatId!=null;
    if(active && !evidence.has(storage)) evidence.set(storage,new Map());
    const cache=active?evidence.get(storage):null;
    const projectKey=project?.id??null;
    const scope=JSON.stringify([settings.provider,projectKey,document?.id??null,chatId]);
    const key="agent.task."+scope;
    const keys={عام:"agent.preferences",محادثة:"agent.memory."+scope};
    if(projectKey!==null) keys["مشروع"]="agent.project."+JSON.stringify(projectKey);
    const get=k=>active?storage.getItem(k)||"":"";
    const command=request.trim().match(/^(احفظ|اعرض|امسح) (عام|مشروع|محادثة)(?:\s+([\s\S]+))?$/);
    let response;
    if(active && command){
        const [,op,kind,value]=command, k=keys[kind];
        if(!k) response="لا يوجد مشروع نشط.";
        else if(op==="اعرض") response=get(k)||"الذاكرة فارغة.";
        else if(op==="امسح"){ storage.removeItem(k); response="تم مسح الذاكرة المحددة."; }
        else if(!value || value.length>4000) response="اكتب من حرف إلى ٤٠٠٠ حرف.";
        else { storage.setItem(k,value); response="حُفظت الملاحظة محل السابقة."; }
    }
    let task;
    try { task=JSON.parse(get(key)); } catch {}
    const resume=/^(استأنف|تابع المهمة|resume)$/i.test(request.trim());
    if(active && request.trim()==="حالة المهمة")response=task?task.steps.map((item,i)=>
        (i<task.next?"✓ ":"○ ")+item.goal).join("\\n"):"لا توجد مهمة محفوظة.";
    if(active && request.trim()==="ألغ المهمة"){ storage.removeItem(key); cache.delete(key); response="أُلغيت المهمة."; }
    if(resume && !task) response="لا توجد مهمة محفوظة في هذه المحادثة.";
    if(!resume) task=null;
    const save=()=>{if(active)storage.setItem(key,JSON.stringify(task));};
    const activity=(name,state)=>onActivity?.(labels[name]||"أداة",state);
    function register(registry){
        if(active) registry.register("plan_task",{
            description:"Before a long research task, plan ordered read-only steps. Each successful listed tool completes one step. Use unique short goal descriptions. Never include document text or credentials.",
            schema:{type:"object",properties:{steps:{type:"array",maxItems:24,items:{type:"object",
                properties:{goal:{type:"string",minLength:1,maxLength:160},tool:{type:"string",enum:registry.catalog().filter(t=>!t.writes && /^(read_|search_|research_source)/.test(t.name)).map(t=>t.name)}},required:["goal","tool"]}}},required:["steps"]},
            validate:a=>a.steps.length>0, writes:false,
            execute:async({steps})=>{
                if(!task){
                    if(get(key)) throw new Error("استأنف المهمة المحفوظة أو ألغها أولًا.");
                    cache.delete(key); task={steps,next:0,completed:[]}; save();
                }
                return task;
            }
        });
    }
    return {response,register,activity,scope,preferences:get(keys.عام),
        memory:Object.entries(keys).filter(([k])=>k!=="عام").map(([k,v])=>({scope:k,text:get(v)})).filter(x=>x.text),
        get task(){return task?{...task,recentEvidence:cache.get(key)||[]}:null;},
        step(name,result){
            if(task?.steps?.[task.next]?.tool===name && result && !result.error && !result.editError){
                if(["search_library","research_source"].includes(name)){
                    const entries=cache.get(key)||[];
                    entries.push({step:task.next,excerpt:JSON.stringify(result).slice(0,3000)});
                    if(cache.size>=8 && !cache.has(key))cache.delete(cache.keys().next().value);
                    cache.set(key,entries.slice(-4));
                }
                task.completed.push({tool:name,goal:task.steps[task.next].goal});
                task.next++; save();
            }
        },
        finish(){if(task && task.next===task.steps.length){storage.removeItem(key);cache.delete(key);}}
    };
}
module.exports={session};

// Render provider content as text, including line breaks and numbered references.
module.exports.confirmEdit=function confirmEdit(doc,preview,current){
    if(!current())return false;
    return new Promise(resolve=>{
        const dialog=doc.createElement("dialog");
        dialog.dir="rtl";
        dialog.setAttribute?.("aria-label","معاينة التعديل");
        dialog.style.cssText="box-sizing:border-box;width:calc(100% - 24px);max-width:760px;max-height:88vh;overflow:auto;border:1px solid #cbd5e1;border-radius:12px;padding:16px;background:Canvas;color:CanvasText;font-family:inherit;text-align:right;box-shadow:0 12px 36px #0003";
        function add(tag,text){
            const node=doc.createElement(tag);
            node.textContent=text;
            dialog.appendChild(node);
            return node;
        }
        add("h3",preview.target==="selection"?"مراجعة التحديد":"مراجعة تعديل المستند").style.cssText="margin:0 0 14px;font-size:17px;font-weight:700";
        for(const [label,value] of [["النص الأصلي",preview.original],["النص المقترح",preview.replacement]]){
            add("strong",label).style.cssText="display:block;font-size:13px;margin:12px 0 6px";
            const block=add("p",value);
            block.dir="auto";
            block.style.cssText="box-sizing:border-box;white-space:pre-wrap;overflow-wrap:anywhere;line-height:1.95;font-family:Tahoma,Arial,sans-serif;font-size:14px;text-align:start;padding:12px;margin:0 0 14px;border:1px solid #94a3b866;border-inline-start:3px solid "+(label==="النص الأصلي"?"#94a3b8":"#39866a")+";border-radius:8px;background:color-mix(in srgb, CanvasText 4%, Canvas);max-height:32vh;overflow:auto";
        }
        const finish=accepted=>{dialog.remove();resolve(accepted && current());};
        const reject=add("button","رفض التعديل");
        reject.style.cssText="font:inherit;padding:9px 14px;border:1px solid #94a3b8;border-radius:6px;background:Canvas;color:CanvasText;cursor:pointer";
        reject.onclick=()=>finish(false);
        const accept=add("button","اعتماد التعديل");
        accept.style.cssText="font:inherit;background:#185682;color:white;border:0;border-radius:6px;padding:9px 14px;margin:6px;cursor:pointer";
        accept.onclick=()=>finish(true);
        dialog.oncancel=()=>finish(false);
        doc.body.appendChild(dialog);
        try { dialog.showModal(); reject.focus(); }
        catch { dialog.remove(); resolve(current() && doc.defaultView.confirm(dialog.textContent)); }
    });
};
