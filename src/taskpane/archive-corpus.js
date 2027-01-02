"use strict";

// Session-only LRU. Never store book text in Word, localStorage or model history.
const cache=new Map();
let bytes=0;
const fold=s=>String(s||"").normalize("NFD").replace(/[\p{M}ـ]/gu,"")
    .replace(/[ىی]/g,"ي").replace(/ک/g,"ك").replace(/-\s*\n/g,"")
    .replace(/[^\p{L}\p{N}]+/gu," ").trim().toLowerCase();
const field=x=>Array.isArray(x)?x.join(" "):String(x||"");
async function pool(items,n,fn){
    let i=0;
    await Promise.all(Array.from({length:Math.min(n,items.length)},async()=>{
        while(i<items.length)await fn(items[i++]);
    }));
}

async function editions(items,scope,read){
    const choices=[];
    const candidates=items.filter(x=>/^[a-zA-Z0-9_][a-zA-Z0-9_.-]{0,127}$/.test(x.identifier) &&
        (" "+fold(x.title)+" ").includes(" "+fold(scope.book)+" ")).slice(0,6);
    await pool(candidates,3,async item=>{
        try{
            const data=JSON.parse(await read({identifier:item.identifier}));
            const m=data.metadata;
            if(m.identifier!==item.identifier || data.is_dark || m["access-restricted-item"]==="true")return;
            const info=fold([m.title,m.creator,m.description].map(field).join(" "));
            if(scope.author && !(" "+info+" ").includes(" "+fold(scope.author)+" "))return;
            const files=data.files.filter(f=>f.format==="DjVuTXT" && !f.private && f.name.endsWith("_djvu.txt") && Number(f.size)>0);
            if(files.length)choices.push({identifier:item.identifier,files,size:files.reduce((n,f)=>n+Number(f.size),0)});
        }catch{/* An unavailable edition must not hide another one. */}
    });
    choices.sort((a,b)=>b.files.length-a.files.length||b.size-a.size||a.identifier.localeCompare(b.identifier));
    return choices[0];
}

function near(a,b){
    if(a===b)return true;
    if(Math.min(a.length,b.length)<4 || Math.abs(a.length-b.length)>1)return false;
    let i=0;
    while(a[i]===b[i])i++;
    return a.slice(i+Number(a.length>=b.length))===b.slice(i+Number(b.length>=a.length));
}

function locate(text,terms){
    const hits=[];
    for(const term of terms){
        const q=fold(term);
        if(!q)continue;
        for(let i=text.indexOf(q);i>=0 && hits.length<100;i=text.indexOf(q,i+q.length)){
            if(!hits.some(h=>i<h.end && i+q.length>h.start))hits.push({start:i,end:i+q.length,term});
        }
    }
    const keys=fold(terms[0]).split(" ").filter(w=>w.length>=3&&!["على","الي","من","هذا","الذي"].includes(w));
    if(keys.length>=2 && hits.length<100){
        const words=text.matchAll(/\S+/gu);
        let start=0,next=0,gap=0;
        for(const w of words){
            if(next && ++gap>4)next=0;
            if(near(w[0],keys[0])||near(w[0].replace(/^[وف]/,""),keys[0])){
                start=w.index;next=1;gap=0;
            }else if(next && near(w[0],keys[next])){
                gap=0;
                if(++next===keys.length){
                    const end=w.index+w[0].length;
                    if(!hits.some(h=>start<h.end && end>h.start))hits.push({start,end,term:text.slice(start,end),approx:true});
                    next=0;
                    if(hits.length>=100)break;
                }
            }
        }
    }
    return hits;
}

async function scan(state,read,warn){
    const {identifier,edition,scope}=state;
    const began=Date.now(),found=[];
    let size=0,checked=0;
    await pool(edition.files,3,async file=>{
        if(Date.now()-began>65000 || Number(file.size)>6*1024*1024 || (size+=Number(file.size))>48*1024*1024)return;
        const key=JSON.stringify([identifier,file.name,file.md5||file.mtime||file.size]);
        try{
            let text=cache.get(key);
            if(text)cache.delete(key);
            else{
                const raw=await read({identifier,file:file.name});
                if(!raw?.trim() || new TextEncoder().encode(raw).length!==Number(file.size))return;
                text=fold(raw);
                if(!text)return;
                bytes+=text.length*2;
            }
            cache.set(key,text);
            while(bytes>48*1024*1024){
                const first=cache.keys().next().value;
                bytes-=cache.get(first).length*2;
                cache.delete(first);
            }
            checked++;
            const matches=locate(text,state.additional||scope.variants);
            if(matches.length){
                const first=matches[0];
                found.push({file:file.name,matches,excerpt:text.slice(Math.max(0,first.start-65),first.end+80)});
            }
        }catch{/* Partial downloads are retried through MCP. */}
    });
    warn("فحص محلي لنسخة [الأرشيف](https://archive.org/details/"+identifier+") شمل "+checked+" من "+edition.files.length+" ملفًا نصيًا. عدد الملفات ذات التطابقات المرشحة "+found.length+".");
    if(found.length)warn("ملفات مرشحة من النص الآلي تحتاج إلى التحقق من الصور "+found.map(x=>x.file).slice(0,20).join("، "));
    if(found.length)warn("قرائن آلية بعد توحيد الرسم، لا تصلح للاقتباس قبل مراجعة الصور\n"+found.slice(0,5).map(x=>x.excerpt).join("\n"));
    state.localComplete=checked===edition.files.length;
    return found;
}
module.exports={editions,scan,locate,fold};
