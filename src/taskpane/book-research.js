"use strict";
const {scanArchive}=require("./archive-progress");

const normalize=value=>String(value||"").normalize("NFD").replace(/[\p{M}ـ]/gu,"")
    .replace(/[^\p{L}\p{N}]+/gu," ").trim().toLowerCase();

function selectBook(items,scope){
    const title=normalize(scope.book),author=normalize(scope.author);
    const contains=(s,q)=>(" "+s+" ").includes(" "+q+" ");
    const matches=items.filter(item=>{
        const name=normalize(item.title);
        const writer=normalize(item.author?.name||item.creator);
        return contains(name,title) && (!author || contains(name,author) || contains(writer,author));
    });
    return matches.find(item=>normalize(item.title)===title)||matches[0];
}

function archiveId(id){
    return typeof id==="string" && /^[A-Za-z0-9_][A-Za-z0-9_.-]{0,127}$/.test(id);
}

function compact(name,data){
    if(name==="list_books" && Array.isArray(data.books))
        return data.books.map(b=>({id:b.id,title:b.title,author:b.author?.name,url:b.url}));
    if(name==="search" && Array.isArray(data.results))
        return data.results.map(r=>({book_id:r.book?.id,title:r.book?.title,file_id:r.file_id,
            page_number:r.page_number,url:r.url,excerpt:r.excerpt?.slice(0,320)}));
    if(name==="get_page" && data.page)
        return {book:data.page.book?.title,author:data.page.book?.author?.name,file_id:data.page.file_id,
            volume:data.page.file_name,page_number:data.page.page_number,url:data.page.url,text:data.text,navigation:data.navigation};
    if(name==="ia_search_items" && Array.isArray(data.items))
        return data.items.map(({identifier,title,creator})=>({identifier,title,creator}));
    if(name==="ia_get_item" && Array.isArray(data.files))
        return {identifier:data.identifier,title:data.title,creator:data.creator,files:data.files.map(f=>f.name)};
    if(name==="ia_search_book" && Array.isArray(data.matches))
        return {search_incomplete:data.search_incomplete,matches:data.matches.map(m=>({document:m.document,
            pages:(m.pages||[]).map(({visual_text,visual_page_number,page_url})=>({visual_text,visual_page_number,page_url}))}))};
    return data;
}

async function namedBook(server,scope,call,has,warn,record,progress){
    const {book,author,query}=scope;
    if(server==="aljam3"){
        const list=await call("list_books",{q:book,per_page:20});
        const target=selectBook(list.books||[],scope);
        if(!Number.isSafeInteger(target?.id) || target.id<1) return warn("لم يتأكد تطابق عنوان الكتاب والمؤلف في فهرس الجامع.");
        if(record){
            const seen=new Set();
            for(const q of scope.variants){
                const result=await call("search",{q,book_id:target.id,per_page:10});
                for(const r of result.results||[]){
                    if(r.book?.id!==target.id||!Number.isSafeInteger(r.file_id)||!Number.isSafeInteger(r.page_number))continue;
                    const id=r.file_id+":"+r.page_number;
                    if(seen.has(id))continue;
                    if(seen.size>=9){warn("اقتصر فتح صفحات الجامع على تسع صفحات.");break;}
                    seen.add(id);
                    const page=await call("get_page",{file_id:r.file_id,page_number:r.page_number,max_chars:10000});
                    if(page.page?.book?.id===target.id && page.page.file_id===r.file_id && page.page.page_number===r.page_number)
                        record(page.text?.content,"["+book+" "+page.page.file_name+" ص "+r.page_number+"]("+page.page.url+")",server);
                }
                if(result.results?.length>=10)warn("قد توجد نتائج أخرى في الجامع.");
            }
            return;
        }
        const hits=await call("search",{q:query,book_id:target.id,per_page:5});
        const hit=hits.results?.find(r=>r.book?.id===target.id && Number.isSafeInteger(r.file_id) &&
            r.file_id>0 && Number.isSafeInteger(r.page_number) && r.page_number>0);
        if(!hit) return warn("لم يظهر موضع مطابق في نتائج الجامع الأولى.");
        await call("get_page",{file_id:hit.file_id,page_number:hit.page_number,
            offset:Math.max(0,(Number(hit.excerpt_offset)||0)-400),max_chars:3600});
        return;
    }
    const state=progress||{scope};
    if(!state.identifier){
        const items=await call("ia_search_items",{query:[book,author].filter(Boolean).join(" "),mediatype:"texts",rows:has.archiveRead?30:10});
        if(has.archiveRead){
            state.edition=await require("./archive-corpus").editions(items.items||[],scope,has.archiveRead);
            if(!state.edition)warn("لم تتوفر مقارنة محلية للنسخ. استُخدم فهرس MCP.");
        }
        const target=state.edition||selectBook(items.items||[],scope);
        if(!archiveId(target?.identifier)) return warn("لم يتأكد تطابق عنوان الكتاب والمؤلف في فهرس الأرشيف.");
        state.identifier=target.identifier;
    }
    await scanArchive(state,call,has,warn,record);
}
module.exports={namedBook,compact,archiveId};
