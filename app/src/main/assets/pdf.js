'use strict';
let pdfSession=null;
function disposePdf(){
    if(!pdfSession)return;
    clearTimeout(pdfSession.timer);
    for(const entry of pdfSession.active.values())entry.remove();
    content.style.height='';
    pdfSession=null;
}
function schedulePdf(){
    if(!pdfSession)return;
    if(!pdfSession.timer)pdfSession.timer=setTimeout(()=>{
        if(!pdfSession)return;
        pdfSession.timer=0;
        renderVisiblePdf();
    },85);
}
pane.addEventListener('scroll',schedulePdf,{passive:true});
function renderVisiblePdf(){
    const session=pdfSession;
    if(!session)return;
    const top=pane.scrollTop/scale,height=pane.clientHeight/scale;
    const start=top-height*.6,end=top+height*1.6;
    const wanted=new Set();
    for(let i=0;i<pageStarts.length && pageStarts[i]<end;i++){
        if(pageStarts[i]+session.pages[i].h>start)wanted.add(i);
    }
    for(const [i,entry] of session.active)if(!wanted.has(i)){
        entry.remove();
        session.active.delete(i);
    }
    for(const i of wanted){
        const {x,w,h}=session.pages[i];
        let entry=session.active.get(i);
        if(!entry){
            const sheet=add(content,'div','','pdfSheet');
            Object.assign(sheet.style,{left:x+'px',top:pageStarts[i]+'px',width:w+'px',height:h+'px'});
            sheet.setAttribute('aria-label','Страница '+(i+1));
            entry={sheet,width:0,remove(){
                this.request?.abort();
                if(this.url)URL.revokeObjectURL(this.url);
                sheet.remove();
            }};
            session.active.set(i,entry);
        }
        const target=Math.min(2560,Math.max(384,Math.ceil(w*scale*devicePixelRatio/128)*128));
        if(entry.width<target || entry.width>target*2)renderPdfImage(session,entry,i,target);
    }
}
async function renderPdfImage(session,entry,i,width){
    entry.request?.abort();
    const request=new AbortController();
    entry.request=request;
    entry.width=width;
    let url;
    try{
        const response=await fetch('pdf/'+session.ticket+'/'+i+'/'+width,{signal:request.signal,cache:'no-store'});
        if(!response.ok)throw Error('Page unavailable');
        const image=new Image();
        image.alt='Страница '+(i+1);
        url=URL.createObjectURL(await response.blob());
        image.src=url;
        await image.decode();
        if(request.signal.aborted)return;
        entry.sheet.replaceChildren(image);
        if(entry.url)URL.revokeObjectURL(entry.url);
        entry.url=url;
        url=null;
        if(!session.confirmed){
            session.confirmed=true;
            confirmOpen(session.name,session.ticket,session.cached);
        }
    }catch(error){
        if(!request.signal.aborted && !entry.url){
            entry.sheet.replaceChildren();
            add(entry.sheet,'button','Повторить загрузку').onclick=()=>renderPdfImage(session,entry,i,width);
        }
    }finally{if(url)URL.revokeObjectURL(url)}
}
function readPdf(name,ticket,cached,sizes){
    resetEditor(name,'pdf',null);
    $('viewer').dataset.type='pdf';
    $('title').textContent=name;
    $('status').textContent='';
    const pages=[];
    const width=1000;
    let y=10;
    pageStarts=[];
    for(const [pw,ph] of sizes){
        if(!(pw>0 && ph>0))return failed();
        const h=Math.round(width*ph/pw);
        pageStarts.push(y);
        pages.push({x:10,w:width,h,pw});
        y+=h+18;
    }
    pdfSession={name,ticket,cached,pages,active:new Map()};
    content.style.height=y+'px';
    fitting=true;
    layout(width+20);
    pane.scrollTo(0,0);
    updateCount();
    renderVisiblePdf();
}
