'use strict';
const findBar=$('findBar'),queryField=$('findQuery');
const findButton=document.createElement('button');
findButton.id='openFind';
findButton.hidden=true;
findButton.setAttribute('aria-label','Поиск по файлу');
findButton.append(document.querySelector('.fileSearch svg').cloneNode(true));
$('edit').before(findButton);

let findVersion=0,findTimer,results=[],positionInFile=-1;
function clearMarks(){
    content.querySelectorAll('.findMark').forEach(el=>el.remove());
    CSS.highlights?.delete('allread-results');
    CSS.highlights?.delete('allread-current');
    document.querySelectorAll('.findCell,.findOther').forEach(el=>el.classList.remove('findCell','findOther'));
}
function findStatus(text){
    $('findCount').textContent=text;
    $('findPrev').disabled=$('findNext').disabled=!results.length;
}
function closeFind(){
    clearTimeout(findTimer);
    findVersion++;
    clearMarks();
    results=[];
    positionInFile=-1;
    findBar.hidden=true;
    queryField.value='';
    findStatus('');
}
findButton.onclick=()=>{
    if(!findBar.hidden)return closeFind();
    commitCell();
    findBar.hidden=false;
    queryField.focus();
};
$('findClose').onclick=closeFind;
$('findPrev').onclick=()=>stepFind(-1);
$('findNext').onclick=()=>stepFind(1);
queryField.oninput=queueFind;
queryField.onkeydown=e=>{
    if(e.key==='Escape')closeFind();
    if(e.key==='Enter'){
        e.preventDefault();
        if(findTimer){clearTimeout(findTimer);runFind(findVersion)}
        else stepFind(e.shiftKey?-1:1);
    }
};
function queueFind(){
    clearTimeout(findTimer);
    findTimer=null;
    clearMarks();
    results=[];
    positionInFile=-1;
    const version=++findVersion;
    const query=queryField.value.trim();
    findStatus(query?'…':'');
    if(query)findTimer=setTimeout(()=>runFind(version),240);
}
function occurrences(text,query,visit){
    const lower=text.toLowerCase();
    for(let i=lower.indexOf(query);i>=0;i=lower.indexOf(query,i+query.length))visit(i);
}
function textHits(root,query,visit){
    const walk=document.createTreeWalker(root,NodeFilter.SHOW_TEXT);
    let text='',node,part=0;
    const runs=[];
    while((node=walk.nextNode())){
        if(!node.length || node.parentElement.closest('style,script,button,.label'))continue;
        runs.push({node,start:text.length});
        text+=node.parentElement.dataset?.original??node.data;
    }
    occurrences(text,query,i=>{
        while(runs[part+1]?.start<=i)part++;
        let end=part;
        while(runs[end+1]?.start<i+query.length)end++;
        const range=document.createRange();
        const a=runs[part],b=runs[end];
        range.setStart(a.node,Math.min(a.node.length-1,i-a.start));
        range.setEnd(b.node,Math.min(b.node.length,i+query.length-b.start));
        visit(range);
    });
}
function sheetHits(query,hits){
    editor.book.SheetNames.forEach((name,index)=>{
        const sheet=editor.book.Sheets[name];
        const addresses=new Set(Object.keys(sheet).filter(a=>/^[A-Z]+[0-9]+$/.test(a)));
        for(const patch of editor.changes.values())if(patch.index===index)addresses.add(patch.addr);
        const cells=[];
        for(const addr of addresses){
            const {r,c}=XLSX.utils.decode_cell(addr);
            const value=filterValue(sheet,index,r,c);
            if(!value.toLowerCase().includes(query))continue;
            if(!visibleRows(index,r,r,sheet).length)continue;
            cells.push({index,addr,r,c});
        }
        cells.sort((a,b)=>a.r-b.r || a.c-b.c);
        for(const cell of cells)hits.push(cell);
    });
}
async function slideHits(query,hits,version){
    const root='ppt/presentation.xml', rel=await related(root);
    const paths=nodes(await part(root),'sldId').map(n=>rel.get(relId(n))).filter(Boolean);
    for(const [slide,path] of paths.entries()){
        if(version!==findVersion)return;
        const doc=await part(path);
        let ordinal=0;
        for(const p of nodes(doc,'p')){
            const text=nodes(p,'t').map(t=>t.textContent).join('');
            occurrences(text,query,()=>hits.push({slide,ordinal:ordinal++}));
        }
    }
}
async function runFind(version){
    findTimer=null;
    const query=queryField.value.trim().toLowerCase(),hits=[];
    if(!query)return;
    try{
        if(editor.book)sheetHits(query,hits);
        else if(editor.active){
            for(const input of $('fields').querySelectorAll('textarea')){
                if(input.getClientRects().length)occurrences(input.value,query,start=>hits.push({input,start}));
            }
        }else if(editor.presentation)await slideHits(query,hits,version);
        else if(pdfSession){
            const session=pdfSession;
            for(const [i,page] of session.pages.entries()){
                const res=await fetch('find/'+session.ticket+'/'+i+'/'+encodeURIComponent(query),{cache:'no-store'});
                if(!res.ok)throw Error();
                const matches=await res.json();
                if(version!==findVersion)return;
                if(!matches)return findStatus('Нужен Android 15+');
                for(const boxes of matches)hits.push({page,i,boxes});
                findStatus((i+1)+'/'+session.pages.length+'…');
            }
        }else{
            for(const block of content.querySelectorAll('.docx p,.paper p,.paper>div:not(.label),.textDocument>*,.textDocument tr')){
                if(block.localName!=='table')textHits(block,query,range=>hits.push({range}));
            }
        }
        if(version!==findVersion)return;
        results=hits;
        if(!hits.length)return findStatus('Нет');
        stepFind(1);
    }catch(error){
        console.error(error);
        if(version===findVersion)findStatus('Ошибка');
    }
}
function markBox(x,y,w,h,active){
    const mark=add(content,'div','','findMark'+(active?' current':''));
    Object.assign(mark.style,{left:x+'px',top:y+'px',width:w+'px',height:h+'px'});
}
function paintRanges(ranges,current){
    if(CSS.highlights && window.Highlight){
        const all=new Highlight(),focus=new Highlight();
        for(const range of ranges)(range===current?focus:all).add(range);
        CSS.highlights.set('allread-results',all);
        CSS.highlights.set('allread-current',focus);
    }else{
        content.querySelectorAll('.findMark').forEach(el=>el.remove());
        const origin=content.getBoundingClientRect();
        for(const range of ranges)for(const r of range.getClientRects())if(r.width && r.height)
            markBox((r.left-origin.left)/scale,(r.top-origin.top)/scale,r.width/scale,r.height/scale,range===current);
    }
}
function paintSearchGrid(){
    if(!results.length || findBar.hidden || !editor?.book)return;
    const index=Array.from(tabs.children).findIndex(t=>t.classList.contains('active'));
    const matches=new Set(results.filter(h=>h.index===index).map(h=>h.addr));
    const hit=results[positionInFile];
    for(const cell of content.querySelectorAll('td[data-addr]')){
        if(!matches.has(cell.dataset.addr))continue;
        cell.classList.add(hit?.index===index && hit.addr===cell.dataset.addr?'findCell':'findOther');
    }
}
let slideSearchFrame;
function repaintSlideMatches(){
    if(findBar.hidden || !results.length || !editor?.presentation || slideSearchFrame)return;
    slideSearchFrame=requestAnimationFrame(()=>{
        slideSearchFrame=0;
        if(!findBar.hidden && editor?.presentation && results[positionInFile]?.slide!==undefined)slideRanges();
    });
}
function slideRanges(){
    const ranges=[],hit=results[positionInFile];
    let current;
    for(const [i,page] of editor.presentation.pages.entries()){
        if(!page.childElementCount)continue;
        let ordinal=0;
        textHits(page,queryField.value.trim().toLowerCase(),range=>{
            if(hit.slide===i && hit.ordinal===ordinal)current=range;
            ordinal++;
            ranges.push(range);
        });
    }
    paintRanges(ranges,current);
    return current;
}
function stepFind(delta){
    if(!results.length)return;
    clearMarks();
    positionInFile=(positionInFile+delta+results.length)%results.length;
    const hit=results[positionInFile],query=queryField.value.trim().toLowerCase();
    findStatus((positionInFile+1)+'/'+results.length);
    let target,range=hit.range;
    if(hit.addr){
        const tab=tabs.children[hit.index];
        const locate=()=>content.querySelector('td[data-addr="'+hit.addr+'"]');
        if(!tab.classList.contains('active') || !locate())tab.showCell(hit.addr);
        target=locate();
        paintSearchGrid();
        if(editor.active)target?.click();
    }else if(hit.input){
        for(const item of results)if(item.input!==hit.input)item.input.classList.add('findOther');
        target=hit.input;
        target.setSelectionRange(hit.start,hit.start+query.length);
    }else if(hit.page){
        for(const item of results){
            const k=item.page.w/item.page.pw;
            for(const [x,y,w,h] of item.boxes)
                markBox(item.page.x+x*k,pageStarts[item.i]+y*k,w*k,h*k,item===hit);
        }
        target=content.querySelector('.findMark.current');
    }else if(hit.slide!==undefined){
        jumpSlide(hit.slide);
        editor.presentation.mount(hit.slide);
        range=slideRanges();
    }else if(range)paintRanges(results.map(r=>r.range),range);
    if(range){
        const r=range.getBoundingClientRect(),p=pane.getBoundingClientRect();
        pane.scrollBy(r.left+r.width/2-p.left-p.width/2,r.top+r.height/2-p.top-p.height/2);
    }
    if(target && !hit.page)target.classList.add('findCell');
    target?.scrollIntoView({block:'center',inline:'center'});
    if(hit.page)renderVisiblePdf();
}
