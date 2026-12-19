'use strict';
const $=id=>document.getElementById(id);
const content=$('page'), tabs=$('tabs'), pane=$('content');
let scale=1, fitting=false, pinch=null;
const bounds=$('bounds');
const pageCount=$('pageCount');
let pageStarts=[],pageFrame=0;
function measurePages(){
    if(editor?.ext==='pdf'){updateCount();return}
    pageStarts=[];
    const word=editor?.ext==='docx';
    const sheets=content.querySelectorAll(word?'section.docx':'.docPage');
    const origin=content.getBoundingClientRect().top;
    for(const sheet of sheets){
        const top=(sheet.getBoundingClientRect().top-origin)/scale;
        const css=getComputedStyle(sheet);
        const margins=parseFloat(css.paddingTop)+parseFloat(css.paddingBottom);
        const height=parseFloat(css.minHeight)||1123;
        // A continuous section without Word pagination markers may span several sheets.
        const usable=Math.max(1,height-margins);
        const count=Math.max(1,Math.ceil((sheet.offsetHeight-margins-2)/usable));
        for(let i=0;i<count;i++)pageStarts.push(top+i*sheet.offsetHeight/count);
    }
    updateCount();
}
function updateCount(){
    pageCount.hidden=!pageStarts.length || pane.hidden;
    if(pageCount.hidden)return;
    const scroll=pane.scrollTop, max=pane.scrollHeight-pane.clientHeight;
    const focus=(scroll+pane.clientHeight*(editor?.ext==='pdf' ? 0.15 : 0.5))/scale;
    let index=0;
    if(scroll>1){
        if(scroll>=max-1)index=pageStarts.length-1;
        else{
            let end=pageStarts.length;
            while(index+1<end){
                const mid=(index+end)>>1;
                if(pageStarts[mid]<=focus)index=mid;
                else end=mid;
            }
        }
    }
    pageCount.textContent=(index+1)+'/'+pageStarts.length;
    pageCount.setAttribute('aria-label','Страница '+(index+1)+' из '+pageStarts.length+'. Перейти к странице');
}
function countAfterScroll(){
    if(!pageStarts.length || pageFrame)return;
    pageFrame=requestAnimationFrame(()=>{pageFrame=0;updateCount()});
}
pane.addEventListener('scroll',countAfterScroll,{passive:true});
pageCount.onclick=()=>{
    const n=Number(prompt('Номер страницы от 1 до '+pageStarts.length,pageCount.textContent.split('/')[0]));
    if(!Number.isInteger(n) || n<1 || n>pageStarts.length)return;
    const start=pageStarts[n-1],end=pageStarts[n]??pageHeight;
    if(editor?.ext!=='pdf' && (end-start)*scale<pane.clientHeight){
        fitting=false;
        zoomTo(pane.clientHeight/(end-start)+.01,0,0);
    }
    pane.scrollTo(0,n===1?0:start*scale);
    updateCount();
};
let pageWidth=1,pageHeight=1;
function paint(){
    if(editor?.ext==='pdf')schedulePdf();
    if(content.lastElementChild?.classList.contains('slidePage')){
        const page=content.lastElementChild;
        const space=Math.max(0,Math.ceil(pane.clientHeight/scale)-page.offsetHeight-page.previousElementSibling.offsetHeight);
        page.style.marginBottom=space+'px';
        pageHeight=content.scrollHeight;
    }
    bounds.style.width=Math.ceil(pageWidth*scale)+'px';
    const lastStart=pageStarts[pageStarts.length-1]||0;
    const height=editor?.ext==='pdf'?Math.max(pageHeight*scale,lastStart*scale+pane.clientHeight):pageHeight*scale;
    bounds.style.height=Math.ceil(height)+'px';
    content.style.transform='scale('+scale+')';
    countAfterScroll();
}
function layout(width){
    content.style.width=Math.ceil(width)+'px';
    pageWidth=content.scrollWidth;
    pageHeight=content.scrollHeight;
    if(fitting)fitWidth();
    else paint();
}
if(window.ResizeObserver)new ResizeObserver(()=>{
    if(!content.childElementCount)return;
    pageHeight=content.scrollHeight;
    paint();
    if(pageStarts.length && !pane.hidden)measurePages();
}).observe(content);
let viewportWidth=0;
function resizeViewer(){
    // An ACTION_VIEW launch can render before Android applies the window insets.
    const width=pane.clientWidth;
    if(width && width!==viewportWidth && fitting && content.childElementCount)fitWidth();
    viewportWidth=width;
    countAfterScroll();
}
if(window.ResizeObserver)new ResizeObserver(resizeViewer).observe(pane);
function zoomTo(value,x=pane.clientWidth/2,y=pane.clientHeight/2){
    const next=Math.max(.05,Math.min(4,value));
    const ratio=next/scale;
    const margin=Math.max(0,(pane.clientWidth-pageWidth*scale)/2);
    const left=(pane.scrollLeft+x-margin)*ratio-x, top=(pane.scrollTop+y)*ratio-y;
    scale=next;
    paint();
    pane.scrollTo(left,top);
}
function fitWidth(){
    fitting=true;
    const sheet=content.querySelector('.sheetCanvas');
    const width=sheet?Number(sheet.dataset.fitWidth):pageWidth;
    zoomTo(Math.max(sheet ? .65 : 0,Math.min(1,pane.clientWidth/width)),0,0);
    pane.scrollLeft=0;
}
let tap=null;
pane.addEventListener('touchend',e=>{
    if(pinch || e.touches.length){tap=null;pinch=null;return}
    const {clientX:x,clientY:y}=e.changedTouches[0], now=Date.now();
    if(tap && now-tap.time<320 && Math.hypot(x-tap.x,y-tap.y)<32){
        const rect=pane.getBoundingClientRect();
        if(Math.abs(scale-1)>.02){fitting=false;zoomTo(1,x-rect.left,y-rect.top)}
        else if((content.querySelector('.grid')||content).getBoundingClientRect().width>pane.clientWidth)fitWidth();
        else zoomTo(2,x-rect.left,y-rect.top);
        tap=null;
    }else tap={x,y,time:now};
});
function distance([a,b]){return Math.hypot(a.clientX-b.clientX,a.clientY-b.clientY)}
pane.addEventListener('touchstart',e=>{
    if(e.touches.length!==2)return;
    e.preventDefault();
    const [a,b]=e.touches, rect=pane.getBoundingClientRect();
    pinch={start:Math.max(1,distance(e.touches)),scale,x:(a.clientX+b.clientX)/2-rect.left,y:(a.clientY+b.clientY)/2-rect.top};
    fitting=false;
},{passive:false});
pane.addEventListener('touchmove',e=>{
    if(!pinch || e.touches.length!==2)return;
    e.preventDefault();
    zoomTo(pinch.scale*distance(e.touches)/pinch.start,pinch.x,pinch.y);
},{passive:false});
pane.ontouchcancel=()=>{pinch=null;tap=null};
window.addEventListener('resize',resizeViewer);
function add(parent,tag,text='',cls=''){
    const el=document.createElement(tag);
    el.textContent=text;
    el.className=cls;
    parent.appendChild(el);
    return el;
}
function recent(files){
    $('recent').replaceChildren();
    $('clear').hidden=!files.length;
    if(!files.length)add($('recent'),'div','Здесь появятся документы,\nкоторые вы откроете','empty').style.whiteSpace='pre-line';
    files.forEach(({name},i)=>{
        const btn=add($('recent'),'button');
        const ext=name.split('.').pop().toLowerCase();
        add(btn,'b',ext.toUpperCase(),ext.slice(0,3));
        add(btn,'span',name);
        add(btn,'small','›');
        btn.onclick=()=>Reader.reopen(i);
    });
}
$('pick').onclick=()=>Reader.pick();
$('back').onclick=()=>leaveDocument();
$('clear').onclick=()=>{Reader.clear();recent([])};
recent(JSON.parse(Reader.recent()));
function loading(){
    closeFind();
    disposeGrid();
    $('openFind').hidden=true;
    disposePdf();
    pageStarts=[];
    pageCount.hidden=true;
    scale=1;
    fitting=false;
    content.style.transform='none';
    content.style.width='auto';
    $('home').hidden=true;
    $('viewer').hidden=false;
    $('title').textContent='AllRead';
    $('status').textContent='Открываем файл…';
    content.replaceChildren();
    tabs.replaceChildren();
}
function unsupported(){
    $('status').textContent='Выберите PDF, DOC, DOCX, PPT, PPTX, XLS или XLSX.';
}
function tooLarge(){
    $('status').textContent='Размер файла превышает 40 МБ.';
}
function unavailable(){
    $('status').textContent='Нет доступа к файлу. Возможно, он был перемещён или приложение выдало временный доступ.';
    add($('status'),'button','Выбрать файл заново').onclick=()=>Reader.pick();
}
function failed(){
    content.replaceChildren();
    tabs.replaceChildren();
    $('status').textContent='Не удалось прочитать содержимое. Проверьте формат файла и защиту паролем.';
    add($('status'),'button','Выбрать другой файл').onclick=()=>Reader.pick();
}
async function readFile(name,create=false,ticket=0,cached=false){
    $('title').textContent=name;
    try{
        const ext=name.split('.').pop().toLowerCase();
        const response=await fetch(create?'blank.'+ext:'document',{cache:'no-store'}).catch(()=>null);
        if(!response?.ok)return unavailable();
        const data=await response.arrayBuffer();
        if(!data.byteLength || data.byteLength>40*1024*1024){
            $('status').textContent='Выберите непустой файл размером до 40 МБ.';
            return;
        }
        resetEditor(name,ext,data);
        editor.created=create;
        editor.writable=!create && !cached && Reader.canOverwrite();
        $('viewer').dataset.type=ext.slice(0,3);
        await renderFile(data,ext);
        $('edit').hidden=!['docx','pptx','xlsx','xls'].includes(ext);
        $('status').textContent='';
        confirmOpen(name,ticket,cached);
        if(create){await toggleEditor();changed()}
    }catch(error){console.error(error);failed()}
}
function confirmOpen(name,ticket,cached){
    $('openFind').hidden=false;
    if(ticket)Reader.opened(ticket);
    if(cached){
        $('title').textContent='Копия · '+name;
        $('status').textContent='Оригинал недоступен. Открыта последняя сохранённая копия.';
        add($('status'),'button','Понятно').onclick=()=>{$('status').textContent=''};
    }
}
async function renderFile(data,ext){
        pageStarts=[];
        pageCount.hidden=true;
        disposeSlides();
        content.replaceChildren();
        tabs.replaceChildren();
        if(ext==='docx'){
            await docx.renderAsync(data,content,null,{ignoreWidth:false,ignoreHeight:false,ignoreFonts:true,breakPages:true,ignoreLastRenderedPageBreak:false,renderAltChunks:false,useBase64URL:true});
            const pages=Array.from(content.querySelectorAll('section.docx'));
            await Promise.all([...content.querySelectorAll('img')].map(img=>img.decode().catch(()=>{})));
            await document.fonts.ready;
            fitting=true;
            layout(Math.max(1,...pages.map(p=>p.offsetWidth||794))+16);
        }else if(ext==='pptx')await slides(data);
        else if(ext.startsWith('xls'))await workbook(data);
        else legacy(data,ext);
        if(ext!=='docx' && ext!=='pptx' && !ext.startsWith('xls'))layout(pane.clientWidth);
        if(ext==='docx'||ext==='doc')measurePages();
}
async function workbook(data){
    const book=XLSX.read(data,{type:'array',cellHTML:false,cellStyles:true,cellNF:true});
    editor.book=book;
    // Exporters sometimes leave a stale dimension after adding rows or columns.
    for(const sheet of Object.values(book.Sheets)){
        const range=XLSX.utils.decode_range(sheet['!ref']||'A1');
        for(const addr in sheet)if(/^[A-Z]{1,3}[1-9]\d{0,6}$/.test(addr))includeCell(range,addr);
        sheet['!ref']=XLSX.utils.encode_range(range);
    }
    if(editor.created)book.Sheets[book.SheetNames[0]]['!ref']='A1:L100';
    if(editor.ext==='xlsx')await loadFilters(book);
    if(!book.SheetNames.length)throw Error('Empty workbook');
    book.SheetNames.forEach((name,index)=>sheetTab(book,name,index));
    tabs.firstChild.click();
}
function includeCell(range,addr){
    const {r,c}=XLSX.utils.decode_cell(addr);
    if(r>=1048576 || c>=16384)return;
    range.s.r=Math.min(range.s.r,r);
    range.s.c=Math.min(range.s.c,c);
    range.e.r=Math.max(range.e.r,r);
    range.e.c=Math.max(range.e.c,c);
}
function columnWidth(sheet,c){
    const info=sheet['!cols']?.[c];
    // XLSX widths are expressed in units of the normal font's widest digit.
    // Avoid SheetJS's guessed pixel ratio, which can vary across workbooks.
    const width=info?.width || sheet['!defaultWidth'];
    if(width>0)return Math.max(1,Math.round(width*7));
    return info?.wpx || 80;
}
function mergedCells(sheet,rows,start,end){
    const cells=new Map();
    for(const range of sheet['!merges']||[]){
        if(range.e.c<start || range.s.c>end || range.e.r<rows[0] || range.s.r>rows[rows.length-1])continue;
        const members=rows.filter(r=>r>=range.s.r && r<=range.e.r);
        const first=Math.max(start,range.s.c),last=Math.min(end,range.e.c);
        for(const r of members)for(let c=first;c<=last;c++){
            cells.set(r+':'+c,r===members[0] && c===first
                ? {anchor:range.s,rows:members.length,cols:last-first+1} : null);
        }
    }
    return cells;
}
// Excel allows text to extend over adjacent blank cells without changing
// their addresses, column widths or tap targets.
function spillRow(tr){
    let spare=0,next=-1;
    for(let i=tr.cells.length-1;i>0;i--){
        const td=tr.cells[i],c=Number(td.dataset.col);
        if(c+1!==next)spare=0; // gap occupied by a vertical merge
        next=c;
        if(td.classList.contains('spill')){
            td.textContent=td.textContent;
            td.classList.remove('spill');
        }
        if(td.colSpan>1 || td.rowSpan>1 || td.querySelector('button')){
            spare=0;
            continue;
        }
        const width=Number(td.dataset.width);
        if(!td.textContent && !td.dataset.formula){
            spare+=width;
            continue;
        }
        if(spare && td.dataset.text && td.style.textAlign!=='right'){
            const span=document.createElement('span');
            span.textContent=td.textContent;
            span.style.maxWidth=Math.max(1,width+spare-9)+'px';
            td.replaceChildren(span);
            td.classList.add('spill');
        }
        spare=0;
    }
}
let disposeGrid=()=>{};
function sheetTab(book,name,index){
    const btn=add(tabs,'button',name);
    btn.onclick=()=>btn.showCell();
    btn.showCell=target=>{
        clearCell();
        disposeGrid();
        for(const other of tabs.children)other.classList.toggle('active',btn===other);
        const sheet=book.Sheets[name];
        if(!sheet['!ref'])sheet['!ref']='A1';
        const used=XLSX.utils.decode_range(sheet['!ref']).e;
        for(const merge of sheet['!merges']||[]){
            used.r=Math.max(used.r,merge.e.r);
            used.c=Math.max(used.c,merge.e.c);
        }
        for(const edit of editor.changes.values())if(edit.index===index){
            const pos=XLSX.utils.decode_cell(edit.addr);
            used.r=Math.max(used.r,pos.r);
            used.c=Math.max(used.c,pos.c);
        }
        const lastRow=Math.min(1048575,Math.max(99,used.r+20));
        const lastCol=Math.min(16383,Math.max(11,used.c+4));
        ensureFilterHeaders(sheet,index);
        const visible=visibleRows(index,0,lastRow,sheet);
        const offsets=[48];
        for(let c=0;c<=lastCol;c++)offsets.push(offsets[c]+columnWidth(sheet,c));
        const width=offsets[lastCol+1];
        const virtual=visible.length*(lastCol+1)>35000;
        const rowSize=32;
        const root=document.createElement('div');
        content.replaceChildren(root);
        root.style.width=width+'px';
        root.className='sheetCanvas';
        root.dataset.fitWidth=offsets[Math.min(lastCol,Math.max(3,used.c))+1];
        if(!target)fitting=true;
        const pos=target?XLSX.utils.decode_cell(target):{r:0,c:0};
        const focus=Math.max(0,visible.indexOf(pos.r));
        let frame=0,grid,firstRow=-1,endRow=-1,col=-1,endC=-1;
        function draw(top,left){
            const height=pane.clientHeight/scale,screen=pane.clientWidth/scale;
            const start=virtual?Math.max(0,Math.floor(top/rowSize)-40):0;
            const end=virtual?Math.min(visible.length,Math.ceil((top+height)/rowSize)+40):visible.length;
            let from=0,to=lastCol;
            if(virtual && lastCol>75){
                while(from<lastCol && offsets[from+1]<left-480)from++;
                while(to>from && offsets[to]>left+screen+480)to--;
            }
            if(grid && firstRow<=Math.max(0,start+24) && endRow>=Math.min(visible.length,end-24)
                && offsets[col]<=Math.max(48,left-100) && offsets[endC+1]>=Math.min(width,left+screen+100))return;
            firstRow=start;endRow=end;col=from;endC=to;
            const rows=visible.slice(start,end);
            const table=document.createElement('table');
            table.className=virtual?'grid windowed':'grid';
            table.style.width=(48+offsets[to+1]-offsets[from])+'px';
            table.style.marginLeft=(offsets[from]-48)+'px';
            if(virtual)table.style.top=(start*rowSize)+'px';
            const cols=add(table,'colgroup');
            add(cols,'col').style.width='48px';
            for(let c=from;c<=to;c++)add(cols,'col').style.width=columnWidth(sheet,c)+'px';
            const head=add(add(table,'thead'),'tr');
            add(head,'th');
            for(let c=from;c<=to;c++)add(head,'th',XLSX.utils.encode_col(c));
            const body=add(table,'tbody');
            const merges=mergedCells(sheet,rows,from,to);
            for(const r of rows){
                const tr=add(body,'tr');
                add(tr,'th',r+1);
                for(let c=from;c<=to;c++){
                    const merge=merges.get(r+':'+c);
                    if(merge===null)continue;
                    const addr=XLSX.utils.encode_cell(merge?.anchor||{r,c});
                    const cell=sheet[addr];
                    const td=add(tr,'td',cell ? cell.w ?? cell.v ?? (cell.f?'='+cell.f:'') : '');
                    td.dataset.col=c;
                    td.dataset.width=columnWidth(sheet,c);
                    if(merge){td.colSpan=merge.cols;td.rowSpan=merge.rows}
                    if(cell?.t==='n')td.style.textAlign='right';
                    bindCell(td,index,addr,cell);
                    bindFilter(td,index,r,c,sheet,()=>btn.click());
                }
            }
            root.replaceChildren(table);
            grid=table;
            if(editor.ext==='xlsx')refreshFormulas(index);
            for(const tr of body.rows)spillRow(tr);
            placeFilterArrows(grid);
        }
        function update(){
            frame=0;
            const top=pane.scrollTop/scale;
            if(virtual)draw(top,pane.scrollLeft/scale);
            grid.tHead.style.transform='translateY('+Math.max(0,top-firstRow*rowSize)+'px)';
        }
        function schedule(){if(!frame)frame=requestAnimationFrame(update)}
        if(virtual)root.style.height=(visible.length*rowSize+42)+'px';
        draw(focus*rowSize,offsets[pos.c]);
        layout(width);
        pane.scrollTo(target?Math.max(0,offsets[pos.c]*scale-pane.clientWidth/2):0,
            target && virtual?Math.max(0,focus*rowSize*scale-pane.clientHeight/2):0);
        update();
        pane.addEventListener('scroll',schedule);
        const observer=new ResizeObserver(schedule);
        observer.observe(bounds);
        observer.observe(pane);
        disposeGrid=()=>{
            pane.removeEventListener('scroll',schedule);
            observer.disconnect();
            cancelAnimationFrame(frame);
        };
        if(editor.active && !target)root.querySelector('td[data-addr]')?.click();
    };
}
const nodes=(root,tag)=>Array.from(root.getElementsByTagNameNS('*',tag));
let disposeSlides=()=>{};
// A substituted font can push a line into the top edge of an inline photo.
// Wait for the renderer to create the images and finish its font adjustment.
function fitSlideText(handle){
    const slide=handle.element;
    handle.ready.then(()=>requestAnimationFrame(()=>requestAnimationFrame(()=>{
        if(!slide.isConnected || !slide.offsetHeight)return;
        const bounds=slide.getBoundingClientRect();
        const ratio=bounds.height/slide.offsetHeight;
        if(!ratio)return;
        const lines=[];
        for(const shape of slide.children){
            if(!shape.textContent.trim() || shape.querySelector('img,svg,canvas'))continue;
            const walker=document.createTreeWalker(shape,NodeFilter.SHOW_TEXT);
            for(let node=walker.nextNode();node;node=walker.nextNode()){
                if(!node.textContent.trim())continue;
                const range=document.createRange();
                range.selectNodeContents(node);
                lines.push(...range.getClientRects());
            }
        }
        for(const picture of slide.children){
            if(!picture.querySelector('img') || picture.textContent.trim() || picture.style.transform)continue;
            const rect=picture.getBoundingClientRect();
            if(rect.height>bounds.height*.75 || rect.height<bounds.height*.1)continue;
            const overlap=lines.filter(line=>line.left<rect.right && line.right>rect.left &&
                line.top<rect.top && line.bottom>rect.top && line.bottom-rect.top<line.height);
            if(!overlap.length)continue;
            const delta=Math.max(...overlap.map(l=>l.bottom))-rect.top+4*ratio;
            if(delta>rect.height*.25)continue;
            const space=Math.min(bounds.bottom,...lines.filter(l=>l.top>=rect.bottom &&
                l.left<rect.right && l.right>rect.left).map(l=>l.top));
            const k=Math.min(1,(space-rect.top-delta)/rect.height);
            if(k<.78)continue;
            picture.style.transformOrigin='top center';
            picture.style.transform='translateY('+delta/ratio+'px) scale('+k+')';
        }
    }))).catch(()=>{});
}
async function slides(data){
    const mounted=new Map();
    let observer;
    disposeSlides=()=>{
        observer?.disconnect();
        for(const handle of mounted.values())handle.dispose();
        mounted.clear();
    };
    try{
        const api=await import('./presentation.js');
        const files=await api.parseZip(data,api.RECOMMENDED_ZIP_LIMITS);
        const deck=api.buildPresentation(files);
        if(!deck.slides.length || !deck.width || !deck.height)throw Error('Missing slide layout');
        editor.presentation={api,deck,pages:[],index:0};
        editor.presentation.mount=mount;
        $('play').hidden=false;
        const pages=editor.presentation.pages;
        function mount(index){
            const page=pages[index];
            if(mounted.has(page))return;
            const handle=api.renderSlide(deck,deck.slides[index],{
                externalMedia:'block',
                onNavigate:target=>pages[target.slideIndex]?.scrollIntoView({block:'center'})
            });
            page.replaceChildren(handle.element);
            fitSlideText(handle);
            mounted.set(page,handle);
        }
        for(let i=0;i<deck.slides.length;i++){
            const label=add(content,'div','Слайд '+(i+1)+' из '+deck.slides.length,'slideNumber');
            label.style.fontSize=Math.round(deck.width/30)+'px';
            const read=add(label,'button','Текст');
            read.onclick=()=>showNotes(i);
            const start=add(label,'button','▶ Показ');
            start.onclick=()=>showSlide(i);
            const page=add(content,'div','','slidePage');
            page.style.width=deck.width+'px';
            page.style.height=deck.height+'px';
            page.dataset.index=i;
            pages.push(page);
        }
        fitting=true;
        layout(deck.width);
        pane.scrollTo(0,0);
        setupSlideStrip();
        if(deck.slides.length>12 && window.IntersectionObserver){
            observer=new IntersectionObserver(entries=>{
                for(const {target,isIntersecting} of entries){
                    if(isIntersecting){
                        try{mount(+target.dataset.index)}
                        catch(e){target.textContent='Не удалось показать слайд'}
                    }else if(mounted.has(target)){
                        mounted.get(target).dispose();
                        mounted.delete(target);
                        target.replaceChildren();
                    }
                }
            },{root:pane,rootMargin:'120% 0px'});
            pages.forEach(page=>observer.observe(page));
            mount(0);
        }else pages.forEach((_,i)=>mount(i));
    }catch(error){
        console.error(error);
        editor.presentation=null;
        $('play').hidden=true;
        tabs.replaceChildren();
        disposeSlides();
        content.replaceChildren();
        add(content,'div','Упрощённый просмотр · макет слайдов недоступен','empty');
        await slideText(data);
        layout(pane.clientWidth);
    }
}
async function slideText(data){
    const zip=await JSZip.loadAsync(data);
    async function xml(path){
        return new DOMParser().parseFromString(await zip.file(path).async('string'),'application/xml');
    }
    async function links(path){
        const rel=path.replace(/([^/]+)$/,'_rels/$1.rels');
        const map=new Map();
        if(zip.file(rel))for(const item of nodes(await xml(rel),'Relationship')){
            if(item.getAttribute('TargetMode')==='External')continue;
            const url=new URL(item.getAttribute('Target'),'https://reader.invalid/'+path);
            map.set(item.getAttribute('Id'),decodeURIComponent(url.pathname.slice(1)));
        }
        return map;
    }
    const root='ppt/presentation.xml', rel=await links(root);
    const order=nodes(await xml(root),'sldId').map(n=>rel.get(n.getAttribute('r:id'))).filter(Boolean);
    if(!order.length)throw Error('No slides');
    for(const [index,path] of order.entries()){
        const slide=await xml(path), images=await links(path);
        const card=add(content,'section','','paper');
        add(card,'div','Слайд '+(index+1)+' из '+order.length,'label');
        for(const shape of Array.from(slide.getElementsByTagName('*'))){
            if(shape.localName==='blip'){
                const file=images.get(shape.getAttribute('r:embed'));
                if(file && /\.(png|jpe?g|gif|webp)$/i.test(file) && zip.file(file)){
                    const img=add(card,'img');
                    img.src=URL.createObjectURL(await zip.file(file).async('blob'));
                }
            }else if(shape.localName==='p'){
                const text=nodes(shape,'t').map(t=>t.textContent).join('');
                if(text.trim())add(card,card.childElementCount===1?'h2':'p',text);
            }
        }
        if(card.childElementCount===1)add(card,'p','Нет текста или поддерживаемых изображений');
    }
}
function legacy(data,ext){
    const cfb=XLSX.CFB.read(new Uint8Array(data),{type:'array'});
    const stream=name=>{
        const b=XLSX.CFB.find(cfb,name).content;
        return new DataView(new Uint8Array(b).buffer);
    };
    function decode(view,start,size,compressed){
        const bytes=new Uint8Array(view.buffer,start,size);
        return new TextDecoder(compressed?'windows-1251':'utf-16le').decode(bytes);
    }
    const parts=[];
    if(ext==='doc'){
        const word=stream('WordDocument');
        const flags=word.getUint16(10,true);
        if(flags&256)throw Error('Encrypted');
        const table=stream(flags&512?'1Table':'0Table');
        let offset=word.getUint32(418,true);
        while(table.getUint8(offset)===1)offset+=3+table.getUint16(offset+1,true);
        if(table.getUint8(offset)!==2)throw Error('Missing piece table');
        const count=(table.getUint32(offset+1,true)-4)/12;
        offset+=5;
        const limit=word.getUint32(76,true);
        for(let i=0;i<count;i++){
            const start=table.getUint32(offset+4*i,true);
            if(start>=limit)break;
            const length=Math.min(limit,table.getUint32(offset+4*i+4,true))-start;
            const fc=table.getUint32(offset+4*(count+1)+8*i+2,true);
            const compressed=!!(fc&0x40000000);
            parts.push(decode(word,(fc&0x3fffffff)/(compressed?2:1),length*(compressed?1:2),compressed));
        }
    }else{
        const ppt=stream('PowerPoint Document');
        function scan(pos,end,depth){
            if(depth>32)return;
            while(pos+8<=end){
                const container=(ppt.getUint16(pos,true)&15)===15;
                const type=ppt.getUint16(pos+2,true),size=ppt.getUint32(pos+4,true);
                pos+=8;
                if(pos+size>end)break;
                if(container)scan(pos,pos+size,depth+1);
                else if(type===4000||type===4008)parts.push(decode(ppt,pos,size,type===4008));
                pos+=size;
            }
        }
        scan(0,ppt.byteLength,0);
    }
    const text=parts.join(ext==='ppt'?'\n':'').replace(/\r|\v/g,'\n').replace(/\x07/g,'\t').replace(/[\x00-\x08\x0e-\x1f]/g,'').trim();
    if(!text)throw Error('No text');
    if(ext==='doc'){
        for(const section of text.split('\f')){
            const page=add(content,'article','','paper docPage');
            add(page,'div','Текстовый просмотр · примерная разбивка','label');
            add(page,'div',section);
        }
        return;
    }
    const card=add(content,'article','','paper');
    add(card,'div','Текстовый просмотр','label');
    add(card,'div',text);
}
