'use strict';
const $=id=>document.getElementById(id);
const content=$('page'), tabs=$('tabs'), pane=$('content');
let scale=1, fitting=false, pinch=null;
const bounds=$('bounds');
let pageWidth=1,pageHeight=1;
function paint(){
    bounds.style.width=Math.ceil(pageWidth*scale)+'px';
    bounds.style.height=Math.ceil(pageHeight*scale)+'px';
    content.style.transform='scale('+scale+')';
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
}).observe(content);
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
    zoomTo(Math.min(1,pane.clientWidth/pageWidth),0,0);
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
window.addEventListener('resize',()=>{if(fitting)fitWidth()});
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
    scale=1;
    fitting=false;
    content.style.transform='none';
    content.style.width='auto';
    $('home').hidden=true;
    $('viewer').hidden=false;
    $('title').textContent='Ридер';
    $('status').textContent='Открываем файл…';
    content.replaceChildren();
    tabs.replaceChildren();
}
function unsupported(){
    $('status').textContent='Выберите документ DOC, DOCX, PPT, PPTX, XLS или XLSX.';
}
function failed(){
    content.replaceChildren();
    tabs.replaceChildren();
    $('status').textContent='Не удалось открыть файл. Выберите его заново и проверьте, что он не повреждён и не защищён паролем.';
}
async function readFile(name){
    $('title').textContent=name;
    try{
        const response=await fetch('document',{cache:'no-store'});
        if(!response.ok)throw Error('Unavailable');
        const data=await response.arrayBuffer();
        if(!data.byteLength || data.byteLength>40*1024*1024){
            $('status').textContent='Выберите непустой файл размером до 40 МБ.';
            return;
        }
        const ext=name.split('.').pop().toLowerCase();
        resetEditor(name,ext,data);
        await renderFile(data,ext);
        $('edit').hidden=!['docx','pptx','xlsx'].includes(ext);
        $('status').textContent='';
    }catch(error){console.error(error);failed()}
}
async function renderFile(data,ext){
        content.replaceChildren();
        tabs.replaceChildren();
        if(ext==='docx'){
            await docx.renderAsync(data,content,null,{ignoreWidth:false,ignoreHeight:false,ignoreFonts:true,renderAltChunks:false,useBase64URL:true});
            const pages=Array.from(content.querySelectorAll('section.docx'));
            fitting=true;
            layout(Math.max(1,...pages.map(p=>p.offsetWidth||794))+16);
        }else if(ext==='pptx')await slides(data);
        else if(ext.startsWith('xls'))await workbook(data);
        else legacy(data,ext);
        if(ext!=='docx' && !ext.startsWith('xls'))layout(pane.clientWidth);
}
async function workbook(data){
    const book=XLSX.read(data,{type:'array',cellHTML:false,cellStyles:true});
    if(editor.ext==='xlsx')await loadFilters(book);
    if(!book.SheetNames.length)throw Error('Empty workbook');
    book.SheetNames.forEach((name,index)=>sheetTab(book,name,index));
    tabs.firstChild.click();
}
function sheetTab(book,name,index){
        const btn=add(tabs,'button',name);
        btn.onclick=()=>{
            for(const other of tabs.children)other.classList.toggle('active',btn===other);
            const sheet=book.Sheets[name];
            if(!sheet['!ref'])sheet['!ref']='A1';
            const {s,e}=XLSX.utils.decode_range(sheet['!ref']);
            let row=s.r,col=s.c;
            function draw(){
                content.replaceChildren();
                pane.scrollTo(0,0);
                const visible=visibleRows(index,s.r,e.r,sheet);
                const endC=Math.min(e.c,col+49);
                if(visible.length>200 || e.c-s.c>=50){
                    const bar=add(content,'div','','row');
                    function jump(label,r,c){
                        add(bar,'button',label).onclick=()=>{row=r;col=c;draw()};
                    }
                    if(row>s.r)jump('↑ 200',row-200,col);
                    if(col>s.c)jump('← 50',row,col-50);
                    if(endC<e.c)jump('50 →',row,col+50);
                    if(row-s.r+200<visible.length)jump('200 ↓',row+200,col);
                }
                const table=add(content,'table','','grid');
                const cols=add(table,'colgroup');
                let width=48;
                add(cols,'col').style.width='48px';
                for(let c=col;c<=endC;c++){
                    const info=(sheet['!cols']||[])[c];
                    const px=info && info.wpx>0 ? info.wpx : 80;
                    add(cols,'col').style.width=px+'px';
                    width+=px;
                }
                table.style.width=width+'px';
                const head=add(add(table,'thead'),'tr');
                add(head,'th');
                for(let c=col;c<=endC;c++)add(head,'th',XLSX.utils.encode_col(c));
                const body=add(table,'tbody');
                for(const r of visible.slice(row-s.r,row-s.r+200)){
                    const tr=add(body,'tr');
                    add(tr,'th',r+1);
                    for(let c=col;c<=endC;c++){
                        const cell=sheet[XLSX.utils.encode_cell({r,c})];
                        const td=add(tr,'td',cell ? cell.w ?? cell.v ?? (cell.f?'='+cell.f:'') : '');
                        if(cell && cell.t==='n')td.style.textAlign='right';
                        if(editor.ext==='xlsx'){
                            bindCell(td,index,XLSX.utils.encode_cell({r,c}),cell);
                            bindFilter(td,index,r,c,sheet,()=>{row=s.r;draw()});
                        }
                    }
                }
                layout(width);
                if(editor.ext==='xlsx')refreshFormulas(index);
            }
            draw();
        };
}
const nodes=(root,tag)=>Array.from(root.getElementsByTagNameNS('*',tag));
async function slides(data){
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
    const card=add(content,'article','','paper');
    add(card,'div','Текстовый просмотр','label');
    add(card,'div',text);
}
