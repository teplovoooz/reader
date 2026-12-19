'use strict';
const names={docx:'Документ',xlsx:'Книга',pptx:'Презентация'};
$('create').onclick=async e=>{
    const button=e.target.closest('button');
    if(!button)return;
    const type=button.dataset.type;
    Reader.newFile();
    loading();
    await readFile(names[type]+'.'+type,true);
};
$('findFile').oninput=e=>{
    const query=e.target.value.trim().toLowerCase();
    for(const row of $('recent').querySelectorAll('button')){
        row.hidden=!row.querySelector('span').textContent.toLowerCase().includes(query);
    }
    $('noResults').hidden=!query || !!$('recent').querySelector('button:not([hidden])');
};
add($('home'),'div','Совпадений нет','empty').id='noResults';
$('noResults').hidden=true;

let activeCell=null;
function updateHistory(){
    $('history').hidden=!editor.active;
    $('undo').disabled=!editor.past.length;
    $('redo').disabled=!editor.future.length;
}
function rememberEdit(edit){
    if(editor.replaying || edit.before===edit.after)return;
    const last=editor.past.at(-1),now=Date.now();
    if(edit.field && edit.field===last?.field && !editor.replacing && now-last.time<800 && last.after===edit.before){
        last.after=edit.after;
        last.time=now;
    }else{
        editor.past.push({...edit,time:now});
        if(editor.past.length>80)editor.past.shift();
    }
    editor.future.length=0;
    updateHistory();
}
$('fields').addEventListener('beforeinput',e=>{e.target.previousText=e.target.value});
$('fields').addEventListener('input',e=>{
    const field=e.target;
    if(field.previousText!==undefined)rememberEdit({field,before:field.previousText,after:field.value});
    field.previousText=field.value;
});
function replay(undo){
    commitCell();
    const from=undo?editor.past:editor.future,to=undo?editor.future:editor.past;
    while(from.length){
        const edit=from.pop(),value=undo?edit.before:edit.after;
        if(edit.field && !edit.field.isConnected)continue;
        editor.replaying=true;
        try{
            if(edit.field){
                edit.field.value=value;
                edit.field.dispatchEvent(new Event('input',{bubbles:true}));
                edit.field.scrollIntoView({block:'nearest'});
            }else{
                clearCell();
                const sheet=editor.book.Sheets[editor.book.SheetNames[edit.index]];
                const td=document.createElement('td');
                bindCell(td,edit.index,edit.addr,sheet[edit.addr]);
                td.setValue(value);
                tabs.children[edit.index].click();
                const target=content.querySelector('td[data-addr="'+edit.addr+'"]');
                if(target){
                    if(activeCell?.td!==target)target.click();
                    target.scrollIntoView({block:'nearest',inline:'nearest'});
                }
            }
            to.push(edit);
        }finally{editor.replaying=false}
        break;
    }
    updateHistory();
}
$('undo').onclick=()=>replay(true);
$('redo').onclick=()=>replay(false);
function commitCell(){
    if(!activeCell)return;
    const field=$('value');
    if(field.value!==activeCell.current()){
        activeCell.td.setValue(field.value);
        field.value=activeCell.current();
    }
}
function clearCell(){
    commitCell();
    activeCell?.td.classList.remove('selected');
    activeCell=null;
    $('value').value='';
    $('value').disabled=true;
    $('address').textContent='—';
}
function openCell(td,key,addr,index,current){
    if(activeCell?.td===td){$('value').focus();return}
    commitCell();
    activeCell={td,current};
    selectField(td,key,editor.sheets[index]);
    $('value').disabled=false;
    $('address').textContent=addr;
    $('value').value=current();
    $('value').scrollLeft=0;
}
$('address').onclick=()=>{
    const addr=prompt('Перейти к ячейке на экране',activeCell?.td.dataset.addr||'A1')?.trim().toUpperCase();
    if(!addr || !/^[A-Z]{1,3}\d{1,7}$/.test(addr))return;
    const td=content.querySelector('td[data-addr="'+addr+'"]');
    if(!td)return alert('Ячейка вне текущей области. Для ввода по адресу используйте «+ Ячейка».');
    td.click();
    td.scrollIntoView({block:'center',inline:'center'});
};
$('value').onblur=commitCell;
$('value').oninput=()=>{$('save').disabled=false};
$('value').onkeydown=e=>{
    if(e.key==='Enter'){e.preventDefault();$('value').blur()}
    if(e.key==='Escape' && activeCell){$('value').value=activeCell.current();$('value').blur()}
};
$('enterCell').onclick=()=>{commitCell();$('value').blur()};
function displayWorkspace(active){
    $('play').hidden=active || !editor.presentation;
    tabs.hidden=active && editor.ext==='pptx';
    $('formula').hidden=!active || editor.ext!=='xlsx';
    clearCell();
    if(!active)return;
    if(editor.ext==='xlsx'){
        const td=content.querySelector('td[data-addr]');
        if(td)queueMicrotask(()=>td.click());
    }else{
        requestAnimationFrame(()=>{
            for(const input of $('fields').querySelectorAll('textarea'))growText(input);
        });
    }
}
function growText(input){
    if(!input.clientWidth)return;
    input.rows=1;
    input.style.height='auto';
    input.style.height=(input.scrollHeight+3)+'px';
}
$('fields').addEventListener('input',e=>growText(e.target));
window.addEventListener('resize',()=>{
    if(!$('fields').hidden)for(const input of $('fields').querySelectorAll('textarea'))growText(input);
});
function replaceWords(){
    const term=prompt('Найти в документе');
    if(!term)return;
    const value=prompt('Заменить все вхождения «'+term+'» на');
    if(value===null)return;
    let count=0;
    editor.replacing=true;
    for(const field of $('fields').querySelectorAll('textarea')){
        const parts=field.value.split(term);
        if(parts.length<2)continue;
        count+=parts.length-1;
        field.previousText=field.value;
        field.value=parts.join(value);
        field.dispatchEvent(new Event('input',{bubbles:true}));
    }
    editor.replacing=false;
    if(editor.past.length)editor.past.at(-1).time=0;
    $('hint').textContent=count?'Заменено вхождений — '+count:'Текст не найден';
}
function setupSlideStrip(){
    tabs.replaceChildren();
    const pres=editor.presentation;
    pres.pages.forEach((page,i)=>{
        const btn=add(tabs,'button',i+1);
        btn.setAttribute('aria-label','Слайд '+(i+1));
        btn.onclick=()=>jumpSlide(i);
    });
    highlightSlide(0);
}
function highlightSlide(index){
    const pres=editor?.presentation;
    if(!pres || !tabs.children[index])return;
    tabs.children[pres.index]?.classList.remove('active');
    pres.index=index;
    const btn=tabs.children[index];
    btn.classList.add('active');
    if(btn.offsetLeft<tabs.scrollLeft || btn.offsetLeft+btn.offsetWidth>tabs.scrollLeft+tabs.clientWidth)
        tabs.scrollLeft=btn.offsetLeft-tabs.clientWidth/2+btn.offsetWidth/2;
}
function jumpSlide(index){
    const page=editor.presentation.pages[index];
    if(!page)return;
    const label=page.previousElementSibling;
    pane.scrollTo(0,label.offsetTop*scale);
    highlightSlide(index);
}
let slideFrame=0;
pane.addEventListener('scroll',()=>{
    if(!editor?.presentation || slideFrame || editor.active)return;
    slideFrame=requestAnimationFrame(()=>{
        slideFrame=0;
        if(!editor?.presentation || editor.active)return;
        const pages=editor.presentation.pages;
        const first=pages[0],stride=(first.offsetHeight+first.previousElementSibling.offsetHeight)*scale;
        const index=Math.floor((pane.scrollTop+Math.min(pane.clientHeight/2,stride*.55))/stride);
        if(index!==editor.presentation.index)highlightSlide(Math.min(index,pages.length-1));
    });
},{passive:true});
function showNotes(index){
    const page=editor.presentation.pages[index];
    const body=$('slideText');
    body.replaceChildren();
    const blocks=page.querySelectorAll('div[style*="flex-direction: column"],td');
    for(const block of blocks){
        const value=block.innerText.trim();
        if(value)add(body,'p',value);
    }
    if(!body.childElementCount)body.textContent=page.innerText.trim()||'На слайде нет доступного текста.';
    $('textTitle').textContent='Слайд '+(index+1);
    $('readSlide').hidden=false;
    body.scrollTop=0;
}
$('closeSlideText').onclick=()=>{$('readSlide').hidden=true};
let playing=null;
function fitShow(){
    if(!playing)return;
    const {deck}=editor.presentation,stage=$('stage');
    const k=Math.min(stage.clientWidth/deck.width,stage.clientHeight/deck.height);
    playing.handle.element.style.transform='translate(-50%, -50%) scale('+k+')';
}
function showSlide(index){
    const {deck,api}=editor.presentation;
    if(index<0 || index>=deck.slides.length)return;
    const handle=api.renderSlide(deck,deck.slides[index],{externalMedia:'block',
        onNavigate:target=>{if(Number.isInteger(target.slideIndex))showSlide(target.slideIndex)}});
    playing?.handle.dispose();
    playing={index,handle};
    $('show').hidden=false;
    $('stage').replaceChildren(handle.element);
    Object.assign(handle.element.style,{position:'absolute',top:'50%',left:'50%',transformOrigin:'center'});
    $('position').textContent=(index+1)+' / '+deck.slides.length;
    $('prev').disabled=index===0;
    $('next').disabled=index===deck.slides.length-1;
    fitShow();
    fitSlideText(handle);
}
function endShow(){
    const index=playing?.index;
    playing?.handle.dispose();
    playing=null;
    $('stage').replaceChildren();
    $('show').hidden=true;
    if(index!=null)jumpSlide(index);
}
window.addEventListener('resize',fitShow);
$('play').onclick=()=>showSlide(editor.presentation.index);
$('position').onclick=()=>{
    const n=Number(prompt('Номер слайда от 1 до '+editor.presentation.deck.slides.length,playing.index+1));
    if(Number.isInteger(n) && n>0)showSlide(n-1);
};
$('exitShow').onclick=endShow;
$('next').onclick=()=>showSlide(playing.index+1);
$('prev').onclick=()=>showSlide(playing.index-1);
let slideTouch;
$('stage').addEventListener('touchstart',e=>{slideTouch=e.touches[0].clientX},{passive:true});
$('stage').addEventListener('touchend',e=>{
    const dx=e.changedTouches[0].clientX-slideTouch;
    if(Math.abs(dx)>45)showSlide(playing.index+(dx<0?1:-1));
},{passive:true});
document.addEventListener('keydown',e=>{
    if(!playing)return;
    if(e.key==='Escape')endShow();
    if(e.key==='ArrowRight' || e.key===' ')$('next').click();
    if(e.key==='ArrowLeft')$('prev').click();
});
