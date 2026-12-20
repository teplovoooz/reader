'use strict';
let editor;
function resetEditor(name,ext,data){
    closeFind();
    clearCell();
    $('play').hidden=$('formula').hidden=true;
    editor={format:new Map(),newParagraphs:[],name,ext,data,changes:new Map(),parts:new Map(),filters:new Map(),dirty:false,active:false,busy:false};
    editor.past=[];
    editor.future=[];
    updateHistory();
    $('editBar').hidden=true;
    $('edit').hidden=true;
    $('edit').textContent='Изменить';
    $('tools').hidden=$('fields').hidden=true;
    $('fields').replaceChildren();
    pane.hidden=false;
    updateSaveButtons();
}
function updateSaveButtons(dirty=editor.dirty){
    $('save').disabled=editor.busy || !dirty || (!editor.created && !editor.converted && !editor.writable);
    $('saveAs').disabled=editor.busy;
}
function saveHint(){
    if(editor.converted)return 'Копия в '+editor.ext.toUpperCase()+'. Оригинал сохранится. Оформление может отличаться.';
    if(!editor.created && !editor.writable)return 'Только чтение. Выберите «Сохранить как…».';
    return editor.dirty?'Есть изменения':editor.ext==='xlsx'?'Выберите ячейку':'Введите текст';
}
function busy(value){
    editor.busy=value;
    updateSaveButtons();
    $('value').readOnly=value;
    $('viewer').classList.toggle('busy',value);
    for(const field of $('fields').querySelectorAll('textarea'))field.readOnly=value;
}
function changed(){
    if(!$('findBar').hidden)queueFind();
    editor.dirty=true;
    $('tools').hidden=false;
    updateSaveButtons();
    $('hint').textContent=saveHint();
}
function leaveDocument(){
    if(!$('readSlide').hidden){$('readSlide').hidden=true;return}
    if(!$('show').hidden)return endShow();
    if(!editor)return Reader.home();
    if(editor.busy)return;
    if(!$('filterBox').hidden){closeFilter();return}
    if(!$('findBar').hidden)return closeFind();
    if(editor.active)return toggleEditor();
    if(!editor.dirty || confirm('Выйти без сохранения изменений?'))Reader.home();
}
async function archive(){
    if(!editor.zip)editor.zip=await JSZip.loadAsync(editor.data);
    return editor.zip;
}
async function part(path){
    if(!editor.parts.has(path)){
        const file=(await archive()).file(path);
        if(!file)throw Error('Missing part '+path);
        const xml=new DOMParser().parseFromString(await file.async('string'),'application/xml');
        if(xml.getElementsByTagName('parsererror').length)throw Error('Invalid XML');
        editor.parts.set(path,xml);
    }
    return editor.parts.get(path);
}
async function related(path){
    const rel=path.replace(/([^/]+)$/,'_rels/$1.rels');
    const map=new Map();
    if((await archive()).file(rel))for(const item of nodes(await part(rel),'Relationship')){
        if(item.getAttribute('TargetMode')==='External')continue;
        const url=new URL(item.getAttribute('Target'),'https://reader.invalid/'+path);
        map.set(item.getAttribute('Id'),decodeURIComponent(url.pathname.slice(1)));
    }
    return map;
}
function relId(node){
    return Array.from(node.attributes).find(a=>a.localName==='id' && a.namespaceURI)?.value;
}
function xmlElement(parent,tag){
    return parent.ownerDocument.createElementNS(parent.namespaceURI,(parent.prefix?parent.prefix+':':'')+tag);
}
function preserve(node,value){
    node.setAttributeNS('http://www.w3.org/XML/1998/namespace','xml:space','preserve');
    node.textContent=value;
}
async function textFields(){
    const word=editor.ext==='docx';
    const paths=['word/document.xml'];
    if(!word){
        const root='ppt/presentation.xml', rel=await related(root);
        paths.splice(0,1,...nodes(await part(root),'sldId').map(n=>rel.get(relId(n))).filter(Boolean));
    }
    const fields=$('fields');
    fields.replaceChildren();
    editor.order=[];
    for(const [index,path] of paths.entries()){
        const block=add(fields,'div','','block');
        if(!word)slideControls(block,index,path);
        const doc=await part(path);
        let count=0;
        for(const p of nodes(doc,'p')){
            const runs=nodes(p,'t').filter(n=>n.namespaceURI===p.namespaceURI && n.closest('*|p')===p);
            if(!runs.length)continue;
            const original=runs.map(t=>t.textContent).join('');
            const label=add(block,'label',(word?'Абзац ':'Слайд '+(index+1)+' · текст ')+(++count));
            const input=add(label,'textarea');
            input.value=original;
            if(word && editor.created && !original.trim())input.value='';
            if(word){
                label.firstChild.remove();
                input.placeholder='Начните вводить текст';
                input.setAttribute('aria-label','Абзац '+count);
            }
            input.onfocus=()=>selectField(input,p,path);
            input.rows=Math.max(2,Math.min(10,Math.ceil(original.length/34)+1));
            input.oninput=()=>{
                selectField(input,p,path);
                const value=input.value;
                input.classList.toggle('changed',value!==original);
                if(value===original)editor.changes.delete(p);
                else editor.changes.set(p,{path,runs,value});
                changed();
            };
        }
    }
    if(!fields.querySelector('textarea'))add(fields,'p','Нет текста.');
}
function bindCell(td,index,addr,cell){
    td.dataset.addr=addr;
    const key=index+':'+addr;
    const patch=editor.changes.get(key);
    function cellType(edit){
        td.dataset.formula=(edit?edit.formula:cell?.f)?'1':'';
        td.dataset.text=(edit?!edit.formula && !edit.numeric:cell?.t==='s' || cell?.t==='str')?'1':'';
    }
    cellType(patch);
    if(patch){td.textContent=patch.value;td.classList.add('changed')}
    if(editor.format.has(key))applyStyle(td,editor.format.get(key).style);
    const initial=cell?.f?'='+cell.f:String(cell?.t==='n'?cell.v:cell?.w ?? cell?.v ?? '');
    const current=()=>editor.changes.get(key)?.value ?? initial;
    td.setValue=value=>{
        if(value===null || value===current())return;
        if(cell?.F)return alert('Формулу массива нельзя изменить по одной ячейке.');
        if(value.startsWith('='))value=normalizeFormula(value);
        if(value.length>32767)return alert('В ячейке может быть до 32 767 символов.');
        rememberEdit({key,index,addr,before:current(),after:value});
        if(value===initial)editor.changes.delete(key);
        else editor.changes.set(key,{index,addr,value,formula:value.startsWith('=') && value.length>1,numeric: /^-?(0|[1-9]\d*)([.,]\d+)?$/.test(value)});
        const funnel=td.querySelector('.funnel');
        if(funnel){
            funnel.firstChild.textContent=value;
            funnel.setAttribute('aria-label','Фильтр: '+value);
            placeFilterArrows(td.parentElement);
        }
        else td.textContent=value;
        td.classList.toggle('changed',value!==initial);
        refreshFormulas(index);
        cellType(editor.changes.get(key));
        if(td.parentElement)spillRow(td.parentElement);
        changed();
    };
    td.onclick=()=>{
        if(!editor.active || editor.busy)return;
        if(!td.isConnected){
            td.setValue(prompt('Ячейка '+addr+' · значение или =формула',current()));
            return;
        }
        openCell(td,key,addr,index,current);
    };
}
async function prepareLegacyWorkbook(){
    const original=editor;
    $('tools').hidden=false;
    $('hint').textContent='Подготовка XLSX…';
    try{
        const data=XLSX.write(original.book,{bookType:'xlsx',type:'array',compression:true,cellStyles:true});
        editor={...original,ext:'xlsx',data,converted:true,parts:new Map(),filters:new Map()};
        await loadFilters(original.book);
        original.book.SheetNames.forEach((name,index)=>ensureFilterHeaders(original.book.Sheets[name],index));
    }catch(error){
        editor=original;
        throw error;
    }
}
async function toggleEditor(){
    if(editor.busy)return;
    closeFind();
    commitCell();
    const starting=!editor.active;
    busy(true);
    try{
        if(starting && editor.ext==='xls')await prepareLegacyWorkbook();
        if(editor.ext!=='xlsx'){
            if(starting && !$('fields').childElementCount)await textFields();
            if(!starting)pane.hidden=false;
            if(!starting){
                await renderFile(await buildCopy(),editor.ext);
            }
            $('fields').hidden=!starting;
            pane.hidden=starting;
            updateCount();
            if(!starting && fitting)fitWidth();
        }
        editor.active=starting;
        if(!starting && editor.ext==='xlsx' && editor.changes.size){
            const x=pane.scrollLeft,y=pane.scrollTop;
            tabs.querySelector('.active')?.showCell(activeCell?.td.dataset.addr||'A1');
            pane.scrollTo(x,y);
        }
        updateHistory();
        showBar(starting);
        displayWorkspace(starting);
        $('edit').textContent=starting?'Готово':'Изменить';
        $('tools').hidden=!starting && !editor.dirty;
        $('hint').textContent=saveHint();
    }catch(error){
        console.error(error);
        $('tools').hidden=!editor.dirty;
        alert(editor.ext==='xls'?'Не удалось преобразовать XLS в XLSX. Исходный файл сохранён без изменений.':'Не удалось переключить режим редактирования.');
    }
    finally{busy(false)}
}
$('edit').onclick=toggleEditor;
function updateText(doc,change){
    const runs=change.runs;
    const old=runs.map(t=>t.textContent).join('');
    const value=change.value;
    let left=0,right=0;
    while(left<old.length && old[left]===value[left])left++;
    while(right<old.length-left && right<value.length-left && old[old.length-1-right]===value[value.length-1-right])right++;
    let offset=0,inserted=false;
    for(const source of runs){
        const node=doc.textMap.get(source);
        const text=source.textContent;
        const end=offset+text.length;
        let result=text.slice(0,Math.max(0,left-offset));
        if(!inserted && end>=left){
            result+=value.slice(left,value.length-right);
            inserted=true;
        }
        result+=text.slice(Math.max(0,old.length-right-offset));
        offset=end;
        const lines=result.split('\n');
        preserve(node,lines.shift());
        let last=node;
        for(const line of lines){
            const br=xmlElement(node,'br'), next=node.cloneNode(false);
            preserve(next,line);
            if(editor.ext==='docx'){last.after(br,next);last=next}
            else{
                const run=last.parentNode.cloneNode(false);
                const style=nodes(last.parentNode,'rPr')[0];
                if(style)run.append(style.cloneNode(true));
                run.append(next);
                last.parentNode.after(br,run);
                last=next;
            }
        }
    }
}
function updateCell(doc,{addr,value,numeric,formula}){
    const body=nodes(doc,'sheetData')[0], pos=XLSX.utils.decode_cell(addr);
    const number=pos.r+1;
    let row=body.querySelector('row[r="'+number+'"]');
    if(!row){
        row=xmlElement(body,'row');
        row.setAttribute('r',number);
        body.insertBefore(row,Array.from(body.children).find(r=>+r.getAttribute('r')>number)||null);
    }
    let cell=row.querySelector('c[r="'+addr+'"]');
    if(!cell){
        cell=xmlElement(row,'c');
        cell.setAttribute('r',addr);
        row.insertBefore(cell,Array.from(row.children).find(c=>c.localName==='c' && XLSX.utils.decode_cell(c.getAttribute('r')).c>pos.c)||null);
    }
    for(const f of nodes(cell,'f')){
        if(f.getAttribute('t')==='shared')throw Error('Shared formula');
        f.remove();
    }
    for(const n of Array.from(cell.children))if(['is','v'].includes(n.localName))n.remove();
    cell.removeAttribute('t');
    if(value==='')return;
    if(formula){
        const f=xmlElement(cell,'f');
        f.textContent=value.slice(1);
        cell.prepend(f);
    }else if(numeric){
        const v=xmlElement(cell,'v');
        v.textContent=value.replace(',','.');
        cell.prepend(v);
    }else{
        const inline=xmlElement(cell,'is'),text=xmlElement(cell,'t');
        preserve(text,value);
        inline.append(text);
        cell.setAttribute('t','inlineStr');
        cell.prepend(inline);
    }
}
async function buildCopy(){
    const zip=await JSZip.loadAsync(editor.data);
    const edited=new Map();
    async function clone(path){
        if(!edited.has(path)){
            const original=await part(path), doc=original.cloneNode(true);
            if(editor.ext!=='xlsx'){
                const copies=nodes(doc,'t');
                const paragraphs=nodes(doc,'p');
                doc.paragraphs=new Map(nodes(original,'p').map((n,i)=>[n,paragraphs[i]]));
                doc.textMap=new Map(nodes(original,'t').map((n,i)=>[n,copies[i]]));
            }
            edited.set(path,doc);
        }
        return edited.get(path);
    }
    for(const change of editor.changes.values()){
        if(editor.ext==='xlsx')updateCell(await clone(editor.sheets[change.index]),change);
        else updateText(await clone(change.path),change);
    }
    if(editor.ext==='xlsx'){
        await writeFilters(clone);
        await writeCalculatedValues(clone);
        const book=await clone('xl/workbook.xml');
        const calc=nodes(book,'calcPr')[0];
        if(calc)calc.setAttribute('fullCalcOnLoad','1');
    }
    await writeFormatting(clone,zip,edited);
    for(const [path,doc] of edited)zip.file(path,new XMLSerializer().serializeToString(doc));
    return zip.generateAsync({type:'arraybuffer',compression:'DEFLATE',compressionOptions:{level:4}});
}
async function fingerprint(bytes){
    const hash=await crypto.subtle.digest('SHA-256',bytes);
    return btoa(String.fromCharCode(...new Uint8Array(hash)));
}
function copyDone(result,name){
    let message='Не удалось сохранить. Выберите «Сохранить как…».';
    if(result===1){
        editor.dirty=false;
        editor.savedHash=editor.nextHash;
        if(name){
            editor.name=name;
            $('title').textContent=name;
            $('status').replaceChildren();
            editor.created=editor.converted=false;
        }
        editor.writable=Reader.canOverwrite();
        message=name?'Сохранено в «'+name+'»':'Изменения сохранены';
    }else if(result===0)message='Сохранение отменено';
    else if(result===-2){
        editor.writable=false;
        message='Файл изменился после открытия. Сохраните правки через «Сохранить как…».';
    }else if(result===-3){
        editor.writable=false;
        message='Ошибка записи. Проверьте оригинал и сохраните правки в новый файл. Резервная копия осталась в кэше.';
    }else if(result===-4)message='Файл больше 40 МБ. Уменьшите его размер.';
    editor.nextHash=null;
    busy(false);
    $('hint').textContent=message;
}
async function saveDocument(asCopy){
    if(editor.busy)return;
    commitCell();
    const overwrite=!asCopy && !editor.created && !editor.converted;
    if(overwrite && (!editor.writable || !Reader.canOverwrite())){
        editor.writable=false;
        updateSaveButtons();
        $('hint').textContent=saveHint();
        return;
    }
    busy(true);
    $('hint').textContent=overwrite?'Сохраняем изменения…':'Готовим файл…';
    try{
        const bytes=new Uint8Array(await buildCopy());
        if(bytes.length>40*1024*1024)return copyDone(-4);
        const expected=overwrite?(editor.savedHash||await fingerprint(editor.data)):null;
        editor.nextHash=await fingerprint(bytes);
        if(!Reader.beginCopy())throw Error('No storage');
        for(let i=0;i<bytes.length;i+=24576){
            if(!Reader.appendCopy(btoa(String.fromCharCode(...bytes.subarray(i,i+24576)))))throw Error('Write failed');
        }
        if(overwrite){
            if(!Reader.overwrite(expected))copyDone(-1);
        }else{
            const name=editor.created?editor.name:editor.name.replace(/\.[^.]+$/,
                (editor.converted && !asCopy?'':' — копия')+'.'+editor.ext);
            if(!Reader.chooseCopy(name))copyDone(-1);
        }
    }catch(error){console.error(error);copyDone(-1)}
}
$('save').onclick=()=>saveDocument(false);
$('saveAs').onclick=()=>saveDocument(true);
