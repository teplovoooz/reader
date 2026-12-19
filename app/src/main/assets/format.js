'use strict';
function action(bar,title,callback){
    const button=add(bar,'button',title);
    button.onmousedown=e=>e.preventDefault();
    button.onclick=callback;
    return button;
}
function selectField(el,key,path){
    editor.selected?.el.classList.remove('selected');
    editor.selected={el,key,path};
    el.classList.add('selected');
    $('target').hidden=true;
    $('target').textContent=typeof key==='string'?key.split(':')[1]:'Текст';
}
function setStyle(prop,value){
    if(!editor.selected)return alert('Сначала выберите текст или ячейку.');
    const {el,key,path}=editor.selected;
    const record=editor.format.get(key)||{path,style:{}};
    const style=record.style;
    if(value===undefined)value=!style[prop];
    style[prop]=value;
    editor.format.set(key,record);
    applyStyle(el,style);
    if(el.classList.contains('filterHeader'))placeFilterArrows(el.parentElement);
    if(el.tagName==='TEXTAREA')growText(el);
    changed();
}
function applyStyle(el,style){
    if('b' in style)el.style.fontWeight=style.b?'bold':'normal';
    if('i' in style)el.style.fontStyle=style.i?'italic':'normal';
    if('u' in style)el.style.textDecoration=style.u?'underline':'none';
    if(style.color)el.style.color=style.color;
    if(style.size)el.style.fontSize=style.size+'pt';
    if(style.align)el.style.textAlign=style.align;
}
function showBar(active){
    const toolbar=$('editBar');
    toolbar.hidden=!active;
    toolbar.replaceChildren();
    toolbar.scrollTop=0;
    editor.selected=null;
    if(!active)return;
    const excel=editor.ext==='xlsx';
    const actions=add(toolbar,'div','','editActions');
    const bar=add(toolbar,'div','','formatActions');
    const target=add(actions,'b');
    target.id='target';
    target.hidden=true;
    if(editor.ext==='docx'){
        action(actions,'+ Абзац',newParagraph);
        action(actions,'Заменить',replaceWords);
    }
    if(excel)action(actions,'+ Ячейка',extendSheet);
    if(excel)action(actions,'+ Лист',addSheet);
    if(editor.ext==='pptx')action(actions,'+ Слайд',()=>duplicateSlide(editor.order.at(-1),true));
    const toggle=action(actions,'Формат ▾',()=>{
        bar.hidden=!bar.hidden;
        toggle.textContent=bar.hidden?'Формат ▾':'Формат ▴';
        toggle.setAttribute('aria-expanded',String(!bar.hidden));
    });
    bar.hidden=true;
    toggle.setAttribute('aria-expanded','false');
    action(bar,'Ж',()=>setStyle('b')).style.fontWeight='bold';
    action(bar,'К',()=>setStyle('i')).style.fontStyle='italic';
    action(bar,'Ч',()=>setStyle('u')).style.textDecoration='underline';
    action(bar,'Размер',()=>{
        const n=Number(prompt('Размер шрифта в пунктах (6–96)','12'));
        if(n>=6 && n<=96)setStyle('size',Math.round(n));
    });
    const color=add(bar,'input');
    color.type='color';
    color.title='Цвет текста';
    color.onchange=()=>setStyle('color',color.value);
    for(const [name,value] of [['Слева','left'],['По центру','center'],['Справа','right']])action(bar,name,()=>setStyle('align',value));
}
function newParagraph(){
    const label=add($('fields'),'label');
    const input=add(label,'textarea');
    input.placeholder='Новый абзац';
    input.setAttribute('aria-label','Новый абзац');
    input.rows=3;
    editor.newParagraphs.push(input);
    input.onfocus=()=>selectField(input,input,'word/document.xml');
    input.oninput=changed;
    input.focus();
    input.scrollIntoView({block:'center'});
    changed();
}
function slideControls(block,index,path){
    const item={index,path,block};
    editor.order.push(item);
    const bar=add(block,'div','','slideActions');
    add(bar,'b','Слайд '+(index+1));
    function move(step){
        const i=editor.order.indexOf(item),other=editor.order[i+step];
        if(!other)return;
        if(step===1)other.block.after(block);
        else other.block.before(block);
        editor.order.splice(i,1);
        editor.order.splice(i+step,0,item);
        changed();
    }
    action(bar,'↑',()=>move(-1));
    action(bar,'↓',()=>move(1));
    action(bar,'Копия',()=>duplicateSlide(item));
    action(bar,'Удалить',()=>{
        if(editor.order.length<2)return alert('Оставьте хотя бы один слайд.');
        if(!confirm('Убрать слайд из презентации?'))return;
        editor.order.splice(editor.order.indexOf(item),1);
        block.remove();
        changed();
    });
}
function duplicateSlide(source,blank=false){
    const block=add($('fields'),'div','','block');
    source.block.after(block);
    slideControls(block,source.index,source.path);
    const copy=editor.order.pop();
    copy.copy=true;
    editor.order.splice(editor.order.indexOf(source)+1,0,copy);
    block.querySelector('b').textContent=blank?'Новый':'Копия';
    for(const original of source.block.querySelectorAll('textarea')){
        const label=add(block,'label','Текст слайда');
        const input=add(label,'textarea');
        input.value=blank?'':original.value;
        input.placeholder='Введите текст';
        input.onfocus=()=>selectField(input,input,copy.path);
        input.oninput=changed;
    }
    block.scrollIntoView({block:'center'});
    changed();
}
function extendSheet(){
    const index=Array.from(tabs.children).findIndex(t=>t.classList.contains('active'));
    const sheet=editor.book.Sheets[editor.book.SheetNames[index]];
    const addr=prompt('Адрес ячейки, например B12','')?.trim().toUpperCase();
    if(!addr || !/^[A-Z]{1,3}[1-9]\d{0,6}$/.test(addr))return;
    const pos=XLSX.utils.decode_cell(addr);
    if(pos.c>=16384 || pos.r>=1048576)return alert('Адрес за пределами листа.');
    const range=XLSX.utils.decode_range(sheet['!ref']||'A1');
    for(const axis of ['r','c']){
        range.s[axis]=Math.min(range.s[axis],pos[axis]);
        range.e[axis]=Math.max(range.e[axis],pos[axis]);
    }
    const td=document.createElement('td');
    bindCell(td,index,addr,sheet[addr]);
    td.click();
    if(!editor.changes.has(index+':'+addr))return;
    sheet['!ref']=XLSX.utils.encode_range(range);
    tabs.children[index].click();
}
function child(parent,name,first=false){
    let el=Array.from(parent.children).find(n=>n.localName===name);
    if(!el){
        el=xmlElement(parent,name);
        if(first)parent.prepend(el);
        else parent.append(el);
    }
    return el;
}
function wordAttr(node,value){
    node.setAttributeNS(node.namespaceURI,'w:val',value);
}
function formatParagraph(p,style,word){
    if(style.align){
        const pr=child(p,'pPr',true);
        if(word)wordAttr(child(pr,'jc'),style.align);
        else pr.setAttribute('algn',{left:'l',center:'ctr',right:'r'}[style.align]);
    }
    for(const run of nodes(p,'r')){
        const pr=child(run,'rPr',true);
        for(const key of ['b','i','u'])if(key in style){
            if(word)wordAttr(child(pr,key),key==='u'?(style.u?'single':'none'):Number(style[key]));
            else pr.setAttribute(key,key==='u'?(style.u?'sng':'none'):Number(style[key]));
        }
        if(style.size){
            if(word)wordAttr(child(pr,'sz'),style.size*2);
            else pr.setAttribute('sz',style.size*100);
        }
        if(style.color){
            if(word)wordAttr(child(pr,'color'),style.color.slice(1));
            else{
                const fill=child(pr,'solidFill');
                fill.replaceChildren();
                child(fill,'srgbClr').setAttribute('val',style.color.slice(1));
            }
        }
    }
}
async function styleCell(clone,key,path,style){
    const doc=await clone(path);
    const addr=key.split(':')[1];
    let cell=doc.querySelector('c[r="'+addr+'"]');
    if(!cell){
        updateCell(doc,{addr,value:''});
        cell=doc.querySelector('c[r="'+addr+'"]');
    }
    const styles=await clone('xl/styles.xml');
    const fonts=nodes(styles,'fonts')[0],xfs=nodes(styles,'cellXfs')[0];
    const xf=xfs.children[+cell.getAttribute('s')||0].cloneNode(true);
    const font=fonts.children[+xf.getAttribute('fontId')||0].cloneNode(true);
    for(const key of ['b','i','u'])if(key in style){
        if(!style[key])child(font,key).remove();
        else child(font,key).setAttribute('val',key==='u'?'single':'1');
    }
    if(style.size)child(font,'sz').setAttribute('val',style.size);
    if(style.color){
        child(font,'color').remove();
        child(font,'color').setAttribute('rgb','FF'+style.color.slice(1));
    }
    xf.setAttribute('fontId',fonts.children.length);
    xf.setAttribute('applyFont',1);
    fonts.append(font);
    fonts.setAttribute('count',fonts.children.length);
    if(style.align){
        child(xf,'alignment',true).setAttribute('horizontal',style.align);
        xf.setAttribute('applyAlignment',1);
    }
    cell.setAttribute('s',xfs.children.length);
    xfs.append(xf);
    xfs.setAttribute('count',xfs.children.length);
}
async function writeFormatting(clone,zip,edited){
    const word=editor.ext==='docx';
    for(const [key,{path,style}] of editor.format){
        if(typeof key==='string')await styleCell(clone,key,path,style);
        else if(key.localName==='p')formatParagraph((await clone(path)).paragraphs.get(key),style,word);
    }
    if(word){
        const body=nodes(await clone('word/document.xml'),'body')[0];
        for(const input of editor.newParagraphs){
            const p=xmlElement(body,'p');
            body.insertBefore(p,Array.from(body.children).find(n=>n.localName==='sectPr')||null);
            const run=child(p,'r');
            for(const [i,line] of input.value.split('\n').entries()){
                if(i)run.append(xmlElement(run,'br'));
                const t=xmlElement(run,'t');
                preserve(t,line);
                run.append(t);
            }
            formatParagraph(p,editor.format.get(input)?.style||{},true);
        }
    }else if(editor.ext==='pptx'){
        const pres=await clone('ppt/presentation.xml');
        const list=nodes(pres,'sldIdLst')[0],slides=Array.from(list.children);
        let id=Math.max(...slides.map(n=>Number(n.getAttribute('id'))));
        list.replaceChildren();
        for(const item of editor.order){
            const original=slides[item.index];
            if(!item.copy){list.append(original);continue}
            const slide=(await clone(item.path)).cloneNode(true);
            const paragraphs=nodes(slide,'p').filter(p=>nodes(p,'t').length);
            item.block.querySelectorAll('textarea').forEach((input,i)=>{
                const p=paragraphs[i];
                if(!p)return;
                nodes(p,'t').forEach((n,j)=>preserve(n,j?'':input.value));
                formatParagraph(p,editor.format.get(input)?.style||{},false);
            });
            const rels=await clone('ppt/_rels/presentation.xml.rels');
            const rel=nodes(rels,'Relationship').find(r=>r.getAttribute('Id')===relId(original)).cloneNode(true);
            const entry=original.cloneNode(true);
            do{id++}while(zip.file('ppt/slides/slide'+id+'.xml'));
            const file='slides/slide'+id+'.xml',rid='rReader'+id;
            entry.setAttribute('id',id);
            entry.setAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships','r:id',rid);
            rel.setAttribute('Id',rid);
            rel.setAttribute('Target',file);
            rels.documentElement.append(rel);
            list.append(entry);
            edited.set('ppt/'+file,slide);
            const src=item.path.replace('slides/','slides/_rels/')+'.rels';
            if(zip.file(src)){
                const links=(await part(src)).cloneNode(true);
                for(const r of nodes(links,'Relationship'))if(r.getAttribute('Type').endsWith('/notesSlide'))r.remove();
                edited.set('ppt/slides/_rels/slide'+id+'.xml.rels',links);
            }
            const types=(await clone('[Content_Types].xml')).documentElement;
            const entryType=xmlElement(types,'Override');
            entryType.setAttribute('PartName','/ppt/'+file);
            entryType.setAttribute('ContentType','application/vnd.openxmlformats-officedocument.presentationml.slide+xml');
            types.append(entryType);
        }
    }else{
        for(const [index,path] of editor.sheets.entries()){
            if(index>=editor.originalCount)await registerSheet(index,path,clone);
            if(!edited.has(path))continue;
            const range=XLSX.utils.decode_range(editor.book.Sheets[editor.book.SheetNames[index]]['!ref']||'A1');
            for(const change of editor.changes.values())if(change.index===index)includeCell(range,change.addr);
            for(const key of editor.format.keys())if(key.startsWith(index+':'))includeCell(range,key.split(':')[1]);
            nodes(edited.get(path),'dimension')[0]?.setAttribute('ref',XLSX.utils.encode_range(range));
        }
    }
}
