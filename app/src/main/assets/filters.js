'use strict';
async function loadFilters(book){
    const path='xl/workbook.xml',root=await part(path),links=await related(path);
    editor.sheets=nodes(root,'sheet').map(n=>links.get(relId(n)));
    editor.originalCount=editor.sheets.length;
    editor.book=book;
    for(const [index,sheetPath] of editor.sheets.entries()){
        if(!sheetPath || !(await archive()).file(sheetPath))continue;
        const sheet=await part(sheetPath);
        const format=nodes(sheet,'sheetFormatPr')[0];
        const defaultWidth=Number(format?.getAttribute('defaultColWidth'));
        if(defaultWidth>0)book.Sheets[book.SheetNames[index]]['!defaultWidth']=defaultWidth;
        const paths=[sheetPath];
        if(nodes(sheet,'tablePart').length){
            const rel=await related(sheetPath);
            for(const table of nodes(sheet,'tablePart')){
                const target=rel.get(relId(table));
                if(target && editor.zip.file(target))paths.push(target);
            }
        }
        const groups=[];
        for(const target of paths){
            const doc=await part(target);
            const filter=nodes(doc,'autoFilter')[0];
            if(!filter || !filter.hasAttribute('ref'))continue;
            const range=XLSX.utils.decode_range(filter.getAttribute('ref').replaceAll('$',''));
            const columns=new Map(),disabled=new Set();
            for(const column of nodes(filter,'filterColumn')){
                const c=range.s.c+Number(column.getAttribute('colId'));
                if(column.getAttribute('hiddenButton')==='1')disabled.add(c);
                const filters=nodes(column,'filters')[0];
                if(filters && !nodes(filters,'dateGroupItem').length){
                    const selected=new Set(nodes(filters,'filter').map(v=>v.getAttribute('val')));
                    if(filters.getAttribute('blank')==='1')selected.add('');
                    if(selected.size)columns.set(c,selected);
                }
            }
            groups.push({index,target,range,columns,disabled,touched:new Set()});
        }
        editor.filters.set(index,groups);
    }
}
function filterValue(sheet,index,r,c){
    const addr=XLSX.utils.encode_cell({r,c});
    const patch=editor.changes.get(index+':'+addr);
    return String(patch?.value ?? sheet[addr]?.w ?? sheet[addr]?.v ?? '');
}
function matches(group,sheet,r){
    for(const [c,selected] of group.columns){
        const value=filterValue(sheet,group.index,r,c);
        if(!selected.has(value) && !selected.has(String(sheet[XLSX.utils.encode_cell({r,c})]?.v??value)))return false;
    }
    return true;
}
function visibleRows(index,start,end,sheet){
    const groups=editor.filters.get(index)||[], rows=[];
    for(let r=start;r<=end;r++){
        let hidden=!!sheet['!rows']?.[r]?.hidden;
        for(const group of groups){
            if(r<=group.range.s.r || r>group.range.e.r)continue;
            if(group.touched.size)hidden=!matches(group,sheet,r);
            else if(group.columns.size && !matches(group,sheet,r))hidden=true;
        }
        if(!hidden)rows.push(r);
    }
    return rows;
}
// Prefer explicit worksheet/table filters. For plain reports, look for a
// row of labels above data, ignoring titles merged across several columns.
function ensureFilterHeaders(sheet,index){
    const groups=editor.filters.get(index)||[];
    if(groups.some(g=>!g.auto || g.touched.size))return;
    let first=null,header=null,last=-1;
    const labels=new Map();
    function inspect(addr,value,isText){
        if(value==null || (typeof value==='string' && !value.trim()))return;
        const {r,c}=XLSX.utils.decode_cell(addr);
        last=Math.max(last,r);
        if(!isText || sheet['!rows']?.[r]?.hidden || (header && r>header.r))return;
        let row=labels.get(r);
        if(!row){
            row={r,first:c,last:c};
            labels.set(r,row);
            if(!first || r<first.r)first=row;
        }
        row.first=Math.min(row.first,c);
        row.last=Math.max(row.last,c);
        if(row.first!==row.last && (!header || r<header.r))header=row;
    }
    for(const addr in sheet){
        if(!/^[A-Z]{1,3}[1-9]\d{0,6}$/.test(addr) || editor.changes.has(index+':'+addr))continue;
        const cell=sheet[addr];
        inspect(addr,cell.v,cell.t==='s'||cell.t==='str');
    }
    for(const edit of editor.changes.values())if(edit.index===index)
        inspect(edit.addr,edit.value,!edit.numeric && !edit.formula);
    if(!header || header.r===last)header=first;
    if(!header || header.r===last){editor.filters.set(index,[]);return}
    const range={s:{r:header.r,c:header.first},e:{r:last,c:header.last}};
    editor.filters.set(index,[{index,target:editor.sheets?.[index],range,auto:true,
        columns:new Map(),disabled:new Set(),touched:new Set()}]);
}
function criterionMatches(type,value,a,b){
    const text=value.trim().toLowerCase(),needle=a.trim().toLowerCase();
    if(type==='empty')return !text;
    if(type==='filled')return !!text;
    if(type==='has')return text.includes(needle);
    if(type==='not')return !text.includes(needle);
    if(type==='starts')return text.startsWith(needle);
    if(type==='ends')return text.endsWith(needle);
    const number=v=>{
        let s=v.replace(/[\s₽$€]/g,'');
        if(!s)return NaN;
        if(s.includes(',') && s.includes('.'))s=s.lastIndexOf(',')>s.lastIndexOf('.')?s.replaceAll('.',''):s.replaceAll(',','');
        return Number(s.replace(',','.'));
    };
    const x=number(text),y=number(needle);
    const equal=isNaN(x)||isNaN(y)?text===needle:x===y;
    if(type==='eq')return equal;
    if(type==='ne')return !equal;
    if(type==='gt')return x>y;
    if(type==='ge')return x>=y;
    if(type==='lt')return x<y;
    if(type==='le')return x<=y;
    return x>=y && x<=number(b);
}
function bindFilter(td,index,r,c,sheet,draw){
    const atHeader=g=>g.range.s.r===r && c>=g.range.s.c && c<=g.range.e.c && !g.disabled.has(c);
    const group=(editor.filters.get(index)||[]).find(atHeader);
    if(!group || !td.textContent.trim())return;
    const label=td.textContent;
    td.textContent='';
    td.classList.toggle('filtered',group.columns.has(c));
    td.classList.add('filterHeader');
    const button=add(td,'button','','funnel');
    add(button,'span',label,'filterLabel');
    const arrow=add(button,'span','▾','filterArrow');
    button.setAttribute('aria-label','Фильтр: '+label);
    button.onclick=async e=>{
        e.stopPropagation();
        if(editor.busy)return;
        if(editor.active && e.target!==arrow){td.click();return}
        commitCell();
        if(editor.ext==='xls'){
            busy(true);
            try{await prepareLegacyWorkbook()}
            catch(error){alert('Не удалось подготовить таблицу для фильтрации.');return}
            finally{busy(false);$('tools').hidden=!editor.dirty}
        }
        const current=editor.filters.get(index)?.find(atHeader);
        if(!current)return;
        if(current.auto)for(const edit of editor.changes.values()){
            if(edit.index===index)current.range.e.r=Math.max(current.range.e.r,XLSX.utils.decode_cell(edit.addr).r);
        }
        showFilter(current,c,sheet,filterValue(sheet,index,r,c),draw);
    };
}
// The arrow is out of flow. Only use the right edge if the original text
// leaves room, including after a font change or a user edit.
function placeFilterArrows(root){
    const rows=new Map();
    for(const label of root.querySelectorAll('.filterLabel')){
        const td=label.closest('td');
        const edge=td.getBoundingClientRect().right-28*scale;
        const below=Array.from(label.getClientRects()).some(rect=>rect.right>edge);
        const row=td.parentElement;
        rows.set(row,below || rows.get(row) || false);
    }
    // Keep every label on the same baseline even in a mix of narrow and wide columns.
    for(const [row,below] of rows){
        for(const td of row.querySelectorAll('.filterHeader'))td.classList.toggle('filterBelow',below);
    }
}
function closeFilter(){$('filterBox').hidden=true;$('values').replaceChildren()}
$('cancelFilter').onclick=closeFilter;
function showFilter(group,c,sheet,label,draw){
    const all=new Set();
    const last=group.range.e.r;
    for(let r=group.range.s.r+1;r<=last;r++)all.add(filterValue(sheet,group.index,r,c));
    const chosen=new Set(group.columns.get(c)||all);
    $('filterBox').hidden=false;
    $('filterTitle').textContent=label||XLSX.utils.encode_col(c);
    $('search').value='';
    const values=Array.from(all);
    const criterion=$('criterion'),search=$('search'),upper=$('upperLimit');
    const filtered=()=>values.filter(v=>criterion.value?
        criterionMatches(criterion.value,v,search.value,upper.value):
        v.toLowerCase().includes(search.value.toLowerCase()));
    criterion.value='';
    criterion.onchange=()=>{
        $('all').parentElement.hidden=!!criterion.value;
        upper.hidden=criterion.value!=='between';
        search.hidden=['empty','filled'].includes(criterion.value);
        search.placeholder=criterion.value?(upper.hidden?'Значение':'От включительно'):'Поиск значений';
        search.value=upper.value='';
        list();
    };
    upper.oninput=list;
    function list(){
        const container=$('values');
        container.replaceChildren();
        const shown=filtered();
        if(criterion.value){
            add(container,'p','Подходящих значений: '+shown.length);
            for(const v of shown.slice(0,30))add(container,'div',v||'(Пустые)');
            return;
        }
        let offset=0;
        function more(){
            for(const v of shown.slice(offset,offset+150)){
                const line=add(container,'label');
                const box=add(line,'input');
                box.type='checkbox';
                box.checked=chosen.has(v);
                box.onchange=()=>box.checked?chosen.add(v):chosen.delete(v);
                add(line,'span',v||'(Пустые)');
            }
            offset+=150;
            if(offset<shown.length){
                const next=add(container,'button','Ещё значения');
                next.onclick=()=>{next.remove();more()};
            }
        }
        more();
    }
    $('search').oninput=list;
    $('all').onclick=()=>{filtered().forEach(v=>chosen.add(v));list()};
    $('none').onclick=()=>{filtered().forEach(v=>chosen.delete(v));list()};
    function apply(set){
        if(!set.size && all.size)return alert('Нет подходящих значений. Измените условие.');
        if(set.size===all.size)group.columns.delete(c);
        else group.columns.set(c,set);
        group.touched.add(c);
        closeFilter();
        changed();
        draw();
    }
    $('applyFilter').onclick=()=>{
        if(criterion.value && ((!search.hidden && !search.value.trim()) || (!upper.hidden && !upper.value.trim())))return alert('Введите значение для сравнения.');
        apply(criterion.value?new Set(filtered()):chosen);
    };
    $('clearFilter').onclick=()=>apply(all);
    criterion.onchange();
}
async function writeFilters(clone){
    for(const [index,groups] of editor.filters){
        const sheet=editor.book.Sheets[editor.book.SheetNames[index]];
        for(const group of groups){
            if(!group.touched.size)continue;
            const target=await clone(group.target);
            let filter=nodes(target,'autoFilter')[0];
            if(!filter){
                if(!group.columns.size)continue;
                filter=xmlElement(target.documentElement,'autoFilter');
                const before=Array.from(target.documentElement.children).find(n=>!['sheetPr','dimension','sheetViews','sheetFormatPr','cols','sheetData','sheetCalcPr','sheetProtection','protectedRanges','scenarios'].includes(n.localName));
                target.documentElement.insertBefore(filter,before||null);
            }
            const prevRef=filter.getAttribute('ref');
            if(prevRef){
                const shift=XLSX.utils.decode_range(prevRef.replaceAll('$','')).s.c-group.range.s.c;
                if(shift)for(const col of nodes(filter,'filterColumn'))
                    col.setAttribute('colId',Number(col.getAttribute('colId'))+shift);
            }
            filter.setAttribute('ref',XLSX.utils.encode_range(group.range));
            for(const c of group.touched){
                const id=c-group.range.s.c;
                const prev=nodes(filter,'filterColumn').find(n=>+n.getAttribute('colId')===id);
                if(prev)prev.remove();
                if(!group.columns.has(c))continue;
                const col=xmlElement(filter,'filterColumn'),set=xmlElement(filter,'filters');
                col.setAttribute('colId',id);
                for(const value of group.columns.get(c)){
                    if(value===''){set.setAttribute('blank',1);continue}
                    if(value===''){set.setAttribute('blank','1');continue}
                    const item=xmlElement(filter,'filter');
                    item.setAttribute('val',value);
                    set.append(item);
                }
                col.append(set);
                filter.prepend(col);
            }
            const doc=await clone(editor.sheets[index]);
            for(const row of nodes(doc,'row')){
                const r=Number(row.getAttribute('r'))-1;
                if(r<=group.range.s.r || r>group.range.e.r)continue;
                if(matches(group,sheet,r))row.removeAttribute('hidden');
                else row.setAttribute('hidden','1');
            }
        }
    }
}
