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
function bindFilter(td,index,r,c,sheet,draw){
    const group=(editor.filters.get(index)||[]).find(g=>g.range.s.r===r && c>=g.range.s.c && c<=g.range.e.c && !g.disabled.has(c));
    if(!group)return;
    const label=td.textContent;
    td.textContent='';
    td.classList.toggle('filtered',group.columns.has(c));
    const button=add(td,'button',label,'funnel');
    add(button,'span',group.columns.has(c)?'●':'▾');
    button.onclick=e=>{
        e.stopPropagation();
        if(editor.active && e.target===button){td.click();return}
        showFilter(group,c,sheet,label,draw);
    };
}
function closeFilter(){$('filterBox').hidden=true;$('values').replaceChildren()}
$('cancelFilter').onclick=closeFilter;
function showFilter(group,c,sheet,label,draw){
    const all=new Set();
    const last=Math.min(group.range.e.r,XLSX.utils.decode_range(sheet['!ref']).e.r);
    for(let r=group.range.s.r+1;r<=last;r++)all.add(filterValue(sheet,group.index,r,c));
    const chosen=new Set(group.columns.get(c)||all);
    $('filterBox').hidden=false;
    $('filterTitle').textContent=label||XLSX.utils.encode_col(c);
    $('search').value='';
    const values=Array.from(all);
    const filtered=()=>values.filter(v=>v.toLowerCase().includes($('search').value.toLowerCase()));
    function list(){
        const container=$('values');
        container.replaceChildren();
        const shown=filtered();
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
        if(!set.size && all.size)return alert('Выберите хотя бы одно значение.');
        if(set.size===all.size)group.columns.delete(c);
        else group.columns.set(c,set);
        group.touched.add(c);
        closeFilter();
        changed();
        draw();
    }
    $('applyFilter').onclick=()=>apply(chosen);
    $('clearFilter').onclick=()=>apply(all);
    list();
}
async function writeFilters(clone){
    for(const [index,groups] of editor.filters){
        const sheet=editor.book.Sheets[editor.book.SheetNames[index]];
        for(const group of groups){
            if(!group.touched.size)continue;
            const filter=nodes(await clone(group.target),'autoFilter')[0];
            for(const c of group.touched){
                const id=c-group.range.s.c;
                const prev=nodes(filter,'filterColumn').find(n=>+n.getAttribute('colId')===id);
                if(prev)prev.remove();
                if(!group.columns.has(c))continue;
                const col=xmlElement(filter,'filterColumn'),set=xmlElement(filter,'filters');
                col.setAttribute('colId',id);
                for(const value of group.columns.get(c)){
                    if(value===''){set.setAttribute('blank',1);continue}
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
