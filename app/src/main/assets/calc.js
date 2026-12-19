'use strict';
function normalizeFormula(value){
    const names={'СУММ':'SUM','СРЗНАЧ':'AVERAGE','МИН':'MIN','МАКС':'MAX','СЧЁТ':'COUNT','ОКРУГЛ':'ROUND'};
    return value.split('"').map((part,i)=>i%2?part:part.replace(/[а-яё]+(?=\()/gi,s=>names[s.toUpperCase()]||s).replaceAll(';',',')).join('"');
}
// Parse arithmetic without executing spreadsheet input as JavaScript.
function calculate(sheet,index,addr,stack=new Set()){
    if(stack.has(addr)||stack.size>60)throw Error('Circular reference');
    const cell=sheet[addr],edit=editor.changes.get(index+':'+addr);
    const formula=edit?(edit.formula?edit.value.slice(1):null):cell?.f;
    if(!formula){
        if(edit)return edit.numeric?Number(edit.value.replace(',','.')):edit.value;
        return cell?.v;
    }
    stack.add(addr);
    const input=formula.toUpperCase().replace(/[\s$]/g,'');
    const tokens=input.match(/[A-Z]+\d*|\d+(?:\.\d+)?|[-+*/^():,]/g)||[];
    if(tokens.join('')!==input || tokens.length>1500)throw Error('Unsupported expression');
    let i=0;
    function consume(char){if(tokens[i]===char){i++;return true}return false}
    function requireToken(char){if(!consume(char))throw Error('Expected '+char)}
    function get(ref){return calculate(sheet,index,ref,stack)}
    function atom(){
        if(consume('-'))return -atom();
        if(consume('+'))return atom();
        if(consume('(')){const n=expr();requireToken(')');return n}
        const t=tokens[i++];
        if(/^\d/.test(t))return Number(t);
        if(/^[A-Z]+\d+$/.test(t)){
            const x=get(t);
            return x==null||x===''?0:Number(x);
        }
        requireToken('(');
        const args=[];
        do{
            if(tokens[i+1]===':'){
                const range=XLSX.utils.decode_range(tokens[i]+':'+tokens[i+2]);
                i+=3;
                if((range.e.c-range.s.c+1)*(range.e.r-range.s.r+1)>20000)throw Error('Large range');
                for(let r=range.s.r;r<=range.e.r;r++)for(let c=range.s.c;c<=range.e.c;c++){
                    const v=get(XLSX.utils.encode_cell({r,c}));
                    if(typeof v==='number')args.push(v);
                }
            }else args.push(expr());
        }while(consume(','));
        requireToken(')');
        const sum=args.reduce((a,b)=>a+b,0);
        switch(t){
            case 'SUM':return sum;
            case 'AVERAGE':return sum/args.length;
            case 'COUNT':return args.length;
            case 'MAX':return Math.max(...args);
            case 'MIN':return Math.min(...args);
            case 'ROUND':return Math.round(args[0]*10**args[1])/10**args[1];
            default:throw Error('Other function');
        }
    }
    function expr(min=1){
        let x=atom();
        const priority={'+':1,'-':1,'*':2,'/':2,'^':3};
        while(priority[tokens[i]]>=min){
            const op=tokens[i++],y=expr(priority[op]+1);
            x=op==='+'?x+y:op==='-'?x-y:op==='*'?x*y:op==='/'?x/y:x**y;
        }
        return x;
    }
    const result=expr();
    stack.delete(addr);
    if(i!==tokens.length || !Number.isFinite(result))throw Error('No result');
    return result;
}
function refreshFormulas(index){
    const sheet=editor.book.Sheets[editor.book.SheetNames[index]];
    for(const td of content.querySelectorAll('td[data-addr]')){
        const addr=td.dataset.addr,edit=editor.changes.get(index+':'+addr);
        if(td.querySelector('button') || !(edit?edit.formula:sheet[addr]?.f))continue;
        if(!edit && !editor.changes.size && sheet[addr].v!=null)continue;
        try{td.textContent=String(calculate(sheet,index,addr))}
        catch(e){td.textContent=edit?.value||'='+sheet[addr].f}
    }
}
async function writeCalculatedValues(clone){
    for(const index of new Set(Array.from(editor.changes.values()).map(c=>c.index))){
        const sheet=editor.book.Sheets[editor.book.SheetNames[index]];
        const doc=await clone(editor.sheets[index]);
        for(const f of nodes(doc,'f')){
            if(!f.textContent || f.hasAttribute('t'))continue;
            const cell=f.parentNode;
            try{
                const result=calculate(sheet,index,cell.getAttribute('r'));
                cell.removeAttribute('t');
                child(cell,'v').textContent=String(result);
            }catch(e){if(child(cell,'v').textContent==='')child(cell,'v').remove()}
        }
    }
}
function addSheet(){
    const book=editor.book,name=prompt('Название листа','Лист'+(book.SheetNames.length+1))?.trim();
    if(!name)return;
    if(name.length>31 || /[\\/?*:[\]]/.test(name) || book.SheetNames.some(n=>n.toLowerCase()===name.toLowerCase()))return alert('Введите другое название листа.');
    const index=book.SheetNames.length;
    const path='xl/worksheets/reader'+index+'.xml';
    const doc=new DOMParser().parseFromString('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:H30"/><sheetData/></worksheet>','application/xml');
    editor.parts.set(path,doc);
    editor.sheets.push(path);
    book.SheetNames.push(name);
    book.Sheets[name]={'!ref':'A1:H30'};
    sheetTab(book,name,index);
    tabs.lastChild.click();
    tabs.lastChild.scrollIntoView();
    changed();
}
async function registerSheet(index,path,clone){
    await clone(path);
    const wb=await clone('xl/workbook.xml'),list=nodes(wb,'sheets')[0];
    const sheet=xmlElement(list,'sheet');
    sheet.setAttribute('sheetId',1+Math.max(...nodes(list,'sheet').map(s=>Number(s.getAttribute('sheetId')))));
    sheet.setAttribute('name',editor.book.SheetNames[index]);
    const ns='http://schemas.openxmlformats.org/officeDocument/2006/relationships',id='rReaderSheet'+index;
    sheet.setAttributeNS(ns,'r:id',id);
    list.append(sheet);
    const root=(await clone('xl/_rels/workbook.xml.rels')).documentElement;
    const rel=xmlElement(root,'Relationship');
    rel.setAttribute('Id',id);
    rel.setAttribute('Type',ns+'/worksheet');
    rel.setAttribute('Target',path.slice(3));
    root.append(rel);
    const types=(await clone('[Content_Types].xml')).documentElement;
    const type=xmlElement(types,'Override');
    type.setAttribute('PartName','/'+path);
    type.setAttribute('ContentType','application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml');
    types.append(type);
}
