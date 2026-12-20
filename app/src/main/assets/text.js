'use strict';
function isTextFile(ext){return ['txt','md','markdown'].includes(ext)}
function decodeText(data){
    const b=new Uint8Array(data);
    if(b[0]===255 && b[1]===254)return new TextDecoder('utf-16le').decode(b);
    if(b[0]===254 && b[1]===255)return new TextDecoder('utf-16be').decode(b);
    try{return new TextDecoder('utf-8',{fatal:true}).decode(b)}
    catch{return new TextDecoder('windows-1251').decode(b)}
}
// Create only local DOM nodes. Markdown must never inject HTML or load a remote image.
function inlineText(el,line){
    const tokens=/(\x60[^\x60\n]+\x60|\*\*[^*\n]+\*\*|__[^_\n]+__|~~[^~\n]+~~|\*[^*\n]+\*|_[^_\n]+_|!?\[[^\]\n]*\]\([^)\n]*\))/g;
    let pos=0;
    for(const match of line.matchAll(tokens)){
        const value=match[0],pair=value.slice(0,2);
        el.append(line.slice(pos,match.index));
        if(value.startsWith('[')||value.startsWith('!')){
            const split=value.indexOf('](');
            const label=value.slice(value.indexOf('[')+1,split);
            add(el,'span',value.startsWith('!')?'▧ '+label:(label||value.slice(split+2,-1)),'mdLink');
        }else if(['**','__','~~'].includes(pair))add(el,pair==='~~'?'s':'b',value.slice(2,-2));
        else add(el,value.startsWith('\x60')?'code':'em',value.slice(1,-1));
        pos=match.index+value.length;
    }
    el.append(line.slice(pos));
}
function renderText(data,ext){
    const text=decodeText(data).replace(/\r\n?/g,'\n');
    const page=add(content,'article','','textDocument');
    const width=Math.max(300,Math.min(800,pane.clientWidth||innerWidth));
    if(!text.trim())add(page,'p','Пустой файл','empty');
    else if(ext==='txt'||text.length>3000000){
        for(let i=0;i<text.length;){
            let end=Math.min(text.length,i+24000);
            if(end<text.length){
                const newline=text.lastIndexOf('\n',end-1);
                if(newline>i)end=newline+1;
            }
            add(page,'span',text.slice(i,end),'plainChunk');
            i=end;
        }
    }else{
        const lines=text.split('\n');
        const cells=line=>line.trim().replace(/^\||\|$/g,'').split('|').map(v=>v.trim());
        let list;
        for(let i=0;i<lines.length;i++){
            const line=lines[i],trim=line.trim();
            const item=trim.match(/^([-+*]|\d+[.)])\s+(.+)/);
            if(item){
                const tag=/^\d/.test(item[1])?'ol':'ul';
                if(list?.localName!==tag)list=add(page,tag);
                inlineText(add(list,'li'),item[2].replace(/^\[([ xX])\]\s/,(_,v)=>v===' '?'☐ ':'☑ '));
                continue;
            }
            list=null;
            if(!trim)continue;
            const fence=trim.match(/^(\x60{3,}|~{3,})/);
            const heading=trim.match(/^(#{1,6})\s+(.+)/);
            if(fence){
                const code=[];
                while(++i<lines.length && !lines[i].trimStart().startsWith(fence[1]))code.push(lines[i]);
                add(page,'pre',code.join('\n'));
            }else if(heading)inlineText(add(page,'h'+heading[1].length),heading[2]);
            else if(/^(---+|\*\*\*+|___+)$/.test(trim))add(page,'hr');
            else if(trim.includes('|') && lines[i+1]?.includes('|') && cells(lines[i+1]).every(c=>/^:?-{2,}:?$/.test(c))){
                const table=add(page,'table');
                const row=(s,tag)=>{
                    const tr=add(table,'tr');
                    for(const value of cells(s))inlineText(add(tr,tag),value);
                };
                row(line,'th');
                i++;
                while(lines[i+1]?.includes('|'))row(lines[++i],'td');
            }else if(trim.startsWith('>'))inlineText(add(page,'blockquote'),trim.slice(1).trim());
            else inlineText(add(page,'p'),line);
        }
    }
    fitting=true;
    layout(width);
    pane.scrollTo(0,0);
}
