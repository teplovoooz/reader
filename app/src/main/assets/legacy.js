'use strict';
// Rebuild an editable OOXML package from the main binary document streams.
// Never copy embedded macros, external links or unused revisions into the new file.
async function convertOffice(data,ext){
    const cfb=XLSX.CFB.read(new Uint8Array(data),{type:'array'});
    function stream(name){
        const bytes=XLSX.CFB.find(cfb,name)?.content;
        if(!bytes)return null;
        return ArrayBuffer.isView(bytes)?new DataView(bytes.buffer,bytes.byteOffset,bytes.byteLength):
            new DataView(new Uint8Array(bytes).buffer);
    }
    const template=await fetch('blank.'+ext+'x');
    if(!template.ok)throw Error('Missing Office template');
    const zip=await JSZip.loadAsync(await template.arrayBuffer());
    if(ext==='doc')await importWord(zip,stream);
    else await importDeck(zip,stream);
    zip.file('[Content_Types].xml',imageTypes(await zip.file('[Content_Types].xml').async('string')));
    return zip.generateAsync({type:'arraybuffer',compression:'DEFLATE',compressionOptions:{level:4}});
}
function binaryText(view,start,length,encoding){
    if(start<0 || length<0 || start+length>view.byteLength)throw Error('Invalid text span');
    return new TextDecoder(encoding).decode(new Uint8Array(view.buffer,view.byteOffset+start,length));
}
function xmlText(value){
    return value.replace(/[\x00-\x08\x0b-\x1f\ufffe\uffff]/g,'').replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;');
}
// Word and PowerPoint share the OfficeArt raster record format.
function officePicture(view,pos,end){
    if(!view || pos+8>end || end>view.byteLength)return;
    const type=view.getUint16(pos+2,true);
    if(type!==0xf01d && type!==0xf01e && type!==0xf02a)return;
    const limit=pos+8+view.getUint32(pos+4,true);
    const start=pos+8+17+((view.getUint16(pos,true)>>>4)&1)*16;
    if(limit>end || start+4>=limit)return;
    const signature=view.getUint16(start);
    const ext=signature===0x8950?'png':signature===0xffd8?'jpeg':null;
    if(ext)return {ext,bytes:new Uint8Array(view.buffer,view.byteOffset+start,limit-start)};
}
function putImage(zip,root,id,image){
    const path='media/import'+id+'.'+image.ext;
    zip.file(root+'/'+path,image.bytes);
    const target=(root==='ppt'?'../':'')+path;
    return '<Relationship Id="rImage'+id+'" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="'+target+'"/>';
}
function imageTypes(xml){
    for(const ext of ['png','jpeg'])if(!xml.includes('Extension="'+ext+'"'))
        xml=xml.replace('<Override ','<Default Extension="'+ext+'" ContentType="image/'+ext+'"/><Override ');
    return xml;
}
function pictureXml(prefix,id,imageId,x,y,w,h){
    const tag=prefix+':',name='Image '+imageId;
    return '<'+tag+'pic><'+tag+'nvPicPr><'+tag+'cNvPr id="'+id+'" name="'+name+'"/><'+tag+'cNvPicPr/>'+
        (prefix==='p'?'<p:nvPr/>':'')+'</'+tag+'nvPicPr><'+tag+'blipFill><a:blip r:embed="rImage'+imageId+'"/>'+
        '<a:stretch><a:fillRect/></a:stretch></'+tag+'blipFill><'+tag+'spPr><a:xfrm><a:off x="'+x+'" y="'+y+'"/>'+
        '<a:ext cx="'+w+'" cy="'+h+'"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></'+tag+'spPr></'+tag+'pic>';
}
function wordImage(data,pos,zip,links){
    if(!data || pos==null || pos+68>data.byteLength)return '';
    const end=pos+data.getUint32(pos,true);
    if(end>data.byteLength)return '';
    const shape=pos+data.getUint16(pos+4,true);
    if(shape+8>end)return '';
    const entry=shape+8+data.getUint32(shape+4,true);
    if(entry+44>end || data.getUint16(entry+2,true)!==0xf007)return '';
    const image=officePicture(data,entry+44+data.getUint8(entry+41),end);
    if(!image)return '';
    const id=links.length+1;
    links.push(putImage(zip,'word',id,image));
    const dim=i=>Math.max(1,Math.round(data.getUint16(pos+i,true)*635*data.getUint16(pos+i+4,true)/1000));
    const w=dim(28),h=dim(30);
    const ns='http://schemas.openxmlformats.org/drawingml/2006/';
    return '<w:r><w:drawing><wp:inline><wp:extent cx="'+w+'" cy="'+h+'"/><wp:docPr id="'+id+'" name="Image '+id+'"/>'+
        '<a:graphic xmlns:a="'+ns+'main" xmlns:pic="'+ns+'picture"><a:graphicData uri="'+ns+'picture">'+
        pictureXml('pic',id,id,0,0,w,h)+'</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
}
function wordProperties(view,start,end){
    const props=new Map(),lengths=[1,1,2,4,2,2,0,3];
    for(let i=start;i+2<=end;){
        const key=view.getUint16(i,true);
        i+=2;
        const size=lengths[key>>>13]||view.getUint8(i++);
        if(i+size>end)break;
        if(size===1)props.set(key,view.getUint8(i));
        if(size===4)props.set(key,view.getUint32(i,true));
        if(size===2)props.set(key,view.getUint16(i,true));
        i+=size;
    }
    return props;
}
function wordStyles(word,table){
    // CHPX pages map byte offsets in WordDocument to direct font formatting.
    const runs=[];
    const base=word.getUint32(250,true),size=word.getUint32(254,true);
    if(size<12 || base+size>table.byteLength)return runs;
    const count=(size-4)/8;
    if(!Number.isInteger(count))return runs;
    const seen=new Set();
    for(let i=0;i<count;i++){
        const page=512*table.getUint32(base+4*(count+1+i),true);
        if(page+512>word.byteLength || seen.has(page))continue;
        seen.add(page);
        const n=word.getUint8(page+511);
        if(n>101)continue;
        for(let j=0;j<n;j++){
            const start=word.getUint32(page+4*j,true),end=word.getUint32(page+4*j+4,true);
            const off=2*word.getUint8(page+4*(n+1)+j);
            if(!off || end<=start)continue;
            const limit=page+off+1+word.getUint8(page+off);
            if(limit>page+511)continue;
            const p=wordProperties(word,page+off+1,limit);
            const on=k=>p.get(k)===1 || p.get(k)===129;
            let style=(on(0x0835)?'<w:b/>':'')+(on(0x0836)?'<w:i/>':'');
            if(p.get(0x2a3e))style+='<w:u w:val="single"/>';
            const font=p.get(0x4a43);
            if(font>=2 && font<=1638)style+='<w:sz w:val="'+font+'"/>';
            if(style || p.has(0x6a03))runs.push({start,end,style,image:p.get(0x6a03)});
            if(runs.length>150000)throw Error('Too many formatting runs');
        }
    }
    return runs.sort((a,b)=>a.start-b.start);
}
async function importWord(zip,stream){
    const word=stream('WordDocument');
    if(!word || word.byteLength<426)throw Error('Invalid Word document');
    const flags=word.getUint16(10,true);
    if(flags&256)throw Error('Encrypted');
    const table=stream(flags&512?'1Table':'0Table');
    const limit=word.getUint32(76,true);
    if(limit>20000000)throw Error('Document too large');
    const styles=wordStyles(word,table);
    const encoding=(word.getUint16(6,true)&1023)===9?'windows-1252':'windows-1251';
    const paragraphs=[],links=[],pictures=stream('Data');
    let paragraph='',field=0;
    function append(text,style,image){
        const props=style?'<w:rPr>'+style+'</w:rPr>':'';
        for(const part of text.split(/([\x01\r\v\f\x13-\x15])/)){
            if(!part)continue;
            if(part==='\x13'){field++;continue}
            if(part==='\x14'){field=Math.max(0,field-1);continue}
            if(part==='\x15'||field)continue;
            if(part==='\x01'){paragraph+=wordImage(pictures,image,zip,links);continue}
            if(part==='\r'){
                paragraphs.push('<w:p>'+(paragraph||'<w:r><w:t/></w:r>')+'</w:p>');
                paragraph='';
            }else if(part==='\f'||part==='\v'){
                paragraph+='<w:r><w:br'+(part==='\f'?' w:type="page"':'')+'/></w:r>';
            }else{
                const content=xmlText(part.replaceAll('\x07','\t'));
                if(content)paragraph+='<w:r>'+props+'<w:t xml:space="preserve">'+content+'</w:t></w:r>';
            }
            if(paragraphs.length>100000)throw Error('Too many paragraphs');
        }
    }
    let off=word.getUint32(418,true);
    while(table.getUint8(off)===1)off+=3+table.getUint16(off+1,true);
    if(table.getUint8(off)!==2)throw Error('Missing piece table');
    const count=(table.getUint32(off+1,true)-4)/12;
    off+=5;
    if(!Number.isInteger(count)||count<0||off+12*count+4>table.byteLength)throw Error('Invalid piece table');
    for(let i=0;i<count;i++){
        const start=table.getUint32(off+4*i,true);
        if(start>=limit)break;
        const length=Math.min(limit,table.getUint32(off+4*i+4,true))-start;
        const fc=table.getUint32(off+4*(count+1)+8*i+2,true);
        const compressed=!!(fc&0x40000000);
        let cursor=(fc&0x3fffffff)/(compressed?2:1);
        const end=cursor+length*(compressed?1:2);
        let lo=0,hi=styles.length;
        while(lo<hi){
            const mid=(lo+hi)>>1;
            if(styles[mid].end<=cursor)lo=mid+1;else hi=mid;
        }
        while(cursor<end){
            const run=styles[lo],inside=run && run.start<=cursor;
            const stop=run?Math.min(end,inside?run.end:run.start):end;
            if(stop>cursor)append(binaryText(word,cursor,stop-cursor,compressed?encoding:'utf-16le'),inside?run.style:'',inside?run.image:null);
            cursor=Math.max(stop,cursor);
            if(inside)lo++;
        }
    }
    if(paragraph || !paragraphs.length)append('\r','');
    if(links.length){
        const rel='word/_rels/document.xml.rels';
        zip.file(rel,(await zip.file(rel).async('string')).replace('</Relationships>',links.join('')+'</Relationships>'));
    }
    const path='word/document.xml';
    let doc=await zip.file(path).async('string');
    // Preserve the page size and margins of the first Word section.
    const section=word.getUint32(202,true),sectionSize=word.getUint32(206,true);
    if(sectionSize>=20 && section+sectionSize<=table.byteLength){
        const pos=table.getUint32(section+4*(1+Math.floor((sectionSize-4)/16))+2,true);
        if(pos+2<word.byteLength){
            const end=pos+2+word.getUint16(pos,true);
            if(end<=word.byteLength){
                const p=wordProperties(word,pos+2,end);
                for(const [key,attr] of [[0xb01f,'w'],[0xb020,'h'],[0xb021,'left'],[0xb022,'right'],[0x9023,'top'],[0x9024,'bottom']]){
                    if(p.has(key) && p.get(key)<32000)
                        doc=doc.replace(new RegExp('w:'+attr+'="\\d+"'),'w:'+attr+'="'+p.get(key)+'"');
                }
            }
        }
    }
    zip.file(path,doc.replace(/<w:p>[\s\S]*?<\/w:p>/,()=>paragraphs.join('')));
}

function pptRecords(data,from,to){
    const records=[];
    for(let i=from;i+8<=to;){
        const flags=data.getUint16(i,true),type=data.getUint16(i+2,true);
        const start=i+8,end=start+data.getUint32(i+4,true);
        if(end>to)break;
        records.push({offset:i,type,instance:flags>>>4,start,end});
        if(records.length>100000)throw Error('Too many PowerPoint records');
        i=end;
    }
    return records;
}
function readPowerPoint(stream){
    const data=stream('PowerPoint Document'),user=stream('Current User');
    if(!data)throw Error('Missing presentation');
    const uint=i=>data.getUint32(i,true);
    const children=r=>pptRecords(data,r.start,r.end);
    const roots=pptRecords(data,0,data.byteLength);
    const byOffset=new Map(roots.map(r=>[r.offset,r]));
    const persist=new Map();
    // Latest persist directory wins. Slide order is independent of disk order.
    let edit=user && user.byteLength>=20?user.getUint32(16,true):roots.findLast(r=>r.type===4085)?.offset;
    const visited=new Set();
    let documentId;
    while(edit && !visited.has(edit)){
        visited.add(edit);
        const record=byOffset.get(edit);
        if(record?.type!==4085 || record.end-record.start<20)break;
        documentId??=uint(record.start+16);
        const dir=byOffset.get(uint(record.start+12));
        if(!dir || ![6001,6002].includes(dir.type))break;
        for(let i=dir.start;i+4<=dir.end;){
            const entry=uint(i),id=entry&0xfffff,n=entry>>>20;
            i+=4;
            if(i+4*n>dir.end)break;
            for(let j=0;j<n;j++,i+=4)if(!persist.has(id+j))persist.set(id+j,byOffset.get(uint(i)));
        }
        edit=uint(record.start+8);
    }
    const doc=persist.get(documentId)||roots.findLast(r=>r.type===1000);
    const meta=doc?children(doc):[];
    const size=meta.find(r=>r.type===1001);
    const width=size?uint(size.start):5760,height=size?uint(size.start+4):4320;
    if(!width || !height || width>40000 || height>40000)throw Error('Invalid slide size');
    const list=meta.find(r=>r.type===4080 && r.instance===0);
    const order=[];
    const isText=r=>r.type===4000||r.type===4008;
    const text=r=>binaryText(data,r.start,r.end-r.start,r.type===4008?'windows-1252':'utf-16le');
    const slides=roots.filter(r=>r.type===1006);
    if(list){
        for(const atom of children(list)){
            if(atom.type===1011){
                const record=persist.get(uint(atom.start))||slides[order.length];
                order.push({record,outline:[]});
            }else if(isText(atom) && order.length)order.at(-1).outline.push(text(atom));
        }
    }
    if(!order.length)for(const record of slides)order.push({record,outline:[]});
    if(!order.length || order.length>2000)throw Error('Invalid slide count');
    const pictures=stream('Pictures'),images=[];
    const drawing=meta.find(r=>r.type===1035);
    const group=drawing && children(drawing).find(r=>r.type===0xf000);
    const store=group && children(group).find(r=>r.type===0xf001);
    if(pictures && store)for(const entry of children(store)){
        if(entry.type===0xf007 && entry.start+36<=entry.end)
            images.push(officePicture(pictures,uint(entry.start+28),pictures.byteLength));
    }
    const pages=order.map(({record,outline})=>{
        const shapes=[],used=new Set();
        function scan(r,depth){
            if(depth>32)return;
            for(const item of children(r)){
                if([1036,0xf002,0xf003].includes(item.type))scan(item,depth+1);
                if(item.type!==0xf004)continue;
                const shape=children(item),box=shape.find(n=>n.type===0xf00d);
                const props=shape.find(n=>n.type===0xf00b);
                let image;
                if(props)for(let k=0;k<props.instance;k++){
                    const pos=props.start+6*k;
                    if(pos+6>props.end)break;
                    if((data.getUint16(pos,true)&0x3fff)===260)image=images[uint(pos+2)-1];
                }
                if(!box && !image)continue;
                const atoms=box?children(box):[];
                const ref=atoms.find(n=>n.type===3998);
                const id=ref?uint(ref.start):-1;
                const value=atoms.filter(isText).map(text).join('\r')||outline[id];
                if(!value && !image)continue;
                used.add(id);
                const role=atoms.find(n=>n.type===3999);
                const anchor=shape.find(n=>n.type===0xf010);
                let rect;
                if(anchor && anchor.end-anchor.start>=8){
                    const long=anchor.end-anchor.start>=16;
                    const [top,left,right,bottom]=[0,1,2,3].map(i=>long?data.getInt32(anchor.start+i*4,true):data.getInt16(anchor.start+i*2,true));
                    if(right>left && bottom>top)rect=[left,top,right-left,bottom-top];
                }
                if(image)shapes.push({image,rect});
                if(value)shapes.push({value,rect,title:role && [0,6].includes(uint(role.start))});
            }
        }
        if(record?.type===1006)scan(record,0);
        outline.forEach((value,i)=>{
            if(!used.has(i) && value && !shapes.some(s=>s.value===value))shapes.push({value,title:!shapes.length});
        });
        if(!shapes.some(s=>!s.image))shapes.push({value:'',title:true});
        return shapes;
    });
    return {width,height,pages};
}
async function importDeck(zip,stream){
    const {width,height,pages}=readPowerPoint(stream);
    const base='ppt/presentation.xml',rels='ppt/_rels/presentation.xml.rels',types='[Content_Types].xml';
    const load=path=>zip.file(path).async('string');
    const [pres,links,content,slide,slideLinks]=await Promise.all(
        [base,rels,types,'ppt/slides/slide1.xml','ppt/slides/_rels/slide1.xml.rels'].map(load));
    const ids=[],relationships=[],overrides=[];
    const media=new Map();
    const emu=n=>Math.round(n*1587.5);
    for(const [index,shapes] of pages.entries()){
        const n=index+1,path='slides/slide'+n+'.xml';
        const rid=index?'rAllRead'+n:'rId7';
        ids.push('<p:sldId id="'+(256+index)+'" r:id="'+rid+'"/>');
        if(index){
            relationships.push('<Relationship Id="'+rid+'" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="'+path+'"/>');
            overrides.push('<Override PartName="/ppt/'+path+'" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>');
        }
        const slideImages=new Map();
        const boxes=shapes.map(({value,rect,title,image},i)=>{
            const step=height*.9/shapes.length;
            const [x,y,w,h]=(rect||[width*.05,height*.05+i*step,width*.9,step]).map(emu);
            if(image){
                if(!media.has(image))media.set(image,media.size+1);
                const imageId=media.get(image);
                slideImages.set(imageId,putImage(zip,'ppt',imageId,image));
                return pictureXml('p',i+2,imageId,x,y,w,h);
            }
            const font=title?3000:1800;
            const lines=value.split(/[\r\n\v]/).map(line=>'<a:p><a:r><a:rPr sz="'+font+'"/><a:t>'+xmlText(line)+'</a:t></a:r></a:p>').join('');
            return '<p:sp><p:nvSpPr><p:cNvPr id="'+(i+2)+'" name="Text '+(i+1)+'"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'+
                '<p:spPr><a:xfrm><a:off x="'+x+'" y="'+y+'"/><a:ext cx="'+w+'" cy="'+h+'"/></a:xfrm>'+
                '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'+
                '<p:txBody><a:bodyPr><a:normAutofit/></a:bodyPr><a:lstStyle/>'+lines+'</p:txBody></p:sp>';
        }).join('');
        zip.file('ppt/'+path,slide.replace(/<p:sp>[\s\S]*<\/p:sp>/,()=>boxes));
        zip.file('ppt/slides/_rels/slide'+n+'.xml.rels',slideLinks.replace('</Relationships>',[...slideImages.values()].join('')+'</Relationships>'));
    }
    zip.file(base,pres.replace(/<p:sldIdLst>.*?<\/p:sldIdLst>/,'<p:sldIdLst>'+ids.join('')+'</p:sldIdLst>')
        .replace(/<p:sldSz [^>]+\/>/,'<p:sldSz cx="'+emu(width)+'" cy="'+emu(height)+'"/>'));
    zip.file(rels,links.replace('</Relationships>',relationships.join('')+'</Relationships>'));
    zip.file(types,content.replace('</Types>',overrides.join('')+'</Types>'));
}
