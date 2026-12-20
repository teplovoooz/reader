'use strict';
// A formula typed as Unicode text is not an Office Math object. Keep each
// variable, accent and script together; WebView fonts often lack modifier glyphs.
function typesetSymbols(root){
    const walk=document.createTreeWalker(root,NodeFilter.SHOW_TEXT);
    const targets=[];
    const accent=/[\u0302\u0304\u0305]/;
    const sub='₀₁₂₃₄₅₆₇₈₉₊₋₌₍₎ₐₑₒₓₔₕₖₗₘₙₚₛₜᵢⱼᵣᵤᵥᵦᵧᵨᵩᵪ';
    const sup='⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼⁽⁾ⁿⁱᵃᵇᶜᵈᵉᶠᵍʰʲᵏˡᵐᵒᵖʳˢᵗᵘᵛʷˣʸᶻ';
    const pattern=new RegExp('([\\p{L}\\p{N})\\]→])([\\u0302\\u0304\\u0305]?)(['+sub+']*)(['+sup+']+(?:⁄['+sup+']+)?)?','gu');
    const special=new RegExp('['+sup+sub+'\\u0302\\u0304\\u0305]');
    for(let n=walk.nextNode();n;n=walk.nextNode()){
        if(n.parentElement.namespaceURI!=='http://www.w3.org/1999/xhtml' ||
           n.parentElement.closest('math,svg,style,script,.mathAtom'))continue;
        if(special.test(n.data) || n.parentElement.closest('.docx_equationline'))targets.push(n);
    }
    for(const node of targets){
        const frag=document.createDocumentFragment(),str=node.data;
        let pos=0;
        for(const m of str.matchAll(pattern)){
            const [full,base,mark,lower,upper]=m;
            let unit=base,diacritic=mark;
            if(!mark && accent.test(base.normalize('NFD')) && (lower||upper||node.parentElement.closest('.docx_equationline'))){
                [unit,diacritic]=base.normalize('NFD');
            }
            if(!diacritic && !lower && !upper)continue;
            frag.append(str.slice(pos,m.index));
            const atom=add(frag,'span','','mathAtom');
            atom.setAttribute('aria-label',full);
            const symbol=add(atom,'span',unit,diacritic==='\u0302'?'mathHat':diacritic?'mathBar':'mathBase');
            symbol.dataset.original=base+mark;
            if(lower||upper){
                const suffix=add(atom,'span','','mathScripts');
                if(lower)add(suffix,'span',lower.normalize('NFKC'),'mathSub').dataset.original=lower;
                if(upper)add(suffix,'span',upper.normalize('NFKC').replaceAll('⁄','/'),'mathSup').dataset.original=upper;
            }
            pos=m.index+full.length;
        }
        if(pos){frag.append(str.slice(pos));node.replaceWith(frag)}
    }
}
