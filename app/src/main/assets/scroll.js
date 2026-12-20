'use strict';
(()=>{
    const rail=$('scrollRail'),thumb=$('scrollThumb'),tip=$('scrollTip'),fields=$('fields');
    let frame=0,drag=null;
    const scroller=()=>pane.hidden?fields:pane;
    function caption(view,percent){
        if(view===pane){
            if(pageStarts.length){
                updateCount();
                return 'Страница '+pageCount.textContent;
            }
            const sheet=content.querySelector('.sheetCanvas');
            if(sheet){
                const row=sheet.rowAt();
                if(row)return 'Строка '+row;
            }
            const pres=editor?.presentation;
            if(pres){
                const stride=pres.pages[0].offsetHeight+pres.pages[0].previousElementSibling.offsetHeight;
                const i=Math.floor((view.scrollTop+Math.min(view.clientHeight/2,stride*scale*.55))/(stride*scale));
                return 'Слайд '+Math.min(pres.pages.length,i+1)+'/'+pres.pages.length;
            }
        }
        return percent+'%';
    }
    function stop(e){
        if(!drag || (e && e.pointerId!==drag.id))return;
        drag=null;
        tip.hidden=true;
        thumb.classList.remove('dragging');
    }
    function render(){
        frame=0;
        const view=scroller(),rect=view.getBoundingClientRect();
        const max=view.scrollHeight-view.clientHeight;
        rail.hidden=max<2 || rect.height<88 || $('viewer').hidden;
        if(rail.hidden || drag?.view && drag.view!==view)stop();
        if(rail.hidden)return;
        rail.style.top=rect.top+4+'px';
        rail.style.height=(rect.height-8)+'px';
        const ratio=Math.max(0,Math.min(1,view.scrollTop/max));
        const percent=Math.round(ratio*100);
        thumb.style.transform='translateY('+ratio*(rail.clientHeight-thumb.offsetHeight)+'px)';
        thumb.setAttribute('aria-controls',view.id);
        thumb.setAttribute('aria-valuenow',percent);
        if(drag)tip.textContent=caption(view,percent);
    }
    function schedule(){if(!frame)frame=requestAnimationFrame(render)}
    thumb.onpointerdown=e=>{
        if(!e.isPrimary || e.button!==0)return;
        e.preventDefault();
        const view=scroller();
        thumb.setPointerCapture(e.pointerId);
        drag={id:e.pointerId,view,grab:e.clientY-thumb.getBoundingClientRect().top};
        thumb.classList.add('dragging');
        tip.hidden=false;
        schedule();
    };
    thumb.onpointermove=e=>{
        if(!drag || e.pointerId!==drag.id)return;
        const view=drag.view;
        const pos=e.clientY-rail.getBoundingClientRect().top-drag.grab;
        const ratio=Math.min(1,Math.max(0,pos/(rail.clientHeight-thumb.offsetHeight)));
        view.scrollTop=ratio*(view.scrollHeight-view.clientHeight);
        schedule();
    };
    thumb.onpointerup=thumb.onpointercancel=thumb.onlostpointercapture=stop;
    thumb.onkeydown=e=>{
        const view=scroller();
        const move={ArrowDown:48,ArrowUp:-48,PageDown:view.clientHeight*.9,PageUp:-view.clientHeight*.9,
            Home:-view.scrollHeight,End:view.scrollHeight}[e.key];
        if(move!==undefined){e.preventDefault();view.scrollTop+=move}
    };
    for(const view of [pane,fields])view.addEventListener('scroll',schedule,{passive:true});
    // Virtual rows can be mounted one frame after a fast drag.
    pane.addEventListener('gridpaint',()=>{if(drag)schedule()});
    const observer=new ResizeObserver(schedule);
    for(const el of [pane,fields,bounds,$('tools'),tabs,$('status')])observer.observe(el);
    new MutationObserver(schedule).observe(fields,{subtree:true,childList:true,attributes:true,attributeFilter:['style','hidden']});
    window.addEventListener('resize',schedule);
    schedule();
})();
