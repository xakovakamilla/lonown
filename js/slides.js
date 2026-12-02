/* Renders the deck from slides-data.js (built by tools/gen_slides.py).
   Desktop: every slide is a fixed 1280x720 stage scaled to fit the viewport,
   items are placed exactly as in the pptx.
   Narrow screens: every slide is reflowed into a readable column -
   heading, text, then a grid of the slide's photos and clips. */
(function(){
  "use strict";
  var D=SLIDES, W=1280, H=720;
  var PT=H/540; /* slide height is 540pt, so 1pt = H/540 px on the stage */
  var LH=1.2;   /* PowerPoint line height at 100% spacing, in font sizes */
  var deck=document.getElementById("deck");
  var dots=document.getElementById("dots");
  /* phones and portrait tablets get the reflowed column: a scaled stage
     would shrink the deck text there to about 13px */
  var MOBILE=matchMedia("(max-width:720px), (orientation:portrait) and (max-width:900px)");
  var ALGN={l:"left",ctr:"center",r:"right",just:"justify"};
  var ANCHOR={t:"flex-start",ctr:"center",b:"flex-end"};

  function esc(s){return s.replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;")}

  /* desktop: points to px on the 1280x720 stage */
  function dpx(pt){return (pt*PT).toFixed(1)}
  /* mobile: compress the deck's pt scale so body text stays near 15px
     and headings still fit the screen width */
  function mpx(pt){return (pt<=20?14+(pt-14)*.5:16+(pt-20)*.5).toFixed(1)}

  function isMedia(it){return it.k==="img"||it.k==="vid"}
  function isHeading(it){
    return it.k==="txt"&&it.paras.some(function(p){return p.sz>=28});
  }
  function byPos(a,b){return (a.y-b.y)||(a.x-b.x)}

  function parasHTML(it,px,mobile){
    var html="";
    it.paras.forEach(function(p,pi){
      var lh=(p.lh||1)*LH;
      if(mobile) lh=p.sz>=28?Math.max(lh,1.05):Math.max(lh,1.5);
      /* the paragraph carries the size too, so its strut does not inflate lines */
      var pst="font-size:"+px(p.sz)+"px;";
      pst+=(p.lhpt&&!mobile)?"line-height:"+px(p.lhpt)+"px;":"line-height:"+lh.toFixed(3)+";";
      if(p.algn&&ALGN[p.algn]) pst+="text-align:"+ALGN[p.algn]+";";
      /* PowerPoint skips space-before on the first paragraph of a text box */
      if(p.sb&&pi>0) pst+="margin-top:"+px(p.sb)+"px;";
      /* mobile: a small gap between back-to-back paragraphs, the deck packs them tight */
      else if(mobile&&pi>0&&p.runs.length&&it.paras[pi-1].runs.length) pst+="margin-top:.55em;";
      if(p.sa) pst+="margin-bottom:"+px(p.sa)+"px;";
      var line="";
      p.runs.forEach(function(r){
        var st="font-size:"+px(r.sz)+"px;font-weight:"+r.wt+";";
        /* AppleGothic is an Apple system font and cannot be embedded:
           the cover title uses Jost Light, the closest open geometric sans */
        if(r.f&&/AppleGothic/i.test(r.f)) st="font-size:"+px(r.sz)+"px;font-weight:300;font-family:Jost,sans-serif;";
        if(r.i) st+="font-style:italic;";
        if(r.c) st+="color:"+r.c+";";
        /* letter spacing in em so it follows the mobile size mapping */
        if(r.spc) st+="letter-spacing:"+(r.spc/r.sz).toFixed(4)+"em;";
        if(r.cap) st+="text-transform:uppercase;";
        line+='<span style="'+st+'">'+esc(r.t)+"</span>";
      });
      html+='<p style="'+pst+'">'+(line||"&nbsp;")+"</p>";
    });
    return html;
  }

  function mediaEl(it){
    if(it.k==="img"){
      var im=document.createElement("img");
      im.loading="lazy"; im.decoding="async"; im.alt="";
      im.src="assets/img/"+it.src;
      return im;
    }
    var v=document.createElement("video");
    v.muted=true; v.loop=true; v.playsInline=true; v.preload="none";
    v.setAttribute("muted",""); v.setAttribute("playsinline","");
    if(it.poster) v.poster="assets/poster/"+it.src+".jpg";
    v.dataset.src="assets/video/"+it.src+".mp4";
    return v;
  }

  /* ---------- desktop: fixed 1280x720 stage, scaled to fit the viewport ---------- */
  function buildEl(it,n){
    var el=document.createElement("div");
    el.className="el"+(it.k==="txt"?" txt":"");
    el.style.left=(it.x*W).toFixed(1)+"px";
    el.style.top=(it.y*H).toFixed(1)+"px";
    el.style.width=(it.w*W).toFixed(1)+"px";
    el.style.height=(it.h*H).toFixed(1)+"px";
    el.style.transitionDelay=Math.min(n*45,600)+"ms";
    var tf="";
    if(it.rot) tf+="rotate("+it.rot+"deg) ";
    if(it.fh) tf+="scaleX(-1) ";
    if(it.fv) tf+="scaleY(-1) ";
    if(tf) el.style.transform=tf;
    if(it.k==="txt"){
      if(it.fill) el.style.background=it.fill;
      el.style.justifyContent=ANCHOR[it.anchor]||"flex-start";
      /* insets come in pptx order (left, top, right, bottom), CSS wants top, right, bottom, left */
      el.style.padding=[it.ins[1],it.ins[2],it.ins[3],it.ins[0]]
        .map(function(v){return dpx(v)+"px"}).join(" ");
      if(!it.wrap) el.style.whiteSpace="pre";
      el.innerHTML=parasHTML(it,dpx,false);
    }else{
      el.appendChild(mediaEl(it));
    }
    return el;
  }

  function buildStageSlide(s,i){
    var sec=document.createElement("section");
    sec.className="slide"; sec.dataset.i=i;
    var stage=document.createElement("div");
    stage.className="stage";
    if(s.bg) stage.style.background=s.bg;
    s.items.forEach(function(it,n){stage.appendChild(buildEl(it,n))});
    sec.appendChild(stage);
    return sec;
  }

  /* ---------- mobile: one readable column per slide ---------- */
  function mText(it,cls){
    var t=document.createElement("div");
    t.className="m-txt"+(cls?" "+cls:"");
    t.innerHTML=parasHTML(it,mpx,true);
    return t;
  }

  function buildMobileSlide(s,i){
    var sec=document.createElement("section");
    sec.className="slide"; sec.dataset.i=i;
    var box=document.createElement("div");
    box.className="mslide";
    if(s.bg) box.style.background=s.bg;
    var txts=s.items.filter(function(it){return it.k==="txt"}).sort(byPos);
    var media=s.items.filter(isMedia).sort(byPos);
    /* a slide without media is the cover: centered on a full screen */
    if(!media.length) box.className+=" m-cover";
    txts.filter(isHeading).forEach(function(it){box.appendChild(mText(it,"m-head"))});
    txts.filter(function(it){return !isHeading(it)}).forEach(function(it){box.appendChild(mText(it))});
    if(media.length) box.appendChild(mMedia(media));
    sec.appendChild(box);
    return sec;
  }

  function frameAr(it){return (it.w*W)/(it.h*H)}
  function mCell(it){
    var cell=document.createElement("div");
    cell.className="m-cell";
    cell.style.aspectRatio=frameAr(it).toFixed(4);
    cell.appendChild(mediaEl(it));
    return cell;
  }

  /* landscape clips go full width first (they are sharp enough for it),
     everything else fills two columns, each frame keeping its slide aspect
     ratio and going into the currently shorter column so no gaps appear */
  function mMedia(media){
    var wrap=document.createElement("div");
    wrap.className="m-media";
    media.filter(function(it){return it.k==="vid"&&frameAr(it)>=1.2}).forEach(function(it){
      var c=mCell(it); c.className+=" wide";
      wrap.appendChild(c);
    });
    var rest=media.filter(function(it){return !(it.k==="vid"&&frameAr(it)>=1.2)});
    if(rest.length){
      var cols=document.createElement("div");
      cols.className="m-cols";
      var col=[document.createElement("div"),document.createElement("div")], hgt=[0,0];
      col.forEach(function(c){c.className="m-col";cols.appendChild(c)});
      rest.forEach(function(it){
        var k=hgt[0]<=hgt[1]?0:1;
        col[k].appendChild(mCell(it));
        hgt[k]+=1/frameAr(it);
      });
      wrap.appendChild(cols);
    }
    return wrap;
  }

  /* ---------- layout ---------- */
  function fit(){
    var s=Math.min(window.innerWidth/W, window.innerHeight/H);
    document.documentElement.style.setProperty("--s", s.toFixed(4));
  }
  fit(); addEventListener("resize",fit);

  var slides=[], vio=null, sio=null, isMobile=null, cur=0;

  /* lazy-load and play videos only near the viewport;
     on mobile slides are tall, so observe each video instead of the slide */
  function observe(){
    if(vio) vio.disconnect();
    if(sio) sio.disconnect();
    vio=new IntersectionObserver(function(es){
      es.forEach(function(e){
        var vids=e.target.tagName==="VIDEO"?[e.target]:e.target.querySelectorAll("video");
        [].forEach.call(vids,function(v){
          if(e.isIntersecting){
            if(!v.src&&v.dataset.src) v.src=v.dataset.src;
            v.play().catch(function(){});
          }else if(v.src){
            v.pause();
          }
        });
      });
    },{root:deck,rootMargin:isMobile?"30% 0px":"60% 0px"});
    var targets=isMobile?deck.querySelectorAll("video"):slides;
    [].forEach.call(targets,function(t){vio.observe(t)});
    /* reveal a slide once it is mostly on screen, and track the current one */
    sio=new IntersectionObserver(function(es){
      es.forEach(function(e){
        if(e.isIntersecting) e.target.classList.add("in");
        if(!isMobile&&e.intersectionRatio>=.5){
          cur=slides.indexOf(e.target);
          markDot();
        }
      });
    },{root:deck,threshold:[.25,.5]});
    slides.forEach(function(s){sio.observe(s)});
  }

  function render(){
    var m=MOBILE.matches;
    if(m===isMobile) return;
    var keep=cur;
    isMobile=m;
    deck.classList.toggle("m",m);
    document.body.classList.toggle("m",m);
    deck.innerHTML="";
    D.slides.forEach(function(s,i){
      deck.appendChild(m?buildMobileSlide(s,i):buildStageSlide(s,i));
    });
    slides=[].slice.call(deck.querySelectorAll(".slide"));
    observe();
    /* keep the reader on the same slide when the layout mode flips */
    if(keep>0) requestAnimationFrame(function(){go(keep,false)});
  }

  function go(i,smooth){
    cur=Math.max(0,Math.min(slides.length-1,i));
    slides[cur].scrollIntoView({behavior:smooth?"smooth":"auto"});
    markDot();
  }

  /* dot navigation on the right edge (desktop) */
  D.slides.forEach(function(s,i){
    var b=document.createElement("button");
    b.type="button";
    b.setAttribute("aria-label","Слайд "+(i+1));
    b.addEventListener("click",function(){
      history.replaceState(null,"","#"+(i+1));
      go(i,true);
    });
    dots.appendChild(b);
  });
  function markDot(){
    [].forEach.call(dots.children,function(b,k){b.classList.toggle("on",k===cur)});
  }

  /* mobile slides are taller than the screen and never half visible,
     so the current one is the last slide whose top passed mid-screen */
  deck.addEventListener("scroll",function(){
    if(!isMobile) return;
    var mid=deck.scrollTop+deck.clientHeight/2, k=0;
    while(k<slides.length-1&&slides[k+1].offsetTop<=mid) k++;
    cur=k;
    saveAnchor();
  },{passive:true});

  /* mobile slide heights follow the screen width and the loaded fonts,
     so remember the place inside the current slide and restore it when
     the width changes or the web fonts arrive after a #N jump */
  var anchor={i:0,f:0}, lastW=innerWidth;
  function saveAnchor(){
    var s=slides[cur];
    if(s) anchor={i:cur,f:(deck.scrollTop-s.offsetTop)/Math.max(1,s.offsetHeight)};
  }
  function restoreAnchor(){
    var s=slides[anchor.i];
    if(isMobile&&s) deck.scrollTop=s.offsetTop+anchor.f*s.offsetHeight;
  }
  /* height-only resizes are mobile toolbars showing and hiding: leave those alone */
  addEventListener("resize",function(){
    if(innerWidth===lastW) return;
    lastW=innerWidth;
    restoreAnchor();
  });
  if(document.fonts&&document.fonts.ready) document.fonts.ready.then(restoreAnchor);

  render();
  if(MOBILE.addEventListener) MOBILE.addEventListener("change",render);
  else MOBILE.addListener(render);
  markDot();

  /* #N in the URL opens slide N */
  function fromHash(smooth){
    var n=parseInt(location.hash.slice(1),10);
    if(n>=1&&n<=slides.length) go(n-1,smooth);
  }
  requestAnimationFrame(function(){fromHash(false)});
  addEventListener("hashchange",function(){fromHash(true)});

  addEventListener("keydown",function(e){
    var d=0;
    if(e.key==="ArrowDown"||e.key==="ArrowRight"||e.key==="PageDown"||e.key===" ") d=1;
    else if(e.key==="ArrowUp"||e.key==="ArrowLeft"||e.key==="PageUp") d=-1;
    else if(e.key==="Home"){e.preventDefault();go(0,true);return}
    else if(e.key==="End"){e.preventDefault();go(slides.length-1,true);return}
    /* on mobile slides are taller than the screen: leave scrolling to the browser */
    if(d&&!isMobile){
      e.preventDefault();
      go(cur+d,true);
    }
  });
})();
