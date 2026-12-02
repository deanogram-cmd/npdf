/* NPDF office tools: Word -> PDF, Excel -> PDF, PDF -> Word, PDF password.
   Loaded only when one of these tools is used. Everything runs in the browser.
   Messages are written in Uzbek (Latin); the page translates them. */
(function(){
"use strict";
const { PDFDocument, rgb, pushGraphicsState, popGraphicsState, rectangle, clip, endPath, concatTransformationMatrix } = PDFLib;
const PX = 0.75;                                   // CSS px -> PDF pt
const FONT_DIR = "fonts/doc/";
const FAMS = { serif:"liberationserif", sans:"liberationsans", mono:"liberationmono", calibri:"carlito" };
const VAR = { "00":"regular", "10":"bold", "01":"italic", "11":"bolditalic" };
/* Height of a "single" line in Word, as a share of the font size (ascent + descent + line gap). */
const LF = { serif:1.15, sans:1.15, mono:1.133, calibri:1.221 };
const fontUrl = (fam,b,i) => FONT_DIR + FAMS[fam] + "-" + VAR[(b?"1":"0")+(i?"1":"0")] + ".ttf";

/* ---------- loading ---------- */
const scripts = {};
function loadScript(src){
  if(!scripts[src]) scripts[src] = new Promise((res,rej)=>{
    const el=document.createElement("script"); el.src=src; el.onload=res;
    el.onerror=()=>{ el.remove(); delete scripts[src]; rej(new Error("skript yuklanmadi (internetni tekshiring)")); };
    document.head.appendChild(el);
  });
  return scripts[src];
}
const needFontkit = () => window.fontkit ? Promise.resolve() : loadScript("vendor/fontkit.umd.min.js");
const needDocx = () => window.docx && window.docx.renderAsync ? Promise.resolve() : loadScript("vendor/docx-preview.min.js");
const needXlsx = () => window.XLSX ? Promise.resolve() : loadScript("vendor/xlsx.core.min.js");

const fontBytes = {}, fontParsed = {};
function getFontBytes(url){
  if(!fontBytes[url]) fontBytes[url] = fetch(url).then(r=>{ if(!r.ok) throw new Error("shrift yuklanmadi"); return r.arrayBuffer(); }).catch(e=>{ delete fontBytes[url]; throw e; });
  return fontBytes[url];
}
async function getParsed(url){
  if(!fontParsed[url]){ await needFontkit(); fontParsed[url] = window.fontkit.create(new Uint8Array(await getFontBytes(url))); }
  return fontParsed[url];
}

let facesAdded = false;
function addFaces(){
  if(facesAdded) return; facesAdded = true;
  let css = "";
  for(const fam of Object.keys(FAMS)) for(const b of [0,1]) for(const i of [0,1])
    css += `@font-face{font-family:"npdf-${fam}";font-weight:${b?700:400};font-style:${i?"italic":"normal"};src:url("${fontUrl(fam,b,i)}") format("truetype");font-display:block}\n`;
  css += `.npdf-np::before,.npdf-np::after{content:none!important}.npdf-nm{list-style:none!important}`;
  const st=document.createElement("style"); st.textContent=css; document.head.appendChild(st);
}

/* Which of our fonts stands in for a font named in the document. */
function pickFam(list){
  const n = String(list||"").split(",")[0].replace(/["']/g,"").trim().toLowerCase();
  if(n.startsWith("npdf-")) return n.slice(5) in FAMS ? n.slice(5) : "sans";
  if(/calibri|carlito/.test(n)) return "calibri";
  if(/courier|mono|consolas|lucida console|menlo/.test(n)) return "mono";
  if(n==="serif" || (/times|serif|roman|georgia|cambria|garamond|book|palatino|minion|bodoni|century/.test(n) && !/sans/.test(n))) return "serif";
  return "sans";
}

/* ---------- small helpers ---------- */
function parseColor(s){
  const m = String(s||"").match(/rgba?\(([^)]+)\)/); if(!m) return null;
  const p = m[1].split(/[\s,\/]+/).filter(Boolean).map(parseFloat);
  const a = p.length>3 ? p[3] : 1; if(!(a>0.05)) return null;
  return { c: rgb(p[0]/255,p[1]/255,p[2]/255), a };
}
const isBold = w => (parseInt(w,10)||400) >= 600;
const tick = () => new Promise(r=>setTimeout(r,0));
const PUA = { "\uF0B7":"•", "\uF0A7":"▪", "\uF0D8":"➢", "\uF076":"❖", "\uF0FC":"✓", "\uF0A8":"•", "\uF06C":"•", "\uF06E":"▪", "\uF0E0":"→", "\uF0D2":"•" };

/* ---------- CSS counters -> real text (list numbers, bullets) ---------- */
function toAlpha(n,up){ let s=""; while(n>0){ n--; s=String.fromCharCode(97+n%26)+s; n=Math.floor(n/26); } return up?s.toUpperCase():s; }
function toRoman(n,up){ if(n<=0||n>3999) return String(n); const t=[[1000,"m"],[900,"cm"],[500,"d"],[400,"cd"],[100,"c"],[90,"xc"],[50,"l"],[40,"xl"],[10,"x"],[9,"ix"],[5,"v"],[4,"iv"],[1,"i"]]; let s=""; for(const [v,r] of t) while(n>=v){ s+=r; n-=v; } return up?s.toUpperCase():s; }
const CYR = "абвгдежзиклмнопрстуфхцчшщэюя";
function fmtCounter(n,style){
  switch((style||"decimal").trim()){
    case "none": return "";
    case "disc": return "•"; case "circle": return "◦"; case "square": return "▪";
    case "decimal-leading-zero": return (n<10&&n>=0?"0":"")+n;
    case "lower-alpha": case "lower-latin": return toAlpha(n,false);
    case "upper-alpha": case "upper-latin": return toAlpha(n,true);
    case "lower-roman": return toRoman(n,false); case "upper-roman": return toRoman(n,true);
    case "lower-russian": case "cyrillic-lower": return n>0&&n<=CYR.length?CYR[n-1]:String(n);
    case "upper-russian": case "cyrillic-upper": return n>0&&n<=CYR.length?CYR[n-1].toUpperCase():String(n);
    default: return String(n);
  }
}
function parsePairs(v,def){
  const out=[]; if(!v || v==="none") return out;
  const t=v.trim().split(/\s+/);
  for(let i=0;i<t.length;i++){ const name=t[i]; let val=def; if(i+1<t.length && /^-?\d+$/.test(t[i+1])){ val=parseInt(t[i+1],10); i++; } out.push([name,val]); }
  return out;
}
function unescapeCss(s){ return s.replace(/\\([0-9a-fA-F]{1,6})\s?/g,(m,h)=>String.fromCodePoint(parseInt(h,16))).replace(/\\(.)/g,"$1"); }
function evalContent(content,counters){
  if(!content || content==="none" || content==="normal") return null;
  let out="", m; const re=/"((?:[^"\\]|\\.)*)"|'((?:[^'\\]|\\.)*)'|counters?\(\s*([\w-]+)\s*(?:,\s*("[^"]*"|'[^']*'))?\s*(?:,\s*([\w-]+))?\s*\)/g;
  let any=false;
  while((m=re.exec(content))){
    any=true;
    if(m[1]!=null) out+=unescapeCss(m[1]);
    else if(m[2]!=null) out+=unescapeCss(m[2]);
    else { const v=counters.get(m[3])||0; out+=fmtCounter(v, m[5] || (m[4] && !/^["']/.test(m[4]) ? m[4] : "decimal")); }
  }
  return any ? out : null;
}
/* counter(name, style): the second argument is a style; regex above treats a quoted 2nd arg as counters() separator */

function materialize(root){
  const counters=new Map(); const tabs=[];
  const apply=cs=>{
    for(const [n,v] of parsePairs(cs.counterReset,0)) counters.set(n,v);
    for(const [n,v] of parsePairs(cs.counterIncrement,1)) counters.set(n,(counters.get(n)||0)+v);
    for(const [n,v] of parsePairs(cs.counterSet,0)) counters.set(n,v);
  };
  const els=[root,...root.querySelectorAll("*")];
  for(const el of els){
    const cs=getComputedStyle(el); if(cs.display==="none") continue;
    apply(cs);
    for(const ps of ["::before","::after"]){
      const pc=getComputedStyle(el,ps); const c=pc.content;
      if(!c || c==="none" || c==="normal") continue;
      if(ps==="::before") apply(pc);
      let text=evalContent(c,counters); if(text==null) continue;
      text=text.replace(/[\uF000-\uF0FF]/g,ch=>PUA[ch]||"•");
      const tab=/\t$/.test(text) || /\u00a0$/.test(text)&&false; text=text.replace(/\t+$/,"");
      el.classList.add("npdf-np");
      if(!text && !tab) continue;
      const sp=document.createElement("span"); sp.textContent=text; sp.dataset.npdfGen="1";
      sp.style.cssText=`font-family:${cs.fontFamily};font-weight:${pc.fontWeight};font-style:${pc.fontStyle};font-size:${pc.fontSize};color:${pc.color};white-space:pre;text-decoration:none`;
      if(ps==="::before"){ el.insertBefore(sp,el.firstChild); if(tab){ const t=document.createElement("span"); t.style.cssText="display:inline-block;width:0;height:1px"; t.dataset.npdfTab="1"; sp.after(t); tabs.push(t); } }
      else el.appendChild(sp);
    }
    if(cs.display==="list-item" && cs.listStyleType && cs.listStyleType!=="none"){
      const k="npdf-li"; counters.set(k,(counters.get(k)||0)+1);
      const mark=/disc|circle|square/.test(cs.listStyleType) ? fmtCounter(0,cs.listStyleType) : fmtCounter(counters.get(k),cs.listStyleType)+".";
      el.classList.add("npdf-nm");
      const sp=document.createElement("span"); sp.textContent=mark+"\u00a0"; sp.style.whiteSpace="pre"; el.insertBefore(sp,el.firstChild);
    }
  }
  return tabs;
}
/* A list number followed by a tab: the text after it starts at the paragraph indent or the next 1.25 cm stop. */
function fixTabs(tabs){
  const STOP=1.25/2.54*96;
  for(const t of tabs){
    const p=t.closest("p,div,li")||t.parentElement; const pr=p.getBoundingClientRect(), pcs=getComputedStyle(p);
    const left=pr.left+parseFloat(pcs.paddingLeft||0)+parseFloat(pcs.borderLeftWidth||0);
    const x=t.getBoundingClientRect().left;
    let target = x < left-1 ? left : left + Math.ceil((x-left+2)/STOP)*STOP;
    t.style.width=Math.max(4,target-x)+"px";
  }
}

/* ---------- reading the laid-out page ---------- */
function fontsOf(root){
  const used=new Set();
  for(const el of [root,...root.querySelectorAll("*")]){
    const cs=getComputedStyle(el); const fam=pickFam(cs.fontFamily);
    el.style.setProperty("font-family",`npdf-${fam}`,"important");
    el.style.setProperty("--npdf-lf",String(LF[fam]));
    used.add(`${fam}|${isBold(cs.fontWeight)?1:0}|${cs.fontStyle==="normal"?0:1}`);
  }
  return used;
}
async function loadFaces(used){
  await Promise.all([...used].map(k=>{ const [f,b,i]=k.split("|"); return document.fonts.load(`${i==="1"?"italic":"normal"} ${b==="1"?700:400} 16px "npdf-${f}"`).catch(()=>{}); }));
  try{ await document.fonts.ready; }catch(e){}
}

function decoOf(el){
  for(let e=el, k=0; e && k<4; e=e.parentElement, k++){
    const cs=getComputedStyle(e); const l=cs.textDecorationLine||"";
    if(l && l!=="none") return { u:/underline/.test(l), s:/line-through/.test(l), style:cs.textDecorationStyle, color:parseColor(cs.textDecorationColor)||parseColor(cs.color) };
    if(cs.display!=="inline") break;
  }
  return null;
}

/* Collect what to draw: words, decorations, boxes, images. Coordinates are CSS px relative to the viewport. */
function collect(root,skip=[]){
  const words=[], decos=[], boxes=[], imgs=[], rows=[];
  const rg=document.createRange();
  const skipped=e=>skip.some(k=>k.contains(e));
  const w=document.createTreeWalker(root,NodeFilter.SHOW_TEXT); let n;
  while((n=w.nextNode())){
    const t=n.nodeValue; const p=n.parentElement; if(!p || skipped(p)) continue;
    const cs=getComputedStyle(p);
    if(cs.visibility!=="visible" || cs.display==="none" || parseFloat(cs.opacity)===0) continue;
    const deco=decoOf(p);
    if(deco && (deco.u||deco.s) && t.length){
      rg.selectNodeContents(n);
      for(const r of rg.getClientRects()) if(r.width>0.5) decos.push({x:r.left,w:r.width,top:r.top,bottom:r.bottom,size:parseFloat(cs.fontSize),...deco});
    }
    if(!/\S/.test(t)) continue;
    const fam=pickFam(cs.fontFamily), b=isBold(cs.fontWeight), it=cs.fontStyle!=="normal", size=parseFloat(cs.fontSize);
    const color=parseColor(cs.color)||{c:rgb(0,0,0),a:1};
    const re=/\S+/g; let m;
    while((m=re.exec(t))){
      rg.setStart(n,m.index); rg.setEnd(n,m.index+m[0].length);
      const rs=rg.getClientRects();
      if(!rs.length) continue;
      if(rs.length===1){ const r=rs[0]; if(r.width>0||r.height>0) words.push({x:r.left,top:r.top,bottom:r.bottom,h:r.height,text:m[0],fam,b,it,size,color}); continue; }
      // a word broken over lines: place each character
      for(let k=0;k<m[0].length;k++){
        const cp=m[0].codePointAt(k); const len=cp>0xffff?2:1;
        rg.setStart(n,m.index+k); rg.setEnd(n,m.index+k+len); const r=rg.getBoundingClientRect();
        if(r.width||r.height) words.push({x:r.left,top:r.top,bottom:r.bottom,h:r.height,text:String.fromCodePoint(cp),fam,b,it,size,color});
        if(len===2) k++;
      }
    }
  }
  for(const el of [root,...root.querySelectorAll("*")]){
    if(skipped(el)) continue;
    const cs=getComputedStyle(el);
    if(cs.display==="none" || cs.visibility!=="visible") continue;
    if(el.tagName==="TR"){ const r=el.getBoundingClientRect(); if(r.height) rows.push({top:r.top,bottom:r.bottom}); }
    if(el.tagName==="IMG"){ const r=el.getBoundingClientRect(); if(r.width>1&&r.height>1&&el.naturalWidth) imgs.push({el,x:r.left,top:r.top,w:r.width,h:r.height,bottom:r.bottom}); continue; }
    const bg=el===root?null:parseColor(cs.backgroundColor);
    const bw=["Top","Right","Bottom","Left"].map(s=>cs["border"+s+"Style"]!=="none"&&cs["border"+s+"Style"]!=="hidden" ? parseFloat(cs["border"+s+"Width"])||0 : 0);
    if(!bg && !bw.some(Boolean)) continue;
    const rects = cs.display==="inline" ? [...el.getClientRects()] : [el.getBoundingClientRect()];
    for(const r of rects){
      if(r.width<=0 || r.height<=0) continue;
      const bc=["Top","Right","Bottom","Left"].map(s=>parseColor(cs["border"+s+"Color"]));
      const bs=["Top","Right","Bottom","Left"].map(s=>cs["border"+s+"Style"]);
      boxes.push({x:r.left,top:r.top,w:r.width,h:r.height,bottom:r.bottom,bg,bw,bc,bs,col:(el.tagName==="TD"||el.tagName==="TH")&&cs.borderCollapse==="collapse"});
    }
  }
  return {words,decos,boxes,imgs,rows};
}

/* ---------- pagination ---------- */
function blocksOf(list){
  const iv=list.map(o=>[o.top,o.bottom]).filter(a=>a[1]>a[0]).sort((a,b)=>a[0]-b[0]);
  const out=[];
  for(const [a,b] of iv){ const l=out[out.length-1]; if(l && a < l[1]-0.5) l[1]=Math.max(l[1],b); else out.push([a,b]); }
  return out;
}
/* Split a tall page box into windows of one PDF page each. */
function windows(top,bottom,H,mTop,mBottom,data){
  const all=[...data.words,...data.imgs];
  const contentBottom = all.reduce((m,o)=>Math.max(m,o.bottom), top);
  if(contentBottom <= top+H+1) return [{y0:top,y1:Math.max(bottom,top+H),off:0}];
  const strict=blocksOf([...data.words,...data.imgs,...data.rows]), loose=blocksOf(all);
  const wins=[]; let start=top, off=0, limit=top+H-mBottom;
  for(let guard=0; guard<5000; guard++){
    if(contentBottom <= limit+0.5){ wins.push({y0:start,y1:Math.max(contentBottom+1,limit),off}); break; }
    const min = start + (limit-start)*0.3;
    let cut=null, next=null;
    for(const bl of [strict,loose]){
      let i=-1; for(let k=0;k<bl.length;k++){ if(bl[k][1]<=limit+0.5 && bl[k][1]>min) i=k; if(bl[k][0]>limit) break; }
      if(i>=0 && i+1<bl.length){ cut=bl[i][1]+0.01; next=bl[i+1][0]; break; }
    }
    if(cut==null){ cut=limit; next=limit; }
    wins.push({y0:start,y1:cut,off});
    start=next; off=mTop; limit=start+(H-mTop-mBottom);
  }
  return wins;
}

/* ---------- drawing ---------- */
class Painter{
  constructor(pdf){ this.pdf=pdf; this.fonts={}; this.imgCache=new Map(); }
  async font(fam,b,it){
    const key=fam+(b?1:0)+(it?1:0);
    if(!this.fonts[key]) this.fonts[key]=(async()=>{
      const url=fontUrl(fam,b,it);
      const [bytes,parsed]=await Promise.all([getFontBytes(url),getParsed(url)]);
      const f=await this.pdf.embedFont(bytes,{subset:true});
      const asc=parsed.ascent, desc=Math.abs(parsed.descent);
      return {f,parsed,ratio:asc/(asc+desc)};
    })();
    return this.fonts[key];
  }
  async image(el){
    if(this.imgCache.has(el.src)) return this.imgCache.get(el.src);
    const p=(async()=>{
      try{
        const buf=new Uint8Array(await (await fetch(el.src)).arrayBuffer());
        if(buf[0]===0xFF && buf[1]===0xD8) return await this.pdf.embedJpg(buf);
        if(buf[0]===0x89 && buf[1]===0x50) return await this.pdf.embedPng(buf);
      }catch(e){}
      try{
        const c=document.createElement("canvas"); c.width=el.naturalWidth; c.height=el.naturalHeight;
        c.getContext("2d").drawImage(el,0,0);
        const b=await new Promise(r=>c.toBlob(r,"image/png")); return await this.pdf.embedPng(new Uint8Array(await b.arrayBuffer()));
      }catch(e){ return null; }
    })();
    this.imgCache.set(el.src,p); return p;
  }
  /* The browser applies the font's kerning (e.g. "Te", "Ту"); PDF text does not. Split a word where kerning
     moves the next letter, so the letters land where the browser put them. dx in pt. */
  kern(F,text,size){
    let gr; try{ gr=F.parsed.layout(text,{liga:false,clig:false,dlig:false,calt:false}); }catch(e){ return [{t:text,dx:0}]; }
    const k=size/(F.parsed.unitsPerEm||1000); const out=[]; let x=0, cur="", start=0;
    gr.glyphs.forEach((g,i)=>{
      const adv=gr.positions[i].xAdvance;
      cur+=String.fromCodePoint(...(g.codePoints||[])); x+=adv*k;
      if(Math.abs(adv-g.advanceWidth)>1 && i<gr.glyphs.length-1){ out.push({t:cur,dx:start}); cur=""; start=x; }
    });
    if(cur) out.push({t:cur,dx:start});
    return out.map(o=>o.t).join("")===text ? out : [{t:text,dx:0}];
  }
  drawKerned(page,F,text,x,y,size,op){ for(const c of this.kern(F,text,size)) page.drawText(c.t,{x:x+c.dx,y,size,font:F.f,...op}); }
  /* Draw one window of laid-out content onto a new PDF page. */
  async page(Wpt,Hpt,left,win,data,clipIt,layers){
    const page=this.pdf.addPage([Wpt,Hpt]);
    const X=x=>(x-left)*PX, Y=y=>Hpt-(y-win.y0+win.off)*PX;
    if(clipIt){
      const yTop = win.off ? Y(win.y0) : Hpt, yBot = Y(win.y1);
      page.pushOperators(pushGraphicsState(), rectangle(0,yBot,Wpt,yTop-yBot), clip(), endPath());
    }
    await this.draw(page,data,X,Y,win);
    if(clipIt) page.pushOperators(popGraphicsState());
    for(const l of layers||[]) await this.draw(page,l.data,X,l.Y,{y0:-Infinity,y1:Infinity});
    return page;
  }
  async draw(page,data,X,Y,win){
    const inWin=o=>o.top>=win.y0-0.5 && o.top<win.y1;
    const hits=o=>o.bottom>win.y0 && o.top<win.y1;
    for(const bx of data.boxes){ if(!hits(bx) || !bx.bg) continue;
      page.drawRectangle({x:X(bx.x),y:Y(bx.bottom),width:bx.w*PX,height:bx.h*PX,color:bx.bg.c,opacity:bx.bg.a}); }
    for(const bx of data.boxes){ if(!hits(bx)) continue;
      const [t,r,b,l]=bx.bw, [ct,cr,cb,cl]=bx.bc;
      const line=(x1,y1,x2,y2,w,c,st)=>{ if(!w||!c) return; page.drawLine({start:{x:x1,y:y1},end:{x:x2,y:y2},thickness:Math.max(0.25,w*PX),color:c.c,opacity:c.a,dashArray:st==="dashed"?[3,2]:st==="dotted"?[1,1.5]:undefined}); };
      const x0=X(bx.x), x1=X(bx.x+bx.w), y0=Y(bx.top), y1=Y(bx.bottom), h=bx.col?0:PX/2;   // shared table borders sit on the cell edge
      line(x0,y0-t*h,x1,y0-t*h,t,ct,bx.bs[0]);
      line(x0,y1+b*h,x1,y1+b*h,b,cb,bx.bs[2]);
      line(x0+l*h,y0,x0+l*h,y1,l,cl,bx.bs[3]);
      line(x1-r*h,y0,x1-r*h,y1,r,cr,bx.bs[1]);
    }
    for(const im of data.imgs){ if(!hits(im)) continue;
      const e=await this.image(im.el); if(e) page.drawImage(e,{x:X(im.x),y:Y(im.bottom),width:im.w*PX,height:im.h*PX}); }
    for(const d of data.decos){ if(!inWin(d)) continue;
      const fy=(d.top+d.bottom)/2, th=Math.max(0.4,d.size*PX*0.06);
      const yU=Y(d.top+(d.bottom-d.top)*0.86)+0.0, yS=Y(fy);
      const opt={thickness:th,color:(d.color||{c:rgb(0,0,0)}).c,dashArray:d.style==="dotted"?[1,1.5]:d.style==="dashed"?[3,2]:undefined};
      if(d.u) page.drawLine({start:{x:X(d.x),y:yU},end:{x:X(d.x+d.w),y:yU},...opt});
      if(d.s) page.drawLine({start:{x:X(d.x),y:yS},end:{x:X(d.x+d.w),y:yS},...opt});
    }
    for(const wd of data.words){ if(!inWin(wd)) continue;
      const F=await this.font(wd.fam,wd.b,wd.it);
      let text=wd.text.replace(/[\uF000-\uF0FF]/g,c=>PUA[c]||"•");
      text=[...text].map(c=>F.parsed.hasGlyphForCodePoint(c.codePointAt(0))?c:(c==="\u2003"||c==="\u00a0"?" ":"?")).join("");
      if(!text.trim()) continue;
      const base=wd.top+wd.h*F.ratio;
      try{ this.drawKerned(page,F,text,X(wd.x),Y(base),wd.size*PX,{color:wd.color.c,opacity:wd.color.a<1?wd.color.a:undefined}); }catch(e){}
    }
  }
}

/* Lay out an element in the hidden stage and turn each page box into PDF pages. */
async function stagePages(pageEls,pdf,prog){
  const P=new Painter(pdf); pdf.registerFontkit(window.fontkit);
  let done=0;
  for(const pg of pageEls){
    const r=pg.getBoundingClientRect(), cs=getComputedStyle(pg);
    const W=r.width, H=parseFloat(pg.dataset.h||cs.minHeight)||r.height;
    const mTop=parseFloat(cs.paddingTop)||0, mBottom=parseFloat(cs.paddingBottom)||0;
    const hf=[...pg.children].filter(e=>e.tagName==="HEADER"||e.tagName==="FOOTER");
    const data=collect(pg,hf);
    const layers=hf.map(e=>{ const d=collect(e); const Hpt=H*PX;
      return e.tagName==="HEADER" ? {data:d,Y:y=>Hpt-(y-r.top)*PX} : {data:d,Y:y=>Hpt-(H-(r.bottom-y))*PX}; });
    const wins=windows(r.top,r.bottom,H,mTop,mBottom,data);
    for(const win of wins){
      await P.page(W*PX,H*PX,r.left,win,data,wins.length>1,layers);
      if(prog) prog(`Sahifa ${++done}`);
      await tick();
    }
  }
  return done;
}

function makeStage(){
  addFaces();
  const st=document.createElement("div");
  st.setAttribute("aria-hidden","true"); st.setAttribute("data-notr","");
  st.style.cssText="position:absolute;left:-30000px;top:0;width:auto;pointer-events:none;contain:layout style;background:#fff;color:#000;text-rendering:geometricPrecision;font-kerning:normal";
  document.body.appendChild(st); return st;
}

/* ---------- Word -> PDF ---------- */
async function docxToPdf(file,prog){
  prog("Hujjat o'qilmoqda…");
  await Promise.all([needDocx(),needFontkit()]);
  const buf=await file.arrayBuffer();
  const st=makeStage(); const styles=document.createElement("div"); st.appendChild(styles); const body=document.createElement("div"); st.appendChild(body);
  const queued=[]; const realST=window.setTimeout;
  window.setTimeout=function(fn,ms,...a){ if(ms===500){ queued.push(fn); return 0; } return realST.call(window,fn,ms,...a); };
  try{
    await window.docx.renderAsync(buf,body,styles,{inWrapper:true,ignoreLastRenderedPageBreak:false,experimental:true,breakPages:true,renderHeaders:true,renderFooters:true,renderFootnotes:true,renderEndnotes:true,useBase64URL:false,ignoreFonts:true,renderChanges:false,renderComments:false});
  }catch(e){
    window.setTimeout=realST; st.remove();
    throw new Error(file.name+" ochilmadi. Fayl buzilgan yoki DOCX formatida emas.");
  }
  window.setTimeout=realST;
  try{
    const wrap=body.querySelector(".docx-wrapper"); if(wrap){ wrap.style.background="none"; wrap.style.padding="0"; wrap.style.display="block"; }
    /* docx-preview styles the default paragraph style only on paragraphs that name it; Word leaves the name out */
    const sm=(styles.textContent||"").match(/\.docx span\s*\{([^}]*)\}/);
    if(sm){ const fs=sm[1].match(/font-size:\s*([^;]+);/); if(fs){ const el=document.createElement("style"); el.textContent=`.docx p{font-size:${fs[1]}}`; styles.insertBefore(el,styles.firstChild); } }
    const dm=(styles.textContent||"").match(/\.docx p,\s*p\.(docx_[\w-]+) span/);
    if(dm) body.querySelectorAll("p").forEach(p=>{ if(![...p.classList].some(c=>c.startsWith("docx_"))) p.classList.add(dm[1]); });
    /* Word line spacing "multiple N" means N times the font's own line height, CSS means N times the font size */
    const lhFix=t=>t.replace(/line-height:\s*([\d.]+)\s*(;|$|!)/g,(m,n,e)=>`line-height: calc(${n} * var(--npdf-lf, 1.15))${e}`);
    for(const s of styles.querySelectorAll("style")) s.textContent=lhFix(s.textContent);
    for(const s of body.querySelectorAll("style")) s.textContent=lhFix(s.textContent);
    body.querySelectorAll("[style*='line-height']").forEach(e=>{ const v=e.style.lineHeight; if(/^[\d.]+$/.test(v)) e.style.lineHeight=`calc(${v} * var(--npdf-lf, 1.15))`; });
    const pages=[...body.querySelectorAll("section.docx")];
    if(!pages.length) throw new Error("Hujjatda sahifa topilmadi.");
    pages.forEach(p=>{ p.style.boxShadow="none"; p.style.margin="0 0 40px 0"; });
    prog("Shriftlar yuklanmoqda…");
    const used=fontsOf(body);
    const tabs=materialize(body);
    await loadFaces(used);
    await Promise.all([...body.querySelectorAll("img")].map(im=>im.complete?0:new Promise(r=>{ im.onload=im.onerror=r; })));
    queued.forEach(f=>{ try{ f(); }catch(e){} });
    fixTabs(tabs);
    await tick();
    const pdf=await PDFDocument.create();
    const n=await stagePages(pages,pdf,prog);
    prog("Saqlanmoqda…");
    return {bytes:await pdf.save(),pages:n};
  } finally { st.remove(); }
}

/* ---------- Excel -> PDF ---------- */
const A4=[595.28,841.89];
async function xlsxToPdf(file,opts,prog){
  prog("Jadval o'qilmoqda…");
  await Promise.all([needXlsx(),needFontkit()]);
  let wb;
  try{ wb=window.XLSX.read(new Uint8Array(await file.arrayBuffer()),{type:"array",cellStyles:true,cellNF:false,cellDates:false}); }
  catch(e){ throw new Error(file.name+" ochilmadi. Fayl buzilgan yoki parol bilan himoyalangan bo'lishi mumkin."); }
  const X=window.XLSX, st=makeStage(); const pages=[];
  try{
    const meta=(wb.Workbook&&wb.Workbook.Sheets)||[];
    wb.SheetNames.forEach((name,si)=>{
      if(meta[si] && meta[si].Hidden) return;
      const ws=wb.Sheets[name]; if(!ws || !ws["!ref"]) return;
      let r0=Infinity,r1=-1,c0=Infinity,c1=-1;
      for(const k of Object.keys(ws)){ if(k[0]==="!") continue; const c=ws[k]; if(c==null || c.v==null || c.v==="" ) continue; const a=X.utils.decode_cell(k); r0=Math.min(r0,a.r); r1=Math.max(r1,a.r); c0=Math.min(c0,a.c); c1=Math.max(c1,a.c); }
      if(r1<0) return;
      const merges=ws["!merges"]||[]; const cover=new Set(), span={};
      for(const m of merges){ if(m.e.r>r1) r1=Math.max(r1,Math.min(m.e.r,r1)); for(let r=m.s.r;r<=m.e.r;r++) for(let c=m.s.c;c<=m.e.c;c++) if(r!==m.s.r||c!==m.s.c) cover.add(r+":"+c); span[m.s.r+":"+m.s.c]=[m.e.r-m.s.r+1,m.e.c-m.s.c+1]; }
      const colsInfo=ws["!cols"]||[], rowsInfo=ws["!rows"]||[];
      const cols=[]; for(let c=c0;c<=c1;c++){ const ci=colsInfo[c]||{}; if(ci.hidden) continue; cols.push({c,w:ci.wpx||(ci.wch?ci.wch*7+5:(ci.width?ci.width*7+5:64))}); }
      const natural=cols.reduce((a,b)=>a+b.w,0);
      const portraitW=(A4[0]-2*36)/PX;
      let land = opts.orient==="land" || (opts.orient!=="port" && natural>portraitW*1.02);
      const [Wpt,Hpt]= land ? [A4[1],A4[0]] : A4;
      const contentW=(Wpt-2*36)/PX;
      const k = opts.fit ? Math.max(0.3,Math.min(1,contentW/natural)) : 1;
      const fs=13.333*k, pad=Math.max(1,3*k);
      const grid=opts.grid ? `border:${Math.max(0.6,1*k)}px solid #BFBFBF;` : "";
      let h=`<table style="border-collapse:collapse;table-layout:fixed;width:${(natural*k).toFixed(1)}px;font-size:${fs.toFixed(2)}px;line-height:1.2;font-family:'npdf-calibri'"><colgroup>${cols.map(o=>`<col style="width:${(o.w*k).toFixed(1)}px">`).join("")}</colgroup>`;
      for(let r=r0;r<=r1;r++){
        const ri=rowsInfo[r]||{}; if(ri.hidden) continue;
        h+=`<tr style="height:${(((ri.hpx)||20)*k).toFixed(1)}px">`;
        for(const o of cols){
          const key=r+":"+o.c; if(cover.has(key)) continue;
          const cell=ws[X.utils.encode_cell({r,c:o.c})]; const sp=span[key];
          let txt=""; let align="left";
          if(cell && cell.v!=null){ txt = cell.w!=null ? cell.w : String(cell.v); if(cell.t==="n") align="right"; else if(cell.t==="b"){ align="center"; txt=cell.v?"TRUE":"FALSE"; } else if(cell.t==="e") align="center"; }
          let bg=""; const fg=cell&&cell.s&&cell.s.fgColor&&cell.s.fgColor.rgb; if(fg && /^[0-9A-F]{6}$/i.test(fg) && fg.toUpperCase()!=="FFFFFF" && cell.s.patternType!=="none") bg=`background:#${fg};`;
          h+=`<td${sp?` rowspan="${sp[0]}" colspan="${sp[1]}"`:""} style="${grid}${bg}padding:${pad.toFixed(1)}px;text-align:${align};vertical-align:bottom;white-space:pre-wrap;overflow-wrap:anywhere">${esc(txt)}</td>`;
        }
        h+="</tr>";
      }
      h+="</table>";
      const pg=document.createElement("div");
      pg.style.cssText=`width:${(Wpt/PX).toFixed(2)}px;padding:${(36/PX).toFixed(2)}px;box-sizing:border-box;background:#fff;margin-bottom:40px;font-family:'npdf-calibri'`;
      pg.dataset.h=(Hpt/PX).toFixed(2);
      const multi=wb.SheetNames.length>1;
      pg.innerHTML=(multi?`<div style="font:700 ${(14*Math.max(k,0.7)).toFixed(1)}px 'npdf-calibri';margin:0 0 6px">${esc(name)}</div>`:"")+h;
      st.appendChild(pg); pages.push(pg);
    });
    if(!pages.length) throw new Error("Jadvalda ma'lumot topilmadi.");
    prog("Shriftlar yuklanmoqda…");
    await loadFaces(new Set(["calibri|0|0","calibri|1|0"]));
    await tick();
    const pdf=await PDFDocument.create();
    const n=await stagePages(pages,pdf,prog);
    prog("Saqlanmoqda…");
    return {bytes:await pdf.save(),pages:n,sheets:pages.length};
  } finally { st.remove(); }
}
const esc=s=>String(s).replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));

/* ---------- PowerPoint -> PDF ----------
   Slides are drawn to HTML/SVG by pptx-renderer, one at a time. Text becomes real PDF text in our fonts;
   shapes (SVG) and charts are turned into sharp pictures. Everything is painted in slide order. */
let pptxLib=null;
const needPptx=()=>pptxLib||(pptxLib=import(new URL("vendor/pptx-renderer.min.js",document.baseURI).href).catch(e=>{ pptxLib=null; throw e; }));
const RASTER=2;                                     // picture resolution for shapes and charts (x CSS px)
const ID=[1,0,0,1];
const mul=(p,o)=>[p[0]*o[0]+p[2]*o[1], p[1]*o[0]+p[3]*o[1], p[0]*o[2]+p[2]*o[3], p[1]*o[2]+p[3]*o[3]];
const plainOf=L=>Math.abs(L[1])<1e-3 && Math.abs(L[2])<1e-3 && L[0]>0 && Math.abs(L[0]-L[3])<1e-3;
const sleep=ms=>new Promise(r=>setTimeout(r,ms));
function blobUrl(b){ return URL.createObjectURL(b); }
function loadImg(src){ return new Promise((res,rej)=>{ const im=new Image(); im.onload=()=>res(im); im.onerror=()=>rej(new Error("img")); im.src=src; }); }
async function toDataUrl(src){
  const b=await (await fetch(src)).blob();
  return await new Promise(r=>{ const fr=new FileReader(); fr.onload=()=>r(fr.result); fr.onerror=()=>r(src); fr.readAsDataURL(b); });
}
/* An SVG shape as a PNG, with room for its outline, arrow heads and shadow. */
async function rasterSvg(svg,urls){
  const vb=svg.viewBox&&svg.viewBox.baseVal, has=vb&&vb.width>0&&vb.height>0;
  const lw=svg.width.baseVal.value||0, lh=svg.height.baseVal.value||0;
  const kx=has&&lw?lw/vb.width:1, ky=has&&lh?lh/vb.height:1;
  const vx=has?vb.x:0, vy=has?vb.y:0, vw=has?vb.width:lw, vh=has?vb.height:lh;
  let x0=vx, y0=vy, x1=vx+vw, y1=vy+vh;
  try{ const bb=svg.getBBox(); if(bb.width||bb.height){ x0=Math.min(x0,bb.x); y0=Math.min(y0,bb.y); x1=Math.max(x1,bb.x+bb.width); y1=Math.max(y1,bb.y+bb.height); } }catch(e){}
  let sw=0; for(const e of svg.querySelectorAll("[stroke-width]")) sw=Math.max(sw,parseFloat(e.getAttribute("stroke-width"))||0);
  const m=Math.max(2,sw*(svg.querySelector("marker,[marker-end],[marker-start]")?6:1));
  x0-=m; y0-=m; x1+=m; y1+=m;
  for(const f of svg.querySelectorAll("filter")){
    if(f.getAttribute("filterUnits")!=="userSpaceOnUse") continue;
    const a=["x","y","width","height"].map(k=>parseFloat(f.getAttribute(k)));
    if(a.every(Number.isFinite)){ x0=Math.min(x0,a[0]); y0=Math.min(y0,a[1]); x1=Math.max(x1,a[0]+a[2]); y1=Math.max(y1,a[1]+a[3]); }
  }
  const W=(x1-x0)*kx, H=(y1-y0)*ky; if(!(W>0.5&&H>0.5)) return null;
  const sc=Math.min(RASTER, 4096/Math.max(W,H));
  const c=svg.cloneNode(true);
  c.setAttribute("xmlns","http://www.w3.org/2000/svg"); c.setAttribute("xmlns:xlink","http://www.w3.org/1999/xlink");
  c.setAttribute("viewBox",`${x0} ${y0} ${x1-x0} ${y1-y0}`); c.setAttribute("preserveAspectRatio","none");
  c.setAttribute("width",Math.ceil(W*sc)); c.setAttribute("height",Math.ceil(H*sc)); c.removeAttribute("style");
  for(const im of c.querySelectorAll("image")){
    const h=im.getAttribute("href")||im.getAttribute("xlink:href");
    if(h && !h.startsWith("data:")){ const d=await toDataUrl(h).catch(()=>null); if(d){ im.setAttribute("href",d); im.removeAttribute("xlink:href"); } }
  }
  const src=blobUrl(new Blob([new XMLSerializer().serializeToString(c)],{type:"image/svg+xml"}));
  try{
    const img=await loadImg(src);
    const cv=document.createElement("canvas"); cv.width=Math.ceil(W*sc); cv.height=Math.ceil(H*sc);
    cv.getContext("2d").drawImage(img,0,0,cv.width,cv.height);
    const b=await new Promise(r=>cv.toBlob(r,"image/png")); if(!b) return null;
    const url=blobUrl(b); urls.push(url);
    /* where the picture's centre sits, measured from the SVG box centre, in the shape's own (unrotated) px */
    return {src:url,w0:W,h0:H,dx:((x0+x1)/2-(vx+vw/2))*kx,dy:((y0+y1)/2-(vy+vh/2))*ky};
  }catch(e){ return null; } finally { URL.revokeObjectURL(src); }
}

async function collectSlide(root,charts,urls){
  const items=[]; const order=new Map(); let k=0;
  for(const el of [root,...root.querySelectorAll("*")]) order.set(el,k++);
  const LM=new Map([[root,ID]]);
  const lin=el=>{
    if(LM.has(el)) return LM.get(el);
    const p=el.parentElement && root.contains(el.parentElement) ? lin(el.parentElement) : ID;
    const t=getComputedStyle(el).transform; let L=p;
    if(t && t!=="none"){ const v=t.match(/matrix(3d)?\(([^)]+)\)/); if(v){ const n=v[2].split(",").map(parseFloat); L=mul(p, v[1]?[n[0],n[1],n[4],n[5]]:n.slice(0,4)); } }
    LM.set(el,L); return L;
  };
  const center=r=>({cx:r.left+r.width/2, cy:r.top+r.height/2});
  const chartDoms=charts.map(c=>{ try{ return c.getDom(); }catch(e){ return null; } }).filter(Boolean);
  const inChart=e=>chartDoms.some(d=>d.contains(e));
  /* text */
  const rg=document.createRange();
  const w=document.createTreeWalker(root,NodeFilter.SHOW_TEXT); let n;
  while((n=w.nextNode())){
    const t=n.nodeValue; const p=n.parentElement; if(!p || !/\S/.test(t) || inChart(p) || p.closest("svg")) continue;
    const cs=getComputedStyle(p);
    if(cs.visibility!=="visible" || cs.display==="none" || parseFloat(cs.opacity)===0) continue;
    let L=lin(p);
    const wm=cs.writingMode||"";
    if(/^(vertical|sideways)-rl|^vertical-lr/.test(wm)) L=mul(L,[0,1,-1,0]); else if(wm==="sideways-lr") L=mul(L,[0,-1,1,0]);
    const base={fam:pickFam(cs.fontFamily), b:isBold(cs.fontWeight), it:cs.fontStyle!=="normal", size:parseFloat(cs.fontSize), color:parseColor(cs.color)||{c:rgb(0,0,0),a:1}, L, ord:order.get(p)+0.5};
    const deco=plainOf(L)?decoOf(p):null;
    if(deco && (deco.u||deco.s)){ rg.selectNodeContents(n); for(const r of rg.getClientRects()) if(r.width>0.5) items.push({k:"d",x:r.left,w:r.width,top:r.top,bottom:r.bottom,size:base.size*L[0],...deco,ord:base.ord}); }
    const re=/\S+/g; let m;
    while((m=re.exec(t))){
      rg.setStart(n,m.index); rg.setEnd(n,m.index+m[0].length);
      const rs=rg.getClientRects(); if(!rs.length) continue;
      const push=(r,text)=>{ if(r.width>0||r.height>0) items.push({k:"w",x:r.left,top:r.top,h:r.height,...center(r),text,...base}); };
      if(rs.length===1){ push(rs[0],m[0]); continue; }
      for(let j=0;j<m[0].length;j++){
        const cp=m[0].codePointAt(j); const len=cp>0xffff?2:1;
        rg.setStart(n,m.index+j); rg.setEnd(n,m.index+j+len); push(rg.getBoundingClientRect(),String.fromCodePoint(cp));
        if(len===2) j++;
      }
    }
  }
  /* boxes, pictures, shapes */
  for(const el of [root,...root.querySelectorAll("*")]){
    if(el instanceof SVGElement && el.ownerSVGElement) continue;
    if(inChart(el)) continue;
    const cs=getComputedStyle(el);
    if(cs.display==="none" || cs.visibility!=="visible" || parseFloat(cs.opacity)===0) continue;
    const ord=order.get(el), L=lin(el), plain=plainOf(L);
    if(el.tagName==="IMG"){
      const r=el.getBoundingClientRect(); if(!(r.width>1&&r.height>1&&el.naturalWidth)) continue;
      let clip=null;
      if(plain) for(let a=el.parentElement; a && a!==root; a=a.parentElement){ const s=getComputedStyle(a); if(s.overflow!=="visible"){ const q=a.getBoundingClientRect(); clip={x:q.left,top:q.top,w:q.width,h:q.height}; break; } }
      items.push({k:"i",el,x:r.left,top:r.top,w:r.width,h:r.height,...center(r),w0:el.offsetWidth,h0:el.offsetHeight,L,clip,ord});
      continue;
    }
    if(el.tagName==="svg"){
      const ras=await rasterSvg(el,urls); if(!ras) continue;
      const r=el.getBoundingClientRect(); const c=center(r);
      const cx=c.cx+L[0]*ras.dx+L[2]*ras.dy, cy=c.cy+L[1]*ras.dx+L[3]*ras.dy;
      const s=Math.sqrt(Math.abs(L[0]*L[3]-L[1]*L[2]))||1;
      items.push({k:"i",el:{src:ras.src},cx,cy,w0:ras.w0,h0:ras.h0,x:cx-ras.w0*s/2,top:cy-ras.h0*s/2,w:ras.w0*s,h:ras.h0*s,L,ord});
      continue;
    }
    const bi=cs.backgroundImage||"";
    const um=bi.match(/^url\("?([^")]+)"?\)/);
    if(um){ const r=el.getBoundingClientRect(); if(r.width>1&&r.height>1) items.push({k:"i",el:{src:um[1]},x:r.left,top:r.top,w:r.width,h:r.height,...center(r),w0:el.offsetWidth,h0:el.offsetHeight,L,ord:ord+0.1}); }
    else if(/gradient\(/.test(bi) && plain){ const r=el.getBoundingClientRect(); const g=await rasterBg(el,r,urls); if(g) items.push({k:"i",el:{src:g},x:r.left,top:r.top,w:r.width,h:r.height,...center(r),w0:el.offsetWidth,h0:el.offsetHeight,L,ord:ord+0.1}); }
    if(!plain) continue;
    const bg=parseColor(cs.backgroundColor);
    const bw=["Top","Right","Bottom","Left"].map(s=>cs["border"+s+"Style"]!=="none"&&cs["border"+s+"Style"]!=="hidden" ? parseFloat(cs["border"+s+"Width"])||0 : 0);
    if(!bg && !bw.some(Boolean)) continue;
    const r=el.getBoundingClientRect(); if(r.width<=0 || r.height<=0) continue;
    items.push({k:"b",x:r.left,top:r.top,w:r.width,h:r.height,bottom:r.bottom,bg,bw,col:(el.tagName==="TD"||el.tagName==="TH")&&cs.borderCollapse==="collapse",
      bc:["Top","Right","Bottom","Left"].map(s=>parseColor(cs["border"+s+"Color"])), bs:["Top","Right","Bottom","Left"].map(s=>cs["border"+s+"Style"]), ord});
  }
  /* charts */
  for(const ch of charts){
    try{
      const d=ch.getDom(); const r=d.getBoundingClientRect(); if(!(r.width>1&&r.height>1)) continue;
      const o=ch.getOption(); o.animation=false; ch.setOption(o,true);
      const url=ch.getDataURL({type:"png",pixelRatio:RASTER,backgroundColor:"rgba(0,0,0,0)"});
      items.push({k:"i",el:{src:url},x:r.left,top:r.top,w:r.width,h:r.height,...center(r),w0:d.offsetWidth,h0:d.offsetHeight,L:lin(d),ord:order.get(d)??1e9});
    }catch(e){}
  }
  return items.sort((a,b)=>a.ord-b.ord);
}
/* A CSS gradient background as a picture: draw the element alone inside an SVG. */
async function rasterBg(el,r,urls){
  const cs=getComputedStyle(el); const W=Math.ceil(r.width), H=Math.ceil(r.height);
  const sc=Math.min(1, 2048/Math.max(W,H));
  const svg=`<svg xmlns="http://www.w3.org/2000/svg" width="${Math.ceil(W*sc)}" height="${Math.ceil(H*sc)}" viewBox="0 0 ${W} ${H}"><foreignObject width="${W}" height="${H}"><div xmlns="http://www.w3.org/1999/xhtml" style="width:${W}px;height:${H}px;background-image:${cs.backgroundImage.replace(/"/g,"'")};background-size:${cs.backgroundSize};background-position:${cs.backgroundPosition};background-repeat:${cs.backgroundRepeat}"></div></foreignObject></svg>`;
  const src=blobUrl(new Blob([svg],{type:"image/svg+xml"}));
  try{
    const img=await loadImg(src); const cv=document.createElement("canvas"); cv.width=Math.ceil(W*sc); cv.height=Math.ceil(H*sc);
    cv.getContext("2d").drawImage(img,0,0);
    const b=await new Promise(res=>cv.toBlob(res,"image/png")); if(!b) return null;
    const u=blobUrl(b); urls.push(u); return u;
  }catch(e){ return null; } finally { URL.revokeObjectURL(src); }
}

Painter.prototype.slide=async function(page,items,X,Y){
  const xf=(it,fn)=>{ const L=it.L; page.pushOperators(pushGraphicsState(), concatTransformationMatrix(PX*L[0],-PX*L[1],-PX*L[2],PX*L[3],X(it.cx),Y(it.cy))); try{ fn(); } finally { page.pushOperators(popGraphicsState()); } };
  for(const it of items){
    if(it.k==="b"){
      if(it.bg) page.drawRectangle({x:X(it.x),y:Y(it.bottom),width:it.w*PX,height:it.h*PX,color:it.bg.c,opacity:it.bg.a});
      const [t,r,b,l]=it.bw, [ct,cr,cb,cl]=it.bc;
      const line=(x1,y1,x2,y2,w,c,st)=>{ if(!w||!c) return; page.drawLine({start:{x:x1,y:y1},end:{x:x2,y:y2},thickness:Math.max(0.25,w*PX),color:c.c,opacity:c.a,dashArray:st==="dashed"?[3,2]:st==="dotted"?[1,1.5]:undefined}); };
      /* a collapsed table border is shared by two cells: draw it on the cell edge so both land on the same line */
      const x0=X(it.x), x1=X(it.x+it.w), y0=Y(it.top), y1=Y(it.bottom), h=it.col?0:PX/2;
      line(x0,y0-t*h,x1,y0-t*h,t,ct,it.bs[0]); line(x0,y1+b*h,x1,y1+b*h,b,cb,it.bs[2]);
      line(x0+l*h,y0,x0+l*h,y1,l,cl,it.bs[3]); line(x1-r*h,y0,x1-r*h,y1,r,cr,it.bs[1]);
    } else if(it.k==="i"){
      const e=await this.image(it.el); if(!e) continue;
      if(plainOf(it.L)){
        if(it.clip) page.pushOperators(pushGraphicsState(), rectangle(X(it.clip.x),Y(it.clip.top+it.clip.h),it.clip.w*PX,it.clip.h*PX), clip(), endPath());
        page.drawImage(e,{x:X(it.x),y:Y(it.top+it.h),width:it.w*PX,height:it.h*PX});
        if(it.clip) page.pushOperators(popGraphicsState());
      } else xf(it,()=>page.drawImage(e,{x:-it.w0/2,y:-it.h0/2,width:it.w0,height:it.h0}));
    } else if(it.k==="d"){
      const fy=(it.top+it.bottom)/2, th=Math.max(0.4,it.size*PX*0.06);
      const opt={thickness:th,color:(it.color||{c:rgb(0,0,0)}).c,dashArray:it.style==="dotted"?[1,1.5]:it.style==="dashed"?[3,2]:undefined};
      if(it.u){ const y=Y(it.top+(it.bottom-it.top)*0.86); page.drawLine({start:{x:X(it.x),y},end:{x:X(it.x+it.w),y},...opt}); }
      if(it.s){ const y=Y(fy); page.drawLine({start:{x:X(it.x),y},end:{x:X(it.x+it.w),y},...opt}); }
    } else if(it.k==="w"){
      const F=await this.font(it.fam,it.b,it.it);
      let text=it.text.replace(/[-]/g,c=>PUA[c]||"•");
      text=[...text].map(c=>F.parsed.hasGlyphForCodePoint(c.codePointAt(0))?c:(c===" "||c===" "?" ":"?")).join("");
      if(!text.trim()) continue;
      const op={font:F.f,color:it.color.c,opacity:it.color.a<1?it.color.a:undefined};
      try{
        if(plainOf(it.L)){ const {font,...o}=op; this.drawKerned(page,F,text,X(it.x),Y(it.top+it.h*F.ratio),it.size*it.L[0]*PX,o); }
        else {
          const upm=F.parsed.unitsPerEm||1000, asc=F.parsed.ascent/upm*it.size, desc=Math.abs(F.parsed.descent)/upm*it.size;
          const tw=F.f.widthOfTextAtSize(text,it.size);
          xf(it,()=>page.drawText(text,{x:-tw/2,y:(desc-asc)/2,size:it.size,...op}));
        }
      }catch(e){}
    }
  }
};
const _img=Painter.prototype.image;
Painter.prototype.image=async function(el){
  if(el instanceof HTMLImageElement) return _img.call(this,el);
  if(this.imgCache.has(el.src)) return this.imgCache.get(el.src);
  const p=(async()=>{
    try{
      const buf=new Uint8Array(await (await fetch(el.src)).arrayBuffer());
      if(buf[0]===0xFF && buf[1]===0xD8) return await this.pdf.embedJpg(buf);
      if(buf[0]===0x89 && buf[1]===0x50) return await this.pdf.embedPng(buf);
      const im=await loadImg(el.src); return await _img.call(this,im);
    }catch(e){ return null; }
  })();
  this.imgCache.set(el.src,p); return p;
};

async function pptxToPdf(file,prog){
  prog("Taqdimot o'qilmoqda…");
  const [R]=await Promise.all([needPptx(),needFontkit()]);
  let pres;
  try{
    const files=await R.parseZipLazyMedia(await file.arrayBuffer(),R.RECOMMENDED_ZIP_LIMITS);
    pres=R.buildPresentation(files,{lazySlides:true});
  }catch(e){ throw new Error(file.name+" ochilmadi. Fayl buzilgan yoki PPTX formatida emas."); }
  const hidden=s=>!!s.hidden || /<p:sld\b[^>]*\sshow="(?:0|false)"/.test(String(s.sourceXml||"").slice(0,4000));
  const slides=pres.slides.filter(s=>!hidden(s));
  if(!slides.length) throw new Error("Taqdimotda slayd topilmadi.");
  const st=makeStage(); st.style.width=pres.width+"px";
  const media=new Map(), charts=new Set(), urls=[];
  const pdf=await PDFDocument.create(); pdf.registerFontkit(window.fontkit);
  const P=new Painter(pdf); const Wpt=pres.width*PX, Hpt=pres.height*PX;
  try{
    let n=0;
    for(const s of slides){
      prog(`Slayd ${n+1} / ${slides.length}`);
      try{ R.materializeSlideNodes(pres,s); }catch(e){}
      /* PowerPoint does not show empty placeholders ("Click to add title") in a slide show or PDF */
      const hasText=nd=>nd.textBody && (nd.textBody.paragraphs||[]).some(p=>(p.runs||[]).some(r=>r.text));
      if(Array.isArray(s.nodes)) s.nodes=s.nodes.filter(nd=>!(nd && nd.nodeType==="shape" && nd.placeholder && !hasText(nd)));
      let h=null;
      try{ h=R.renderSlide(pres,s,{mediaUrlCache:media,chartInstances:charts,pdfjs:false,externalMedia:"block"}); }catch(e){}
      if(!h){ pdf.addPage([Wpt,Hpt]); n++; continue; }
      const el=h.element; st.appendChild(el);
      try{
        await Promise.race([h.ready.catch(()=>{}), sleep(10000)]);
        const used=fontsOf(el); await loadFaces(used);
        await Promise.all([...el.querySelectorAll("img")].map(im=>im.complete?0:new Promise(r=>{ im.onload=im.onerror=r; })));
        await tick();
        const r=el.getBoundingClientRect(); const k=r.width?pres.width/r.width:1;
        const items=await collectSlide(el,[...charts],urls);
        const page=pdf.addPage([Wpt,Hpt]);
        await P.slide(page,items,x=>(x-r.left)*k*PX,y=>Hpt-(y-r.top)*k*PX);
      } finally {
        try{ h.dispose(); }catch(e){}
        charts.clear(); el.remove();
        while(urls.length) URL.revokeObjectURL(urls.pop());
      }
      n++; await tick();
    }
    prog("Saqlanmoqda…");
    return {bytes:await pdf.save(),pages:n};
  } finally {
    st.remove();
    for(const u of media.values()) try{ URL.revokeObjectURL(u); }catch(e){}
  }
}

/* ---------- PDF -> Word ---------- */
const xesc=s=>String(s).replace(/[&<>"]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c])).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g,"");
function famName(raw,generic){
  let n=String(raw||"").replace(/^[A-Z]{6}\+/,"");
  if(/times/i.test(n)) return "Times New Roman";
  if(/arial|helvetica|liberationsans|arimo/i.test(n)) return "Arial";
  if(/calibri|carlito/i.test(n)) return "Calibri";
  if(/cambria/i.test(n)) return "Cambria";
  if(/courier|mono/i.test(n)) return "Courier New";
  if(/liberationserif|tinos|serif/i.test(n)) return "Times New Roman";
  n=n.replace(/[-,].*$/,"").replace(/(PS|MT|PSMT)$/,"").replace(/([a-z])([A-Z])/g,"$1 $2").trim();
  if(n && !/^g_d\d|^f\d|^Type3/i.test(n)) return n;
  return /serif/i.test(generic||"") && !/sans/i.test(generic||"") ? "Times New Roman" : "Arial";
}
function rpr(r){
  return `<w:rPr><w:rFonts w:ascii="${xesc(r.font)}" w:hAnsi="${xesc(r.font)}" w:cs="${xesc(r.font)}" w:eastAsia="${xesc(r.font)}"/>${r.b?"<w:b/><w:bCs/>":""}${r.i?"<w:i/><w:iCs/>":""}<w:sz w:val="${r.hp}"/><w:szCs w:val="${r.hp}"/></w:rPr>`;
}
function runsXml(runs){
  let x="";
  for(const r of runs){
    const parts=r.text.split("\t");
    parts.forEach((p,k)=>{ if(k>0) x+=`<w:r>${rpr(r)}<w:tab/></w:r>`; if(p) x+=`<w:r>${rpr(r)}<w:t xml:space="preserve">${xesc(p)}</w:t></w:r>`; });
  }
  return x;
}
const TW=20, EMU=12700;
function imgXml(id,rid,wPt,hPt){
  const cx=Math.round(wPt*EMU), cy=Math.round(hPt*EMU);
  return `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${id}" name="Rasm ${id}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="image${id}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
}
/* Build a .docx from a list of blocks: {type:"p", runs, jc, ind, first, before, line, pageBreak} | {type:"img", data, ext, w, h, ind, before, pageBreak, jc} | {type:"table", rows:[[cell blocks]], widths} */
async function buildDocx(blocks,sect,extra){
  const zip=new JSZip(); const media=[]; let imgId=0;
  const pXml=b=>{
    const ppr=`<w:pPr>${b.pageBreak?"<w:pageBreakBefore/>":""}${b.keep?"<w:keepNext/>":""}${b.tabs&&b.tabs.length?`<w:tabs>${b.tabs.map(t=>`<w:tab w:val="${t.val}" w:pos="${Math.max(0,Math.round(t.pos*TW))}"/>`).join("")}</w:tabs>`:b.rtab?`<w:tabs><w:tab w:val="right" w:pos="${Math.round(b.rtab*TW)}"/></w:tabs>`:""}<w:spacing w:before="${Math.max(0,Math.round((b.before||0)*TW))}" w:after="${Math.max(0,Math.round((b.after||0)*TW))}" ${b.line?`w:line="${Math.round(b.line)}" w:lineRule="auto"`:`w:line="240" w:lineRule="auto"`}/>${(b.ind||b.first||b.right)?`<w:ind w:left="${Math.round((b.ind||0)*TW)}" w:right="${Math.round((b.right||0)*TW)}" ${b.first>0?`w:firstLine="${Math.round(b.first*TW)}"`:b.first<0?`w:hanging="${Math.round(-b.first*TW)}"`:""}/>`:""}${b.jc&&b.jc!=="left"?`<w:jc w:val="${b.jc}"/>`:""}${b.numId?`<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${b.numId}"/></w:numPr>`:""}</w:pPr>`;
    if(b.type==="img"){ imgId++; const rid="rIdImg"+imgId; media.push({rid,name:`image${imgId}.${b.ext}`,data:b.data}); return `<w:p>${ppr}${imgXml(imgId,rid,b.w,b.h)}</w:p>`; }
    return `<w:p>${ppr}${runsXml(b.runs||[])}</w:p>`;
  };
  let body="";
  for(const b of blocks){
    if(b.type==="table"){
      body+=`<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders>${["top","left","bottom","right","insideH","insideV"].map(s=>`<w:${s} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`).join("")}</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${b.widths.map(w=>`<w:gridCol w:w="${Math.round(w*TW)}"/>`).join("")}</w:tblGrid>`;
      for(const row of b.rows) body+=`<w:tr>${row.map((cell,ci)=>`<w:tc><w:tcPr><w:tcW w:w="${Math.round(b.widths[ci]*TW)}" w:type="dxa"/></w:tcPr>${(cell.length?cell:[{type:"p",runs:[]}]).map(pXml).join("")}</w:tc>`).join("")}</w:tr>`;
      body+=`</w:tbl>`;
    } else body+=pXml(b);
  }
  const doc=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><w:body>${body}<w:sectPr><w:pgSz w:w="${Math.round(sect.w*TW)}" w:h="${Math.round(sect.h*TW)}"${sect.w>sect.h?' w:orient="landscape"':""}/><w:pgMar w:top="${Math.round(sect.top*TW)}" w:right="${Math.round(sect.right*TW)}" w:bottom="${Math.round(sect.bottom*TW)}" w:left="${Math.round(sect.left*TW)}" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>`;
  const font=(extra&&extra.font)||"Times New Roman", hp=(extra&&extra.hp)||24;
  const styles=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:cs="${font}" w:eastAsia="${font}"/><w:sz w:val="${hp}"/><w:szCs w:val="${hp}"/><w:lang w:val="uz-Latn-UZ"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style><w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style></w:styles>`;
  const numbering = extra && extra.numbering;
  zip.file("[Content_Types].xml",`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="jpeg" ContentType="image/jpeg"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>${numbering?'<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>':""}<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>`);
  zip.file("_rels/.rels",`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>`);
  zip.file("docProps/core.xml",`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:creator>NPDF</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">${new Date().toISOString().replace(/\.\d+Z$/,"Z")}</dcterms:created></cp:coreProperties>`);
  zip.file("word/document.xml",doc);
  zip.file("word/styles.xml",styles);
  if(numbering) zip.file("word/numbering.xml",numbering);
  zip.file("word/_rels/document.xml.rels",`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>${numbering?'<Relationship Id="rIdNum" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>':""}${media.map(m=>`<Relationship Id="${m.rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${m.name}"/>`).join("")}</Relationships>`);
  for(const m of media) zip.file("word/media/"+m.name,m.data);
  return zip.generateAsync({type:"uint8array",mimeType:"application/vnd.openxmlformats-officedocument.wordprocessingml.document",compression:"DEFLATE"});
}

/* Track where images are painted on a PDF page (pdf.js operator list). */
async function pageImages(page,OPS){
  const ops=await page.getOperatorList(); const out=[];
  let ctm=[1,0,0,1,0,0]; const stack=[];
  const mul=(m,n)=>[m[0]*n[0]+m[2]*n[1], m[1]*n[0]+m[3]*n[1], m[0]*n[2]+m[2]*n[3], m[1]*n[2]+m[3]*n[3], m[0]*n[4]+m[2]*n[5]+m[4], m[1]*n[4]+m[3]*n[5]+m[5]];
  for(let i=0;i<ops.fnArray.length;i++){
    const fn=ops.fnArray[i], a=ops.argsArray[i];
    if(fn===OPS.save) stack.push(ctm.slice());
    else if(fn===OPS.restore) ctm=stack.pop()||[1,0,0,1,0,0];
    else if(fn===OPS.transform) ctm=mul(ctm,a);
    else if(fn===OPS.paintImageXObject || fn===OPS.paintJpegXObject){
      const xs=[ctm[4],ctm[4]+ctm[0],ctm[4]+ctm[2],ctm[4]+ctm[0]+ctm[2]], ys=[ctm[5],ctm[5]+ctm[1],ctm[5]+ctm[3],ctm[5]+ctm[1]+ctm[3]];
      out.push({id:a[0],x0:Math.min(...xs),x1:Math.max(...xs),y0:Math.min(...ys),y1:Math.max(...ys)});
    }
  }
  return {imgs:out,ops};
}
function objGet(objs,id){
  return new Promise(res=>{ let done=false; const t=setTimeout(()=>{ if(!done){ done=true; res(null); } },3000);
    try{ objs.get(id,v=>{ if(!done){ done=true; clearTimeout(t); res(v); } }); }catch(e){ try{ const v=objs.get(id); done=true; clearTimeout(t); res(v); }catch(e2){} } });
}
async function imgToPng(o){
  if(!o) return null;
  const c=document.createElement("canvas"); const x=c.getContext("2d");
  if(o.bitmap){ c.width=o.bitmap.width; c.height=o.bitmap.height; x.drawImage(o.bitmap,0,0); }
  else if(o.data && o.width){
    c.width=o.width; c.height=o.height; const id=x.createImageData(o.width,o.height); const d=id.data, s=o.data;
    if(o.kind===3){ d.set(s.subarray(0,d.length)); }
    else if(o.kind===2){ for(let i=0,j=0;j<d.length;i+=3,j+=4){ d[j]=s[i]; d[j+1]=s[i+1]; d[j+2]=s[i+2]; d[j+3]=255; } }
    else if(o.kind===1){ const rowBytes=(o.width+7)>>3; for(let y=0;y<o.height;y++) for(let xx=0;xx<o.width;xx++){ const bit=(s[y*rowBytes+(xx>>3)]>>(7-(xx&7)))&1; const v=bit?255:0; const j=(y*o.width+xx)*4; d[j]=d[j+1]=d[j+2]=v; d[j+3]=255; } }
    else return null;
    x.putImageData(id,0,0);
  } else return null;
  const b=await new Promise(r=>c.toBlob(r,"image/png")); c.width=c.height=0;
  return b ? new Uint8Array(await b.arrayBuffer()) : null;
}

async function pdfToDocx(bytes,prog){
  const doc=await pdfjsLib.getDocument({data:new Uint8Array(bytes.slice(0)),isEvalSupported:false}).promise;
  const OPS=pdfjsLib.OPS; const blocks=[]; let sect=null; let scanned=0, textPages=0, imgCount=0;
  const fontCache={};
  for(let pn=1; pn<=doc.numPages; pn++){
    prog(`Sahifa ${pn} / ${doc.numPages}`);
    const page=await doc.getPage(pn); const vp=page.getViewport({scale:1});
    const Wp=vp.width, Hp=vp.height;
    if(!sect) sect={w:Wp,h:Hp,top:56.7,bottom:56.7,left:85,right:42.5};
    const {imgs}=await pageImages(page,OPS);
    const tc=await page.getTextContent({includeMarkedContent:false});
    const items=[];
    for(const it of tc.items){
      if(!it.str || !it.str.length) continue;
      const t=it.transform; if(Math.abs(t[1])>0.01*Math.abs(t[0]) || Math.abs(t[2])>0.01*Math.abs(t[3])) { if(Math.abs(t[0])<0.01) continue; }
      const size=Math.hypot(t[2],t[3])||Math.abs(t[3])||10;
      let fo=fontCache[it.fontName];
      if(!fo){ let name="",bold=false,ital=false; try{ const f=page.commonObjs.get(it.fontName); name=f&&f.name||""; bold=!!(f&&f.bold)||/bold|black|heavy|semibold|demi/i.test(name); ital=!!(f&&f.italic)||/italic|oblique/i.test(name); }catch(e){}
        const gen=tc.styles[it.fontName]&&tc.styles[it.fontName].fontFamily; fo=fontCache[it.fontName]={font:famName(name,gen),b:bold,i:ital}; }
      items.push({x:t[4], y:Hp-t[5], w:it.width, size, str:it.str, ...fo});
    }
    const chars=items.reduce((a,b)=>a+b.str.replace(/\s/g,"").length,0);
    const pageBreak = pn>1;
    if(chars<10){
      scanned++;
      prog(`Sahifa ${pn} / ${doc.numPages} · rasm`);
      const scale=150/72; const v2=page.getViewport({scale}); const c=document.createElement("canvas"); c.width=Math.ceil(v2.width); c.height=Math.ceil(v2.height);
      const cx=c.getContext("2d"); cx.fillStyle="#fff"; cx.fillRect(0,0,c.width,c.height);
      await page.render({canvasContext:cx,viewport:v2}).promise;
      const b=await new Promise(r=>c.toBlob(r,"image/jpeg",0.85)); c.width=c.height=0;
      const avW=sect.w-sect.left-sect.right, avH=sect.h-sect.top-sect.bottom-2; const k=Math.min(avW/Wp,avH/Hp);
      blocks.push({type:"img",data:new Uint8Array(await b.arrayBuffer()),ext:"jpeg",w:Wp*k,h:Hp*k,pageBreak,jc:"center"});
      page.cleanup(); continue;
    }
    textPages++;
    /* lines */
    items.sort((a,b)=>a.y-b.y || a.x-b.x);
    const lines=[];
    for(const it of items){
      let L=null;
      for(let k=lines.length-1;k>=0 && k>=lines.length-4;k--){ const l=lines[k]; if(Math.abs(l.y-it.y) < Math.max(l.size,it.size)*0.45){ L=l; break; } }
      if(!L){ L={y:it.y,size:it.size,items:[]}; lines.push(L); }
      L.items.push(it); if(it.size>L.size) L.size=it.size;
    }
    const PUAX=/[-]/g;
    for(const L of lines){
      L.items.sort((a,b)=>a.x-b.x);
      const segs=[]; let seg=null, prevEnd=null;
      for(const it of L.items){
        if(!/\S/.test(it.str)) continue;   /* spaces and tabs come from the gaps */
        let s=it.str.replace(PUAX,c=>PUA[c]||"•");
        const gap = prevEnd==null ? 0 : it.x-prevEnd;
        if(!seg || gap>Math.max(L.size*1.8,14)){ seg={x0:it.x,x1:it.x+it.w,runs:[]}; segs.push(seg); s=s.replace(/^\s+/,""); }
        else if(gap>L.size*0.08){ const last=seg.runs[seg.runs.length-1]; if(last && !/\s$/.test(last.text) && !/^\s/.test(s)) s=" "+s; }
        const hp=Math.max(2,Math.round(it.size*2));
        const last=seg.runs[seg.runs.length-1];
        if(last && last.font===it.font && last.b===it.b && last.i===it.i && last.hp===hp) last.text+=s; else if(s) seg.runs.push({text:s,font:it.font,b:it.b,i:it.i,hp});
        seg.x1=Math.max(seg.x1,it.x+it.w); prevEnd=it.x+it.w;
      }
      L.segs=segs.filter(g=>g.runs.length);
      if(!L.segs.length) L.segs=[{x0:L.items[0].x,x1:L.items[0].x+L.items[0].w,runs:[]}];
      L.runs=[]; L.segs.forEach((g,k)=>{ g.runs.forEach((r,j)=>L.runs.push(k>0&&j===0?{...r,text:"\t"+r.text}:{...r})); });
      L.x0=L.segs[0].x0; L.x1=Math.max(...L.segs.map(g=>g.x1)); L.text=L.runs.map(r=>r.text).join("");
    }
    /* margins of this page */
    const xs=lines.map(l=>l.x0), xe=lines.map(l=>l.x1);
    const left=Math.max(20,Math.min(...xs)), right=Math.min(Wp-20,Math.max(...xe));
    if(pn===1 || textPages===1){ sect.left=Math.max(28,Math.min(left,150)); sect.right=Math.max(28,Math.min(Wp-right,150)); sect.top=Math.max(28,Math.min(lines[0].y-lines[0].size,120)); }
    const textW=right-left, mid=(left+right)/2;
    /* tables: runs of lines split into columns that line up */
    const groups=[]; // {kind:"lines", lines} | {kind:"table", lines, cols}
    for(let i=0;i<lines.length;){
      if(lines[i].segs.length>=2){
        let j=i; const xsAll=[];
 while(j<lines.length && (j===i || lines[j].y-lines[j-1].y < lines[j].size*2.2) && (lines[j].segs.length>=2 || (j>i && lines[j].segs.length===1 && lines[j].y-lines[j-1].y < lines[j].size*1.6 && xsAll.some(x=>Math.abs(x-lines[j].segs[0].x0)<6)))){ lines[j].segs.forEach(g=>xsAll.push(g.x0)); j++; }
        if(j-i>=2){
          const cols=[]; for(const x of xsAll.sort((a,b)=>a-b)){ const c=cols[cols.length-1]; if(c && x-c.x<8){ c.n++; } else cols.push({x,n:1}); }
          const good=cols.filter(c=>c.n>=2);
          if(good.length>=2 && good.length<=12){ groups.push({kind:"table",lines:lines.slice(i,j),cols:good.map(c=>c.x)}); i=j; continue; }
        }
      }
      const g=groups[groups.length-1]; if(g && g.kind==="lines") g.lines.push(lines[i]); else groups.push({kind:"lines",lines:[lines[i]]});
      i++;
    }
    /* paragraphs */
    const isCent=l=>Math.abs((l.x0+l.x1)/2-mid)<Math.max(l.size,6) && l.x0>left+l.size*1.5;
    const paras=[];
    for(const g of groups){
      if(g.kind==="table"){ paras.push({table:true,g,top:g.lines[0].y-g.lines[0].size}); continue; }
      let P=null;
      for(let i=0;i<g.lines.length;i++){
        const L=g.lines[i], prev=g.lines[i-1];
        let join=false;
        if(P && prev && L.segs.length===1 && prev.segs.length===1){
          const pitch=L.y-prev.y; const sameSize=Math.abs(L.size-prev.size)<=Math.max(0.6,prev.size*0.12);
          const pitchOk=pitch>0 && pitch < prev.size*1.75 && (!P.pitch || Math.abs(pitch-P.pitch)<prev.size*0.35);
          const prevFull=prev.x1 >= right - Math.max(prev.size*4,textW*0.12);
          const ref=P.lines[P.lines.length>1?1:0].x0;
          const leftOk=Math.abs(L.x0-ref) < prev.size*1.2 || (P.lines.length===1 && L.x0 < prev.x0 && L.x0 >= left-1);
          join = sameSize && pitchOk && ((prevFull && leftOk && !isCent(L)) || (isCent(L) && isCent(prev) && P.lines.every(isCent)));
          if(join && !P.pitch) P.pitch=pitch;
        }
        if(join) P.lines.push(L); else { P={lines:[L],top:L.y-L.size,pitch:null}; paras.push(P); }
      }
    }
    for(const P of paras){ if(P.table) continue;
      const n=P.lines.length, L0=P.lines[0], sz=L0.size;
      if(P.lines.every(isCent)) P.jc="center";
      else if(n===1 && L0.x0>left+sz*2 && L0.x1>right-sz*0.8) P.jc="right";
      else if(n>1 && P.lines.slice(0,-1).every(l=>l.x1>right-sz*1.5)) P.jc="both";
    }
    /* images on this page, in reading order with paragraphs */
    const pimgs=[];
    for(const im of imgs){
      const w=im.x1-im.x0, h=im.y1-im.y0; if(w<16||h<16) continue;
      if(w*h > Wp*Hp*0.7) continue;
      const o=await objGet(page.objs,im.id); const data=await imgToPng(o); if(!data) continue;
      imgCount++;
      pimgs.push({type:"img",data,ext:"png",w:Math.min(w,sect.w-sect.left-sect.right),h:h*Math.min(1,(sect.w-sect.left-sect.right)/w),y:Hp-im.y1,ind:Math.max(0,im.x0-sect.left)});
    }
    const seq=[...paras.map(p=>({kind:"p",y:p.top,p})),...pimgs.map(m=>({kind:"img",y:m.y,m}))].sort((a,b)=>a.y-b.y);
    let prevBottom=null, first=true;
    for(const s of seq){
      if(s.kind==="img"){ const m=s.m; m.before=prevBottom==null?0:Math.max(0,m.y-prevBottom); if(first){ m.pageBreak=pageBreak; first=false; } prevBottom=m.y+m.h; blocks.push(m); continue; }
      const p=s.p;
      if(p.table){
        const {lines:TL,cols}=p.g; const rows=[];
        const colOf=x=>{ let k=0; for(let c=0;c<cols.length;c++) if(x>=cols[c]-8) k=c; return k; };
        TL.forEach((L,k)=>{
          const cells=cols.map(()=>[]); const ends=cols.map(()=>null);
          for(const it of L.items){
            if(!/\S/.test(it.str)) continue;
            const c=colOf(it.x), cell=cells[c], hp=Math.max(2,Math.round(it.size*2));
            let t=it.str.replace(PUAX,ch=>PUA[ch]||"•");
            if(ends[c]!=null && it.x-ends[c]>it.size*0.08 && cell.length && !/\s$/.test(cell[cell.length-1].text) && !/^\s/.test(t)) t=" "+t;
            const last=cell[cell.length-1];
            if(last && last.font===it.font && last.b===it.b && last.i===it.i && last.hp===hp) last.text+=t; else cell.push({text:t,font:it.font,b:it.b,i:it.i,hp});
            ends[c]=it.x+it.w;
          }
          cells.forEach(c=>{ if(c.length) c[0].text=c[0].text.replace(/^\s+/,""); });
          const prevL=TL[k-1], filled=cells.filter(c=>c.length).length;
          if(rows.length && prevL && filled<=Math.max(1,cols.length/2-1) && L.y-prevL.y < L.size*1.6){
            const pr=rows[rows.length-1]; cells.forEach((c,ci)=>{ if(c.length){ const t=pr[ci]; if(t.length){ const last=t[t.length-1]; last.text+=" "; } t.push(...c.map(r=>({...r}))); } });
          } else rows.push(cells);
        });
        const maxX=Math.max(...TL.map(l=>l.x1));
        const widths=cols.map((x,c)=>Math.max(20,(c+1<cols.length?cols[c+1]:maxX+14)-x));
        const scale=Math.min(1,(sect.w-sect.left-sect.right)/widths.reduce((a,b)=>a+b,0));
        if(first && pageBreak) blocks.push({type:"p",runs:[],pageBreak:true});
        first=false;
        blocks.push({type:"table",widths:widths.map(w=>w*scale),rows:rows.map(r=>r.map(c=>[{type:"p",runs:c}]))});
        prevBottom=TL[TL.length-1].y+TL[TL.length-1].size*0.25;
        continue;
      }
      const L0=p.lines[0];
      const runs=[];
      p.lines.forEach((L,k)=>{
        L.runs.forEach((r,j)=>{
          let t=r.text; if(j===0 && k>0){ const lastRun=runs[runs.length-1]; if(lastRun && /[A-Za-zА-Яа-яЎўҚқҒғҲҳʻ‘’']-$/.test(lastRun.text) && /^[a-zа-яўқғҳ]/.test(t)) lastRun.text=lastRun.text.slice(0,-1); else if(lastRun && !/\s$/.test(lastRun.text)) t=" "+t; }
          const last=runs[runs.length-1];
          if(last && last.font===r.font && last.b===r.b && last.i===r.i && last.hp===r.hp) last.text+=t; else runs.push({...r,text:t});
        });
      });
      const size=L0.size; const pitch=p.pitch||size*1.15;
      const lineRatio = p.lines.length>1 ? Math.min(2.5,Math.max(1,pitch/(size*1.15))) : 1;
      const b={type:"p",runs,before:prevBottom==null? 0 : Math.max(0,(L0.y-size)-prevBottom-size*0.15),line:240*lineRatio};
      if(p.jc==="center"||p.jc==="right") b.jc=p.jc;
      else {
        const minX=Math.min(...p.lines.slice(p.lines.length>1?1:0).map(l=>l.x0));
        b.ind=Math.max(0,minX-sect.left); b.first=Math.round(L0.x0-minX);
        if(p.jc==="both") b.jc="both";
        if(p.lines.length===1 && L0.segs.length>1){ b.ind=Math.max(0,L0.x0-sect.left); b.first=0; const lastSeg=L0.segs[L0.segs.length-1];
          b.tabs=L0.segs.slice(1).map(g=>g===lastSeg && g.x1>right-size ? {val:"right",pos:g.x1-sect.left} : {val:"left",pos:g.x0-sect.left}); }
      }
      if(first){ b.pageBreak=pageBreak; b.before=0; first=false; }
      prevBottom=p.lines[p.lines.length-1].y+size*0.25;
      blocks.push(b);
    }
    page.cleanup();
    await tick();
  }
  await doc.destroy();
  if(!blocks.length) throw new Error("PDF da matn topilmadi.");
  prog("Word hujjat yig'ilmoqda…");
  sect.bottom=Math.max(28,Math.min(sect.top,90));
  const out=await buildDocx(blocks,sect);
  return {bytes:out,scanned,textPages,images:imgCount};
}

/* ---------- PDF password (qpdf) ---------- */
let qpdfFactory=null;
async function qpdf(args,input){
  if(!qpdfFactory){ await loadScript("vendor/qpdf.js"); qpdfFactory=window.Module; try{ delete window.Module; }catch(e){ window.Module=undefined; } }
  const log=[]; let code=0, mod;
  const ce=console.error, cl=console.log, cw=console.warn;
  console.error=console.log=console.warn=(...a)=>log.push(a.join(" "));   /* qpdf.js binds the console when it starts */
  try{
    mod=await qpdfFactory({locateFile:()=>"vendor/qpdf.wasm",noInitialRun:true,print:s=>log.push(s),printErr:s=>log.push(s)});
    mod.FS.writeFile("/in.pdf",new Uint8Array(input));
    try{ code=mod.callMain([...args.map(a=>a==="IN"?"/in.pdf":a==="OUT"?"/out.pdf":a)]); }
    catch(e){ if(e && typeof e.status==="number") code=e.status; else { log.push(String(e&&e.message||e)); code=2; } }
  } finally{ console.error=ce; console.log=cl; console.warn=cw; }
  let out=null; try{ out=mod.FS.readFile("/out.pdf"); }catch(e){}
  return {code,out,log:log.join("\n")};
}
async function protect(bytes,pw,restrict){
  const owner=Array.from(crypto.getRandomValues(new Uint8Array(18)),b=>b.toString(16).padStart(2,"0")).join("");
  const args=["--encrypt",pw,owner,"256",...(restrict?["--print=none","--modify=none","--extract=n","--annotate=n","--form=n","--assemble=n"]:[]),"--","IN","OUT"];
  const r=await qpdf(args,bytes);
  if(!r.out || r.code===2) throw new Error("Parol qo'yib bo'lmadi."+(r.log?" ("+r.log.split("\n").pop().slice(0,160)+")":""));
  return r.out;
}
async function unprotect(bytes,pw){
  const r=await qpdf(["--password="+pw,"--decrypt","IN","OUT"],bytes);
  if(/invalid password/i.test(r.log) || (!r.out && await isEncrypted(bytes))) { const e=new Error(pw?"Parol noto'g'ri.":"Bu faylni ochish uchun parol kerak. Parolni kiriting."); e.code="pw"; throw e; }
  if(!r.out || r.code===2) throw new Error("Parolni olib tashlab bo'lmadi."+(r.log?" ("+r.log.split("\n").pop().slice(0,160)+")":""));
  return r.out;
}
async function isEncrypted(bytes){
  const r=await qpdf(["--is-encrypted","IN"],bytes); return r.code===0;
}

/* ---------- samples ---------- */
async function sampleDocx(t){
  const P=(text,o={})=>({type:"p",runs:[{text,font:o.font||"Times New Roman",b:!!o.b,i:!!o.i,hp:o.hp||28}],jc:o.jc,before:o.before||0,after:o.after==null?6:o.after,ind:o.ind,first:o.first,numId:o.numId,line:o.line||276,rtab:o.rtab});
  const blocks=[
    P(t.org,{b:true,jc:"center",hp:28,after:0}),
    P(t.city+"\t"+t.date,{after:18,rtab:467.7}),
    P(t.title,{b:true,jc:"center",hp:32,after:12}),
    P(t.p1,{jc:"both",first:35.4}),
    P(t.p2,{jc:"both",first:35.4}),
    P(t.l1,{numId:1,ind:35.4,first:-17.7,after:0}),P(t.l2,{numId:1,ind:35.4,first:-17.7,after:0}),P(t.l3,{numId:1,ind:35.4,first:-17.7}),
    {type:"table",widths:[40,250,90,90],rows:t.rows.map((r,i)=>r.map(c=>[{type:"p",runs:[{text:c,font:"Times New Roman",b:i===0,hp:24}],jc:i===0?"center":undefined}]))},
    P("",{}),
    P(t.sign,{b:true,before:12,rtab:467.7})
  ];
  const numbering=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="708" w:hanging="354"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`;
  return buildDocx(blocks,{w:595.3,h:841.9,top:56.7,bottom:56.7,left:85.05,right:42.55},{numbering,font:"Times New Roman",hp:28});
}
async function sampleXlsx(t){
  await needXlsx(); const X=window.XLSX;
  const ws=X.utils.aoa_to_sheet(t.rows);
  ws["!cols"]=[{wch:5},{wch:34},{wch:12},{wch:14},{wch:16}];
  ws["!merges"]=[];
  const wb=X.utils.book_new(); X.utils.book_append_sheet(wb,ws,t.sheet);
  return X.write(wb,{type:"array",bookType:"xlsx"});
}

/* A small 3-slide PowerPoint file for the "Namuna" button. t: {ps,psub,ph,pb (lines),pt,rows,pnote} */
async function samplePptx(t){
  const NS='xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
  const X='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  const IN=914400, W=12192000, H=6858000, R="http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
  const fill=c=>c?`<a:solidFill><a:srgbClr val="${c}"/></a:solidFill>`:"<a:noFill/>";
  const run=(text,o)=>`<a:r><a:rPr lang="${o.lang||"uz-Latn-UZ"}" sz="${Math.round(o.sz*100)}" b="${o.b?1:0}" dirty="0">${fill(o.color||"262626")}<a:latin typeface="Calibri"/><a:cs typeface="Calibri"/></a:rPr><a:t>${xesc(text)}</a:t></a:r>`;
  const para=(text,o={})=>`<a:p><a:pPr algn="${o.algn||"l"}"${o.bullet?' marL="457200" indent="-342900"':""}>${o.after?`<a:spcAft><a:spcPts val="${o.after*100}"/></a:spcAft>`:""}${o.bullet?`<a:buClr><a:srgbClr val="${o.bullet}"/></a:buClr><a:buFont typeface="Arial"/><a:buChar char="•"/>`:"<a:buNone/>"}</a:pPr>${run(text,o)}</a:p>`;
  let id=1;
  const sp=(x,y,w,h,o)=>`<p:sp><p:nvSpPr><p:cNvPr id="${++id}" name="Shape ${id}"/><p:cNvSpPr${o.tx?' txBox="1"':""}/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm${o.rot?` rot="${o.rot*60000}"`:""}><a:off x="${Math.round(x*IN)}" y="${Math.round(y*IN)}"/><a:ext cx="${Math.round(w*IN)}" cy="${Math.round(h*IN)}"/></a:xfrm><a:prstGeom prst="${o.geom||"rect"}"><a:avLst/></a:prstGeom>${fill(o.fill)}<a:ln${o.line?' w="19050"':""}>${fill(o.line)}</a:ln></p:spPr><p:txBody><a:bodyPr wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720" anchor="${o.anchor||"t"}"><a:noAutofit/></a:bodyPr><a:lstStyle/>${o.paras||"<a:p><a:endParaRPr/></a:p>"}</p:txBody></p:sp>`;
  const slide=(body,bg)=>X+`<p:sld ${NS}><p:cSld>${bg?`<p:bg><p:bgPr>${fill(bg)}<a:effectLst/></p:bgPr></p:bg>`:""}<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${body}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;
  const blue="1F4E79", accent="E8703A", light="DCE6F2";
  const lines=String(t.pb).split("\n");
  const s1=slide(
    sp(0,2.3,13.333,0.08,{fill:accent})+
    sp(1,2.6,11.333,1.4,{tx:1,anchor:"ctr",paras:para(t.ps,{sz:48,b:1,color:"FFFFFF",algn:"ctr"})})+
    sp(1,4.0,11.333,0.8,{tx:1,anchor:"t",paras:para(t.psub,{sz:24,color:"BDD7EE",algn:"ctr"})}),blue);
  const s2=slide(
    sp(0.7,0.5,12,1,{tx:1,anchor:"ctr",paras:para(t.ph,{sz:36,b:1,color:blue})})+
    sp(0.7,0.5+1.05,1.6,0.06,{fill:accent})+
    sp(0.9,1.9,6.6,4.2,{tx:1,paras:lines.map(l=>para(l,{sz:26,bullet:accent,after:12})).join("")})+
    sp(8.3,1.9,4.2,2.4,{geom:"roundRect",fill:accent,anchor:"ctr",paras:para("PDF",{sz:54,b:1,color:"FFFFFF",algn:"ctr"})})+
    sp(9.4,4.6,2.0,1.7,{geom:"ellipse",fill:light,line:blue,anchor:"ctr"}));
  const rows=t.rows, cw=[1.0,5.2,2.2,2.6], rh=0.6;
  const tc=(text,hdr,i,j)=>`<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>${para(text,{sz:20,b:hdr,color:hdr?"FFFFFF":"262626",algn:j===0||j>=2?"ctr":"l"})}</a:txBody><a:tcPr anchor="ctr">${["L","R","T","B"].map(k=>`<a:ln${k} w="12700">${fill("BFBFBF")}</a:ln${k}>`).join("")}${fill(hdr?blue:i%2?"FFFFFF":"F2F6FB")}</a:tcPr></a:tc>`;
  const tbl=`<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${++id}" name="Table ${id}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${Math.round(1.1*IN)}" y="${Math.round(1.9*IN)}"/><a:ext cx="${Math.round(cw.reduce((a,b)=>a+b,0)*IN)}" cy="${Math.round(rows.length*rh*IN)}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1"/><a:tblGrid>${cw.map(w=>`<a:gridCol w="${Math.round(w*IN)}"/>`).join("")}</a:tblGrid>${rows.map((r,i)=>`<a:tr h="${Math.round(rh*IN)}">${r.map((c,j)=>tc(String(c),i===0,i,j)).join("")}</a:tr>`).join("")}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
  const s3=slide(
    sp(0.7,0.5,12,1,{tx:1,anchor:"ctr",paras:para(t.pt,{sz:36,b:1,color:blue})})+
    sp(0.7,0.5+1.05,1.6,0.06,{fill:accent})+tbl+
    sp(1.1,1.9+rows.length*rh+0.4,11,0.6,{tx:1,paras:para(t.pnote,{sz:18,color:"7F7F7F"})}));
  const slides=[s1,s2,s3];
  const clr=[["dk1","000000"],["lt1","FFFFFF"],["dk2","1F4E79"],["lt2","E7E6E6"],["accent1","4472C4"],["accent2","ED7D31"],["accent3","A5A5A5"],["accent4","FFC000"],["accent5","5B9BD5"],["accent6","70AD47"],["hlink","0563C1"],["folHlink","954F72"]];
  const theme=X+`<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="NPDF"><a:themeElements><a:clrScheme name="NPDF">${clr.map(([k,v])=>`<a:${k}><a:srgbClr val="${v}"/></a:${k}>`).join("")}</a:clrScheme><a:fontScheme name="NPDF"><a:majorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme><a:fmtScheme name="NPDF"><a:fillStyleLst>${'<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'.repeat(3)}</a:fillStyleLst><a:lnStyleLst>${[6350,12700,19050].map(w=>`<a:ln w="${w}"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>`).join("")}</a:lnStyleLst><a:effectStyleLst>${'<a:effectStyle><a:effectLst/></a:effectStyle>'.repeat(3)}</a:effectStyleLst><a:bgFillStyleLst>${'<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'.repeat(3)}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`;
  const empty='<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree>';
  const master=X+`<p:sldMaster ${NS}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>${empty}</p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>`;
  const layout=X+`<p:sldLayout ${NS} type="blank" preserve="1"><p:cSld name="Blank">${empty}</p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`;
  const rels=list=>X+`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([id,type,target])=>`<Relationship Id="${id}" Type="${R}${type}" Target="${target}"/>`).join("")}</Relationships>`;
  const zip=new JSZip();
  zip.file("[Content_Types].xml",X+`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/><Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/><Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>${slides.map((_,i)=>`<Override PartName="/ppt/slides/slide${i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`).join("")}</Types>`);
  zip.file("_rels/.rels",rels([["rId1","officeDocument","ppt/presentation.xml"]]));
  zip.file("ppt/presentation.xml",X+`<p:presentation ${NS} saveSubsetFonts="1"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst>${slides.map((_,i)=>`<p:sldId id="${256+i}" r:id="rId${i+3}"/>`).join("")}</p:sldIdLst><p:sldSz cx="${W}" cy="${H}"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`);
  zip.file("ppt/_rels/presentation.xml.rels",rels([["rId1","slideMaster","slideMasters/slideMaster1.xml"],["rId2","theme","theme/theme1.xml"],...slides.map((_,i)=>[`rId${i+3}`,"slide",`slides/slide${i+1}.xml`])]));
  zip.file("ppt/slideMasters/slideMaster1.xml",master);
  zip.file("ppt/slideMasters/_rels/slideMaster1.xml.rels",rels([["rId1","slideLayout","../slideLayouts/slideLayout1.xml"],["rId2","theme","../theme/theme1.xml"]]));
  zip.file("ppt/slideLayouts/slideLayout1.xml",layout);
  zip.file("ppt/slideLayouts/_rels/slideLayout1.xml.rels",rels([["rId1","slideMaster","../slideMasters/slideMaster1.xml"]]));
  zip.file("ppt/theme/theme1.xml",theme);
  slides.forEach((x,i)=>{ zip.file(`ppt/slides/slide${i+1}.xml`,x); zip.file(`ppt/slides/_rels/slide${i+1}.xml.rels`,rels([["rId1","slideLayout","../slideLayouts/slideLayout1.xml"]])); });
  return zip.generateAsync({type:"uint8array",compression:"DEFLATE"});
}

window.NPDF_OFFICE={qpdf,docxToPdf,xlsxToPdf,pptxToPdf,pdfToDocx,protect,unprotect,isEncrypted,sampleDocx,sampleXlsx,samplePptx,buildDocx};
})();
