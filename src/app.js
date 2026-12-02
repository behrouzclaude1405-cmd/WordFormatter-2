'use strict';
/* ===================== تنظیمات قالب ===================== */
const DEFAULT_FMT={font:'Tahoma',titleSz:14,subSz:8.5,fq:9.5,fn:10.5,footSz:7.5,
  NAVY:'1F395F',TEAL:'0D7B85',GRAY:'6B7180',BOX:'DDF0F1',ANS:'F6FBFB',mT:21,mB:34,mL:25,mR:25,gap:52.7};
const FMT_LABELS={font:'فونت',titleSz:'اندازه عنوان درس',subSz:'اندازه زیرعنوان',fq:'اندازه متن پرسش/پاسخ',fn:'اندازه شماره پرسش',footSz:'اندازه پاورقی',
  NAVY:'رنگ متن پرسش و عنوان',TEAL:'رنگ شماره و «پاسخ:»',GRAY:'رنگ پاورقی',BOX:'رنگ کادر عنوان',ANS:'رنگ کادر پاسخ',
  mT:'حاشیه بالا (pt)',mB:'حاشیه پایین (pt)',mL:'حاشیه چپ (pt)',mR:'حاشیه راست (pt)',gap:'فاصله دو ستون (pt)'};
const CFG = { LF:1.36, pageW:16838/20, pageH:11906/20 };
function applyFormat(f){
  const F=Object.assign({},DEFAULT_FMT,f||{});
  Object.assign(CFG,F);
  CFG.topM=F.mT; CFG.botM=F.mB;
  CFG.colWpt=(CFG.pageW-F.mL-F.mR-F.gap)/2;
  CFG.LEVELS=[ {before:66,fq:F.fq,fn:F.fn}, {before:40,fq:F.fq,fn:F.fn}, {before:20,fq:F.fq,fn:F.fn}, {before:20,fq:F.fq-.5,fn:F.fn-.5}, {before:10,fq:F.fq-1,fn:F.fn-1} ];
}
applyFormat();
const ZW='\u200c';
const FA_DIG='۰۱۲۳۴۵۶۷۸۹';
const fa = s => String(s).replace(/[0-9]/g,d=>FA_DIG[+d]);
const en = s => String(s).replace(/[۰-۹]/g,d=>'۰۱۲۳۴۵۶۷۸۹'.indexOf(d));
const esc = s => String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');

/* ===================== خواندن فایل Word ===================== */
async function readDocxText(file){
  const zip = await JSZip.loadAsync(await file.arrayBuffer());
  const f = zip.file('word/document.xml');
  if(!f) throw new Error('این فایل Word معتبر نیست.');
  const xml = await f.async('string');
  const doc = new DOMParser().parseFromString(xml,'application/xml');
  const W='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const ps = doc.getElementsByTagNameNS(W,'p'), out=[];
  for(const p of ps){
    let t='';
    const walk = n => {
      for(const c of n.childNodes){
        if(c.nodeType!==1) continue;
        const ln=c.localName;
        if(ln==='t') t+=c.textContent;
        else if(ln==='br'||ln==='cr') t+='\n';
        else if(ln==='tab') t+='\t';
        else if(ln==='noBreakHyphen') t+='-';
        else if(ln==='drawing'||ln==='pict'||ln==='object'||ln==='instrText') {}
        else walk(c);
      }
    };
    walk(p); out.push(t);
  }
  return out.join('\n');
}

/* ===================== پاک‌سازی و اصلاح متن ===================== */
function norm(s){
  s=s.replace(/ي/g,'ی').replace(/ك/g,'ک').replace(/\s+/g,' ');
  const AR='\\u0600-\\u06FF';
  s=s.replace(/([۰-۹0-9])(?=[آ-ی])/g,'$1 ');
  s=s.replace(new RegExp(`(?<![${AR}\\u200c])(ن?می) (?=[${AR}])`,'g'),(m,a)=>a+ZW);
  s=s.replace(new RegExp(`(?<![${AR}\\u200c])(ن?می)(?=(?:کرد|کن|گوی|خوان|شو|رو|ده|توان|دان|باش|آی|ریز|گذار|گیر|فرما|بین|آموز|خواه|آور|ماند|گذر|پرد|افت|رس|ساز|پوش|ترس|گ)[${AR}]*)`,'g'),(m,a)=>a+ZW);
  s=s.replace(new RegExp(`(?<=[${AR}]) (ها|های|هایی|ترین)(?![${AR}])`,'g'),(m,a)=>ZW+a);
  s=s.replace(new RegExp(`(?<=[${AR}]) تر(?![${AR}])`,'g'),ZW+'تر');
  s=s.replace(new RegExp(`(?<=[${AR}]) ی(?=\\s|$)`,'g'),ZW+'ی');
  s=s.replace(/ ،/g,'،').replace(/ \./g,'.').replace(/ ؟/g,'؟').replace(/ :/g,':');
  s=s.replace(/،(?=[^\s])/g,'، ');
  s=s.replace(/\u200c\u200c/g,ZW).replace(/داشتبرخلاف/g,'داشت. برخلاف').replace(/ امد\./g,' آمد.');
  return s.trim();
}

/* ===================== تشخیص درس‌ها و پرسش‌ها ===================== */
const ORD={'اول':1,'نخست':1,'دوم':2,'سوم':3,'چهارم':4,'پنجم':5,'ششم':6,'هفتم':7,'هشتم':8,'نهم':9,'دهم':10,'یازدهم':11,'دوازدهم':12,'سیزدهم':13,'چهاردهم':14,'پانزدهم':15,'شانزدهم':16,'هفدهم':17,'هجدهم':18,'نوزدهم':19,'بیستم':20};
const GRADES=['اول','دوم','سوم','چهارم','پنجم','ششم'];
const BOOKS=[['هدیه','هدیه‌های آسمان'],['علوم','علوم'],['مطالعات','مطالعات اجتماعی'],['ریاضی','ریاضی'],['فارسی','فارسی'],['قرآن','قرآن'],['نگارش','نگارش'],['کار و فناوری','کار و فناوری']];

function detectBook(text){
  let b=''; for(const [k,v] of BOOKS) if(text.includes(k)){b=v;break;}
  let g=''; const m=text.match(/(?:^|\s)(اول|دوم|سوم|چهارم|پنجم|ششم)(?:\s|$|ابتدایی)/); if(m) g=m[1];
  return (b+(g?' '+g:'')).trim();
}
const ORDRE=Object.keys(ORD).sort((x,y)=>y.length-x.length).join('|');
function detectLessonNum(text){
  let m=text.match(/درس\s*([0-9۰-۹]+)/); if(m) return en(m[1]);
  m=text.match(new RegExp('درس\\s*('+ORDRE+')(?![\\u0600-\\u06FF])')); if(m) return String(ORD[m[1]]);
  return '';
}
function cleanTitle(t){
  t=t.replace(/^[\s:\-–،]+/,'').replace(/^\(\s*(?=[^)]*$)/,'').trim(); while(t.endsWith(')')&&(t.match(/\(/g)||[]).length<(t.match(/\)/g)||[]).length) t=t.slice(0,-1).trim();
  t=t.replace(/(اول|دوم|سوم|چهارم|پنجم|ششم)\s*ابتدایی\s*$/,'').trim();
  return t;
}

function parseSource(rawText){
  let T=rawText.replace(/[\u200e\u200f]/g,'').replace(/\xa0/g,' ').replace(/\ufffc/g,'');
  // «درس ۱۳۱- ...» (شماره‌ی درس و پرسش ۱ چسبیده)
  T=T.replace(/(درس\s*[0-9۰-۹]{2})([0-9۰-۹])\s*-\s*/g,'$1\n$2- ');
  // پرسش ۱ که در همان خط عنوان آمده را به خط جدا ببر
  T=T.replace(/^سوالات[^\n]*$/gm,ln=>{
    if(/(پاسخ|جواب)\s*:/.test(ln)) ln=ln.replace(/(?<![0-9۰-۹])([۱1])\s*-\s*/,(m,d)=>'\n'+d+'- ');
    return ln;
  });
  const markRe=/(?:^|\n)(?:صفحه اصلی\nدانلود برنامه\nگزارش مشکل\nدرباره ما\n)?[ \t]*سوال و جواب درس([^\n]*)\n([^\n]*)\n/g;
  const marks=[...T.matchAll(markRe)];
  const lessons=[];
  if(marks.length){
    marks.forEach((m,i)=>{
      const start=m.index+m[0].length, end=i+1<marks.length?marks[i+1].index:T.length;
      lessons.push({marker:m[1],header:m[2],body:T.slice(start,end)});
    });
  } else lessons.push({marker:'',header:'',body:T});
  return lessons.map(L=>buildLesson(L));
}

function buildLesson(L){
  let book=detectBook(L.header)||detectBook(L.marker)||'';
  let num=detectLessonNum(L.header)||detectLessonNum(L.marker);
  const GL='(?:[0-9۰-۹]+\\s*-\\s*)';
  let title='';
  const hi=L.header.indexOf('درس');
  if(hi>=0){
    let after=L.header.slice(hi).replace(new RegExp('^درس\\s*(?:[0-9۰-۹]+|(?:'+ORDRE+')(?![\\u0600-\\u06FF]))\\s*'),'');
    let m=after.match(/^\(\s*(.*?)\s*\)(?=\s*[0-9۰-۹]+\s*-|\s*$|\s*\/)/);
    if(m) title=m[1];
    else if(/^[:\-–]/.test(after)){
      title=after.replace(/^[\s:\-–]+/,'').replace(/\s*\/.*$/,'').replace(new RegExp('\\s*'+GL+'.*$'),'');
    }
  }
  title=cleanTitle(title);
  if(!title){
    let t=L.marker.replace(new RegExp('(?:^|\\s)(?:'+ORDRE+')(?![\\u0600-\\u06FF])','g'),' ')
      .replace(/هدیه[\s‌]*های[\s‌]*آسمان|مطالعات[\s‌]*اجتماعی|مطالعات|علوم|ریاضی|فارسی|قرآن|کلاس|ابتدایی|(?:اول|دوم|سوم|چهارم|پنجم|ششم)(?![\u0600-\u06FF])/g,' ')
      .replace(/\s+/g,' ').trim();
    title=cleanTitle(t);
  }
  title=norm(title);
  const items=parseItems(L.body);
  return {book,num,title,items,label:num?('درس '+fa(num)):'درس'};
}

function parseItems(body){
  body=body.replace(/ردیف\s*نام استان[\s\S]*$/,'');
  const re=/^[ \t]*([0-9۰-۹]+)[ \t]*[-–]?[ \t]*(?=\S)/gm;
  const ms=[...body.matchAll(re)], items=[];
  ms.forEach((m,i)=>{
    const s=m.index+m[0].length, e=i+1<ms.length?ms[i+1].index:body.length;
    const seg=body.slice(s,e).trim();
    const k=seg.search(/(?:پاسخ|جواب)\s*:/);
    let q,a;
    if(k>=0){ q=seg.slice(0,k); a=seg.slice(k).replace(/^(?:پاسخ|جواب)\s*:/,''); } else {q=seg;a=null;}
    items.push({num:en(m[1]),rawNum:m[1],q:norm(q),a:a===null?null:a,bl:null,note:''});
  });
  items.forEach(it=>{
    let a=it.a;
    if(a!==null){
      const segs=a.split(/\s*–\s*/);
      if(segs.length>=3||(segs.length===2&&segs[0].trim()==='')){
        it.a=norm(segs[0]); it.bl=segs.slice(1).map(x=>norm(x)).filter(x=>x).map(x=>x.replace(/\.+$/,'')+'.');
      } else it.a=norm(a.replace(/\. –/g,'.')).replace(/ – /g,' ـ ');
    } else {
      if(/…/.test(it.q)&&!/؟\s*$/.test(it.q)){
        const found=[...it.q.matchAll(/…\s*(.+?)\s*…/g)].map(x=>x[1].trim());
        if(found.length){ it.q=it.q.replace(/…\s*.+?\s*…/g,'…………'); it.a=found.join(' ـ '); it.note='جای‌خالی'; }
      } else if(it.q.includes('؟')&&!it.q.endsWith('؟')){
        const k=it.q.indexOf('؟')+1; it.a=it.q.slice(k).trim(); it.q=it.q.slice(0,k); it.note='پاسخ چسبیده به پرسش';
      } else it.note='بدون پاسخ';
    }
  });
  // شماره‌گذاری: ترتیب‌دار کردن / شماره‌گذاری مجدد
  const nums=items.map(i=>+i.num), n=items.length;
  const seq=nums.every((x,i)=>x===i+1);
  if(!seq){
    const sorted=[...nums].sort((a,b)=>a-b);
    const perm=new Set(nums).size===n && sorted.every((x,i)=>x===sorted[0]+i);
    if(perm){ items.sort((a,b)=>a.num-b.num); }
    items.forEach((it,i)=>{ if(+it.num!==i+(perm?+items[0].num:1)||!perm) it.note=(it.note?it.note+'، ':'')+'شماره اصلاح شد'; });
    if(!perm||+items[0].num!==1) items.forEach((it,i)=>it.num=String(i+1));
  }
  items.forEach(it=>it.num=fa(it.num));
  return items;
}

/* ===================== اندازه‌گیری و چیدمان ===================== */
const _cv=document.createElement('canvas').getContext('2d');
const _cache=new Map();
function wordW(w,size,bold){
  const key=CFG.font+'|'+w+'|'+size+'|'+bold;
  let v=_cache.get(key); if(v!==undefined) return v;
  _cv.font=(bold?'bold ':'')+size+'px "'+CFG.font+'", Tahoma, "Segoe UI", "DejaVu Sans", Arial, sans-serif';
  v=_cv.measureText(w).width; _cache.set(key,v); return v;
}
function paraH(segs,width,beforePt,opts={}){
  // segs: [{t,size,bold}] ؛ شکستن خط حریصانه
  const words=[]; 
  segs.forEach(s=>{ const parts=s.t.split(/( )/); parts.forEach(p=>{ if(p==='') return; words.push({t:p,size:s.size,bold:s.bold}); }); });
  let lines=1, x=0, maxS=segs.length?segs[0].size:9.5, lineMax=[maxS];
  let curMax=0;
  for(const w of words){
    const ww=wordW(w.t,w.size,w.bold);
    const isSp=w.t===' ';
    if(!isSp && x+ww>width && x>0){ lineMax[lineMax.length-1]=curMax||w.size; lines++; lineMax.push(0); x=0; curMax=0; }
    if(isSp && x===0) continue;
    x+=ww; curMax=Math.max(curMax,w.size);
  }
  lineMax[lineMax.length-1]=curMax||maxS;
  let h=beforePt; lineMax.forEach(sz=>h+=sz*CFG.LF);
  return h;
}
function itemH(it,lv){
  const W=CFG.colWpt, L=CFG.LEVELS[lv];
  let h=paraH([{t:it.num+'ـ',size:L.fn,bold:true},{t:' '+it.q,size:L.fq,bold:true}],W,L.before/20);
  if(it.a===null&&!it.bl) return h;
  const segs=[{t:'پاسخ:',size:L.fq,bold:true}]; if(it.a) segs.push({t:' '+it.a,size:L.fq,bold:false});
  h+=paraH(segs,W,0);
  if(it.bl) it.bl.forEach(b=>{ h+=paraH([{t:'• '+b,size:L.fq,bold:false}],W-18,0); });
  return h;
}
function bannerH(sub,title){
  const W=CFG.colWpt-6-8;
  return 2+CFG.subSz*CFG.LF + paraH([{t:title,size:CFG.titleSz,bold:true}],W,0) + 2 + 5 + 2;
}
function planLesson(les,lv,cap){
  const cols=[]; let cur={items:[],used:bannerH(les.sub,les.titleFull),banner:true};
  les.items.forEach(it=>{
    const h=itemH(it,lv);
    if(cur.items.length>0 && cur.used+h>cap){ cols.push(cur); cur={items:[],used:0,banner:false}; }
    cur.items.push(it); cur.used+=h;
  });
  cols.push(cur); return cols;
}
function planAll(lessons,opts){
  const cap=(CFG.pageH-CFG.topM-CFG.botM)*(1-opts.slack/100);
  lessons.forEach(les=>{
    les.titleFull=(les.label+(les.title?': '+les.title:''));
    let lv=0, cols=planLesson(les,0,cap);
    const tail=c=>c[c.length-1].items.length;
    if(opts.compress && cols.length>1 && tail(cols)<=opts.orphan){
      const base=cols.length;
      let best=null;
      for(let L=1;L<CFG.LEVELS.length;L++){
        const c2=planLesson(les,L,cap);
        if(c2.length<base){
          if(c2.length===1||tail(c2)>opts.orphan){ best={L,c2}; break; }
          if(!best) best={L,c2};
        }
      }
      if(best){ lv=best.L; cols=best.c2; }
    }
    les.level=lv; les.cols=cols;
  });
  // ستون‌ها و برگه‌ها
  const flat=[]; lessons.forEach((les,li)=>les.cols.forEach((c,ci)=>flat.push({les,li,ci,col:c})));
  const sheets=[]; for(let i=0;i<flat.length;i+=2) sheets.push([flat[i],flat[i+1]||null]);
  return {sheets,cap};
}

/* ===================== ساخت XML ===================== */
const rf=()=>`<w:rFonts w:ascii="${esc(CFG.font)}" w:hAnsi="${esc(CFG.font)}" w:cs="${esc(CFG.font)}" w:eastAsia="${esc(CFG.font)}"/>`;
function rPr(size,bold,color){
  const hs=Math.round(size*2);
  return '<w:rPr>'+rf()+(bold?'<w:b/><w:bCs/>':'')+(color?`<w:color w:val="${color}"/>`:'')+`<w:sz w:val="${hs}"/><w:szCs w:val="${hs}"/><w:rtl/></w:rPr>`;
}
function run(text,size,bold,color){ return `<w:r>${rPr(size,bold,color)}<w:t xml:space="preserve">${esc(text)}</w:t></w:r>`; }
const COLBR='<w:r><w:br w:type="column"/></w:r>';
function para(ppr,runs){ return `<w:p><w:pPr>${ppr}</w:pPr>${runs}</w:p>`; }
function bannerXml(les,colbreak){
  const bd='<w:pBdr><w:top w:val="single" w:sz="4" w:space="2" w:color="000000"/><w:left w:val="single" w:sz="4" w:space="4" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="2" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="4" w:color="000000"/></w:pBdr>';
  const common=`${colbreak?'':'<w:keepNext/>'}${bd}<w:shd w:val="clear" w:color="auto" w:fill="${CFG.BOX}"/><w:bidi/>`;
  const p1=para(common+'<w:spacing w:before="40" w:after="0"/><w:ind w:start="60" w:end="60"/><w:jc w:val="center"/>',
     (colbreak?COLBR:'')+run(les.sub+' — سوالات و پاسخ‌ها',CFG.subSz,false,CFG.TEAL));
  const p2=para(common+'<w:spacing w:before="0" w:after="40"/><w:ind w:start="60" w:end="60"/><w:jc w:val="center"/>',
     run(les.titleFull,CFG.titleSz,true,CFG.NAVY));
  const sp=para('<w:keepNext/><w:bidi/><w:spacing w:before="0" w:after="0" w:line="40" w:lineRule="exact"/><w:jc w:val="both"/>',run('',2,false));
  return p1+p2+sp;
}
function itemXml(it,lv,colbreak){
  const L=CFG.LEVELS[lv]; let x='';
  x+=para(`${colbreak?'':'<w:keepNext/>'}<w:bidi/><w:spacing w:before="${L.before}" w:after="0"/><w:jc w:val="both"/>`,
     (colbreak?COLBR:'')+run(it.num+'ـ',L.fn,true,CFG.TEAL)+run(' '+it.q,L.fq,true,CFG.NAVY));
  if(it.a===null&&!it.bl) return x;
  const shd=`<w:shd w:val="clear" w:color="auto" w:fill="${CFG.ANS}"/>`;
  x+=para((it.bl?'<w:keepNext/>':'')+shd+'<w:bidi/><w:spacing w:before="0" w:after="0"/><w:jc w:val="both"/>',
     run('پاسخ:',L.fq,true,CFG.TEAL)+(it.a?run(' '+it.a,L.fq,false):''));
  if(it.bl) it.bl.forEach(b=>{
    x+=para(shd+'<w:bidi/><w:spacing w:before="0" w:after="0"/><w:ind w:start="360" w:end="0" w:hanging="220"/><w:jc w:val="both"/>',
      `<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="${esc(CFG.font)}" w:eastAsia="${esc(CFG.font)}"/><w:b/><w:bCs/><w:color w:val="${CFG.TEAL}"/><w:sz w:val="${Math.round(L.fq*2)}"/><w:szCs w:val="${Math.round(L.fq*2)}"/><w:rtl/></w:rPr><w:t>•</w:t></w:r>`+run(' '+b,L.fq,false));
  });
  return x;
}
function footerXml(cells){
  const tw=Math.round((CFG.pageW-CFG.mL-CFG.mR-CFG.gap)*10), gw=Math.round(CFG.gap*20), W=[tw,gw,tw];
  const cell=(w,txt,line)=>`<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr><w:p><w:pPr>${line?'<w:pBdr><w:top w:val="single" w:sz="4" w:space="4" w:color="D0D0D0"/></w:pBdr>':''}<w:bidi/><w:jc w:val="center"/></w:pPr>${txt?run(txt,CFG.footSz,false,CFG.GRAY):''}</w:p></w:tc>`;
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:tbl><w:tblPr><w:tblW w:w="${W[0]*2+W[1]}" w:type="dxa"/><w:bidiVisual/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="${W[0]}"/><w:gridCol w:w="${W[1]}"/><w:gridCol w:w="${W[2]}"/></w:tblGrid><w:tr>${cell(W[0],cells[0],true)}${cell(W[1],'',false)}${cell(W[2],cells[1],true)}</w:tr></w:tbl><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/></w:pPr></w:p></w:ftr>`;
}
function sectPr(rid){
  return `<w:sectPr><w:footerReference w:type="default" r:id="${rid}"/><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="${Math.round(CFG.mT*20)}" w:right="${Math.round(CFG.mR*20)}" w:bottom="${Math.round(CFG.mB*20)}" w:left="${Math.round(CFG.mL*20)}" w:header="200" w:footer="360" w:gutter="0"/><w:cols w:num="2" w:space="${Math.round(CFG.gap*20)}" w:sep="1"/><w:bidi/><w:docGrid w:linePitch="360"/></w:sectPr>`;
}
async function buildDocx(lessons,plan,title){
  const NS='xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
  let body='', rels='', ct='', foots=[];
  const pageNo={};
  plan.sheets.forEach((sh,si)=>{
    const cellTxt=[];
    sh.forEach((c,k)=>{
      if(!c){cellTxt.push('');return;}
      const key=c.li; pageNo[key]=(pageNo[key]||0)+1;
      cellTxt.push((c.les.book?c.les.book+' · ':'')+c.les.label+' · صفحه '+pageNo[key]);
      if(k===0&&true){}
    });
    sh.forEach((c,k)=>{
      if(!c) return;
      const first=c.ci===0, lv=c.les.level;
      // ستون سمت راست = اولین ستون برگه؛ شکست ستون فقط برای ستون دوم
      const needBreak=(k===1);
      let x='';
      if(first) x+=bannerXml(c.les,needBreak);
      c.col.items.forEach((it,ii)=>{ x+=itemXml(it,lv,needBreak&&!first&&ii===0); });
      body+=x;
    });
    const rid='rIdF'+(si+1);
    body+=`<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/>${si<plan.sheets.length-1?sectPr(rid):''}</w:pPr></w:p>`;
    if(si===plan.sheets.length-1) body+=sectPr(rid);
    foots.push(footerXml(cellTxt));
    rels+=`<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer${si+1}.xml"/>`;
    ct+=`<Override PartName="/word/footer${si+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>`;
  });
  const zip=new JSZip();
  zip.file('[Content_Types].xml',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>${ct}</Types>`);
  zip.file('_rels/.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>');
  zip.file('docProps/core.xml',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>${esc(title)}</dc:title><dc:language>fa-IR</dc:language></cp:coreProperties>`);
  zip.file('word/_rels/document.xml.rels',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdS" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rIdSet" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>${rels}</Relationships>`);
  zip.file('word/styles.xml',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles ${NS}><w:docDefaults><w:rPrDefault><w:rPr>${rf()}<w:sz w:val="19"/><w:szCs w:val="19"/><w:lang w:val="en-US" w:eastAsia="en-US" w:bidi="fa-IR"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style></w:styles>`);
  zip.file('word/settings.xml',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings ${NS}><w:themeFontLang w:val="en-US" w:bidi="fa-IR"/><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`);
  zip.file('word/document.xml',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body>${body}</w:body></w:document>`);
  foots.forEach((f,i)=>zip.file(`word/footer${i+1}.xml`,f));
  return zip.generateAsync({type:'blob',mimeType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document',compression:'DEFLATE'});
}

/* ===================== حذف پرسش‌های تکراری ===================== */
function normKey(q){
  return q.replace(/[‌‎‏ً-ٟـ]/g,'').replace(/[؟?!.,،:؛;…()«»"'\-–ـ]/g,' ').replace(/\s+/g,' ').trim();
}
function dice(a,b){
  if(a===b) return 1; if(a.length<2||b.length<2) return 0;
  const bg=s=>{const m=new Map();for(let i=0;i<s.length-1;i++){const k=s.substr(i,2);m.set(k,(m.get(k)||0)+1);}return m;};
  const A=bg(a),B=bg(b); let inter=0; A.forEach((v,k)=>{ if(B.has(k)) inter+=Math.min(v,B.get(k)); });
  return 2*inter/((a.length-1)+(b.length-1));
}
const ansText=it=>normKey((it.a||'')+' '+(it.bl?it.bl.join(' '):''));
/* روی خود lessons تغییر می‌دهد و گزارش را برمی‌گرداند. scope: 'lesson' | 'all' */
function dedupe(lessons,scope,thr){
  const report=[]; let seen=[];
  lessons.forEach(les=>{
    if(scope==='lesson') seen=[];
    const keep=[]; let removed=0;
    les.items.forEach(it=>{
      const k=normKey(it.q); let hit=null, how='';
      for(const s of seen){
        if(k===s.key&&k.length>0){ hit=s; how='یکسان'; break; }
        if(k.length>=12&&s.key.length>=12&&dice(k,s.key)>=thr&&dice(ansText(it),ansText(s.it))>=0.6){ hit=s; how='بسیار مشابه'; break; }
      }
      if(hit){
        removed++;
        const longer=ansText(it).length>ansText(hit.it).length;
        if(longer){ hit.it.a=it.a; hit.it.bl=it.bl; }
        report.push({lesson:les.label,num:it.num,q:it.q,dupLesson:hit.les.label,dupNum:hit.it.num,how,keptLonger:longer});
      } else { seen.push({key:k,it,les}); keep.push(it); }
    });
    les.items=keep;
    if(removed) les.items.forEach((it,i)=>it.num=fa(i+1));
  });
  return report;
}

/* ===================== فرمت‌برداری از فایل نمونه ===================== */
async function extractFormat(file){
  const zip=await JSZip.loadAsync(await file.arrayBuffer());
  const W='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const dm=zip.file('word/document.xml'); if(!dm) throw new Error('فایل نمونه یک Word معتبر نیست (فقط .docx پشتیبانی می‌شود).');
  const parse=async n=>new DOMParser().parseFromString(await zip.file(n).async('string'),'application/xml');
  const child=(el,n)=>{ if(!el) return null; for(const c of el.childNodes) if(c.nodeType===1&&c.localName===n) return c; return null; };
  const val=(el,a='val')=>el?(el.getAttributeNS(W,a)||el.getAttribute('w:'+a)):null;
  const mode=arr=>{ if(!arr.length) return null; const m=new Map(); arr.forEach(x=>m.set(x,(m.get(x)||0)+1)); return [...m.entries()].sort((a,b)=>b[1]-a[1])[0][0]; };
  const hexOk=c=>c&&/^[0-9A-Fa-f]{6}$/.test(c)?c.toUpperCase():null;
  const runsOf=p=>{
    const out=[];
    for(const r of p.getElementsByTagNameNS(W,'r')){
      const t=[...r.getElementsByTagNameNS(W,'t')].map(x=>x.textContent).join(''); if(!t.trim()) continue;
      const rp=child(r,'rPr'), sz=child(rp,'sz'), b=child(rp,'b'), rf=child(rp,'rFonts');
      out.push({t, size:sz?(+val(sz))/2:null, bold:!!b&&val(b)!=='0'&&val(b)!=='false', color:hexOk(val(child(rp,'color'))),
        font:rf?(val(rf,'ascii')||val(rf,'cs')||val(rf,'hAnsi')):null});
    }
    return out;
  };
  const doc=await parse('word/document.xml');
  const f={}, notes=[], fontCount=new Map();
  const L={title:[],titleC:[],sub:[],subC:[],box:[],ans:[],ansLabelC:[],ansSz:[],numC:[],numSz:[],qC:[],qSz:[]};
  let nQ=0,nA=0,nB=0;
  for(const p of doc.getElementsByTagNameNS(W,'p')){
    const runs=runsOf(p); if(!runs.length) continue;
    runs.forEach(r=>{ if(r.font) fontCount.set(r.font,(fontCount.get(r.font)||0)+r.t.length); });
    const ppr=child(p,'pPr'), shd=child(ppr,'shd'), fill=shd?hexOk(val(shd,'fill')):null, bd=!!child(ppr,'pBdr');
    if(fill&&bd){
      nB++; L.box.push(fill);
      const sizes=runs.map(r=>r.size||0), mx=Math.max(...sizes);
      runs.forEach(r=>{ if(r.size&&r.size>=mx&&r.bold){ L.title.push(r.size); if(r.color) L.titleC.push(r.color); } else if(r.size){ L.sub.push(r.size); if(r.color) L.subC.push(r.color); } });
    } else if(fill){
      nA++; L.ans.push(fill);
      const r0=runs[0]; if(/^\s*(پاسخ|جواب)/.test(r0.t)&&r0.color) L.ansLabelC.push(r0.color);
      runs.forEach(r=>{ if(!r.bold&&r.size) L.ansSz.push(r.size); });
    } else if(runs[0].bold&&/^\s*[0-9۰-۹]+\s*[ـ\-–.)]?/.test(runs[0].t)){
      nQ++;
      const r0=runs[0], rest=runs.slice(1).find(r=>r.bold);
      if(runs[0].t.replace(/^\s*[0-9۰-۹]+\s*[ـ\-–.)]?\s*/,'').length>3 && !rest){ if(r0.color) L.qC.push(r0.color); if(r0.size) L.qSz.push(r0.size); }
      else { if(r0.color) L.numC.push(r0.color); if(r0.size) L.numSz.push(r0.size); if(rest){ if(rest.color) L.qC.push(rest.color); if(rest.size) L.qSz.push(rest.size); } }
    }
  }
  const set=(k,v)=>{ if(v!==null&&v!==undefined) f[k]=v; };
  set('font',mode([...fontCount.entries()].sort((a,b)=>b[1]-a[1]).map(x=>x[0]).slice(0,1)));
  set('titleSz',mode(L.title)); set('NAVY',mode(L.qC)||mode(L.titleC)); set('subSz',mode(L.sub));
  set('BOX',mode(L.box)); set('ANS',mode(L.ans)); set('TEAL',mode(L.numC)||mode(L.ansLabelC)||mode(L.subC));
  set('fq',mode(L.ansSz)||mode(L.qSz)); set('fn',mode(L.numSz));
  // پاورقی
  const fs=[],fc=[];
  for(const n of Object.keys(zip.files).filter(n=>/^word\/footer\d*\.xml$/.test(n))){
    const d=await parse(n); for(const p of d.getElementsByTagNameNS(W,'p')) runsOf(p).forEach(r=>{ if(r.size) fs.push(r.size); if(r.color) fc.push(r.color); });
  }
  set('footSz',mode(fs)); set('GRAY',mode(fc));
  // صفحه
  const sp=doc.getElementsByTagNameNS(W,'sectPr')[0];
  if(sp){
    const sz=child(sp,'pgSz'), mg=child(sp,'pgMar'), cols=child(sp,'cols');
    const pw=sz?+val(sz,'w'):0, ph=sz?+val(sz,'h'):0;
    const a4l=Math.abs(pw-16838)<60&&Math.abs(ph-11906)<60, nc=cols?+(val(cols,'num')||1):1;
    if(!(a4l&&nc===2)) notes.push(`چیدمان نمونه (${Math.round(pw/56.7)}×${Math.round(ph/56.7)} میلی‌متر، ${nc} ستون) با چیدمان ثابت برنامه (A4 افقی، دو ستون) فرق دارد؛ فقط فونت، اندازه‌ها و رنگ‌ها برداشته شد.`);
    else if(mg){
      set('mT',+val(mg,'top')/20); set('mB',+val(mg,'bottom')/20); set('mL',+val(mg,'left')/20); set('mR',+val(mg,'right')/20);
      if(cols&&val(cols,'space')) set('gap',+val(cols,'space')/20);
    }
  }
  const found=Object.keys(f).length;
  notes.unshift(`${nB} کادر عنوان، ${nQ} پرسش و ${nA} کادر پاسخ در نمونه بررسی شد؛ ${found} مشخصه‌ی قالب برداشته شد.`);
  const missing=Object.keys(DEFAULT_FMT).filter(k=>!(k in f));
  if(missing.length) notes.push('این موارد در نمونه پیدا نشد و مقدار قبلی ماند: '+missing.map(k=>FMT_LABELS[k]).join('، '));
  return {fmt:f,notes};
}

/* ===================== خروجی PDF (از طریق صفحه‌های HTML) ===================== */
function buildHtml(lessons,plan,title){
  const C=CFG, pt=v=>(+v).toFixed(2)+'pt';
  const colW=C.colWpt, tH=C.pageH-C.topM-C.botM;
  const pageNo={}; let sheetsHtml='';
  plan.sheets.forEach(sh=>{
    let cols='';
    sh.forEach((c,k)=>{
      if(!c) return;
      pageNo[c.li]=(pageNo[c.li]||0)+1;
      const L=C.LEVELS[c.les.level], left=(k===0)?(C.pageW-C.mR-colW):C.mL;
      let h='';
      if(c.ci===0){
        h+=`<div class="ban"><div style="font-size:${pt(C.subSz)};color:#${C.TEAL}">${esc(c.les.sub+' — سوالات و پاسخ‌ها')}</div><div style="font-size:${pt(C.titleSz)};font-weight:bold;color:#${C.NAVY}">${esc(c.les.titleFull)}</div></div><div style="height:2pt"></div>`;
      }
      c.col.items.forEach(it=>{
        h+=`<div class="q" style="margin-top:${pt(L.before/20)};font-size:${pt(L.fq)}"><span style="font-size:${pt(L.fn)};color:#${C.TEAL}">${esc(it.num)}ـ</span> <span style="color:#${C.NAVY}">${esc(it.q)}</span></div>`;
        if(it.a!==null||it.bl){
          h+=`<div class="a" style="font-size:${pt(L.fq)}"><b style="color:#${C.TEAL}">پاسخ:</b>${it.a?' '+esc(it.a):''}</div>`;
          if(it.bl) it.bl.forEach(b=>{ h+=`<div class="a bl" style="font-size:${pt(L.fq)}"><b style="color:#${C.TEAL}">•</b> ${esc(b)}</div>`; });
        }
      });
      const foot=(c.les.book?c.les.book+' · ':'')+c.les.label+' · صفحه '+fa(pageNo[c.li]);
      cols+=`<div class="col" style="left:${pt(left)};top:${pt(C.topM)};width:${pt(colW)};height:${pt(tH)}">${h}</div>`+
            `<div class="ft" style="left:${pt(left)};width:${pt(colW)};font-size:${pt(C.footSz)};color:#${C.GRAY}">${esc(foot)}</div>`;
    });
    const sepX=C.mL+colW+C.gap/2;
    sheetsHtml+=`<section class="sheet"><div class="sep" style="left:${pt(sepX)};top:${pt(C.topM)};height:${pt(tH)}"></div>${cols}</section>`;
  });
  return `<!DOCTYPE html><html lang="fa" dir="rtl"><head><meta charset="utf-8"><title>${esc(title)}</title><style>
@page{size:A4 landscape;margin:0}
*{box-sizing:border-box}
html,body{margin:0;padding:0;background:#fff}
body{font-family:"${C.font}",Tahoma,"Segoe UI",sans-serif;-webkit-print-color-adjust:exact;print-color-adjust:exact;color:#000}
.sheet{position:relative;width:${pt(C.pageW)};height:${pt(C.pageH)};overflow:hidden;page-break-after:always;break-after:page}
.sheet:last-child{page-break-after:auto;break-after:auto}
.col{position:absolute;overflow:visible;line-height:${C.LF};text-align:justify}
.sep{position:absolute;width:0;border-left:.5pt solid #000}
.ban{border:.5pt solid #000;background:#${C.BOX};text-align:center;padding:2pt 3pt;margin:0 3pt;line-height:${C.LF}}
.q{font-weight:bold;color:#${C.NAVY}}
.a{background:#${C.ANS}}
.a.bl{padding-right:18pt;text-indent:-11pt}
.ft{position:absolute;bottom:${pt(18)};text-align:center;border-top:.5pt solid #D0D0D0;padding-top:2pt}
</style></head><body>${sheetsHtml}</body></html>`;
}
function printHtml(html){
  const fr=document.createElement('iframe');
  fr.style.cssText='position:fixed;right:0;bottom:0;width:0;height:0;border:0';
  document.body.appendChild(fr);
  fr.onload=()=>{ setTimeout(()=>{ fr.contentWindow.focus(); fr.contentWindow.print(); setTimeout(()=>fr.remove(),60000); },400); };
  fr.srcdoc=html;
}

/* ===================== رابط کاربری ===================== */
const $=id=>document.getElementById(id);
let LESSONS=[], FILENAME='', LAST=null;
function setStatus(msg,kind){ const s=$('status'); s.textContent=msg; s.className='status '+(kind||''); }
const safeLS={ get(k){ try{return localStorage.getItem(k);}catch(e){return null;} }, set(k,v){ try{localStorage.setItem(k,v);}catch(e){} } };

/* --- قالب --- */
function fmtRows(){
  const tb=$('fbody'); tb.innerHTML='';
  Object.keys(DEFAULT_FMT).forEach(k=>{
    const isC=/^(NAVY|TEAL|GRAY|BOX|ANS)$/.test(k), isT=k==='font';
    const cur=isC?'#'+CFG[k]:CFG[k];
    const tr=document.createElement('tr');
    tr.innerHTML=`<td>${FMT_LABELS[k]}</td><td><input data-f="${k}" type="${isC?'color':isT?'text':'number'}" ${isC||isT?'':'step="0.5"'} value="${String(cur).replace(/"/g,'&quot;')}"></td>`;
    tb.appendChild(tr);
  });
  tb.querySelectorAll('input').forEach(i=>i.addEventListener('input',()=>{ readFmtForm(); }));
}
function readFmtForm(){
  const f={};
  $('fbody').querySelectorAll('input').forEach(i=>{
    const k=i.dataset.f; let v=i.value;
    if(/^(NAVY|TEAL|GRAY|BOX|ANS)$/.test(k)) v=v.replace('#','').toUpperCase();
    else if(k!=='font'){ v=parseFloat(v); if(!isFinite(v)||v<=0&&k!=='mT'&&k!=='mB'&&k!=='mL'&&k!=='mR') v=DEFAULT_FMT[k]; }
    f[k]=v;
  });
  applyFormat(f); safeLS.set('qa_fmt',JSON.stringify(f)); return f;
}
function currentFmt(){ const f={}; Object.keys(DEFAULT_FMT).forEach(k=>f[k]=CFG[k]); return f; }
async function onSample(file){
  try{
    const {fmt,notes}=await extractFormat(file);
    applyFormat(Object.assign(currentFmt(),fmt)); fmtRows(); safeLS.set('qa_fmt',JSON.stringify(currentFmt()));
    $('fnotes').innerHTML=notes.map(n=>'<li>'+esc(n)+'</li>').join('');
  }catch(e){ console.error(e); $('fnotes').innerHTML='<li class="bad">'+esc(e.message)+'</li>'; }
}

/* --- فایل منبع --- */
function dupOpts(){ return {on:$('dedupe').checked, scope:$('dscope').value, thr:(+$('dthr').value||90)/100}; }
function cloneLessons(){ return LESSONS.map(l=>({...l, items:l.items.map(i=>({...i, bl:i.bl?[...i.bl]:null}))})); }
function refreshDups(){
  const box=$('dupbox'); const o=dupOpts();
  if(!LESSONS.length){ box.hidden=true; return; }
  const rep=dedupe(cloneLessons(),o.scope,o.thr);
  box.hidden=false;
  if(!rep.length){ box.innerHTML='پرسش تکراری پیدا نشد.'; return; }
  box.innerHTML=`<b>${rep.length} پرسش تکراری پیدا شد${o.on?' و هنگام ساخت حذف می‌شود':' (حذف خاموش است)'}:</b><ul>`+rep.map(r=>`<li>${esc(r.lesson)} · پرسش ${esc(r.num)} (${r.how}) ← تکرار پرسش ${esc(r.dupNum)}${r.dupLesson!==r.lesson?' در '+esc(r.dupLesson):''}: «${esc(r.q.slice(0,60))}»</li>`).join('')+'</ul>';
}
async function onFile(file){
  try{
    setStatus('در حال خواندن فایل…');
    FILENAME=file.name.replace(/\.docx$/i,'');
    const txt=await readDocxText(file);
    LESSONS=parseSource(txt).filter(l=>l.items.length);
    if(!LESSONS.length){ setStatus('هیچ پرسشی در فایل پیدا نشد. فایل باید پرسش‌ها را به شکل «۱- … پاسخ: …» داشته باشد.','err'); return; }
    renderLessons(); $('step2').hidden=false; $('go').disabled=false; $('out').hidden=true; refreshDups();
    setStatus(`${LESSONS.length} درس و ${LESSONS.reduce((a,l)=>a+l.items.length,0)} پرسش پیدا شد. عنوان‌ها را در صورت نیاز اصلاح کنید و «ساخت فایل» را بزنید.`,'ok');
  }catch(e){ console.error(e); setStatus('خطا: '+e.message,'err'); }
}
function renderLessons(){
  const tb=$('lbody'); tb.innerHTML='';
  LESSONS.forEach((l,i)=>{
    const warn=l.items.filter(x=>x.note).length;
    const tr=document.createElement('tr');
    tr.innerHTML=`<td>${i+1}</td><td><input data-k="book" data-i="${i}" value="${l.book.replace(/"/g,'&quot;')}"></td><td><input data-k="label" data-i="${i}" value="${l.label}" size="8"></td><td><input data-k="title" data-i="${i}" value="${l.title.replace(/"/g,'&quot;')}"></td><td>${l.items.length}</td><td>${warn?`<button class="lnk" data-w="${i}">${warn} مورد</button>`:'—'}</td>`;
    tb.appendChild(tr);
  });
  tb.querySelectorAll('input').forEach(inp=>inp.addEventListener('input',()=>{ LESSONS[+inp.dataset.i][inp.dataset.k]=inp.value; }));
  tb.querySelectorAll('button[data-w]').forEach(b=>b.addEventListener('click',()=>showWarn(+b.dataset.w)));
}
function showWarn(i){
  const l=LESSONS[i];
  $('warnbox').hidden=false;
  $('warnbox').innerHTML=`<b>مواردی که در «${esc(l.label)}» اصلاح یا بررسی شده‌اند:</b><ul>`+l.items.filter(x=>x.note).map(x=>`<li>پرسش ${esc(x.num)}: ${esc(x.note)}</li>`).join('')+'</ul>';
}
async function build(){
  try{
    readFmtForm();
    const opts={slack:+$('slack').value, compress:$('compress').checked, orphan:+$('orphan').value};
    const ls=cloneLessons(); const d=dupOpts();
    const rep=d.on?dedupe(ls,d.scope,d.thr):[];
    ls.forEach(l=>{ l.sub=l.book?(l.book+' ابتدایی'):'سوالات و پاسخ‌ها'; });
    const plan=planAll(ls,opts);
    ls.forEach(l=>{ l.sub=l.book?(l.book+' ابتدایی'):'سوالات و پاسخ‌ها'; });
    const blob=await buildDocx(ls,plan,FILENAME);
    const html=buildHtml(ls,plan,FILENAME);
    LAST={blob,html,plan,ls};
    const url=URL.createObjectURL(blob);
    const a=$('dl'); a.href=url; a.download=FILENAME+'_A4_دو_ستونه.docx';
    const sum=plan.sheets.map((sh,i)=>`برگه ${i+1}: `+sh.map(c=>c?`${c.les.label} (${c.col.items[0].num}–${c.col.items[c.col.items.length-1].num})`:'—').join(' | ')).join('\n');
    const comp=ls.filter(l=>l.level>0).map(l=>`${l.label}(سطح ${l.level})`).join('، ');
    $('summary').textContent=`${plan.sheets.length} برگه A4  ·  ${plan.sheets.reduce((a,s)=>a+s.filter(Boolean).length,0)} صفحه A5\n`+
      (rep.length?`${rep.length} پرسش تکراری حذف شد: `+rep.map(r=>`${r.lesson}/${r.num}`).join('، ')+'\n':'')+
      (comp?`درس‌های فشرده‌شده: ${comp}\n`:'')+'\n'+sum+(plan.sheets[plan.sheets.length-1][1]?'':'\n\nتوجه: ستون آخر تنها است چون تعداد صفحه‌ها فرد شد.');
    $('out').hidden=false; $('dl').classList.remove('off'); $('pdf').disabled=false; setStatus('فایل آماده شد.','ok');
    window.__lastPlan=plan; window.__blob=blob; window.__html=html;
  }catch(e){ console.error(e); setStatus('خطا در ساخت فایل: '+e.message,'err'); }
}
async function makePdf(){
  if(!LAST) return;
  try{
    if(window.electronAPI&&window.electronAPI.savePdf){
      const r=await window.electronAPI.savePdf(LAST.html,FILENAME+'_A4_دو_ستونه.pdf');
      setStatus(r?('PDF ذخیره شد: '+r):'ذخیره‌ی PDF لغو شد.',r?'ok':'');
    } else {
      setStatus('پنجره‌ی چاپ باز شد؛ مقصد را «Save as PDF» بگذارید، اندازه A4، حاشیه None و گزینه‌ی Background graphics را روشن کنید.','ok');
      printHtml(LAST.html);
    }
  }catch(e){ console.error(e); setStatus('خطا در ساخت PDF: '+e.message,'err'); }
}
document.addEventListener('DOMContentLoaded',()=>{
  try{ const s=safeLS.get('qa_fmt'); if(s) applyFormat(JSON.parse(s)); }catch(e){}
  fmtRows();
  const drop=$('drop'), inp=$('file');
  inp.addEventListener('change',()=>inp.files[0]&&onFile(inp.files[0]));
  ['dragover','dragenter'].forEach(ev=>drop.addEventListener(ev,e=>{e.preventDefault();drop.classList.add('over');}));
  ['dragleave','drop'].forEach(ev=>drop.addEventListener(ev,e=>{e.preventDefault();drop.classList.remove('over');}));
  drop.addEventListener('drop',e=>{ const f=e.dataTransfer.files[0]; if(f) onFile(f); });
  $('sample').addEventListener('change',()=>$('sample').files[0]&&onSample($('sample').files[0]));
  $('freset').addEventListener('click',()=>{ applyFormat(DEFAULT_FMT); fmtRows(); safeLS.set('qa_fmt',JSON.stringify(DEFAULT_FMT)); $('fnotes').innerHTML='<li>قالب به حالت پیش‌فرض برگشت.</li>'; });
  $('fexport').addEventListener('click',()=>{
    const a=document.createElement('a'); a.href=URL.createObjectURL(new Blob([JSON.stringify(currentFmt(),null,1)],{type:'application/json'})); a.download='قالب.json'; a.click();
  });
  $('fimport').addEventListener('change',async()=>{
    try{ const t=await $('fimport').files[0].text(); applyFormat(Object.assign(currentFmt(),JSON.parse(t))); fmtRows(); safeLS.set('qa_fmt',JSON.stringify(currentFmt())); $('fnotes').innerHTML='<li>قالب از فایل بارگذاری شد.</li>'; }catch(e){ $('fnotes').innerHTML='<li class="bad">فایل قالب معتبر نیست.</li>'; }
  });
  ['dedupe','dscope','dthr'].forEach(id=>$(id).addEventListener('input',refreshDups));
  $('go').addEventListener('click',build);
  $('pdf').addEventListener('click',makePdf);
});
