/* ============================================================
   نواة الحساب — نسخة محلية بالكامل من تطبيق الإضافي
   الدوال من arDigits لحد fillNat مأخوذة حرفيًا من التطبيق الحالي
   (overtime-lookup/index.html) — نفس القواعد بالحرف، مفيش أي تغيير.
   الملف ده مش بيعمل أي اتصال بالنت ومش بيخزّن أي حاجة.
   ============================================================ */
var OTCore=(function(){
'use strict';
var SHEET_NAT={}, NAT_EMP={}, RULE='iq';
var NAT_FILL={missing:0,fromDup:0,fromEmp:0,fromName:0,still:0,pairs:{},namePairs:{}};


const AR_M=['يناير','فبراير','مارس','أبريل','مايو','يونيو','يوليو','أغسطس','سبتمبر','أكتوبر','نوفمبر','ديسمبر'];

const AR_D=['الأحد','الاثنين','الثلاثاء','الأربعاء','الخميس','الجمعة','السبت'];

const RULES={iq:{n:'عراقي',h:8.5}, ex:{n:'مصري',h:10}};

const NAT_NAME_EXC={ "محمد مهدي علي الحميري":"iq" };   /* خالد: عراقي */

const NAT_CODE_EXC={ "1413":"ex" };   /* خالد: الكود 1413 = مصري (قراره 20 ديسمبر) */

var NAT_NAME_MAP=(function(){ var m={}; for(var k in NAT_NAME_EXC){ m[norm(k)]=NAT_NAME_EXC[k]; } return m; })();

function natOf(v){ const nv=norm(String(v==null?"":v));
  if(nv.indexOf("مصر")>=0||nv.indexOf("egypt")>=0)return "ex";
  if(nv.indexOf("عراق")>=0||nv.indexOf("iraq")>=0)return "iq";
  return ""; }

function arDigits(s){return String(s).replace(/[\u0660-\u0669]/g,c=>String(c.charCodeAt(0)-0x0660)).replace(/[\u06F0-\u06F9]/g,c=>String(c.charCodeAt(0)-0x06F0));}

function norm(s){return arDigits(String(s==null?"":s)).replace(/[\u064B-\u0652\u0670\u0640]/g,"")
  .replace(/[أإآٱ]/g,"ا").replace(/ى/g,"ي").replace(/ة/g,"ه").replace(/ؤ/g,"و").replace(/ئ/g,"ي")
  .replace(/\s+/g," ").trim().toLowerCase();}

function fmtH(n){if(n==null)return "—";const r=Math.round(n*100)/100;return (Math.abs(r-Math.round(r))<0.001)?String(Math.round(r)):String(r);}

function parseCSV(t){
  const rows=[];let row=[],cur="",q=false;
  for(let i=0;i<t.length;i++){const c=t[i];
    if(q){ if(c==='"'){ if(t[i+1]==='"'){cur+='"';i++;} else q=false; } else cur+=c; }
    else { if(c==='"')q=true; else if(c===','){row.push(cur);cur="";} else if(c==='\n'){row.push(cur);rows.push(row);row=[];cur="";}
      else if(c==='\r'){} else cur+=c; } }
  if(cur.length||row.length){row.push(cur);rows.push(row);}
  return rows;
}

function parseTime(v){
  let s=arDigits(String(v==null?"":v)).trim();
  if(!s)return null;
  if(/^\d+(\.\d+)?$/.test(s)){const f=parseFloat(s);if(f>0&&f<1)return Math.round(f*1440);if(f>=1&&f<24&&s.indexOf('.')<0)return Math.round(f*60);return null;}
  const m=s.match(/^(\d{1,2})[:.](\d{2})(?::(\d{2}))?\s*([AaPp][Mm]|[صم])?$/);
  if(!m)return null;
  let h=parseInt(m[1],10),mi=parseInt(m[2],10);const ap=(m[4]||"").toLowerCase();
  if(h>23||mi>59)return null;
  if(ap==="pm"||ap==="م"){ if(h<12)h+=12; } else if(ap==="am"||ap==="ص"){ if(h===12)h=0; }
  return h*60+mi;
}

function fmtTime(mins){
  if(mins==null)return "—";
  let h=Math.floor(mins/60)%24, m=mins%60;
  const ap=h<12?"ص":"م"; let h12=h%12; if(h12===0)h12=12;
  return h12+":"+String(m).padStart(2,"0")+" "+ap;
}

function mkD(y,m,d){ if(!(y>1900&&y<2200&&m>=1&&m<=12&&d>=1&&d<=31))return null;
  const dt=new Date(Date.UTC(y,m-1,d));
  if(dt.getUTCMonth()!==m-1||dt.getUTCDate()!==d)return null;
  return {y,m,d,wd:dt.getUTCDay(),t:dt.getTime()}; }

function fromSerial(n){ if(!(n>20000&&n<80000))return null;
  const dt=new Date(Date.UTC(1899,11,30)+Math.round(n)*86400000);
  return mkD(dt.getUTCFullYear(),dt.getUTCMonth()+1,dt.getUTCDate()); }

function wdOf(txt){ const n=norm(txt); for(let i=0;i<AR_D.length;i++){ if(norm(AR_D[i])===n)return i; } return null; }

function parseDate(v,mHint,wdHint){
  const s=arDigits(String(v==null?"":v)).trim();
  if(!s)return null;
  if(/^\d{4,6}$/.test(s)){const d=fromSerial(parseFloat(s)); if(d)return d;}
  let m=s.match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})/);
  if(m)return mkD(+m[1],+m[2],+m[3]);
  m=s.match(/^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{4})/);
  if(m){
    const a=+m[1],b=+m[2],y=+m[3];
    const dm=mkD(y,b,a), md=mkD(y,a,b);
    if(!dm)return md; if(!md)return dm;
    if(a>12)return dm; if(b>12)return md;
    if(wdHint!=null){ const okD=(dm.wd===wdHint), okM=(md.wd===wdHint);
      if(okD&&!okM)return dm; if(okM&&!okD)return md; }
    if(mHint){ if(b===mHint)return dm; if(a===mHint)return md; }
    return dm;
  }
  return null;
}

function isoOf(d){ return d?d.y+"-"+String(d.m).padStart(2,"0")+"-"+String(d.d).padStart(2,"0"):""; }

function calcWork(inM,outM){ if(inM==null||outM==null)return null;
  let d=outM-inM; if(d<0)d+=1440; return d/60; }

function calcOT(worked,d,rule){
  if(worked==null)return 0;
  if(d&&d.wd===5)return worked;
  const h=(RULES[rule||RULE]||RULES.iq).h;
  return Math.max(0,worked-h);
}

function headerRow(rows,needle){
  for(let i=0;i<Math.min(rows.length,12);i++){
    if(rows[i].some(c=>norm(c)===norm(needle)))return i;
  }
  return -1;
}

function toRecs(rows){
  const hi=headerRow(rows,'الاسم');
  if(hi<0)return [];
  const H=rows[hi].map(c=>norm(c));
  const iN=H.indexOf(norm('الاسم'));
  const pick=(name,off)=>{const i=H.indexOf(norm(name)); return i>=0?i:iN+off;};
  const iD=pick('التاريخ',-3), iS=pick('الوردية',-1), iC=pick('الكود',1),
        iI=pick('دخول',2), iO=pick('خروج',3), iWd=pick('اليوم',-2);
  const iSt=H.indexOf(norm('الحالة'));
  const iNat=H.indexOf(norm('الجنسية')), iId=H.indexOf(norm('id'));
  SHEET_NAT={};
  const out=[];
  for(const r of rows.slice(hi+1)){
    if(iSt>=0 && norm(String(r[iSt]||""))===norm('محذوف'))continue;
    const name=String(r[iN]||"").trim(), code=arDigits(String(r[iC]||"")).trim();
    if(!name&&!code)continue;
    const natRaw=(iNat>=0)?String(r[iNat]||"").trim():"";
    if(natRaw&&code) SHEET_NAT[code]=natOf(natRaw);
    const wd=wdOf(r[iWd]);
    const d=parseDate(r[iD],null,wd);
    if(!d)continue;
    const inM=parseTime(r[iI]), outM=parseTime(r[iO]);
    const worked=calcWork(inM,outM);
    if(worked==null||worked<=0)continue;
    out.push({name,code,d,shift:String(r[iS]||"").trim(),inM,outM,worked,id:iId>=0?String(r[iId]||"").trim():"",
              natRaw:natRaw,nat:"",natSrc:""});
  }
  fillNat(out);
  return out;
}

function fillNat(recs){
  const byCode={};
  recs.forEach(x=>{ const n=natOf(x.natRaw); if(n&&x.code&&!byCode[x.code])byCode[x.code]=n; });
  const st={missing:0,fromDup:0,fromEmp:0,fromName:0,still:0,pairs:{},namePairs:{}};
  recs.forEach(x=>{
    const own=natOf(x.natRaw);
    const exc=x.code?(NAT_CODE_EXC[x.code]||""):"";
    if(exc){ x.nat=exc; x.natSrc="exc"; }
    else if(own){ x.nat=own; x.natSrc="row"; }
    else{
      st.missing++;
      const dup=x.code?byCode[x.code]:"", emp=x.code?(NAT_EMP[x.code]||SHEET_NAT[x.code]||""):"";
      const byName=(!x.code||!dup)?(NAT_NAME_MAP[norm(x.name)]||""):"";
      if(dup){ x.nat=dup; x.natSrc="dup"; st.fromDup++; }
      else if(emp){ x.nat=emp; x.natSrc="emp"; st.fromEmp++; }
      else if(byName){ x.nat=byName; x.natSrc="name"; st.fromName++;
        const nk=norm(x.name); if(nk&&!st.namePairs[nk])st.namePairs[nk]=byName; }
      else { x.nat=""; x.natSrc=""; st.still++; }
    }
    if(x.nat&&x.code&&!st.pairs[x.code])st.pairs[x.code]=x.nat;
    /* خلّي خريطة الجنسية تعرف كل حاجة اتعرّفت — بالكود، وبالاسم لو السجل من غير كود */
    const k=x.code||x.name;
    if(x.nat&&k&&(x.natSrc==="exc"||!SHEET_NAT[k]))SHEET_NAT[k]=x.nat;
  });
  NAT_FILL=st;
  return st;
}
/* ============================================================
   الجزء المحلي: قراءة الملف، التجميع، التصدير
   ============================================================ */

/* أيام الشهر = 30 ثابت دايمًا (قاعدة خالد) */
function monthDaysOf(){ return 30; }

/* الفترة الافتراضية: من 26 الشهر اللي فات لحد 25 الشهر ده */
function defPeriod(){
  var n=new Date(), y=n.getFullYear(), m0=n.getMonth(), dd=n.getDate();
  var s = dd>=26 ? {y:y,m:m0+1,d:26} : (m0===0?{y:y-1,m:12,d:26}:{y:y,m:m0,d:26});
  var e = dd>=26 ? (m0===11?{y:y+1,m:1,d:25}:{y:y,m:m0+2,d:25}) : {y:y,m:m0+1,d:25};
  return {from:isoOf(s), to:isoOf(e)};
}

/* ===== تاب الموظفين: كود ← جنسية + بيانات الموظف ===== */
function readEmpSheet(rows){
  var hi=headerRow(rows,'الاسم');
  if(hi<0)return null;
  var H=rows[hi].map(function(c){return norm(c);});
  var iN=H.indexOf(norm('الاسم'));
  var iC=H.indexOf(norm('الكود'));
  if(iN<0||iC<0)return null;
  var iNat=H.indexOf(norm('الجنسية')), iJob=H.indexOf(norm('المسمى الوظيفي'));
  if(iJob<0)iJob=H.indexOf(norm('المسمى'));
  var iMob=H.indexOf(norm('موبايل'));
  if(iMob<0)iMob=H.indexOf(norm('الهاتف'));
  if(iNat<0&&iJob<0&&iMob<0)return null;   /* ده تاب التسجيل مش تاب الموظفين */
  var list=[], map={};
  for(var i=hi+1;i<rows.length;i++){
    var r=rows[i]||[];
    var name=String(r[iN]||'').trim(), code=arDigits(String(r[iC]||'')).trim();
    if(!name&&!code)continue;
    var nat=(iNat>=0)?natOf(r[iNat]):'';
    if(code&&nat&&!map[code])map[code]=nat;
    list.push({code:code,name:name,nat:nat,
      job:(iJob>=0?String(r[iJob]||'').trim():''),
      mobile:(iMob>=0?String(r[iMob]||'').trim():'')});
  }
  return {rows:list, natByCode:map};
}

/* ===== قراءة كل الملف: تابات الإكسل أو CSV ===== */
/* sheets: [{name:'...', rows:[[...],[...]]}]  →  {ok, recs, emps, natFill, sheetName, error} */
function parseWorkbook(sheets){
  if(!sheets||!sheets.length)return {ok:false, error:'الملف فاضي'};
  /* 1) تاب الموظفين */
  var empSheet=null;
  for(var s=0;s<sheets.length;s++){
    var e=readEmpSheet(sheets[s].rows);
    if(e&&e.rows.length>((empSheet&&empSheet.rows.length)||0))empSheet=e;
  }
  NAT_EMP=empSheet?empSheet.natByCode:{};
  /* 2) تاب التسجيل = التاب اللي فيه أكبر عدد سجلات صالحة */
  var best=null;
  for(var k=0;k<sheets.length;k++){
    var rows=sheets[k].rows;
    if(!rows||!rows.length)continue;
    if(headerRow(rows,'الاسم')<0)continue;
    var recs=[];
    try{ recs=toRecs(rows); }catch(err){ recs=[]; }
    if(!best||recs.length>best.recs.length)best={sheet:sheets[k].name, recs:recs};
  }
  if(!best||!best.recs.length){
    return {ok:false, error:'مفيش سجلات صالحة. لازم يكون فيه تاب فيه عمود «الاسم» وعمود تاريخ وأوقات دخول/خروج.'};
  }
  var recs=best.recs;
  var codes={}, days={};
  recs.forEach(function(r){ codes[r.code||r.name]=1; days[r.d.t]=1; });
  var ts=Object.keys(days).map(Number).sort(function(a,b){return a-b;});
  return {ok:true, recs:recs, emps:(empSheet?empSheet.rows:[]), natFill:NAT_FILL,
    sheetName:best.sheet, empCount:Object.keys(codes).length,
    from:ts.length?ts[0]:0, to:ts.length?ts[ts.length-1]:0};
}

/* ===== التجميع على فترة ===== */
function natRuleOf(rec, overrides){
  var k=rec.code||rec.name;
  if(overrides&&overrides[k])return overrides[k];
  return rec.nat||'';
}
function inPeriod(recs, from, to){
  var f=parseDate(from,null,null), t=parseDate(to,null,null);
  if(!f||!t)return [];
  return recs.filter(function(r){ return r.d.t>=f.t && r.d.t<=t.t; });
}
/* تقرير الفترة: نفس منطق renderReport في التطبيق الحالي */
function summary(recs, from, to, overrides){
  var inR=inPeriod(recs, from, to);
  var work=0, ot=0, undef={}, daySet={}, empSet={};
  var byWd=[]; for(var i=0;i<7;i++)byWd.push({days:{},work:0,ot:0});
  var map={}, order=[];
  inR.forEach(function(r){
    var k=r.code||r.name;
    var rule=natRuleOf(r,overrides);
    var o=rule?calcOT(r.worked,r.d,rule):0;
    work+=r.worked;
    if(rule){ ot+=o; } else { undef[k]=1; }
    daySet[r.d.t]=1; empSet[k]=1;
    var b=byWd[r.d.wd]; b.days[r.d.t]=1; b.work+=r.worked; if(rule)b.ot+=o;
    if(!map[k]){ map[k]={key:k,code:r.code,name:r.name,work:0,ot:0,days:{},rule:rule}; order.push(k); }
    var e=map[k]; e.work+=r.worked; e.ot+=o; e.days[r.d.t]=1;
    if(!e.rule&&rule)e.rule=rule;
  });
  var rows=order.map(function(k){
    var e=map[k];
    return {key:e.key,code:e.code,name:e.name,rule:e.rule,days:Object.keys(e.days).length,work:e.work,ot:e.ot};
  });
  rows.sort(function(a,b){
    var ar=a.rule?1:0, br=b.rule?1:0;
    if(ar!==br)return br-ar;
    if(ar)return b.ot-a.ot||String(a.name).localeCompare(String(b.name),'ar');
    return b.work-a.work||String(a.name).localeCompare(String(b.name),'ar');
  });
  var wdOut=byWd.map(function(b,i){ return {wd:i,days:Object.keys(b.days).length,work:b.work,ot:b.ot}; });
  return {from:from,to:to,rows:rows,totals:{work:work,ot:ot,days:Object.keys(daySet).length,
    emps:Object.keys(empSet).length,undef:Object.keys(undef)},byWd:wdOut};
}

/* كارت الموظف: نفس drawEmp */
function empDetail(recs, key, from, to, overrides){
  var all=recs.filter(function(r){ return (r.code||r.name)===key; });
  var inR=inPeriod(all, from, to);
  var work=0, ot=0, days=[], rule='';
  inR.forEach(function(r){
    var rl=natRuleOf(r,overrides);
    if(!rule&&rl)rule=rl;
    var o=calcOT(r.worked,r.d,rl||'iq');   /* لو الجنسية لسه مش محددة بنحسب بالعراقي للعرض بس */
    work+=r.worked; ot+=rl?o:0;
    days.push({rec:r, ot:rl?o:0, rule:rl});
  });
  days.sort(function(a,b){ return b.rec.d.t-a.rec.d.t; });
  var wd=[]; for(var i=0;i<7;i++)wd.push({wd:i,h:0,n:0});
  inR.forEach(function(r){ wd[r.d.wd].h+=r.worked; wd[r.d.wd].n++; });
  return {key:key, code:all.length?all[0].code:'', name:all.length?all[0].name:'',
    rule:rule, work:work, ot:ot, days:days, byWd:wd,
    workDays:Object.keys(inR.reduce(function(a,r){a[r.d.t]=1;return a;},{})).length};
}

/* أجر الساعة وقيمة الإضافي — نفس معادلة التطبيق الحالي */
function payFor(ot, salary, rule, opt){
  opt=opt||{};
  var mult=(opt.mult>0)?opt.mult:1.5;
  var md=(opt.monthDays>0)?opt.monthDays:monthDaysOf();
  var h=(RULES[rule]||RULES.iq).h;
  var hourly=salary>0?Math.round(salary/md/h):0;
  var pay=Math.round(ot*mult*hourly);
  return {hourly:hourly, pay:pay, mult:mult, monthDays:md, ruleH:h};
}

/* صفوف تصدير الإكسل — نفس أعمدة «تقرير HR» و«ملخص» في التطبيق الحالي */
function exportRows(recs, from, to, overrides){
  var s=summary(recs,from,to,overrides);
  var inR=inPeriod(recs,from,to);
  var emps=s.rows.filter(function(e){ return e.ot>0; });
  var codes={}; emps.forEach(function(e){ codes[String(e.code||e.key)]=1; });
  var detail=inR.filter(function(r){ return codes[String(r.code||r.name)]; })
    .sort(function(a,b){ return (a.d.t-b.d.t)||String(a.name).localeCompare(String(b.name),'ar'); });
  var det=[['م','الكود','الاسم','التاريخ','من','إلى','ساعات العمل','ساعات الإضافي']];
  var totalOT=0, totalWork=0;
  detail.forEach(function(r,i){
    var rl=natRuleOf(r,overrides);
    var o=rl?calcOT(r.worked,r.d,rl):0;
    totalOT+=o; totalWork+=r.worked;
    det.push([i+1, r.code, r.name, isoOf(r.d), fmtTime(r.inM), fmtTime(r.outM),
      Math.round(r.worked*100)/100, Math.round(o*100)/100]);
  });
  det.push(['','الإجمالي','','','','',Math.round(totalWork*100)/100,Math.round(totalOT*100)/100]);
  var sum=[['م','الكود','الاسم','أيام العمل','إجمالي الساعات','الإضافي']];
  emps.forEach(function(e,i){ sum.push([i+1, e.code, e.name, e.days,
    Math.round(e.work*100)/100, Math.round(e.ot*100)/100]); });
  sum.push(['','الإجمالي','',emps.reduce(function(a,e){return a+e.days;},0),
    Math.round(emps.reduce(function(a,e){return a+e.work;},0)*100)/100,
    Math.round(emps.reduce(function(a,e){return a+e.ot;},0)*100)/100]);
  return {detail:det, summary:sum, emps:emps.length, totalOT:totalOT, totalWork:totalWork};
}

return {RULES:RULES,
  setRuleHours:function(iq,ex){ if(iq>0)RULES.iq.h=iq; if(ex>0)RULES.ex.h=ex; }, AR_D:AR_D, AR_M:AR_M,
  norm:norm, arDigits:arDigits, fmtH:fmtH, fmtTime:fmtTime, parseTime:parseTime,
  parseDate:parseDate, isoOf:isoOf, mkD:mkD, calcWork:calcWork, calcOT:calcOT,
  monthDaysOf:monthDaysOf, defPeriod:defPeriod, parseCSV:parseCSV,
  parseWorkbook:parseWorkbook, summary:summary, empDetail:empDetail, payFor:payFor,
  exportRows:exportRows, natRuleOf:natRuleOf, inPeriod:inPeriod};
})();
if(typeof module!=='undefined'&&module.exports)module.exports=OTCore;
