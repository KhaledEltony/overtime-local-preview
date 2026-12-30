/* ============================================================
   الإضافي — نسخة محلية (الواجهة)
   كل البيانات في الذاكرة بس: مفيش localStorage ولا IndexedDB
   ولا أي طلب شبكة. القواعد الحسابية كلها في core.js.
   ============================================================ */
(function(){
'use strict';
var C=window.OTCore;
var $=function(s){return document.querySelector(s);};
var $$=function(s){return Array.prototype.slice.call(document.querySelectorAll(s));};

var S={
  fileName:'', fileSize:0, sheetName:'',
  recs:[], emps:[], natFill:null,
  overrides:{},           /* كود → iq / ex (تعديل الجلسة) */
  sal:{}, hour:{},        /* كود → الراتب الأساسي / أجر الساعة */
  rules:{iq:8.5, ex:10, mult:1.5, days:30},
  period:{from:'', to:''},
  periodMode:'default',
  tab:'summary',
  q:'',
  emp:null
};

/* ================= أدوات ================= */
function fmt(n){ return (Math.round(n*100)/100).toLocaleString('en-US'); }
function money(n){ return Math.round(n).toLocaleString('en-US'); }
function esc(s){ return String(s==null?'':s).replace(/[&<>"']/g,function(c){
  return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]; }); }
function toast(msg){
  var t=$('#toast'); t.textContent=msg; t.classList.add('on');
  clearTimeout(toast._t); toast._t=setTimeout(function(){ t.classList.remove('on'); },2400);
}
function applyRules(){ C.setRuleHours(S.rules.iq, S.rules.ex); }

/* ================= رفع الملف ================= */
function pickFile(){ $('#fileIn').click(); }

function handleFile(file){
  if(!file)return;
  S.fileName=file.name; S.fileSize=file.size;
  var isCSV=/\.csv$/i.test(file.name);
  var fr=new FileReader();
  fr.onerror=function(){ showError('مش قادر أقرا الملف. جرّب تفتحه وتعمله حفظ تاني.'); };
  fr.onload=function(){
    try{
      var sheets=[];
      if(isCSV){
        var txt=String(fr.result||'').replace(/^\uFEFF/,'');
        sheets.push({name:'CSV', rows:C.parseCSV(txt)});
      }else{
        var wb=XLSX.read(new Uint8Array(fr.result),{type:'array',cellDates:false});
        wb.SheetNames.forEach(function(n){
          var rows=XLSX.utils.sheet_to_json(wb.Sheets[n],{header:1,raw:false,defval:'',blankrows:false});
          sheets.push({name:n, rows:rows});
        });
      }
      var res=C.parseWorkbook(sheets);
      if(!res.ok){ showError(res.error); return; }
      S.recs=res.recs; S.emps=res.emps; S.natFill=res.natFill; S.sheetName=res.sheetName;
      S.overrides={}; S.sal={}; S.hour={};
      var dp=C.defPeriod(); S.period={from:dp.from,to:dp.to}; S.periodMode='default';
      fitPeriod();
      $('#errCard').classList.add('hide');
      showData();
      toast('تمت قراءة '+res.recs.length+' سجل');
    }catch(e){
      showError('الملف مش مقروء أو شكله مختلف. اتأكد إنه إكسل أو CSV فيه تاب فيه عمود «الاسم».');
    }
  };
  if(isCSV) fr.readAsText(file,'UTF-8'); else fr.readAsArrayBuffer(file);
}

function showError(msg){
  var c=$('#errCard');
  c.innerHTML='<div class="note err"><div><b>مش قادر أقرا الملف</b><br>'+esc(msg)+'</div></div>';
  c.classList.remove('hide');
}

/* ================= بيانات تجريبية (من غير أي ملف) ================= */
function demoSheets(){
  var AR_D=C.AR_D;
  var EMPS=[
    {code:'2001',name:'موظف تجريبي أ',nat:'عراقي',regNat:'عراقي',job:'أمين مخزن',in:'8:00',out:'18:00'},
    {code:'2002',name:'موظف تجريبي ب',nat:'عراقي',regNat:'عراقي',job:'عامل',in:'8:00',out:'16:30'},
    {code:'2003',name:'موظف تجريبي ج',nat:'مصري',regNat:'مصري',job:'عامل',in:'8:00',out:'18:00'},
    {code:'2004',name:'موظف تجريبي د',nat:'عراقي',regNat:'عراقي',job:'نائب أمين',in:'8:00',out:'20:00'},
    {code:'2005',name:'موظف تجريبي هـ',nat:'مصري',regNat:'',job:'عامل',in:'8:00',out:'21:00'},
    {code:'2006',name:'موظف تجريبي و',nat:'عراقي',regNat:'عراقي',job:'أمين مخزن',in:'16:00',out:'00:30'}
  ];
  var reg=[['التاريخ','اليوم','الوردية','الاسم','الكود','دخول','خروج','الحالة','الجنسية','id']];
  var id=1;
  EMPS.forEach(function(e){
    for(var day=1;day<=15;day++){
      var wd=new Date(Date.UTC(2026,11,day)).getUTCDay();
      if(wd===5){ if(day===4||day===11) reg.push([day+'/12/2026',AR_D[wd],'صباحي',e.name,e.code,'8:00','14:00','',(e.regNat||''),'d'+(id++)]); continue; }
      if(e.code==='2002'&&day===7) continue;
      reg.push([day+'/12/2026',AR_D[wd],'صباحي',e.name,e.code,e.in,e.out,'',(e.regNat!==undefined?e.regNat:e.nat),'d'+(id++)]);
    }
  });
  reg.push(['16/12/2026','الأربعاء','صباحي','موظف تجريبي أ','2001','8:00','18:00','محذوف','عراقي','d'+(id++)]);
  var empSheet=[['الكود','الاسم','الجنسية','المسمى الوظيفي','موبايل']].concat(EMPS.map(function(e){return [e.code,e.name,e.nat,e.job,''];}));
  return [{name:'التسجيل',rows:reg},{name:'الموظفون',rows:empSheet}];
}

function loadDemo(){
  var res=C.parseWorkbook(demoSheets());
  if(!res.ok){ showError(res.error); return; }
  S.fileName='بيانات تجريبية (وهمية)'; S.fileSize=0; S.sheetName=res.sheetName;
  S.recs=res.recs; S.emps=res.emps; S.natFill=res.natFill;
  S.overrides={}; S.sal={}; S.hour={};
  var dp=C.defPeriod(); S.period={from:dp.from,to:dp.to}; S.periodMode='default';
  fitPeriod();
  $('#errCard').classList.add('hide');
  showData();
  toast('بيانات تجريبية — أرقام وهمية للاختبار');
}


/* لو الفترة الافتراضية (26 → 25) مفيهاش أي سجل في الملف، بنعرض كل الفترة اللي في الملف */
function fitPeriod(){
  if(C.inPeriod(S.recs,S.period.from,S.period.to).length)return;
  var a=C.isoOf(S.recs[0].d), b=a;
  S.recs.forEach(function(r){ var i=C.isoOf(r.d); if(i<a)a=i; if(i>b)b=i; });
  S.period={from:a,to:b}; S.periodMode='all';
}

/* ================= عرض ================= */
function showData(){
  $('#scUpload').classList.add('hide');
  $('#scData').classList.remove('hide');
  $('#btnWipe').classList.remove('hide');
  $('#fName').textContent=S.fileName;
  var from=S.recs.length?C.isoOf(S.recs[0].d):'', to=from;
  S.recs.forEach(function(r){ var i=C.isoOf(r.d); if(i<from)from=i; if(i>to)to=i; });
  $('#fMeta').textContent=S.recs.length+' سجل · '+empKeys().length+' موظف · من '+arDate(from)+' إلى '+arDate(to);
  render();
  window.scrollTo(0,0);
}

function arDate(iso){
  var d=C.parseDate(iso,null,null); if(!d)return '—';
  return d.d+' '+C.AR_M[d.m-1]+' '+d.y;
}
function shortDate(iso){
  var d=C.parseDate(iso,null,null); if(!d)return '—';
  return d.d+'/'+d.m+'/'+d.y;
}
function empKeys(){
  var o={}; S.recs.forEach(function(r){ o[r.code||r.name]=1; }); return Object.keys(o);
}

function render(){
  if(S.tab==='summary'){ renderSummary(); }
  else if(S.tab==='report'){ renderReport(); }
  else { renderSettings(); }
}

/* ================= الملخص ================= */
function periodCard(){
  return '<div class="card">'
    +'<div class="ctitle">الفترة</div>'
    +'<div class="period">'
      +'<div class="datefield"><label>من</label><input type="date" id="pFrom" value="'+S.period.from+'"></div>'
      +'<div class="datefield"><label>إلى</label><input type="date" id="pTo" value="'+S.period.to+'"></div>'
    +'</div>'
    +'<div class="pmeta">'+arDate(S.period.from)+' — '+arDate(S.period.to)+'</div>'
    +'<div class="chips">'
      +'<button class="chip'+(S.periodMode==='default'?' on':'')+'" data-p="default">26 → 25</button>'
      +'<button class="chip'+(S.periodMode==='month'?' on':'')+'" data-p="month">الشهر الميلادي</button>'
      +'<button class="chip'+(S.periodMode==='all'?' on':'')+'" data-p="all">كل الفترة</button>'
    +'</div>'
  +'</div>';
}

function kpiCard(sum){
  var t=sum.totals;
  var h='<div class="card kpi">'
    +'<div class="lbl">إجمالي الإضافي · '+shortDate(S.period.from)+' — '+shortDate(S.period.to)+'</div>'
    +'<div class="big"><span class="num">'+C.fmtH(t.ot)+'</span><small>ساعة إضافي</small></div>'
    +'<div class="grid">'
      +'<div><b class="num">'+fmt(t.work)+'</b><span>ساعات العمل</span></div>'
      +'<div><b class="num">'+t.emps+'</b><span>موظف</span></div>'
      +'<div><b class="num">'+t.days+'</b><span>يوم فيه حركة</span></div>'
      +'<div><b class="num">'+C.monthDaysOf()+'</b><span>أيام الشهر</span></div>'
    +'</div></div>';
  if(t.undef.length){
    h+='<div class="note" style="margin-bottom:14px"><div><b>'+t.undef.length+' موظف لسه من غير جنسية</b><br>'
      +'ساعاتهم محسوبة في ساعات العمل، بس مش داخلة في إجمالي الإضافي — زي التطبيق الحالي. اضغط على الموظف وحدد عراقي/مصري.</div></div>';
  }
  return h;
}

function renderSummary(){
  var sum=C.summary(S.recs,S.period.from,S.period.to,S.overrides);
  var box=$('#tabSummary');
  var rows=sum.rows.filter(function(r){
    if(!S.q)return true;
    var q=C.norm(S.q);
    return C.norm(r.name).indexOf(q)>=0 || String(r.code||'').indexOf(q)>=0;
  });
  var html=periodCard()+kpiCard(sum);

  html+='<div class="card tight">'
    +'<div style="padding:14px 14px 10px"><div class="search">'
      +'<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4"><circle cx="11" cy="11" r="7"/><path d="M20 20l-3.5-3.5"/></svg>'
      +'<input id="qIn" placeholder="دوّر باسم أو كود" value="'+esc(S.q)+'" autocomplete="off"></div></div>'
    +'<div class="list">';
  if(!rows.length){ html+='<div class="empty">مفيش موظف بالاسم ده.</div>'; }
  rows.forEach(function(r){
    html+='<div class="row" data-emp="'+esc(r.key)+'">'
      +'<div class="mid"><div class="nm">'+esc(r.name)+ruleTag(r.rule)+'</div>'
        +'<div class="cd">'+(r.code?'كود '+esc(r.code):'من غير كود')+'</div></div>'
      +'<div class="vals">'
        +'<div><b class="num">'+r.days+'</b><span>يوم</span></div>'
        +'<div><b class="num">'+fmt(r.work)+'</b><span>ساعة</span></div>'
        +'<div><b class="num">'+(r.rule?C.fmtH(r.ot):'—')+'</b><span>إضافي</span></div>'
      +'</div><div class="chev">‹</div></div>';
  });
  html+='</div></div>';
  html+='<div style="text-align:center;font-size:11.5px;color:var(--label3);margin:16px 0 4px">البيانات في الذاكرة بس · مش متخزنة في أي مكان</div>';
  box.innerHTML=html;

  $('#qIn').addEventListener('input',function(e){ S.q=e.target.value; renderSummary();
    var i=$('#qIn'); if(i){ i.focus(); i.setSelectionRange(i.value.length,i.value.length); } });
  $$('#tabSummary [data-emp]').forEach(function(el){ el.addEventListener('click',function(){ openEmp(el.getAttribute('data-emp')); }); });
  wirePeriod('#tabSummary');
}

function ruleTag(rule){
  if(rule==='iq')return '<span class="tag iq">عراقي 8,5</span>';
  if(rule==='ex')return '<span class="tag ex">مصري 10</span>';
  return '<span class="tag warn">جنسية؟</span>';
}

function wirePeriod(scope){
  $$(scope+' .chip[data-p]').forEach(function(b){
    b.addEventListener('click',function(){
      var m=b.getAttribute('data-p'); S.periodMode=m;
      var dp;
      if(m==='default'){ dp=C.defPeriod(); }
      else if(m==='month'){
        var n=new Date(), y=n.getFullYear(), mo=n.getMonth();
        var last=new Date(Date.UTC(y,mo+1,0)).getUTCDate();
        dp={from:y+'-'+String(mo+1).padStart(2,'0')+'-01', to:y+'-'+String(mo+1).padStart(2,'0')+'-'+last};
      } else {
        var a=C.isoOf(S.recs[0].d), b2=a;
        S.recs.forEach(function(r){ var i=C.isoOf(r.d); if(i<a)a=i; if(i>b2)b2=i; });
        dp={from:a,to:b2};
      }
      S.period={from:dp.from,to:dp.to};
      render();
    });
  });
  var f=$(scope+' #pFrom'), t=$(scope+' #pTo');
  if(f)f.addEventListener('change',function(){ if(f.value){ S.period.from=f.value; S.periodMode='custom'; render(); } });
  if(t)t.addEventListener('change',function(){ if(t.value){ S.period.to=t.value; S.periodMode='custom'; render(); } });
}

/* ================= تقرير الفترة ================= */
function renderReport(){
  var sum=C.summary(S.recs,S.period.from,S.period.to,S.overrides);
  var box=$('#tabReport');
  var t=sum.totals;
  var html=periodCard()+kpiCard(sum);

  html+='<div class="acts" style="margin:0 0 14px">'
    +'<button class="btn primary" id="btnXls">تصدير إكسل</button>'
    +'<button class="btn ghost" id="btnPdf">طباعة / PDF</button>'
  +'</div>';

  var det=sum.rows.filter(function(r){return r.rule;});
  if(det.length){
    var top=det.slice(0,10), mx=top[0].ot||1;
    html+='<div class="card"><div class="ctitle">أعلى الموظفين في الإضافي</div><div class="bars">';
    top.forEach(function(r){
      html+='<div class="brow"><div class="bn">'+esc(r.name)+'</div>'
        +'<div class="track"><i style="width:'+Math.max(2,Math.round(r.ot/mx*100))+'%"></i></div>'
        +'<div class="bv num">'+C.fmtH(r.ot)+'</div></div>';
    });
    html+='</div></div>';
  }

  var fri=sum.byWd[5];
  html+='<div class="card tight"><div class="ctitle" style="margin:14px 14px 8px">الجمعة — اليوم كله إضافي</div>'
    +'<table class="tbl"><thead><tr><th>اليوم</th><th>أيام</th><th>ساعات</th><th class="l">إضافي</th></tr></thead><tbody>'
    +'<tr><td>الجمعة</td><td class="num">'+fri.days+'</td><td class="num">'+fmt(fri.work)+'</td><td class="l num">'+C.fmtH(fri.ot)+'</td></tr>'
    +'</tbody></table></div>';

  var order=[6,0,1,2,3,4].sort(function(a,b){ return sum.byWd[b].ot-sum.byWd[a].ot; });
  html+='<div class="card tight"><div class="ctitle" style="margin:14px 14px 8px">حسب يوم الأسبوع</div>'
    +'<table class="tbl"><thead><tr><th>اليوم</th><th>أيام</th><th>ساعات</th><th class="l">إضافي</th></tr></thead><tbody>';
  order.forEach(function(i){
    var b=sum.byWd[i];
    if(!b.days)return;
    html+='<tr><td>'+C.AR_D[i]+'</td><td class="num">'+b.days+'</td><td class="num">'+fmt(b.work)+'</td><td class="l num">'+C.fmtH(b.ot)+'</td></tr>';
  });
  html+='</tbody></table></div>';

  html+='<div class="card tight"><div class="ctitle" style="margin:14px 14px 8px">كل الموظفين</div>'
    +'<table class="tbl"><thead><tr><th>الموظف</th><th>أيام</th><th>ساعات</th><th class="l">إضافي</th></tr></thead><tbody>';
  sum.rows.forEach(function(r){
    html+='<tr class="rrow" data-emp="'+esc(r.key)+'" style="cursor:pointer"><td>'+esc(r.name)+'<br><span style="font-size:10.5px;color:var(--label3)">'
      +(r.code?esc(r.code):'—')+(r.rule?' · '+C.RULES[r.rule].n:' · جنسية؟')+'</span></td>'
      +'<td class="num">'+r.days+'</td><td class="num">'+fmt(r.work)+'</td><td class="l num">'+(r.rule?C.fmtH(r.ot):'—')+'</td></tr>';
  });
  html+='</tbody></table></div>';
  box.innerHTML=html;

  wirePeriod('#tabReport');
  $$('#tabReport [data-emp]').forEach(function(el){ el.addEventListener('click',function(){ openEmp(el.getAttribute('data-emp')); }); });
  $('#btnXls').addEventListener('click',exportExcel);
  $('#btnPdf').addEventListener('click',printReport);
}

/* ================= كارت الموظف ================= */
function openEmp(key){
  S.emp=key;
  var d=C.empDetail(S.recs,key,S.period.from,S.period.to,S.overrides);
  if(!d){ toast('مفيش بيانات للموظف ده'); return; }
  var wrap=$('#sheetWrap');
  var sal=S.sal[key]||0;
  var rule=d.rule||'';
  var pr=C.payFor(d.ot,sal,rule||'iq',{mult:S.rules.mult,monthDays:S.rules.days});
  var hour=(S.hour[key]!=null)?S.hour[key]:pr.hourly;

  var h='<div class="sheet" role="dialog">'
    +'<div class="sh"><div style="min-width:0">'
      +'<h2>'+esc(d.name)+'</h2>'
      +'<div class="sub">'+(d.code?'كود '+esc(d.code)+' · ':'')+shortDate(S.period.from)+' — '+shortDate(S.period.to)+'</div>'
    +'</div><button class="x" id="shClose">✕</button></div>'
    +'<div class="body">';

  h+='<div style="display:flex;gap:8px;flex-wrap:wrap;margin-bottom:14px">'
    +'<button class="chip'+(rule==='iq'?' on':'')+'" data-rule="iq">عراقي · 8,5</button>'
    +'<button class="chip'+(rule==='ex'?' on':'')+'" data-rule="ex">مصري · 10</button>'
  +'</div>';
  h+='<div style="font-size:11.5px;color:var(--label2);margin:-8px 2px 14px">'
    +(rule?'الجنسية اتحددت من الملف — تقدر تغيّرها هنا للجلسة بس':'جنسية الكود ده مش موجودة في الملف — اختارها هنا عشان تتحسب')+'</div>';

  h+='<div class="bigot"><b class="num">'+C.fmtH(d.ot)+'</b><span>ساعة إضافي</span></div>';
  h+='<div class="mini"><div><b class="num">'+fmt(d.work)+'</b><span>ساعات العمل</span></div>'
    +'<div><b class="num">'+d.workDays+'</b><span>أيام عمل</span></div>'
    +'<div><b class="num">'+d.days.filter(function(x){return x.ot>0;}).length+'</b><span>أيام إضافي</span></div></div>';

  h+='<div class="sal">'
    +'<div class="line"><span class="k">الراتب الأساسي</span><input id="salIn" inputmode="numeric" placeholder="اكتب الراتب" value="'+(sal?money(sal):'')+'" autocomplete="off"></div>'
    +'<div class="line"><span class="k">أجر الساعة <span style="font-weight:600;color:var(--label3)">(الراتب ÷ '+S.rules.days+' ÷ '+String((rule==='ex'?S.rules.ex:S.rules.iq)).replace('.',',')+')</span></span><input id="hrIn" inputmode="numeric" placeholder="أجر الساعة" value="'+(hour?money(hour):'')+'" autocomplete="off"></div>'
    +'<div class="pay"><div><span>قيمة الإضافي</span><br><span style="font-weight:600" id="payHint">'
      +(hour?'':(d.ot?'اكتب الراتب الأساسي عشان تطلع القيمة':'مفيش إضافي في الفترة دي'))
      +(hour?C.fmtH(d.ot)+' ساعة × '+String(S.rules.mult).replace('.',',')+' × أجر الساعة':'' )+'</span></div>'
      +'<b id="payOut" class="num">'+(hour?money(pr.pay)+' <span style="font-size:12px;font-weight:700">دينار</span>':'—')+'</b></div>'
  +'</div>';

  if(d.days.length){
    h+='<div class="days">';
    d.days.forEach(function(x){
      var r=x.rec;
      h+='<div class="drow"><div class="d">'+C.AR_D[r.d.wd]+' '+r.d.d+' '+(C.AR_M[r.d.m-1]||'')
        +'<small>'+(r.shift?esc(r.shift)+' · ':'')+C.fmtH(r.worked)+' ساعة شغل</small></div>'
        +'<div class="t">'+C.fmtTime(r.inM)+' ← '+C.fmtTime(r.outM)+'</div>'
        +'<div class="h">'+(x.ot>0?C.fmtH(x.ot):'—')+'</div></div>';
    });
    h+='</div>';
  }else{
    h+='<div class="empty">مفيش أيام في الفترة دي.</div>';
  }

  var wd=d.byWd.filter(function(x){return x.h>0;}).sort(function(a,b){return b.h-a.h;});
  if(wd.length){
    var mx=wd[0].h||1;
    h+='<div class="card" style="margin:16px 0 0;background:var(--fill2);box-shadow:none"><div class="ctitle">أكتر أيام الأسبوع شغل</div><div class="bars">';
    wd.forEach(function(x){
      h+='<div class="brow"><div class="bn">'+C.AR_D[x.wd]+'</div><div class="track"><i style="width:'+Math.max(2,Math.round(x.h/mx*100))+'%"></i></div><div class="bv num">'+fmt(x.h)+'</div></div>';
    });
    h+='</div></div>';
  }

  h+='<div class="acts" style="margin-top:16px"><button class="btn primary" id="btnEmpPrint">طباعة تقرير الموظف</button>'
    +'<button class="btn ghost" id="btnEmpClose">رجوع</button></div>';

  h+='<div style="font-size:11px;color:var(--label3);text-align:center;margin-top:14px">الراتب اللي بتكتبه هنا للجلسة بس ومش بيتخزن</div>';
  h+='</div></div>';
  wrap.innerHTML=h;
  wrap.classList.remove('hide');
  document.body.style.overflow='hidden';

  function close(){ wrap.classList.add('hide'); wrap.innerHTML=''; document.body.style.overflow=''; S.emp=null; }
  $('#shClose').addEventListener('click',close);
  $('#btnEmpClose').addEventListener('click',close);
  wrap.addEventListener('click',function(e){ if(e.target===wrap)close(); });

  function recompute(){
    var p=C.payFor(d.ot,S.sal[key]||0,rule||'iq',{mult:S.rules.mult,monthDays:S.rules.days});
    var hr=(S.hour[key]!=null)?S.hour[key]:p.hourly;
    var pay=Math.round(d.ot*(S.rules.mult)*hr);
    $('#payOut').innerHTML=hr?(money(pay)+' <span style="font-size:12px;font-weight:700">دينار</span>'):'—';
    $('#hrIn').value=hr?money(hr):'';
    var hint=$('#payHint');
    if(hint)hint.textContent=hr?(C.fmtH(d.ot)+' ساعة × '+String(S.rules.mult).replace('.',',')+' × أجر الساعة'):
      (d.ot?'اكتب الراتب الأساسي عشان تطلع القيمة':'مفيش إضافي في الفترة دي');
  }
  $('#salIn').addEventListener('input',function(e){
    var v=C.arDigits(e.target.value).replace(/[^\d]/g,'');
    S.sal[key]=v?parseInt(v,10):0;
    delete S.hour[key];
    recompute();
  });
  $('#hrIn').addEventListener('input',function(e){
    var v=C.arDigits(e.target.value).replace(/[^\d]/g,'');
    S.hour[key]=v?parseInt(v,10):0;
    recompute();
  });
  $$('#sheetWrap [data-rule]').forEach(function(b){
    b.addEventListener('click',function(){
      S.overrides[key]=b.getAttribute('data-rule');
      rule=b.getAttribute('data-rule');
      $$('#sheetWrap [data-rule]').forEach(function(x){ x.classList.toggle('on',x===b); });
      var p=C.payFor(d.ot,S.sal[key]||0,rule,{mult:S.rules.mult,monthDays:S.rules.days});
      delete S.hour[key];
      recompute();
      toast('اتحسب بالجنسية الجديدة للجلسة');
    });
  });
  $('#btnEmpPrint').addEventListener('click',function(){ printEmp(d); });
}

/* ================= تصدير ================= */
function exportExcel(){
  var ex=C.exportRows(S.recs,S.period.from,S.period.to,S.overrides);
  if(!ex.emps){ toast('مفيش إضافي في الفترة دي'); return; }
  var wb=XLSX.utils.book_new();
  var ws1=XLSX.utils.aoa_to_sheet(ex.detail);
  ws1['!cols']=[{wch:6},{wch:10},{wch:32},{wch:12},{wch:9},{wch:9},{wch:13},{wch:14}];
  XLSX.utils.book_append_sheet(wb,ws1,'تقرير HR');
  var ws2=XLSX.utils.aoa_to_sheet(ex.summary);
  ws2['!cols']=[{wch:6},{wch:10},{wch:34},{wch:12},{wch:15},{wch:12}];
  XLSX.utils.book_append_sheet(wb,ws2,'ملخص');
  XLSX.writeFile(wb,'الاضافي '+S.period.from+' الى '+S.period.to+'.xlsx');
  toast('تم تنزيل الملف · '+ex.emps+' موظف');
}

function printHead(title,sub){
  return '<div class="ph"><div><h1>'+title+'</h1><div>'+sub+'</div></div><div>Design by Khaled Eltony</div></div>';
}
function printReport(){
  var sum=C.summary(S.recs,S.period.from,S.period.to,S.overrides);
  var t=sum.totals;
  var h=printHead('تقرير الإضافي','من '+shortDate(S.period.from)+' إلى '+shortDate(S.period.to));
  h+='<div class="sum"><b>'+C.fmtH(t.ot)+'</b> ساعة إضافي'
    +'<div class="kv"><span>ساعات العمل: '+fmt(t.work)+'</span><span>موظفين: '+t.emps+'</span><span>أيام فيه حركة: '+t.days+'</span>'
    +(t.undef.length?'<span>'+t.undef.length+' موظف من غير جنسية (مش داخلين في الإجمالي)</span>':'')+'</div></div>';
  h+='<table><thead><tr><th>م</th><th>الكود</th><th>الاسم</th><th>الجنسية</th><th>أيام</th><th>ساعات العمل</th><th>الإضافي</th></tr></thead><tbody>';
  sum.rows.forEach(function(r,i){
    h+='<tr><td>'+(i+1)+'</td><td>'+esc(r.code||'')+'</td><td>'+esc(r.name)+'</td><td>'+(r.rule?C.RULES[r.rule].n:'غير محدد')+'</td>'
      +'<td>'+r.days+'</td><td>'+fmt(r.work)+'</td><td>'+(r.rule?C.fmtH(r.ot):'—')+'</td></tr>';
  });
  h+='</tbody></table>';
  h+='<div class="ft"><span>ملحوظة: الإضافي معتمد على ساعات البصمة المسجلة عند الموارد البشرية.</span><span>'+new Date().toLocaleDateString('en-GB')+'</span></div>';
  doPrint(h);
}
function printEmp(d){
  var h=printHead('إضافي '+d.name,'من '+shortDate(S.period.from)+' إلى '+shortDate(S.period.to)+(d.code?' · كود '+d.code:''));
  var sal=S.sal[d.key]||0;
  var p=C.payFor(d.ot,sal,d.rule||'iq',{mult:S.rules.mult,monthDays:S.rules.days});
  var hr=(S.hour[d.key]!=null)?S.hour[d.key]:p.hourly;
  var pay=Math.round(d.ot*S.rules.mult*hr);
  h+='<div class="sum"><b>'+C.fmtH(d.ot)+'</b> ساعة إضافي'
    +'<div class="kv"><span>أيام: '+d.days.length+'</span><span>ساعات العمل: '+fmt(d.work)+'</span>'
    +(sal?'<span>الراتب: '+money(sal)+'</span><span>أجر الساعة: '+money(hr)+'</span><span>قيمة الإضافي: '+money(pay)+' دينار</span>':'<span>الراتب مش متحدد</span>')+'</div></div>';
  h+='<table><thead><tr><th>اليوم</th><th>التاريخ</th><th>دخول</th><th>خروج</th><th>ساعات العمل</th><th>الإضافي</th></tr></thead><tbody>';
  d.days.forEach(function(x){
    var r=x.rec;
    h+='<tr><td>'+C.AR_D[r.d.wd]+'</td><td>'+r.d.d+'/'+r.d.m+'/'+r.d.y+'</td><td>'+C.fmtTime(r.inM)+'</td><td>'+C.fmtTime(r.outM)+'</td><td>'+C.fmtH(r.worked)+'</td><td>'+(x.ot>0?C.fmtH(x.ot):'—')+'</td></tr>';
  });
  h+='</tbody></table>';
  h+='<div class="ft"><span>ملحوظة: الإضافي معتمد على ساعات البصمة المسجلة عند الموارد البشرية.</span><span>'+new Date().toLocaleDateString('en-GB')+'</span></div>';
  doPrint(h);
}
function doPrint(html){
  $('#printArea').innerHTML=html;
  setTimeout(function(){ window.print(); },60);
}

/* ================= إعدادات ================= */
function renderSettings(){
  var box=$('#tabSettings');
  box.innerHTML='<div class="card">'
    +'<div class="ctitle">قواعد الحساب</div>'
    +'<div class="field"><div><div class="fl">حد الإضافي اليومي — عراقي</div><div class="fh">الساعات الزايدة عنه إضافي</div></div><input id="rIq" inputmode="decimal" value="'+String(S.rules.iq).replace('.',',')+'"></div>'
    +'<div class="field"><div><div class="fl">حد الإضافي اليومي — مصري</div><div class="fh">الساعات الزايدة عنه إضافي</div></div><input id="rEx" inputmode="decimal" value="'+String(S.rules.ex).replace('.',',')+'"></div>'
    +'<div class="field"><div><div class="fl">معامل ساعة الإضافي</div><div class="fh">ساعة ونص = 1,5</div></div><input id="rMult" inputmode="decimal" value="'+String(S.rules.mult).replace('.',',')+'"></div>'
    +'<div class="field"><div><div class="fl">أيام الشهر</div><div class="fh">بتُستخدم في أجر الساعة (الحالي 30)</div></div><input id="rDays" inputmode="numeric" value="'+S.rules.days+'"></div>'
    +'<div class="acts" style="margin-top:14px"><button class="btn ghost sm" id="rReset">إرجاع الافتراضي (8,5 / 10 / 1,5 / 30)</button></div>'
  +'</div>'
  +'<div class="card"><div class="ctitle">عن النسخة دي</div>'
    +'<div style="font-size:13px;line-height:1.9;color:var(--label2)">'
    +'نسخة محلية بالكامل من تطبيق الإضافي: بتقرا الملف من جهازك، بتحسب بنفس قواعد التطبيق الحالي، وبتصدّر إكسل أو PDF.<br>'
    +'مفيش شيت جوجل، مفيش توكن، ومفيش أي بيانات بتتخزن أو بتتبعت.<br>'
    +'أيام الشهر 30 ثابت، والجنسية بتتاخد من عمود «الجنسية» أو تاب «الموظفون»، ولو مش موجودة بتتحدد يدوي للجلسة.'
    +'</div></div>'
  +'<div class="card"><div class="ctitle">مسح البيانات</div>'
    +'<div style="font-size:13px;color:var(--label2);line-height:1.8">الملف اللي رفعته مش متخزن في أي مكان. تقدر تمسح كل حاجة دلوقتي من غير ما تقفل الصفحة.</div>'
    +'<div class="acts" style="margin-top:12px"><button class="btn danger" id="btnWipe2">مسح البيانات الآن</button></div></div>';
  function num(id){ var el=$(id); var v=C.arDigits(el.value).replace(/[^\d.]/g,'').replace('.', '.'); return parseFloat(v)||0; }
  $('#rIq').addEventListener('change',function(){ var v=num('#rIq'); if(v>0){S.rules.iq=v; applyRules(); render();} });
  $('#rEx').addEventListener('change',function(){ var v=num('#rEx'); if(v>0){S.rules.ex=v; applyRules(); render();} });
  $('#rMult').addEventListener('change',function(){ var v=num('#rMult'); if(v>0){S.rules.mult=v; render();} });
  $('#rDays').addEventListener('change',function(){ var v=Math.round(num('#rDays')); if(v>0){S.rules.days=v; render();} });
  $('#rReset').addEventListener('click',function(){ S.rules={iq:8.5,ex:10,mult:1.5,days:30}; applyRules(); render(); toast('رجعت القواعد الافتراضية'); });
  $('#btnWipe2').addEventListener('click',wipe);
}

/* ================= مسح ================= */
function wipe(){
  S.recs=[]; S.emps=[]; S.natFill=null; S.overrides={}; S.sal={}; S.hour={}; S.emp=null;
  S.fileName=''; S.fileSize=0; S.q='';
  $('#fileIn').value='';
  $('#scData').classList.add('hide');
  $('#scUpload').classList.remove('hide');
  $('#btnWipe').classList.add('hide');
  $('#tabSummary').innerHTML=''; $('#tabReport').innerHTML=''; $('#tabSettings').innerHTML='';
  $('#sheetWrap').classList.add('hide'); $('#sheetWrap').innerHTML='';
  document.body.style.overflow='';
  window.scrollTo(0,0);
  toast('تم مسح كل البيانات من الذاكرة');
}

/* ================= ربط ================= */
function init(){
  applyRules();
  $('#btnPick').addEventListener('click',pickFile);
  $('#drop').addEventListener('click',pickFile);
  $('#btnDemo').addEventListener('click',loadDemo);
  $('#btnChange').addEventListener('click',pickFile);
  $('#btnWipe').addEventListener('click',wipe);
  $('#fileIn').addEventListener('change',function(e){ handleFile(e.target.files&&e.target.files[0]); });
  var dz=$('#drop');
  ['dragenter','dragover'].forEach(function(ev){ dz.addEventListener(ev,function(e){ e.preventDefault(); dz.classList.add('over'); }); });
  ['dragleave','drop'].forEach(function(ev){ dz.addEventListener(ev,function(e){ e.preventDefault(); dz.classList.remove('over'); }); });
  dz.addEventListener('drop',function(e){ var f=e.dataTransfer&&e.dataTransfer.files&&e.dataTransfer.files[0]; if(f)handleFile(f); });
  $$('#tabs button').forEach(function(b){
    b.addEventListener('click',function(){
      S.tab=b.getAttribute('data-tab');
      $$('#tabs button').forEach(function(x){ x.classList.toggle('on',x===b); });
      $('#tabSummary').classList.toggle('hide',S.tab!=='summary');
      $('#tabReport').classList.toggle('hide',S.tab!=='report');
      $('#tabSettings').classList.toggle('hide',S.tab!=='settings');
      render();
    });
  });
  /* مسح تلقائي عند قفل الصفحة — مفيش أي تخزين دائم */
  window.addEventListener('pagehide',function(e){ if(!e.persisted) wipeSilent(); });
  window.addEventListener('beforeunload',wipeSilent);
  function wipeSilent(){ S.recs=[]; S.emps=[]; S.sal={}; S.hour={}; S.overrides={}; }
}
init();
})();
