/* v36-js */

/* ===== v36: analysis-in-words (top/bottom N) + faithful Excel import (numbers stay numbers, dates dd/mm/yyyy) ===== */
(function(){
  'use strict';
  function lat(s){return String(s==null?'':s).replace(/[\u0660-\u0669]/g,function(c){return String(c.charCodeAt(0)-1632)}).replace(/[\u06F0-\u06F9]/g,function(c){return String(c.charCodeAt(0)-1776)})}
  function colName(i){var s='';i=Number(i)+1;while(i>0){var m=(i-1)%26;s=String.fromCharCode(65+m)+s;i=Math.floor((i-1)/26)}return s}
  function colIdx(l){var s=0;l=String(l).toUpperCase();for(var i=0;i<l.length;i++)s=s*26+(l.charCodeAt(i)-64);return s-1}
  function norm(s){return lat(s).replace(/[\u064B-\u0652\u0670\u0640]/g,'').replace(/[\u0623\u0625\u0622\u0671]/g,'\u0627').replace(/\u0649/g,'\u064A').replace(/\u0629/g,'\u0647').replace(/\s+/g,' ').trim().toLowerCase()}
  function isEmpty(v){return v==null||String(v).trim()===''}
  function numOf(v){if(typeof v==='number')return isFinite(v)?v:null;var s=lat(v).replace(/,/g,'').replace(/\s/g,'').replace(/%/g,'');if(s===''||!/^[-+]?(\d+\.?\d*|\.\d+)$/.test(s))return null;return parseFloat(s)}
  function isNum(v){return numOf(v)!==null}
  function sheetOf(wb,name){if(name){var f=null;for(var i=0;i<wb.sheets.length;i++)if(wb.sheets[i].name===name)f=wb.sheets[i];if(f)return f}return wb.sheets[wb.active]||wb.sheets[0]}
  function padData(d){var out=[],w=0,i,j;for(i=0;i<d.length;i++)w=Math.max(w,(d[i]||[]).length);for(i=0;i<d.length;i++){var row=[];for(j=0;j<w;j++)row.push(d[i]&&d[i][j]!=null?d[i][j]:'');out.push(row)}return out.length?out:[['']]}
  function uniqueName(wb,name){var base=String(name||'شيت').replace(/[*?:\\\/\[\]]/g,'-').trim().slice(0,28)||'شيت',n=base,k=2,taken=function(x){return wb.sheets.some(function(s){return s.name===x})};while(taken(n))n=base+' '+k++;return n}
  function header(sh,c){return String(((sh.data||[])[0]||[])[c]==null?'':((sh.data||[])[0]||[])[c]).trim()}
  function findCol(sh,ref){if(ref==null)return -1;if(typeof ref==='number'&&ref>=0&&ref<1e3)return ref;var t=String(ref).trim();if(!t)return -1;var nt=norm(t);for(var c=0;c<((sh.data[0]||[]).length);c++)if(norm(header(sh,c))===nt)return c;if(/^[A-Za-z]{1,3}$/.test(t)){var k=colIdx(t);if(k>=0&&k<(sh.data[0]||[]).length)return k}for(var c2=0;c2<((sh.data[0]||[]).length);c2++){var h=norm(header(sh,c2));if(h&&(h.indexOf(nt)>=0||nt.indexOf(h)>=0))return c2}return -1}
  function bodyRows(sh){var out=[],d=sh.data||[];for(var r=1;r<d.length;r++){var row=d[r]||[];var any=false;for(var c=0;c<row.length;c++)if(!isEmpty(row[c]))any=true;if(any)out.push(r)}return out}
  function valueColGuess(sh,exclude){var d=sh.data||[],rows=bodyRows(sh),best=-1,bestScore=-1;for(var c=0;c<((d[0]||[]).length);c++){if(exclude!=null&&c===exclude)continue;var h=norm(header(sh,c));if(/تاريخ|date|يوم|شهر|سنه|سنة|كود|code|رقم قومي|id$|^id/.test(h))continue;var nums=0,tot=0;for(var i=0;i<rows.length;i++){var v=(d[rows[i]]||[])[c];if(isEmpty(v))continue;tot++;if(isNum(v))nums++}if(!tot)continue;var score=nums/tot;if(score>bestScore){bestScore=score;best=c}}return bestScore>=0.6?best:-1}
  function labelColGuess(sh,valCol){var d=sh.data||[],rows=bodyRows(sh);for(var c=0;c<((d[0]||[]).length);c++){if(c===valCol)continue;var nums=0,tot=0;for(var i=0;i<rows.length;i++){var v=(d[rows[i]]||[])[c];if(isEmpty(v))continue;tot++;if(isNum(v))nums++}if(tot&&nums/tot<0.5)return c}return valCol>0?0:-1}
  function nf(n){try{return Number(n).toLocaleString('en-US',{maximumFractionDigits:2})}catch(e){return String(n)}}

  function opTopN(wb,t){
    var sh=sheetOf(wb,t.sheet);
    var n=Math.max(1,Math.min(50,parseInt(lat(t.n||5),10)||5));
    var desc=String(t.order||'desc').toLowerCase()!=='asc';
    var valCol=t.value_column!=null?findCol(sh,t.value_column):-1;
    if(valCol<0)valCol=valueColGuess(sh,t.label_column!=null?findCol(sh,t.label_column):null);
    if(valCol<0)throw Error('محتاج أعرف عمود الأرقام اللي أحسب عليه — قولي اسم العمود (زي «الكمية» أو «المبيعات»).');
    var labCol=t.label_column!=null?findCol(sh,t.label_column):-1;
    if(labCol<0||labCol===valCol)labCol=labelColGuess(sh,valCol);
    if(labCol<0)labCol=valCol===0?1:0;
    var rows=[],d=sh.data;
    for(var r=1;r<d.length;r++){var row=d[r]||[];var v=numOf(row[valCol]);if(v===null)continue;rows.push([String(row[labCol]==null?'':row[labCol]),v,r])}
    if(!rows.length)throw Error('مفيش أرقام في العمود ده أحسب منها.');
    rows.sort(function(a,b){return desc?b[1]-a[1]:a[1]-b[1]});
    var top=rows.slice(0,n);
    var word=desc?'أعلى':'أقل';
    var name=uniqueName(wb,word+' '+n+(header(sh,labCol)?' ('+header(sh,labCol)+')':''));
    var data=[[header(sh,labCol)||'الاسم',header(sh,valCol)||'القيمة']];
    for(var i=0;i<top.length;i++)data.push([top[i][0],top[i][1]]);
    var sh2={name:name,data:padData(data),styles:{}};
    sh2.styles['A1']='font-weight:bold;background-color:#217346;color:#ffffff';
    sh2.styles['B1']='font-weight:bold;background-color:#217346;color:#ffffff';
    wb.sheets.push(sh2);
    wb.active=wb.sheets.length-1;
    wb.charts=wb.charts||[];
    wb.charts.push({type:'bar',title:name,sheet:name,label:0,values:[1],from:2,to:null,group:false});
    var say=top.slice(0,3).map(function(x){return x[0]+' ('+nf(x[1])+')'}).join('، ');
    return word+' '+top.length+' '+(header(sh,labCol)||'صف')+': '+say+' — عملتلك شيت "'+name+'" فيه الجدول والرسم.';
  }

  /* ---- local command understanding that runs before the old parser ---- */
  var RE_TOPSORT=/أعلى|اعلي|أعلا|الاعلي|الأعلى|اكبر|أكبر|الاكبر|الأكبر|top|highest|bottom|أقل|اقل|الاقل|الأقل|اصغر|أصغر|smallest|lowest/i;
  var RE_EXCLUDE=/(رتب|ترتيب|sort|order|اعرض|خلي بس|فلتر|filter|show only|لون|علم)/i;

  function translateFormula(sh,expr){
    var src=lat(expr).trim();
    if(!src)return null;
    var heads=[],c,cols=(sh.data[0]||[]).length;
    for(c=0;c<cols;c++){var h=header(sh,c);if(h)heads.push({n:norm(h),L:colName(c),len:h.length})}
    heads.sort(function(a,b){return b.len-a.len});
    var out='',i=0,guard=0;
    while(i<src.length&&guard++<400){
      var ch=src[i];
      if(ch===' '){i++;continue}
      if(/[0-9.]/.test(ch)){var num='';while(i<src.length&&/[0-9.]/.test(src[i])){num+=src[i++]}out+=num;continue}
      if('+-*/()'.indexOf(ch)>=0){out+=ch;i++;continue}
      var matched=null;
      for(var k=0;k<heads.length;k++){var hn=heads[k].n;if(hn&&norm(src.slice(i,i+heads[k].len))===hn){matched=heads[k];break}}
      if(matched){out+=matched.L+'{r}';i+=matched.len;continue}
      return null;
    }
    if(!out||!/[A-Z]/.test(out))return null;
    return '='+out;
  }


  /* ---- extra local intents the old parser misses ---- */
  var RE_CHART=/^(?:اعمل|ارسم|عمل|رسم|هات|عايز|عاوز|عايزه)\s*(?:لي|لى)?\s*(?:رسم|شكل|تشارت|chart|جراف|بياني|أعمدة|اعمدة|دائري|خطي|خط)/i;
  var RE_PCT=/نسب(?:ة|ه)\s*(?:مئوي(?:ة|ه))?\s*(?:ل|عن|من)?\s*(.{2,25})/i;
  var RE_NEWSHEET=/(?:ضيف|أضف|اضف|اعمل|زود|عايز)\s*(?:لي|لى)?\s*(?:شيت|ورقه|ورقة|صفحه|صفحة)\s*(.*)$/i;
  var RE_COUNT=/^(?:عد|احسب عدد|كم عدد)\s+(.{2,30})$/i;
  var sh_headers=[];
  function norm2(s){return norm(s).replace(/[؟?.,!]/g,'').trim()}
  function headerHas(txt){for(var i=0;i<sh_headers.length;i++){if(sh_headers[i]&&norm2(txt).indexOf(sh_headers[i])>=0)return true}return false}
  function prePlan2(text,wb){
    try{
      var sh=sheetOf(wb);if(!sh||!sh.data||sh.data.length<2)return null;
      var t=String(text||'').trim();if(!t)return null;
      sh_headers=[];
      for(var c=0;c<((sh.data[0]||[]).length);c++){var h=norm2(header(sh,c));if(h.length>=2)sh_headers.push(h)}
      if(RE_CHART.test(t)&&!headerHas(t)){
        var vc=valueColGuess(sh,null),lc=labelColGuess(sh,vc);
        if(vc>=0){
          var type=/دائري|دائره|pie/i.test(t)?'pie':(/خط|line/i.test(t)?'line':'bar');
          return {message:'',actions:[{type:'chart',chart_type:type,title:'رسم '+(header(sh,vc)||''),label_column:lc>=0?header(sh,lc):header(sh,0),value_columns:[header(sh,vc)]}]};
        }
      }
      if(RE_NEWSHEET.test(t)){
        var mm=RE_NEWSHEET.exec(t);
        var nm=String(mm[1]||'').replace(/["'«»]/g,'').replace(/^(?:اسمه|اسم|باسم)\s+/,'').trim();
        return {message:'',actions:[{type:'new_sheet',name:nm||'شيت '+(wb.sheets.length+1),data:[['']]}]};
      }
      if(/نسب/i.test(t)){
        var pm=RE_PCT.exec(t);var target=String((pm&&pm[1])||'').trim();
        var pc=findCol(sh,target);if(pc<0)pc=valueColGuess(sh,null);
        if(pc>=0)return {message:'',actions:[{type:'percent_of_total',column:header(sh,pc)||pc}]};
      }
      var cm=RE_COUNT.exec(t);
      if(cm){
        var cc=findCol(sh,String(cm[1]).trim());
        if(cc>=0){
          var last=1;for(var r=1;r<sh.data.length;r++){var row=sh.data[r]||[];for(var k=0;k<row.length;k++)if(!isEmpty(row[k]))last=r+1}
          var L=colName(cc),cells={};
          cells[L+(last+1)]='=COUNT('+L+'2:'+L+last+')';
          return {message:'',actions:[{type:'set_cells',cells:cells}]};
        }
      }
      if(/^freeze\s*$/i.test(t))return {message:'',actions:[{type:'freeze',on:'on'}]};
    }catch(e){}
    return null;
  }

  function prePlan(text,wb){
    try{
      if(!wb||!wb.sheets)return null;
      var sh=sheetOf(wb);if(!sh||!sh.data||sh.data.length<2)return null;
      var t=String(text||'').trim();if(!t)return null;
      /* 1) top/bottom N analysis */
      if(RE_TOPSORT.test(t)&&!RE_EXCLUDE.test(t)){
        var m=lat(t).match(/(\d{1,2})/);
        if(m){
          var n=parseInt(m[1],10);
          if(n>=1&&n<=50){
            var desc=!/أقل|اقل|اصغر|أصغر|smallest|lowest|bottom/i.test(t)||/أعلى|اعلي|اكبر|أكبر|top|highest/i.test(t);
            var valRef=null,labRef=null,cols2=(sh.data[0]||[]).length;
            for(var c=0;c<cols2;c++){var h=header(sh,c);if(!h)continue;var hn=norm(h);if(hn.length<2)continue;if(norm(t).indexOf(hn)>=0){if(isNum((sh.data[1]||[])[c])){if(valRef===null)valRef=c}else{if(labRef===null)labRef=c}}}
            return {message:'',actions:[{type:'top_n',n:n,order:desc?'desc':'asc',value_column:valRef,label_column:labRef}]};
          }
        }
      }
      /* 2) add a computed column from a plain arithmetic recipe: "ضيف عمود الإجمالي = الكمية * 2" */
      var mm=/^(.{0,40}?)(?:=|يساوي)(.{2,60})$/.exec(t);
      if(mm&&/عمود|احسب|حسب|زود|ضيف|أضف|اضف|اعمل|عايز|عاوز|عايزه|عاوزه/i.test(mm[1])){
        var left=mm[1].replace(/.*?(?:عمود|احسب|حسب|زود|ضيف|أضف|اضف|اعمل|عايز|عاوز|عايزه|عاوزه)\s*/,'').replace(/^(?:ال)?عمود\s+/,'').replace(/^(?:اسمه|باسم|اسم)\s+/,'').replace(/["'«»]/g,'').trim();
        var f=translateFormula(sh,mm[2]);
        if(f){
          var headName=left||'النتيجة';
          return {message:'',actions:[{type:'add_column',header:headName,position:'end',formula:f}]};
        }
      }
    }catch(e){}
    return prePlan2(text,wb);
  }


  /* ---- Excel-2010+ function names & VALUE -> names this engine understands ---- */
  var FNALIAS={'RANK.EQ':'RANK','RANK.AVG':'RANK','MODE.SNGL':'MODE','MODE.MULT':'MODE',
    'PERCENTILE.INC':'PERCENTILE','PERCENTILE.EXC':'PERCENTILE','QUARTILE.INC':'QUARTILE','QUARTILE.EXC':'QUARTILE',
    'STDEV.S':'STDEV','STDEV.P':'STDEVP','VAR.S':'VAR','VAR.P':'VARP',
    'NORM.DIST':'NORMDIST','NORM.INV':'NORMINV','NORM.S.DIST':'NORMSDIST','NORM.S.INV':'NORMSINV',
    'T.DIST':'TDIST','T.INV':'TINV','F.DIST':'FDIST','CHISQ.DIST':'CHIDIST','BINOM.DIST':'BINOMDIST',
    'EXPON.DIST':'EXPONDIST','POISSON.DIST':'POISSON','GAMMA.DIST':'GAMMADIST','LOGNORM.DIST':'LOGNORMDIST',
    'CEILING.MATH':'CEILING','FLOOR.MATH':'FLOOR','ISO.CEILING':'CEILING','CONCAT':'CONCATENATE','VALUE':'NUMBERVALUE'};
  function fixFormula(f){
    if(typeof f!=='string'||f.charAt(0)!=='=')return f;
    var out=f.replace(/^=@+/,'=').replace(/_xlfn\./gi,'').replace(/@(?=[A-Za-z(])/g,'');
    out=out.replace(/([A-Za-z][A-Za-z0-9]*)\.([A-Za-z][A-Za-z0-9]*)\s*\(/g,function(m,a,b){
      var k=(a+'.'+b).toUpperCase();return FNALIAS[k]?FNALIAS[k]+'(':m;
    });
    out=out.replace(/\bVALUE\s*\(/gi,'NUMBERVALUE(');
    return out;
  }
  window.__fixFormula=fixFormula;
  function sweepFormulas(){
    try{
      var A=window.__app;if(!A||!A.wb)return;
      var ae=document.activeElement;if(ae&&/^(INPUT|TEXTAREA)$/.test(ae.tagName))return;
      var sheets=A.wb.sheets||[];
      for(var si=0;si<sheets.length;si++){
        var sh=sheets[si];if(!sh||!sh.data)continue;
        var cells=null,n=0,total=0;
        for(var r=0;r<sh.data.length;r++){
          var row=sh.data[r];if(!row)continue;
          for(var c=0;c<row.length;c++){
            var v=row[c];
            if(typeof v!=='string'||v.charAt(0)!=='=')continue;
            total++;
            var fx=fixFormula(v);
            if(fx!==v){cells=cells||{};cells[colName(c)+(r+1)]=fx;n++}
          }
          if(total>60000)break;
        }
        if(n){try{A.runToolAction({type:'set_cells',sheet:sh.name,cells:cells},'توافق دوال إكسل')}catch(e){}}
      }
    }catch(e){}
  }
  setInterval(sweepFormulas,1500);

  /* ---- faithful Excel import ---- */
  function fmtDate(serial,z){
    try{
      var ms=Math.round((Number(serial)-25569)*86400000);
      var d=new Date(ms);
      if(isNaN(d.getTime()))return String(serial);
      var dd=('0'+d.getUTCDate()).slice(-2),mm=('0'+(d.getUTCMonth()+1)).slice(-2),yy=d.getUTCFullYear();
      var out=dd+'/'+mm+'/'+yy;
      if(/[hHsS]/.test(String(z||'').replace(/"[^"]*"/g,''))){out+=' '+('0'+d.getUTCHours()).slice(-2)+':'+('0'+d.getUTCMinutes()).slice(-2)}
      return out;
    }catch(e){return String(serial)}
  }
  window.__finishSheet=function(sheet,xl){
    try{
      var ref=xl&&xl['!ref'];if(!ref)return sheet;
      var m=/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(ref);if(!m)return sheet;
      var c0=colIdx(m[1]),r0=parseInt(m[2],10),c1=colIdx(m[3]),r1=parseInt(m[4],10);
      var fmtsByCol={};
      for(var r=r0;r<=r1;r++){
        for(var c=c0;c<=c1;c++){
          var cell=xl[colName(c)+r];if(!cell)continue;
          var row=sheet.data[r-r0];if(!row)continue;
          var z=String(cell.z||'');
          if(cell.t==='n'&&/[dmy]/i.test(z)&&!/[#0]/.test(z)){row[c-c0]=fmtDate(cell.v,z);continue}
          if(cell.t==='n'){row[c-c0]=Number(cell.v);if(z&&z!=='General'&&!/[dmy]/i.test(z)){var k=c-c0;fmtsByCol[k]=fmtsByCol[k]||{};fmtsByCol[k][z]=(fmtsByCol[k][z]||0)+1}}
        }
      }
      var fmts={},any=false;
      Object.keys(fmtsByCol).forEach(function(k){var best=null,bn=0;for(var z in fmtsByCol[k])if(fmtsByCol[k][z]>bn){bn=fmtsByCol[k][z];best=z}if(best){fmts[k]=best;any=true}});
      if(any)sheet.formats=fmts;
      try{for(var rr=0;rr<sheet.data.length;rr++){var rw=sheet.data[rr]||[];for(var cc=0;cc<rw.length;cc++){if(typeof rw[cc]==='string'&&rw[cc].charAt(0)==='=')rw[cc]=fixFormula(rw[cc])}}}catch(e){}
    }catch(e){}
    return sheet;
  };

  window.__extraOps={top_n:opTopN};
  window.__prePlan=prePlan;
  window.__extraPrompt='\n- top_n {value_column, label_column, n, order:"desc"|"asc"} builds a new sheet with the ranked table plus a bar chart. Use it for every "أعلى/أقل N" (top/bottom N) question instead of computing the ranking yourself, and never use search for it.\n';
})();



/* v37-js */

/* ===== v37: accessibility + icon + label fixes ===== */
(function(){
  var ICON={
    search:'<circle cx="11" cy="11" r="7"/><path d="m20 20-3.5-3.5"/>',
    template:'<rect x="3" y="3" width="18" height="18" rx="2"/><path d="M3 9h18M9 21V9"/>',
    dashboard:'<rect x="3" y="3" width="7" height="9" rx="1"/><rect x="14" y="3" width="7" height="5" rx="1"/><rect x="14" y="12" width="7" height="9" rx="1"/><rect x="3" y="16" width="7" height="5" rx="1"/>',
    languages:'<path d="m5 8 6 6M4 14l6-6 2-3M2 5h12M7 2h1M22 22l-5-10-5 10M14 18h6"/>',
    presentation:'<path d="M2 3h20M3 3v11a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2V3M12 16v5M8 21h8"/>',
    palette:'<circle cx="13.5" cy="6.5" r=".5"/><circle cx="17.5" cy="10.5" r=".5"/><circle cx="8.5" cy="7.5" r=".5"/><circle cx="6.5" cy="12.5" r=".5"/><path d="M12 2a10 10 0 1 0 0 20c1.1 0 2-.9 2-2 0-.5-.2-1-.5-1.3-.3-.4-.5-.8-.5-1.2 0-1.1.9-2 2-2h2.5A4.5 4.5 0 0 0 22 11c0-5-4.5-9-10-9Z"/>',
    clipboardcheck:'<rect x="8" y="2" width="8" height="4" rx="1"/><path d="M16 4h2a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2h2M9 14l2 2 4-4"/>',
    spreadsheet:'<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><path d="M14 2v6h6M8 13h8M8 17h8M12 13v4"/>',
    printer:'<path d="M6 9V2h12v7M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2M6 14h12v8H6z"/>'
  };
  var ALIAS={searchc:'search',tpl:'template',dash:'dashboard',lang:'languages',present:'presentation',theme:'palette',clipcheck:'clipboardcheck',csv:'spreadsheet',xlsx:'spreadsheet',printer:'printer'};
  function svgFor(name){
    var d=ICON[name];if(!d)return null;
    return '<svg class="ic" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true" focusable="false">'+d+'</svg>';
  }
  function fixIcons(){
    document.querySelectorAll('[data-ic]').forEach(function(el){
      var name=ALIAS[el.dataset.ic]||el.dataset.ic;
      var svg=el.querySelector('svg');
      var shapes=svg?svg.querySelectorAll('path,circle,line,polyline,polygon,ellipse').length:0;
      if(!svg||shapes===0){
        var s=svgFor(name);
        if(s){ if(svg) svg.remove(); el.insertAdjacentHTML('afterbegin',s); }
      }
    });
  }
  function fixA11y(){
    document.querySelectorAll('.jtabs-headers').forEach(function(list){
      list.setAttribute('role','tablist');
      [].slice.call(list.children).forEach(function(ch){
        if(/jtabs-selected/.test(ch.className)){
          ch.setAttribute('role','tab');
          ch.setAttribute('aria-selected','true');
          if(!ch.hasAttribute('tabindex'))ch.setAttribute('tabindex','0');
        }else{
          ch.setAttribute('role','presentation');
          ch.removeAttribute('aria-selected');
          ch.removeAttribute('aria-expanded');
        }
      });
    });
    document.querySelectorAll('#palette').forEach(function(el){
      if(!el.getAttribute('role'))el.setAttribute('role','region');
      if(!el.getAttribute('aria-label'))el.setAttribute('aria-label','أدوات سريعة');
    });
    document.querySelectorAll('.sj-lead,.sj-offline,.fr-line').forEach(function(el,i){
      if(el.tagName==='FORM'){if(!el.getAttribute('aria-label'))el.setAttribute('aria-label','معلومة '+(i+1));return}
      if(!el.getAttribute('role'))el.setAttribute('role','region');
      if(!el.getAttribute('aria-label'))el.setAttribute('aria-label','معلومة '+(i+1));
    });
    var msg=document.getElementById('msg');
    if(msg){var box=msg.closest('.bar')||msg.parentElement;
      if(box&&!box.getAttribute('role')){box.setAttribute('role',box.tagName==='FORM'?'search':'region');box.setAttribute('aria-label','كتابة الأمر')}}
    document.querySelectorAll('#form').forEach(function(f){if(f.tagName==='FORM'&&f.getAttribute('role')==='region'){f.setAttribute('role','search')}});
    document.querySelectorAll('button').forEach(function(b){
      var r=b.getBoundingClientRect();
      if(r.width===0&&r.height===0){b.setAttribute('hidden','');b.setAttribute('aria-hidden','true');b.setAttribute('tabindex','-1')}
    });
    var f=document.querySelector('.fxic'); if(f){f.style.color='#3f4a45';f.style.fontSize='12px'}
  }
  var st=document.createElement('style');
  st.textContent='.tools .lb{font-size:11px !important;line-height:1.15}.jtabs-selected:focus-visible{outline:2px solid var(--ac,#0b6b57);outline-offset:2px}';
  document.head.appendChild(st);
  function boot(){
    if(!window.__app||!window.__app.wb)return false;
    try{fixIcons();fixA11y()}catch(e){}
    return true;
  }
  if(!boot()){
    var n=0,iv=setInterval(function(){n++;if(boot()||n>80)clearInterval(iv)},250);
    window.addEventListener('load',boot);
  }
  setTimeout(boot,1200);setTimeout(boot,3000);
  window.__a11y={fix:function(){fixIcons();fixA11y()}};
})();



/* v38-js */

/* ===== v38: Excel-style error display in cells (Error: #NUM! -> #NUM!) ===== */
(function(){
  var MAP={'#VALUE!':'#VALUE!','#NUM!':'#NUM!','#DIV/0!':'#DIV/0!','#N/A':'#N/A','#NAME?':'#NAME?','#REF!':'#REF!','#NULL!':'#NULL!'};
  function clean(txt){
    var m=/^\s*Error:\s*(#?[A-Z0-9\/]+!?|\?\S*)\s*$/.exec(txt||'');
    if(!m)return null;
    var code=m[1];
    if(code.charAt(0)!=='#')code='#'+code;
    return MAP[code]||code;
  }
  function sweep(){
    try{
      var tds=document.querySelectorAll('.jss_worksheet td');
      for(var i=0;i<tds.length;i++){
        var td=tds[i];
        var t=td.textContent;
        if(t&&t.indexOf('Error:')>=0){
          var fixed=clean(t);
          if(fixed){
            var target=td.querySelector('.jss_cell')||td;
            if(target.textContent!==fixed)target.textContent=fixed;
            td.setAttribute('data-sa-err',fixed);
            td.title=fixed;
          }
        }
      }
    }catch(e){}
  }
  setInterval(sweep,700);
  document.addEventListener('click',function(){setTimeout(sweep,120)},true);
  window.__errfix=sweep;
})();

