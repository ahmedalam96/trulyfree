/* TrulyFree data worker: parsing, comparing, profiling and exporting large tables off the main thread. */
importScripts('papaparse.min.js','xlsx.full.min.js','../jszip.min.js');
var S={A:null,B:null},D=null,VIEW=null,VSIG='';
function post(id,ok,data,tr){postMessage({id:id,ok:ok,data:data},tr||[])}
function prog(id,p,text){postMessage({id:id,prog:p,text:text})}
onmessage=function(e){var m=e.data;Promise.resolve().then(function(){return H[m.t](m)}).then(function(r){post(m.id,true,r&&r.__tr?r.v:r,r&&r.__tr?r.tr:[])}).catch(function(err){post(m.id,false,String(err&&err.message||err))})};
function cell(r,c){var v=r[c];return v===undefined||v===null?'':(typeof v==='string'?v:String(v))}
function colNames(s,has){
 var n=s.ncols,out=[],seen={};
 for(var i=0;i<n;i++){var nm=has&&s.raw[0]?String(cell(s.raw[0],i)).trim():'';if(!nm)nm='Column '+(i+1);var b=nm,k=2;while(seen[nm.toLowerCase()]){nm=b+'_'+k++}seen[nm.toLowerCase()]=1;out.push(nm)}
 return out}
function finish(side,name,raw,extra){
 var n=0,lim=Math.min(raw.length,2000);for(var i=0;i<lim;i++)if(raw[i].length>n)n=raw[i].length;
 for(var j=lim;j<raw.length;j++)if(raw[j].length>n)n=raw[j].length;
 var s=S[side]={name:name,raw:raw,ncols:n,wb:null,sheets:null,sheet:null};if(extra)for(var k in extra)s[k]=extra[k];return s}
function info(side,has){
 var s=S[side],nm=colNames(s,has),off=has?1:0,pv=[];
 for(var i=off;i<Math.min(s.raw.length,off+8);i++){var r=[];for(var c=0;c<s.ncols;c++)r.push(cell(s.raw[i],c));pv.push(r)}
 return{name:s.name,rows:Math.max(0,s.raw.length-off),cols:nm,sheets:s.sheets,sheet:s.sheet,preview:pv,delim:s.delim||null,enc:s.enc||null}}
function sheetRows(wb,name){
 var ws=wb.Sheets[name];if(!ws)return[];
 return XLSX.utils.sheet_to_json(ws,{header:1,raw:false,defval:'',blankrows:false,dateNF:'yyyy-mm-dd'})}
var H={};
H.load=async function(m){
 var f=m.file,ext=(f.name.split('.').pop()||'').toLowerCase(),side=m.side;
 if(['xls','xlsx','xlsm','xlsb','ods','fods','xml','numbers'].indexOf(ext)>=0){
  prog(m.id,.1,'Reading the workbook…');
  var ab=await f.arrayBuffer();prog(m.id,.3,'Unpacking the workbook (large Excel files are slow)…');
  var wb;try{wb=XLSX.read(ab,{type:'array',dense:true,cellDates:true,cellNF:false,cellText:true})}catch(err){throw new Error('Could not read this Excel file. It may be password protected or damaged. ('+(err.message||err)+')')}
  ab=null;var names=wb.SheetNames;if(!names.length)throw new Error('This workbook has no sheets.');
  prog(m.id,.7,'Reading sheet "'+names[0]+'"…');
  var raw=sheetRows(wb,names[0]);var s=finish(side,f.name,raw,{wb:wb,sheets:names,sheet:names[0]});return info(side,m.has)}
 prog(m.id,.05,'Reading the file…');
 var text;
 var autoEnc=null;
 if(!m.enc||/^utf-?8$/i.test(m.enc)){var ab2=await f.arrayBuffer();text=new TextDecoder('utf-8').decode(ab2);if(text.indexOf('\uFFFD')>=0){text=new TextDecoder('windows-1252').decode(ab2);autoEnc='windows-1252'}ab2=null}else{text=new TextDecoder(m.enc).decode(await f.arrayBuffer())}
 if(text.charCodeAt(0)===0xFEFF)text=text.slice(1);
 var rows=[],total=text.length,delim=null;
 await new Promise(function(res,rej){
  Papa.parse(text,{delimiter:'',delimitersToGuess:[',',';','\t','|'],skipEmptyLines:'greedy',chunkSize:1024*1024*8,
   chunk:function(r){var d=r.data;for(var i=0;i<d.length;i++)rows.push(d[i]);if(!delim&&r.meta&&r.meta.delimiter)delim=r.meta.delimiter;prog(m.id,.1+.85*Math.min(1,r.meta.cursor/total),'Parsing… '+rows.length.toLocaleString()+' rows')},
   complete:res,error:rej})});
 text=null;
 if(!rows.length)throw new Error('No rows found in this file.');
 finish(side,f.name,rows,{delim:delim,enc:autoEnc});return info(side,m.has)};
H.sheet=function(m){var s=S[m.side];s.raw=sheetRows(s.wb,m.sheet);var n=0;for(var i=0;i<s.raw.length;i++)if(s.raw[i].length>n)n=s.raw[i].length;s.ncols=n;s.sheet=m.sheet;return info(m.side,m.has)};
H.info=function(m){return info(m.side,m.has)};
H.swap=function(){var t=S.A;S.A=S.B;S.B=t;D=null;VIEW=null;return 1};
H.free=function(m){S[m.side]=null;D=null;VIEW=null;return 1};
/* ---------- helpers for comparing ---------- */
var NR=/^[-+]?(\d{1,3}(,\d{3})+|\d+)?(\.\d+)?([eE][-+]?\d+)?%?$/;
function toNum(s){
 if(s===''||s.length>40)return NaN;var c=s.charCodeAt(0);
 if(c===36||c===8364||c===163||c===165)s=s.slice(1);else if((c===45||c===43)&&s.length>1){var c2=s.charCodeAt(1);if(c2===36||c2===8364||c2===163||c2===165)s=s[0]+s.slice(2)}
 if(!NR.test(s))return NaN;var pct=false;if(s.charCodeAt(s.length-1)===37){pct=true;s=s.slice(0,-1)}
 if(s.indexOf(',')>=0)s=s.replace(/,/g,'');var n=+s;if(n!==n)return NaN;return pct?n/100:n}
function mk(o){
 return function eq(a,b){
  if(o.trim){a=a.trim();b=b.trim()}
  if(a===b)return true;
  var la=a.toLowerCase();if(o.icase&&la===b.toLowerCase())return true;
  if((la==='true'||la==='false')&&la===b.toLowerCase())return true;
  if(o.num){var x=toNum(a);if(x===x){var y=toNum(b);if(y===y)return Math.abs(x-y)<=(o.tol||0)+(o.tol?0:1e-12*Math.max(1,Math.abs(x)))}}
  return false}}
function normKey(v,o){if(o.trim)v=v.trim();if(o.icase)v=v.toLowerCase();return v}
H.suggest=function(m){
 var A=S.A,B=S.B;if(!A||!B)return[];
 var na=colNames(A,m.hasA),nb=colNames(B,m.hasB),bm={};nb.forEach(function(n,i){bm[n.trim().toLowerCase()]=i});
 var offA=m.hasA?1:0,out=[];
 for(var c=0;c<Math.min(na.length,12);c++){
  if(bm[na[c].trim().toLowerCase()]===undefined)continue;var seen=new Set(),ok=true;
  for(var i=offA;i<A.raw.length;i++){var v=cell(A.raw[i],c).trim();if(v===''||seen.has(v)){ok=false;break}seen.add(v)}
  if(ok){out.push(na[c]);break}}
 return out};
/* ---------- compare ---------- */
H.compare=function(m){
 var A=S.A,B=S.B,o=m.opts;if(!A||!B)throw new Error('Load both files first.');
 var na=colNames(A,o.hasA),nb=colNames(B,o.hasB),offA=o.hasA?1:0,offB=o.hasB?1:0,nA=A.raw.length-offA,nB=B.raw.length-offB;
 var ig={};(o.ignore||[]).forEach(function(n){ig[n.trim().toLowerCase()]=1});
 var bmap={};nb.forEach(function(n,i){bmap[n.trim().toLowerCase()]=i});
 var common=[],ca=[],cb=[],onlyA=[],onlyB=[];
 if(o.mode==='position'&&!o.hasA&&!o.hasB){var n=Math.min(na.length,nb.length);for(var i=0;i<n;i++){common.push('Column '+(i+1));ca.push(i);cb.push(i)}for(i=n;i<na.length;i++)onlyA.push(na[i]);for(i=n;i<nb.length;i++)onlyB.push(nb[i])}
 else{na.forEach(function(n,i){var k=n.trim().toLowerCase();if(bmap[k]!==undefined){if(!ig[k]){common.push(n);ca.push(i);cb.push(bmap[k])}}else onlyA.push(n)});
  var am={};na.forEach(function(n){am[n.trim().toLowerCase()]=1});nb.forEach(function(n){if(!am[n.trim().toLowerCase()])onlyB.push(n)})}
 if(!common.length)throw new Error('The two files have no column names in common. Check the "first row is a header" settings.');
 var eq=mk(o),st=[],ra=[],rb=[],chg=[],colN=new Array(common.length).fill(0),same=0,dupA=0,dupB=0;
 var kidx=[];
 if(o.mode==='key'){
  if(!o.keys||!o.keys.length)throw new Error('Pick at least one key column, or switch to "Match by row position".');
  o.keys.forEach(function(k){var p=common.findIndex(function(n){return n.toLowerCase()===k.toLowerCase()});if(p<0)throw new Error('Key column "'+k+'" must exist in both files.');kidx.push(p)})}
 var K=common.length,TOT=nA+nB,done=0;
 if(o.mode==='key'){
  var bmapK=new Map(),cnt=new Map();
  for(var j=0;j<nB;j++){var r=B.raw[j+offB],s='';for(var q=0;q<kidx.length;q++)s+=(q?'\u0001':'')+normKey(cell(r,cb[kidx[q]]),o);
   var c0=cnt.get(s)||0;if(c0)dupB++;cnt.set(s,c0+1);bmapK.set(c0?s+'\u0002'+c0:s,j);if(j%50000===0)prog(m.id,.3*j/nB,'Indexing file B…')}
  var used=new Uint8Array(nB);cnt=new Map();
  for(var i2=0;i2<nA;i2++){
   var rA=A.raw[i2+offA],s2='';for(var q2=0;q2<kidx.length;q2++)s2+=(q2?'\u0001':'')+normKey(cell(rA,ca[kidx[q2]]),o);
   var c1=cnt.get(s2)||0;if(c1)dupA++;cnt.set(s2,c1+1);var key=c1?s2+'\u0002'+c1:s2,jb=bmapK.get(key);
   if(jb===undefined){st.push(2);ra.push(i2);rb.push(-1);chg.push(null)}
   else{used[jb]=1;var rB=B.raw[jb+offB],ch=null;
    for(var c=0;c<K;c++){if(!eq(cell(rA,ca[c]),cell(rB,cb[c]))){(ch||(ch=[])).push(c);colN[c]++}}
    if(ch){st.push(0);ra.push(i2);rb.push(jb);chg.push(ch)}else same++}
   if(i2%50000===0)prog(m.id,.3+.65*i2/nA,'Comparing rows… '+i2.toLocaleString()+' of '+nA.toLocaleString())}
  for(var j2=0;j2<nB;j2++)if(!used[j2]){st.push(1);ra.push(-1);rb.push(j2);chg.push(null)}
 }else{
  var mx=Math.max(nA,nB);
  for(var i3=0;i3<mx;i3++){
   if(i3>=nA){st.push(1);ra.push(-1);rb.push(i3);chg.push(null)}
   else if(i3>=nB){st.push(2);ra.push(i3);rb.push(-1);chg.push(null)}
   else{var rA3=A.raw[i3+offA],rB3=B.raw[i3+offB],ch3=null;for(var c3=0;c3<K;c3++){if(!eq(cell(rA3,ca[c3]),cell(rB3,cb[c3]))){(ch3||(ch3=[])).push(c3);colN[c3]++}}
    if(ch3){st.push(0);ra.push(i3);rb.push(i3);chg.push(ch3)}else same++}
   if(i3%50000===0)prog(m.id,.95*i3/mx,'Comparing rows… '+i3.toLocaleString()+' of '+mx.toLocaleString())}}
 D={st:st,ra:ra,rb:rb,chg:chg,common:common,ca:ca,cb:cb,offA:offA,offB:offB,kidx:kidx,mode:o.mode,A:A,B:B};VIEW=null;VSIG='';
 var cc=0,ad=0,rm=0;for(var t=0;t<st.length;t++){if(st[t]===0)cc++;else if(st[t]===1)ad++;else rm++}
 return{nA:nA,nB:nB,changed:cc,added:ad,removed:rm,same:same,dupA:dupA,dupB:dupB,common:common,onlyA:onlyA,onlyB:onlyB,
  colChanges:common.map(function(n,i){return{name:n,n:colN[i],i:i}}).filter(function(x){return x.n>0}).sort(function(a,b){return b.n-a.n}),keys:kidx.map(function(i){return common[i]})}};
/* ---------- results view ---------- */
function rowVals(d,i,side){
 var raw=side==='a'?D.A.raw:D.B.raw,idx=side==='a'?D.ra[i]:D.rb[i],off=side==='a'?D.offA:D.offB,cm=side==='a'?D.ca:D.cb;
 if(idx<0)return null;var r=raw[idx+off],out=new Array(cm.length);for(var c=0;c<cm.length;c++)out[c]=cell(r,cm[c]);return out}
function buildView(f){
 var sig=JSON.stringify(f);if(VIEW&&VSIG===sig)return VIEW;
 var v=[],q=(f.q||'').trim().toLowerCase(),fs=f.s,col=f.col;
 for(var i=0;i<D.st.length;i++){
  var s=D.st[i];if(fs!=='all'&&!((fs==='changed'&&s===0)||(fs==='added'&&s===1)||(fs==='removed'&&s===2)))continue;
  if(col!=null&&col>=0&&!(D.chg[i]&&D.chg[i].indexOf(col)>=0))continue;
  if(q){var a=rowVals(D,i,'a'),b=rowVals(D,i,'b'),hit=false,arr=[a,b];for(var z=0;z<2&&!hit;z++){var x=arr[z];if(!x)continue;for(var c=0;c<x.length;c++)if(x[c].toLowerCase().indexOf(q)>=0){hit=true;break}}if(!hit)continue}
  v.push(i)}
 VIEW=v;VSIG=sig;return v}
H.count=function(m){return buildView(m.f).length};
H.rows=function(m){
 var v=buildView(m.f),out=[];
 for(var k=m.from;k<Math.min(v.length,m.from+m.n);k++){var i=v[k];
  out.push({s:D.st[i],ra:D.ra[i]<0?null:D.ra[i]+D.offA+1,rb:D.rb[i]<0?null:D.rb[i]+D.offB+1,a:rowVals(D,i,'a'),b:rowVals(D,i,'b'),ch:D.chg[i]||[]})}
 return out};
/* ---------- profile ---------- */
function cyrb(str){var h1=0xdeadbeef,h2=0x41c6ce57;for(var i=0,ch;i<str.length;i++){ch=str.charCodeAt(i);h1=Math.imul(h1^ch,2654435761);h2=Math.imul(h2^ch,1597334677)}h1=Math.imul(h1^(h1>>>16),2246822507)^Math.imul(h2^(h2>>>13),3266489909);h2=Math.imul(h2^(h2>>>16),2246822507)^Math.imul(h1^(h1>>>13),3266489909);return 4294967296*(2097151&h2)+(h1>>>0)}
var DT=/^(\d{4}[-\/]\d{1,2}[-\/]\d{1,2}([ T]\d{1,2}:\d{2}(:\d{2})?)?|\d{1,2}[-\/]\d{1,2}[-\/]\d{2,4})$/;
H.profile=function(m){
 var s=S[m.side];if(!s)throw new Error('Load the file first.');
 var nm=colNames(s,m.has),off=m.has?1:0,n=s.raw.length-off,CAP=100000,cols=[];
 for(var c=0;c<nm.length;c++){
  var cnt=new Map(),capped=false,filled=0,num=[],isN=0,isD=0,isB=0,minL=1e9,maxL=0;
  for(var i=0;i<n;i++){var v=cell(s.raw[i+off],c),t=v.trim();if(t==='')continue;filled++;
   var L=v.length;if(L<minL)minL=L;if(L>maxL)maxL=L;
   var x=toNum(t);if(x===x){isN++;num.push(x)}else if(DT.test(t))isD++;else{var lw=t.toLowerCase();if(lw==='true'||lw==='false'||lw==='yes'||lw==='no')isB++}
   var g=cnt.get(t);if(g!==undefined)cnt.set(t,g+1);else if(cnt.size<CAP)cnt.set(t,1);else capped=true}
  var type=filled===0?'empty':isN>=filled*.95?'number':isD>=filled*.95?'date':isB>=filled*.95?'boolean':'text';
  var top=Array.from(cnt.entries()).sort(function(a,b){return b[1]-a[1]}).slice(0,5);
  var o={name:nm[c],type:type,filled:filled,missing:n-filled,uniq:cnt.size,uniqCapped:capped,top:top,minLen:filled?minL:0,maxLen:maxL};
  if(type==='number'&&num.length){var f64=Float64Array.from(num).sort(),sum=0;for(var q=0;q<f64.length;q++)sum+=f64[q];var med=f64.length%2?f64[(f64.length-1)/2]:(f64[f64.length/2-1]+f64[f64.length/2])/2;
   o.min=f64[0];o.max=f64[f64.length-1];o.mean=sum/f64.length;o.median=med;o.sum=sum;o.p25=f64[Math.floor((f64.length-1)*.25)];o.p75=f64[Math.floor((f64.length-1)*.75)]}
  if(type==='text'||type==='date'){var mn=null,mxv=null;if(type==='date'){cnt.forEach(function(_,k){if(mn===null||k<mn)mn=k;if(mxv===null||k>mxv)mxv=k});o.minText=mn;o.maxText=mxv}}
  cols.push(o);prog(m.id,(c+1)/nm.length,'Profiling column '+(c+1)+' of '+nm.length+'…')}
 var seen=new Set(),dup=0,empty=0;
 for(var r=0;r<n;r++){var row=s.raw[r+off],parts='',any=false;for(var k=0;k<nm.length;k++){var vv=cell(row,k);if(vv.trim()!=='')any=true;parts+=vv+'\u0001'}
  if(!any){empty++;continue}var h=cyrb(parts);if(seen.has(h))dup++;else seen.add(h)}
 return{rows:n,cols:cols,dupRows:dup,emptyRows:empty}};
/* ---------- exports ---------- */
function csvCell(v){v=String(v==null?'':v);return /[",\r\n]/.test(v)||/^[=+\-@]/.test(v)&&false?'"'+v.replace(/"/g,'""')+'"':v}
function csvLine(a){return a.map(csvCell).join(',')}
function keyOf(i){if(!D.kidx.length)return'';var a=rowVals(D,i,D.ra[i]>=0?'a':'b');return D.kidx.map(function(k){return a?a[k]:''}).join(' | ')}
function statusName(s){return s===0?'Changed':s===1?'Added':'Removed'}
H.export=async function(m){
 var v=buildView(m.f),K=D.common.length;
 if(m.kind==='csv-long'||m.kind==='csv-wide'){
  var parts=['\uFEFF'],buf=[];
  if(m.kind==='csv-long')buf.push(csvLine(['Status','Row in A','Row in B','Key','Column','Value in A','Value in B']));
  else{var hd=['Status','Row in A','Row in B','Changed columns'];D.common.forEach(function(n){hd.push(n+' (A)');hd.push(n+' (B)')});buf.push(csvLine(hd))}
  for(var k=0;k<v.length;k++){var i=v[k],s=D.st[i],a=rowVals(D,i,'a'),b=rowVals(D,i,'b'),ra=D.ra[i]<0?'':D.ra[i]+D.offA+1,rb=D.rb[i]<0?'':D.rb[i]+D.offB+1;
   if(m.kind==='csv-long'){
    if(s===0){var ch=D.chg[i];for(var z=0;z<ch.length;z++)buf.push(csvLine(['Changed',ra,rb,keyOf(i),D.common[ch[z]],a[ch[z]],b[ch[z]]]))}
    else buf.push(csvLine([statusName(s),ra,rb,keyOf(i),'(whole row)',a?a.join(' | '):'',b?b.join(' | '):'']))}
   else{var row=[statusName(s),ra,rb,(D.chg[i]||[]).map(function(c){return D.common[c]}).join('; ')];for(var c=0;c<K;c++){row.push(a?a[c]:'');row.push(b?b[c]:'')}buf.push(csvLine(row))}
   if(buf.length>=5000){parts.push(buf.join('\r\n')+'\r\n');buf=[]}
   if(k%50000===0)prog(m.id,k/v.length,'Writing CSV…')}
  if(buf.length)parts.push(buf.join('\r\n')+'\r\n');
  return{blob:new Blob(parts,{type:'text/csv'}),name:m.kind==='csv-long'?'differences-by-cell.csv':'differences-side-by-side.csv',rows:v.length}}
 /* xlsx with highlights, hand written so colors work */
 if(v.length>300000)throw new Error('That is '+v.length.toLocaleString()+' rows, too many for a highlighted Excel file. Use a filter, or export CSV.');
 var esc=function(x){return String(x).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g,'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;')};
 var colL=function(n){var s='';n++;while(n>0){var r=(n-1)%26;s=String.fromCharCode(65+r)+s;n=(n-r-1)/26|0}return s};
 var hdr=['Status','Row in A','Row in B','Changed columns'].concat(D.common),rows=[];
 var cs=function(ci,ri,val,st){return'<c r="'+colL(ci)+ri+'" t="inlineStr"'+(st?' s="'+st+'"':'')+'><is><t xml:space="preserve">'+esc(val)+'</t></is></c>'};
 var cn=function(ci,ri,val,st){return'<c r="'+colL(ci)+ri+'"'+(st?' s="'+st+'"':'')+'><v>'+val+'</v></c>'};
 var PN=/^-?(0|[1-9]\d{0,14})(\.\d{1,10})?$/;
 rows.push('<row r="1">'+hdr.map(function(h,ci){return cs(ci,1,h,4)}).join('')+'</row>');
 for(var k2=0;k2<v.length;k2++){var i2=v[k2],s2=D.st[i2],a2=rowVals(D,i2,'a'),b2=rowVals(D,i2,'b'),ri=k2+2,chs=D.chg[i2]||[];
  var base=s2===1?2:s2===2?3:0,x='<row r="'+ri+'">';
  x+=cs(0,ri,statusName(s2),base)+(D.ra[i2]>=0?cn(1,ri,D.ra[i2]+D.offA+1,base):cs(1,ri,'',base))+(D.rb[i2]>=0?cn(2,ri,D.rb[i2]+D.offB+1,base):cs(2,ri,'',base))+cs(3,ri,chs.map(function(c){return D.common[c]}).join('; '),base);
  for(var c2=0;c2<K;c2++){var isCh=chs.indexOf(c2)>=0,val=isCh?a2[c2]+'  →  '+b2[c2]:(s2===2?a2[c2]:b2[c2]);
   if(isCh)x+=cs(4+c2,ri,val,1);else if(PN.test(val))x+=cn(4+c2,ri,val,base);else x+=cs(4+c2,ri,val,base)}
  rows.push(x+'</row>');if(k2%20000===0)prog(m.id,.8*k2/v.length,'Building Excel file…')}
 var lastCol=colL(hdr.length-1);
 var sheet='<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols><col min="1" max="1" width="11" customWidth="1"/><col min="2" max="3" width="9" customWidth="1"/><col min="4" max="4" width="22" customWidth="1"/><col min="5" max="'+hdr.length+'" width="22" customWidth="1"/></cols><sheetData>'+rows.join('')+'</sheetData><autoFilter ref="A1:'+lastCol+(v.length+1)+'"/></worksheet>';
 var styles='<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="6"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFF2A8"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFCFF0D6"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFF8D0CC"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFE5E7EB"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="5"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="0" fillId="2" borderId="0" xfId="0" applyFill="1"/><xf numFmtId="0" fontId="0" fillId="3" borderId="0" xfId="0" applyFill="1"/><xf numFmtId="0" fontId="0" fillId="4" borderId="0" xfId="0" applyFill="1"/><xf numFmtId="0" fontId="1" fillId="5" borderId="0" xfId="0" applyFill="1" applyFont="1"/></cellXfs></styleSheet>';
 var z=new JSZip();
 z.file('[Content_Types].xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>');
 z.file('_rels/.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
 z.file('xl/workbook.xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Differences" sheetId="1" r:id="rId1"/></sheets></workbook>');
 z.file('xl/_rels/workbook.xml.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
 z.file('xl/styles.xml',styles);z.file('xl/worksheets/sheet1.xml',sheet);
 prog(m.id,.9,'Compressing…');
 var blob=await z.generateAsync({type:'blob',compression:'DEFLATE',compressionOptions:{level:3}});
 return{blob:blob,name:'differences-highlighted.xlsx',rows:v.length}};
