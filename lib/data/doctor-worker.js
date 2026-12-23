/* TrulyFree Data Doctor worker: loads a table, finds problems, applies safe fixes, suggests charts, exports. Runs off the main thread. */
importScripts('papaparse.min.js','xlsx.full.min.js','../jszip.min.js');
var S=null,UNDO=[],LAST=null,APPLIED=0;
function post(id,ok,data){postMessage({id:id,ok:ok,data:data})}
function prog(id,p,text){postMessage({id:id,prog:p,text:text})}
onmessage=function(e){var m=e.data;Promise.resolve().then(function(){return H[m.t](m)}).then(function(r){post(m.id,true,r)}).catch(function(err){post(m.id,false,String(err&&err.message||err))})};
var H={};
/* ---------------- loading ---------------- */
function sheetRows(wb,name){var ws=wb.Sheets[name];if(!ws)return[];return XLSX.utils.sheet_to_json(ws,{header:1,raw:true,defval:'',blankrows:false})}
function xDate(d){if(isNaN(d.getTime()))return '';var y=d.getFullYear(),mo=d.getMonth()+1,da=d.getDate(),h=d.getHours(),mi=d.getMinutes(),se=d.getSeconds();if(se>=30){mi++;if(mi===60){mi=0;h++}}var o=y+'-'+p2(mo)+'-'+p2(da);if(h||mi)o+=' '+p2(h%24)+':'+p2(mi);return o}
function setup(has){
 var raw=S.raw,n=0,i,j;
 for(i=0;i<raw.length;i++)if(raw[i].length>n)n=raw[i].length;
 var off=has?1:0,names=[],seen={};
 for(j=0;j<n;j++){var nm=has&&raw[0]&&raw[0][j]!=null?String(raw[0][j]).trim():'';if(!nm)nm='Column '+(j+1);var b=nm,k=2;while(seen[nm.toLowerCase()])nm=b+'_'+(k++);seen[nm.toLowerCase()]=1;names.push(nm)}
 var rows=raw.slice(off);
 for(i=0;i<rows.length;i++){var r=rows[i];for(j=0;j<n;j++){var v=r[j];if(typeof v!=='string')r[j]=v==null?'':(v instanceof Date?xDate(v):String(v))}r.length=n}
 S.cols=names;S.rows=rows;S.has=has;UNDO=[];LAST=null;APPLIED=0;
 return{name:S.name,rows:rows.length,cols:names.length,sheets:S.sheets||null,sheet:S.sheet||null,delim:S.delim||null}}
H.load=async function(m){
 var f=m.file,ext=(f.name.split('.').pop()||'').toLowerCase(),has=m.has!==false;
 if(['xls','xlsx','xlsm','xlsb','ods','fods','xml','numbers'].indexOf(ext)>=0){
  prog(m.id,.1,'Reading the workbook…');var ab=await f.arrayBuffer();prog(m.id,.3,'Unpacking the workbook (large Excel files take a while)…');
  var wb;try{wb=XLSX.read(ab,{type:'array',dense:true,cellDates:true,cellNF:false,cellText:true})}catch(err){throw new Error('Could not read this Excel file. It may be password protected or damaged.')}
  ab=null;var names=wb.SheetNames;if(!names.length)throw new Error('This workbook has no sheets.');
  prog(m.id,.7,'Reading sheet "'+names[0]+'"…');
  S={name:f.name,raw:sheetRows(wb,names[0]),wb:wb,sheets:names,sheet:names[0]};
  if(!S.raw.length)throw new Error('This sheet is empty.');return setup(has)}
 prog(m.id,.05,'Reading the file…');
 var ab2=await f.arrayBuffer(),text=new TextDecoder('utf-8').decode(ab2);if(text.indexOf('\uFFFD')>=0)text=new TextDecoder('windows-1252').decode(ab2);ab2=null;
 if(text.charCodeAt(0)===0xFEFF)text=text.slice(1);
 var rows=[],total=text.length,delim=null;
 await new Promise(function(res,rej){Papa.parse(text,{delimiter:'',delimitersToGuess:[',',';','\t','|'],skipEmptyLines:'greedy',chunkSize:1024*1024*8,
  chunk:function(r){var d=r.data;for(var i=0;i<d.length;i++)rows.push(d[i]);if(!delim&&r.meta&&r.meta.delimiter)delim=r.meta.delimiter;prog(m.id,.1+.8*Math.min(1,r.meta.cursor/total),'Reading… '+rows.length.toLocaleString()+' rows')},complete:res,error:rej})});
 text=null;if(!rows.length)throw new Error('No rows found in this file.');
 S={name:f.name,raw:rows,sheets:null,sheet:null,delim:delim};return setup(has)};
H.sheet=function(m){S.raw=sheetRows(S.wb,m.sheet);S.sheet=m.sheet;if(!S.raw.length)throw new Error('This sheet is empty.');return setup(S.has!==false)};
H.header=function(m){return setup(!!m.has)};
H.sample=function(m){S={name:m.name,raw:m.raw,sheets:null,sheet:null};return setup(true)};
/* ---------------- parsing helpers ---------------- */
var PH=/^(n\/a|n\.a\.?|na|nan|null|nil|none|undefined|unknown|missing|tbd|tba|#n\/a|#null!|#value!|#ref!|#div\/0!|#name\?|\?+|-+|–|—|\.)$/i;
var NUMRE=/^[-+]?(?:\d{1,3}(?:,\d{3})+|\d+)?(?:\.\d+)?(?:[eE][-+]?\d+)?$/,LF=0;
function numLoose(t){
 if(t.length>32)return NaN;var s=t,neg=false;LF=0;var c=s.charCodeAt(0);
 if(c===40&&s.charCodeAt(s.length-1)===41){neg=true;s=s.slice(1,-1).trim();LF=1;c=s.charCodeAt(0)}
 if(c===36||c===8364||c===163||c===165||c===8377){s=s.slice(1).trim();LF=1}
 else if((c===45||c===43)&&s.length>1){var c1=s.charCodeAt(1);if(c1===36||c1===8364||c1===163||c1===165){s=s[0]+s.slice(2).trim();LF=1}}
 if(s.charCodeAt(s.length-1)===37){s=s.slice(0,-1).trim();LF=2}
 if(s===''||!NUMRE.test(s)||s==='-'||s==='+'||s==='.')return NaN;
 if(s.indexOf(',')>=0){s=s.replace(/,/g,'');if(LF===0)LF=1}
 var n=+s;if(n!==n)return NaN;return neg?-n:n}
var MON={jan:1,feb:2,mar:3,apr:4,may:5,jun:6,jul:7,aug:8,sep:9,sept:9,oct:10,nov:11,dec:12,january:1,february:2,march:3,april:4,june:6,july:7,august:8,september:9,october:10,november:11,december:12};
var R_ISO=/^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T ](\d{1,2}):(\d{2})(?::(\d{2}))?(?:\.\d+)?(?:Z|[+-]\d{2}:?\d{2})?)?$/,R_YMD=/^(\d{4})[\/.](\d{1,2})[\/.](\d{1,2})$/,R_NN=/^(\d{1,2})([\/.\-])(\d{1,2})\2(\d{4}|\d{2})$/,R_N1=/^(\d{1,2})[ \-]([A-Za-z]{3,9})\.?,?[ \-](\d{4})$/,R_N2=/^([A-Za-z]{3,9})\.? (\d{1,2}),? (\d{4})$/;
var D={k:0,y:0,m:0,d:0,a:0,b:0,H:-1,M:0,S:0,fmt:''};
function dateMatch(t){
 if(t.length>32||t.length<6){D.k=0;return 0}var x;D.H=-1;
 if(x=R_ISO.exec(t)){D.k=1;D.y=+x[1];D.m=+x[2];D.d=+x[3];if(x[4]!==undefined){D.H=+x[4];D.M=+x[5];D.S=x[6]?+x[6]:0}D.fmt=D.H>=0?'yyyy-mm-dd hh:mm':'yyyy-mm-dd';return 1}
 if(x=R_YMD.exec(t)){D.k=1;D.y=+x[1];D.m=+x[2];D.d=+x[3];D.fmt='yyyy'+t.charAt(4)+'mm'+t.charAt(4)+'dd';return 1}
 if(x=R_NN.exec(t)){D.k=2;D.a=+x[1];D.b=+x[3];D.y=+x[4];if(x[4].length===2)D.y+=D.y<70?2000:1900;D.fmt='nn'+x[2]+'nn'+x[2]+(x[4].length===4?'yyyy':'yy');return 2}
 if(x=R_N1.exec(t)){var mo=MON[x[2].toLowerCase()];if(!mo){D.k=0;return 0}D.k=1;D.d=+x[1];D.m=mo;D.y=+x[3];D.fmt='d mon yyyy';return 3}
 if(x=R_N2.exec(t)){var mo2=MON[x[1].toLowerCase()];if(!mo2){D.k=0;return 0}D.k=1;D.m=mo2;D.d=+x[2];D.y=+x[3];D.fmt='mon d, yyyy';return 3}
 D.k=0;return 0}
function dim(y,m){return m===2?((y%4===0&&y%100!==0)||y%400===0?29:28):(m===4||m===6||m===9||m===11?30:31)}
function dateMs(order){ /* after dateMatch; returns ms or NaN if not a real calendar date */
 var y=D.y,m=D.m,d=D.d;if(D.k===2){if(order==='dmy'){d=D.a;m=D.b}else{m=D.a;d=D.b}}
 if(m<1||m>12||d<1||d>dim(y,m))return NaN;
 if(D.H>=0&&(D.H>23||D.M>59||D.S>59))return NaN;
 return Date.UTC(y,m-1,d,D.H>=0?D.H:0,D.M,D.S)}
function p2(n){return n<10?'0'+n:''+n}
function isoOut(ms,withTime){var dt=new Date(ms),s=dt.getUTCFullYear()+'-'+p2(dt.getUTCMonth()+1)+'-'+p2(dt.getUTCDate());if(withTime)s+=' '+p2(dt.getUTCHours())+':'+p2(dt.getUTCMinutes())+(dt.getUTCSeconds()?':'+p2(dt.getUTCSeconds()):'');return s}
function lev(a,b,mx){var la=a.length,lb=b.length;if(Math.abs(la-lb)>mx)return mx+1;var p=new Array(lb+1),q=new Array(lb+1),i,j;for(j=0;j<=lb;j++)p[j]=j;for(i=1;i<=la;i++){q[0]=i;var mn=q[0];for(j=1;j<=lb;j++){var cs=a.charCodeAt(i-1)===b.charCodeAt(j-1)?0:1;q[j]=Math.min(p[j]+1,q[j-1]+1,p[j-1]+cs);if(q[j]<mn)mn=q[j]}if(mn>mx)return mx+1;var t=p;p=q;q=t}return p[lb]}
function normKey(s){return s.toLowerCase().replace(/[^\p{L}\p{N}]+/gu,' ').trim()}
var CAP=2000;
function quant(sorted,p){var n=sorted.length;if(!n)return NaN;var h=(n-1)*p,lo=Math.floor(h),hi=Math.ceil(h);return sorted[lo]+(sorted[hi]-sorted[lo])*(h-lo)}
/* ---------------- analysis ---------------- */
H.analyze=function(m){VIEW=null;
 var rows=S.rows,N=rows.length,C=S.cols.length,issues=[],cols=[],IS={},uid=0,i,j,c,v,t;
 function add(o){o.id='i'+(uid++);if(o.idx&&o.idx.length>CAP)o.idx=o.idx.slice(0,CAP);issues.push(o);return o}
 prog(m.id,.02,'Checking rows…');
 /* row-level */
 var blank=[],dupIdx=[],dupCount=0,seenRow=new Map(),SK=new Uint8Array(N);
 for(i=0;i<N;i++){var r=rows[i],allE=true;for(j=0;j<C;j++){if(r[j].trim()!==''){allE=false;break}}
  if(allE){blank.push(i);SK[i]=2;continue}
  var key=r.join('\u0001');if(seenRow.has(key)){dupCount++;SK[i]=1;if(dupIdx.length<CAP)dupIdx.push(i)}else seenRow.set(key,i)}
 seenRow=null;
 if(dupCount)add({sev:0+(dupCount/N>.01?0:1),title:'Duplicate rows',count:dupCount,unit:'rows',col:-1,detail:dupCount.toLocaleString()+' rows are exact copies of an earlier row.',idx:dupIdx,fixes:[{key:'dedupe',label:'Remove duplicates',safe:true}]});
 if(blank.length)add({sev:2,title:'Blank rows',count:blank.length,unit:'rows',col:-1,detail:'Rows where every cell is empty.',idx:blank,fixes:[{key:'dropBlank',label:'Remove blank rows',safe:true}]});
 /* whitespace sweep (all columns, one pass) */
 var spN=new Array(C).fill(0),spI=[];for(j=0;j<C;j++)spI.push([]);
 for(i=0;i<N;i++){var rr=rows[i];for(j=0;j<C;j++){v=rr[j];var L=v.length;if(L&&(v.charCodeAt(0)<=32||v.charCodeAt(L-1)<=32||v.indexOf('  ')>=0||v.indexOf('\u00a0')>=0)){spN[j]++;if(spI[j].length<CAP)spI[j].push(i)}}}
 var spTot=0,spCols=0;for(j=0;j<C;j++)if(spN[j]){spTot+=spN[j];spCols++}
 /* per column */
 var today=Date.now(),charts=[],colData=[];
 for(c=0;c<C;c++){
  prog(m.id,.05+.8*(c/C),'Checking column '+(c+1)+' of '+C+': '+S.cols[c]);
  var name=S.cols[c];
  /* pass 1: infer the type from a sample */
  var step=Math.max(1,Math.floor(N/20000)),ne=0,cn=0,cd=0,lz=0,dmyEv=0,mdyEv=0;
  for(i=0;i<N;i+=step){t=rows[i][c].trim();if(t===''||PH.test(t))continue;ne++;
   var nv=numLoose(t);if(nv===nv){cn++;if(/^[-+]?0\d/.test(t))lz++;continue}
   var dk=dateMatch(t);if(dk){cd++;if(D.k===2){if(D.a>12)dmyEv++;if(D.b>12)mdyEv++}}}
  var type=ne===0?'empty':(cn/ne>=.8&&lz/Math.max(1,cn)<.05?'number':(cd/ne>=.85?'date':'text'));
  var emptyN=0,phN=0,phIdx=[],emptyIdx=[],info={name:name,idx:c,type:type},nums=null,dates=null,sorted=null;
  if(type==='number'){
   nums=new Float64Array(N).fill(NaN);var plain=0,fmtd=0,fmtIdx=[],txt=[],cnt=0;
   for(i=0;i<N;i++){t=rows[i][c].trim();if(t===''){if(SK[i]===2)continue;emptyN++;if(emptyIdx.length<CAP)emptyIdx.push(i);continue}
    if(PH.test(t)){phN++;if(phIdx.length<CAP)phIdx.push(i);continue}
    var x=numLoose(t);if(x===x){nums[i]=x;cnt++;if(LF===0)plain++;else if(LF===1){fmtd++;if(fmtIdx.length<CAP)fmtIdx.push(i)}}else{txt.push(i)}}
   sorted=new Float64Array(cnt);var q=0;for(i=0;i<N;i++){if(nums[i]===nums[i])sorted[q++]=nums[i]}sorted.sort();
   var mn=sorted[0],mx=sorted[cnt-1],q1=quant(sorted,.25),md=quant(sorted,.5),q3=quant(sorted,.75),sum=0;for(i=0;i<cnt;i++)sum+=sorted[i];
   var allInt=true;for(i=0;i<cnt&&allInt;i++)if(sorted[i]%1!==0)allInt=false;
   var dset=new Set(sorted),dist=dset.size;dset=null;
   var isYear=allInt&&mn>=1800&&mx<=2200&&/year|yr|^fy/i.test(name);
   info.type=allInt?'integer':'number';info.n=cnt;info.distinct=dist;info.stats={min:mn,max:mx,median:md,mean:sum/cnt,q1:q1,q3:q3};info.isYear=isYear;
   info.idLike=allInt&&dist>=cnt*.98&&cnt>20;
   /* issues: formatting, text, outliers, negatives */
   if(fmtd&&plain)add({sev:1,title:'Numbers formatted inconsistently',count:fmtd,unit:'cells',col:c,colName:name,detail:'Most values in "'+name+'" are plain numbers, but '+fmtd.toLocaleString()+' have currency symbols, commas or brackets.',idx:fmtIdx,fixes:[{key:'num',label:'Convert to plain numbers',safe:true,col:c}]});
   if(txt.length)add({sev:txt.length/Math.max(1,cnt)>.01?0:1,title:'Text inside a number column',count:txt.length,unit:'cells',col:c,colName:name,detail:'"'+name+'" is mostly numbers, but '+txt.length.toLocaleString()+' cells are text that cannot be read as a number.',idx:txt,fixes:[]});
   var iqr=q3-q1;if(iqr>0&&cnt>=20){var lo=q1-3*iqr,hi=q3+3*iqr,out=[],oc=0;for(i=0;i<N;i++){var nn=nums[i];if(nn===nn&&(nn<lo||nn>hi)){oc++;if(out.length<CAP)out.push(i)}}
    info.outliers=oc;info.fence=[lo,hi];
    if(oc)add({sev:1,title:'Extreme values',count:oc,unit:'cells',col:c,colName:name,detail:oc.toLocaleString()+(oc===1?' value':' values')+' in "'+name+'" fall far outside the normal range ('+fmtN(lo)+' to '+fmtN(hi)+'). They may be typos or real spikes, so check them before changing anything.',idx:out,fixes:[]})}
   var neg=0,negI=[];if(mn<0){for(i=0;i<N;i++){if(nums[i]<0){neg++;if(negI.length<CAP)negI.push(i)}}
    if(neg/cnt<.02)add({sev:1,title:'Unexpected negative numbers',count:neg,unit:'cells',col:c,colName:name,detail:'Almost every value in "'+name+'" is zero or higher, but '+neg.toLocaleString()+(neg===1?' is':' are')+' negative.',idx:negI,fixes:[]})}
   /* histogram */
   var hlo=mn,hhi=mx,beyond=0;if(info.fence){hlo=Math.max(mn,info.fence[0]);hhi=Math.min(mx,info.fence[1])}
   var nb=allInt&&hhi-hlo<24?(hhi-hlo+1):24;if(hhi===hlo)nb=1;var bins=new Array(nb).fill(0),w=(hhi-hlo)/nb||1;
   for(i=0;i<cnt;i++){var xv=sorted[i];if(xv<hlo||xv>hhi){beyond++;continue}var bi=Math.min(nb-1,Math.floor((xv-hlo)/w));bins[bi]++}
   info.viz={kind:'hist',bins:bins,lo:hlo,hi:hhi,beyond:beyond,w:w}
  } else if(type==='date'){
   var order=(dmyEv&&mdyEv)?'conflict':(dmyEv?'dmy':(mdyEv?'mdy':'ambiguous')),use=order==='dmy'?'dmy':'mdy';
   dates=new Float64Array(N).fill(NaN);var fm={},badI=[],txt2=[],oddI=[],cnt2=0,nnCount=0;
   for(i=0;i<N;i++){t=rows[i][c].trim();if(t===''){if(SK[i]===2)continue;emptyN++;if(emptyIdx.length<CAP)emptyIdx.push(i);continue}
    if(PH.test(t)){phN++;if(phIdx.length<CAP)phIdx.push(i);continue}
    var k=dateMatch(t);if(!k){txt2.push(i);continue}
    fm[D.fmt]=(fm[D.fmt]||0)+1;if(D.k===2)nnCount++;
    var ms=dateMs(use);if(ms!==ms){badI.push(i);continue}
    var yr=D.y;if(yr<1900||yr>new Date(today).getUTCFullYear()+25){oddI.push(i);continue}
    dates[i]=ms;cnt2++}
   var fk=Object.keys(fm).sort(function(a,b){return fm[b]-fm[a]}),mixedFmt=fk.filter(function(k){return fm[k]>=Math.max(2,cnt2*.02)});
   info.type='date';info.n=cnt2;info.formats=fk;
   var mnD=Infinity,mxD=-Infinity;for(i=0;i<N;i++){var dv=dates[i];if(dv===dv){if(dv<mnD)mnD=dv;if(dv>mxD)mxD=dv}}
   info.stats={min:mnD,max:mxD};info.distinct=null;info.dateOrder=order;
   if(mixedFmt.length>1){var dIdx=[];var main=mixedFmt[0];for(i=0;i<N&&dIdx.length<CAP;i++){t=rows[i][c].trim();if(t&&!PH.test(t)&&dateMatch(t)&&D.fmt!==main)dIdx.push(i)}
    var fxs=[];if(order==='conflict'){}else if(order==='ambiguous'&&nnCount){fxs=[{key:'date',label:'Standardize as day/month/year',col:c,params:{order:'dmy'}},{key:'date',label:'Standardize as month/day/year',col:c,params:{order:'mdy'}}]}else fxs=[{key:'date',label:'Standardize to YYYY-MM-DD',safe:true,col:c,params:{order:use}}];
    add({sev:0,title:'Dates in mixed formats',count:cnt2-fm[main],unit:'cells',col:c,colName:name,detail:'"'+name+'" uses '+mixedFmt.length+' date formats ('+mixedFmt.slice(0,3).join(', ')+'). Mixed formats break sorting and charts.',idx:dIdx,fixes:fxs})}
   else if(order==='ambiguous'&&nnCount>0&&fk.length&&fk[0].charAt(0)==='n'){add({sev:1,title:'Day and month order is unclear',count:nnCount,unit:'cells',col:c,colName:name,detail:'Every date in "'+name+'" could be day/month or month/day (for example 03/04/2024). Pick one so the column can be standardized.',idx:[],fixes:[{key:'date',label:'Standardize as day/month/year',col:c,params:{order:'dmy'}},{key:'date',label:'Standardize as month/day/year',col:c,params:{order:'mdy'}}]})}
   if(order==='conflict')add({sev:0,title:'Day and month order is mixed',count:nnCount,unit:'cells',col:c,colName:name,detail:'"'+name+'" has some dates that must be day/month and others that must be month/day. This needs a manual check.',idx:[],fixes:[]});
   if(badI.length)add({sev:0,title:'Dates that do not exist',count:badI.length,unit:'cells',col:c,colName:name,detail:'For example 31 February. These cannot be turned into real dates.',idx:badI,fixes:[]});
   if(oddI.length)add({sev:1,title:'Dates far outside the normal range',count:oddI.length,unit:'cells',col:c,colName:name,detail:'Before 1900 or more than 25 years in the future. These are often typos in the year.',idx:oddI,fixes:[]});
   if(txt2.length)add({sev:1,title:'Text inside a date column',count:txt2.length,unit:'cells',col:c,colName:name,detail:'"'+name+'" is mostly dates, but '+txt2.length.toLocaleString()+' cells are not dates.',idx:txt2,fixes:[]});
   /* timeline viz */
   if(cnt2){var span=(mxD-mnD)/86400000,byYear=span>3650,bm=new Map();for(i=0;i<N;i++){var d1=dates[i];if(d1===d1){var dd=new Date(d1),kk=byYear?dd.getUTCFullYear():dd.getUTCFullYear()*12+dd.getUTCMonth();bm.set(kk,(bm.get(kk)||0)+1)}}
    var ks=Array.from(bm.keys()).sort(function(a,b){return a-b}),pts=[],k0=ks[0],k1=ks[ks.length-1];
    for(var kq=k0;kq<=k1&&pts.length<400;kq++)pts.push({k:byYear?String(kq):Math.floor(kq/12)+'-'+p2(kq%12+1),c:bm.get(kq)||0});
    info.viz={kind:'time',points:pts,by:byYear?'year':'month'}}
  } else if(type==='text'||type==='number'&&false){
   var cm=new Map(),big=false,ctotal=0,codeLike=cn/Math.max(1,ne)>=.8&&lz/Math.max(1,cn)>=.05;
   for(i=0;i<N;i++){v=rows[i][c];t=v.trim();if(t===''){if(SK[i]===2)continue;emptyN++;if(emptyIdx.length<CAP)emptyIdx.push(i);continue}
    if(PH.test(t)){phN++;if(phIdx.length<CAP)phIdx.push(i);continue}
    ctotal++;if(cm.size<200000||cm.has(t)){cm.set(t,(cm.get(t)||0)+1)}else big=true}
   var dist2=cm.size;info.type='text';info.n=ctotal;info.distinct=big?'200000+':dist2;info.codeLike=codeLike;
   var ent=Array.from(cm.entries());ent.sort(function(a,b){return b[1]-a[1]});
   var top=ent.slice(0,12).map(function(e){return{label:e[0],count:e[1]}}),topSum=0;top.forEach(function(e){topSum+=e.count});
   info.viz={kind:'bars',items:top,other:ctotal-topSum,distinct:dist2};
   info.idLike=!big&&dist2>=ctotal*.98&&ctotal>20;
   info.stats={top:top.length?top[0].label:'',topCount:top.length?top[0].count:0};
   /* spelling variants and typos on category-like columns */
   if(!big&&dist2>1&&dist2<=5000&&!codeLike){
    var groups=new Map();ent.forEach(function(e){var k2=normKey(e[0]);if(!k2)return;var g=groups.get(k2);if(!g)groups.set(k2,g=[]);g.push(e)});
    var vmap={},vrows=0,vgroups=0;groups.forEach(function(g){if(g.length>1){vgroups++;var canon=g[0][0];for(var z=1;z<g.length;z++){vmap[g[z][0]]=canon;vrows+=g[z][1]}}});
    if(vrows){var vI=[];for(i=0;i<N&&vI.length<CAP;i++){t=rows[i][c].trim();if(vmap[t]!==undefined)vI.push(i)}
     var ex=[];Object.keys(vmap).slice(0,3).forEach(function(k3){ex.push('"'+k3+'" as "'+vmap[k3]+'"')});
     var iss=add({sev:1,title:'Same value spelled different ways',count:vrows,unit:'cells',col:c,colName:name,detail:'In "'+name+'", '+vgroups+' value'+(vgroups>1?'s are':' is')+' written with different capitals or spacing, such as '+ex.join(', ')+'. The fix uses the most common spelling.',idx:vI,fixes:[{key:'canon',label:'Use the most common spelling',safe:true,col:c}]});IS[iss.id]={map:vmap}}
    if(dist2<=400&&ctotal>=30){var base=[];groups.forEach(function(g){base.push(g[0])});var tmap={},trows=0,tn=0,rareMax=Math.max(3,Math.floor(ctotal*.012));
     base.forEach(function(e){if(e[1]>rareMax||e[0].length<4||/\d/.test(e[0]))return;var best=null,bd=9;var mxd=e[0].length>=9?2:1;
      for(var z=0;z<base.length;z++){var o=base[z];if(o===e||o[1]<Math.max(8,e[1]*8)||/\d/.test(o[0]))continue;var la=e[0].toLowerCase(),lb=o[0].toLowerCase(),d2=lev(la,lb,mxd);if(d2>mxd&&la.length===lb.length&&lev(la,lb,2)<=2&&la.split('').sort().join('')===lb.split('').sort().join(''))d2=mxd;if(d2<=mxd&&d2<bd){bd=d2;best=o[0]}}
      if(best){tmap[e[0]]=best;trows+=e[1];tn++}});
     if(trows){var tI=[];for(i=0;i<N&&tI.length<CAP;i++){t=rows[i][c].trim();if(tmap[t]!==undefined)tI.push(i)}
      var ex2=[];Object.keys(tmap).slice(0,3).forEach(function(k4){ex2.push('"'+k4+'" for "'+tmap[k4]+'"')});
      var iss2=add({sev:1,title:'Probable typos',count:trows,unit:'cells',col:c,colName:name,detail:'"'+name+'" has '+tn+' rare value'+(tn>1?'s':'')+' that look like misspellings of a common one: '+ex2.join(', ')+'.',idx:tI,fixes:[{key:'typos',label:'Correct the typos',safe:false,col:c}]});IS[iss2.id]={map:tmap}}}}
   /* emails */
   if(/e-?mail/i.test(name)){var eb=[],ec=0,ere=/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/;for(i=0;i<N;i++){t=rows[i][c].trim();if(t&&!PH.test(t)&&!ere.test(t)){ec++;if(eb.length<CAP)eb.push(i)}}
    if(ec)add({sev:1,title:'Invalid email addresses',count:ec,unit:'cells',col:c,colName:name,detail:ec.toLocaleString()+(ec===1?' value':' values')+' in "'+name+'" do not look like email addresses.',idx:eb,fixes:[]})}
  }
  if(type==='empty'){info.type='empty';info.n=0;info.distinct=0;info.viz=null;add({sev:2,title:'Empty column',count:N,unit:'cells',col:c,colName:name,detail:'"'+name+'" has no values at all.',idx:[],fixes:[{key:'dropCol',label:'Remove this column',safe:true,col:c}]})}
  /* duplicate IDs: nearly-unique key columns with repeats */
  if(type!=='empty'&&type!=='date'){var idName=/(^|[^a-z])(id|code|ref|key|sku|account|invoice|number|no)([^a-z]|$)/i.test(name);
   if(idName||(info.idLike&&info.type==='integer')){var cmap=new Map(),nx=0;for(i=0;i<N;i++){if(SK[i])continue;t=rows[i][c].trim();if(t===''||PH.test(t))continue;nx++;cmap.set(t,(cmap.get(t)||0)+1)}
    var rep=0,repI=[],repVals=0;if(nx>20&&cmap.size>=nx*.9&&cmap.size<nx){cmap.forEach(function(n2){if(n2>1){repVals++}});
     for(i=0;i<N;i++){if(SK[i])continue;t=rows[i][c].trim();if(t&&cmap.get(t)>1){rep++;if(repI.length<CAP)repI.push(i)}}
     if(rep)add({sev:0,title:'Repeated IDs',count:repVals,unit:'IDs',col:c,colName:name,detail:'"'+name+'" looks like a unique ID, but '+repVals.toLocaleString()+(repVals===1?' value appears':' values appear')+' more than once ('+rep.toLocaleString()+' rows).',idx:repI,fixes:[]})}
    cmap=null}}
  /* missing and placeholders */
  var miss=emptyN+phN;info.missing=miss;info.missingPct=N?miss/N:0;
  if(phN){var iph=add({sev:1,title:'Placeholders standing in for blanks',count:phN,unit:'cells',col:c,colName:name,detail:'"'+name+'" has '+phN.toLocaleString()+' values such as "N/A", "null" or "-". They are counted as text or errors by many tools.',idx:phIdx,fixes:[{key:'blank',label:'Replace with blanks',safe:true,col:c}]})}
  if(emptyN&&type!=='empty'){var pc=emptyN/N;add({sev:pc>.4?0:(pc>.05?1:2),title:'Missing values',count:emptyN,unit:'cells',col:c,colName:name,detail:'"'+name+'" is blank in '+emptyN.toLocaleString()+' rows ('+(pc*100<1?'<1':Math.round(pc*100))+'%).',idx:emptyIdx,fixes:[]})}
  if(spN[c]&&type!=='empty')add({sev:2,title:'Extra spaces',count:spN[c],unit:'cells',col:c,colName:name,detail:'"'+name+'" has leading, trailing or doubled spaces. They stop lookups and duplicate checks from matching.',idx:spI[c],fixes:[{key:'trim',label:'Remove extra spaces',safe:true,col:c}]});
  colData.push({nums:nums,dates:dates,info:info,sorted:sorted});cols.push(info)}
 /* ---------- charts ---------- */
 prog(m.id,.88,'Finding charts that fit…');
 var insights=[];try{var bc=buildCharts(rows,N,colData);charts=bc.charts;insights=bc.insights}catch(err){charts=[];insights=[];self.__err=String(err&&err.stack||err)}
 issues.sort(function(a,b){return a.sev-b.sev||b.count-a.count});
 LAST={IS:IS,cd:colData};var affected=0;
 return{file:{name:S.name,rows:N,cols:C,sheets:S.sheets||null,sheet:S.sheet||null,has:S.has},issues:issues,columns:cols,charts:charts,insights:insights,chartErr:self.__err||null,undo:UNDO.length,applied:APPLIED,names:S.cols}};
function fmtN(n){if(Math.abs(n)>=1e9)return(n/1e9).toFixed(1)+'B';if(Math.abs(n)>=1e6)return(n/1e6).toFixed(1)+'M';if(Math.abs(n)>=1e4)return Math.round(n).toLocaleString();return(Math.round(n*100)/100).toLocaleString()}
/* ---------------- chart suggestions (scored) ---------------- */
var SUMHINT=/(amount|total|sales|revenue|cost|qty|quantity|count|volume|usage|units|spend|payment|orders|price|fee|income|profit|balance)/i;
var DOWN=['Sunday','Monday','Tuesday','Wednesday','Thursday','Friday','Saturday'],MOYN=['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
function pearson(a,b,N){var n=0,sa=0,sb=0,i;var step=Math.max(1,Math.floor(N/20000));for(i=0;i<N;i+=step){var x=a[i],y=b[i];if(x===x&&y===y){n++;sa+=x;sb+=y}}if(n<20)return 0;var ma=sa/n,mb=sb/n,sxy=0,sxx=0,syy=0;for(i=0;i<N;i+=step){var xx=a[i],yy=b[i];if(xx===xx&&yy===yy){sxy+=(xx-ma)*(yy-mb);sxx+=(xx-ma)*(xx-ma);syy+=(yy-mb)*(yy-mb)}}return sxx>0&&syy>0?sxy/Math.sqrt(sxx*syy):0}
function pickCols(cd,N){var nums=[],dts=[],cats=[];cd.forEach(function(d){var f=d.info,isNum=f.type==='number'||f.type==='integer';
 if(isNum&&!f.idLike&&!f.isYear&&f.distinct>=5&&f.n>=N*.5)nums.push(d);
 else if(f.type==='date'&&f.n>=N*.5&&f.n>=8)dts.push(d);
 if(f.type==='text'&&!f.codeLike&&!f.idLike&&typeof f.distinct==='number'&&f.distinct>=2&&f.distinct<=30&&f.n>=N*.5)cats.push(d);
 else if(f.type==='integer'&&!f.idLike&&!f.isYear&&f.distinct>=2&&f.distinct<=12&&f.n>=N*.5)cats.push(d)});
 cats.sort(function(a,b){var ia=a.info.type==='integer'?1:0,ib=b.info.type==='integer'?1:0;return ia-ib||Math.abs(a.info.distinct-6)-Math.abs(b.info.distinct-6)});return{nums:nums,dts:dts,cats:cats}}
function lbl(rows,i,ci){var v=rows[i][ci].trim();return v===''||PH.test(v)?null:v}
function aggName(a){return a==='sum'?'Total':a==='mean'?'Average':a==='median'?'Median':a==='min'?'Lowest':a==='max'?'Highest':'Rows'}
var MEANHINT=/(price|rate|ratio|score|rating|age|temp|percent|pct|discount|margin|avg|average|index|level|%|per |lat|lon|height|weight|distance|speed|size|length|width|density|grade|balance|duration|days|hours|minutes|year|zip|postal|phone|code)/i;
function aggOf(d){return SUMHINT.test(d.info.name)&&!MEANHINT.test(d.info.name)?'sum':'mean'}
function fin(b,agg){if(agg==='count')return b.n;if(agg==='sum')return b.s;if(agg==='mean')return b.s/b.n;if(agg==='min')return b.mn;if(agg==='max')return b.mx;return b.s/b.n}
function acc(b,x){b.s+=x;b.n++;if(x<b.mn)b.mn=x;if(x>b.mx)b.mx=x}
function newB(){return{s:0,n:0,mn:Infinity,mx:-Infinity}}
function granOf(dd){var span=(dd.info.stats.max-dd.info.stats.min)/86400000;return span<=92?'day':(span<=1830?'month':'year')}
function pkey(t,gran){var dt=new Date(t);return gran==='day'?Math.floor(t/86400000):(gran==='month'?dt.getUTCFullYear()*12+dt.getUTCMonth():dt.getUTCFullYear())}
function plab(k,gran){return gran==='day'?isoOut(k*86400000):(gran==='month'?Math.floor(k/12)+'-'+p2(k%12+1):String(k))}
function pbounds(k,g){if(g==='day')return[k*864e5,k*864e5+864e5-1];if(g==='month'){var y=Math.floor(k/12),m=k%12;return[Date.UTC(y,m,1),Date.UTC(y,m+1,1)-1]}return[Date.UTC(k,0,1),Date.UTC(k+1,0,1)-1]}
var VIEW=null;
function trimKeys(dd,keys,gran){if(gran==='day'||keys.length<8)return{keys:keys,cut:false};var a=new Date(dd.info.stats.min),e=new Date(dd.info.stats.max),k=keys.slice(),cut=false,pf=gran==='month'?a.getUTCDate()>2:(a.getUTCMonth()>0||a.getUTCDate()>2),pl=gran==='month'?e.getUTCDate()<dim(e.getUTCFullYear(),e.getUTCMonth()+1)-1:!(e.getUTCMonth()===11&&e.getUTCDate()>=30);if(pf&&k.length-1>=6){k.shift();cut=true}if(pl&&k.length-1>=6){k.pop();cut=true}return{keys:k,cut:cut}}
function trendPts(dd,nd,agg,N,filt){var gran=granOf(dd),bm=new Map(),i;
 for(i=0;i<N;i++){var t=dd.dates[i];if(t!==t)continue;var x=nd?nd.nums[i]:1;if(nd&&x!==x)continue;if(filt&&!filt(i))continue;var k=pkey(t,gran),b=bm.get(k);if(!b)bm.set(k,b=newB());acc(b,x)}
 var keys=Array.from(bm.keys()).sort(function(a,b){return a-b});return{gran:gran,keys:keys,bm:bm}}
function groups(rows,N,ci,nd,agg,K){var m=new Map(),i;for(i=0;i<N;i++){var l=lbl(rows,i,ci);if(l===null)continue;var x=nd?nd.nums[i]:1;if(nd&&x!==x)continue;var b=m.get(l);if(!b)m.set(l,b=newB());acc(b,x)}
 var arr=Array.from(m.entries()).map(function(e){return{label:e[0],y:fin(e[1],agg),n:e[1].n}});return arr}
function groupVals(rows,N,ci,nd,K){var cm=new Map(),i;for(i=0;i<N;i++){var l=lbl(rows,i,ci);if(l!==null)cm.set(l,(cm.get(l)||0)+1)}
 var top=Array.from(cm.entries()).sort(function(a,b){return b[1]-a[1]}).slice(0,K),idx=new Map(),out=top.map(function(e,k){idx.set(e[0],k);return{label:e[0],n:e[1],vals:[]}});
 for(i=0;i<N;i++){var x=nd.nums[i];if(x!==x)continue;var l=lbl(rows,i,ci),k=idx.get(l);if(k!==undefined&&out[k].vals.length<60000)out[k].vals.push(x)}
 out.forEach(function(g){g.vals=Float64Array.from(g.vals).sort()});return out.filter(function(g){return g.vals.length>=5})}
function eta2(gs){var tot=0,n=0,i,j;gs.forEach(function(g){for(i=0;i<g.vals.length;i++){tot+=g.vals[i]}n+=g.vals.length});var gm=tot/n,ssb=0,sst=0;gs.forEach(function(g){var s=0;for(i=0;i<g.vals.length;i++){s+=g.vals[i];sst+=(g.vals[i]-gm)*(g.vals[i]-gm)}ssb+=g.vals.length*(s/g.vals.length-gm)*(s/g.vals.length-gm)});return sst>0?ssb/sst:0}
function boxOf(g){var v=g.vals,q1=quant(v,.25),md=quant(v,.5),q3=quant(v,.75),iq=q3-q1,lo=q1-1.5*iq,hi=q3+1.5*iq,wl=v[v.length-1],wh=v[0],i,out=[],no=0;
 for(i=0;i<v.length;i++){if(v[i]>=lo&&v[i]<wl)wl=v[i];if(v[i]<=hi&&v[i]>wh)wh=v[i]}
 /* wl/wh: smallest value >= lo, largest <= hi */
 var wlo=Infinity,whi=-Infinity;for(i=0;i<v.length;i++){if(v[i]>=lo&&v[i]<wlo)wlo=v[i];if(v[i]<=hi&&v[i]>whi)whi=v[i]}
 for(i=0;i<v.length;i++){if(v[i]<lo||v[i]>hi){no++;if(out.length<24&&(i%Math.max(1,Math.floor(v.length/200))===0||out.length<6))out.push(v[i])}}
 return{label:g.label,n:g.n,q1:q1,med:md,q3:q3,lo:wlo,hi:whi,out:out,nout:no}}
function cramer(rows,N,c1,c2){var A=new Map(),B=new Map(),i,l1,l2;for(i=0;i<N;i++){l1=lbl(rows,i,c1);if(l1!==null)A.set(l1,(A.get(l1)||0)+1);l2=lbl(rows,i,c2);if(l2!==null)B.set(l2,(B.get(l2)||0)+1)}
 var ra=Array.from(A.entries()).sort(function(a,b){return b[1]-a[1]}).slice(0,8).map(function(e){return e[0]}),rb=Array.from(B.entries()).sort(function(a,b){return b[1]-a[1]}).slice(0,8).map(function(e){return e[0]}),ia=new Map(),ib=new Map();ra.forEach(function(x,k){ia.set(x,k)});rb.forEach(function(x,k){ib.set(x,k)});
 var M=ra.map(function(){return rb.map(function(){return 0})}),n=0;
 for(i=0;i<N;i++){l1=lbl(rows,i,c1);l2=lbl(rows,i,c2);if(l1===null||l2===null)continue;var a=ia.get(l1),b=ib.get(l2);if(a===undefined||b===undefined)continue;M[a][b]++;n++}
 if(n<30||ra.length<2||rb.length<2)return null;var rs=M.map(function(r){return r.reduce(function(a,b){return a+b},0)}),cs=rb.map(function(_,j){var s=0;M.forEach(function(r){s+=r[j]});return s}),chi=0;
 M.forEach(function(r,a){r.forEach(function(o,b){var e=rs[a]*cs[b]/n;if(e>0)chi+=(o-e)*(o-e)/e})});
 return{rows:ra,cols:rb,cells:M,n:n,v:Math.sqrt(chi/(n*Math.min(ra.length-1,rb.length-1)))}}
function capLine(pts,agg,gran,cut){var f0=pts[0].y,l0=pts[pts.length-1].y,pk=pts[0],lw=pts[0];pts.forEach(function(p){if(p.y>pk.y)pk=p;if(p.y<lw.y)lw=p});
 return 'From '+pts[0].label+' to '+pts[pts.length-1].label+', '+(agg==='sum'?'the total':agg==='count'?'the row count':'the average')+' went from '+fmtN(f0)+' to '+fmtN(l0)+(f0?(' ('+(l0>=f0?'up ':'down ')+Math.abs(Math.round((l0-f0)/Math.abs(f0)*100))+'%)'):'')+'. Peak: '+pk.label+' ('+fmtN(pk.y)+'). Low: '+lw.label+' ('+fmtN(lw.y)+').'+(cut?' Partial first or last '+gran+'s were left out.':' The first and last '+gran+'s can be partial.')}
function lineSpec(dd,nd,agg,N,title){var t=trendPts(dd,nd,agg,N);if(t.keys.length<4)return null;
 var tk=trimKeys(dd,t.keys,t.gran),keys=tk.keys,full=[];for(var k=keys[0];k<=keys[keys.length-1]&&full.length<500;k++)full.push(k);if(full.length>400)return null;
 var pts=full.map(function(k){var b=t.bm.get(k);var bd=pbounds(k,t.gran);return{label:plab(k,t.gran),y:b?fin(b,agg):(agg==='sum'||agg==='count'?0:null),n:b?b.n:0,t0:bd[0],t1:bd[1]}});
 var real=pts.filter(function(p){return p.y!==null});if(real.length<4)return null;
 if(pts.some(function(p){return p.y===null}))pts=real;
 return{kind:'line',title:title||(aggName(agg)+(nd?' '+nd.info.name:' rows')+' by '+t.gran),x:dd.info.name,y:nd?nd.info.name:'Rows',agg:agg,gran:t.gran,data:pts,dc:dd.info.idx,cut:tk.cut,caption:capLine(pts,agg,t.gran,tk.cut)}}
function buildCharts(rows,N,cd,custom){
 var P=pickCols(cd,N),nums=P.nums,dts=P.dts,cats=P.cats,cand=[],ins=[],i,j,k;
 function add(score,why,spec,max){if(!spec)return;spec.why=why;spec.score=score;cand.push(spec)}
 function insight(score,text){ins.push({score:score,text:text})}
 var D0=dts[0];
 /* --- trends --- */
 if(D0){var tn=nums.slice(0,3);if(!tn.length)tn=[null];
  tn.forEach(function(nd,q){var agg=nd?aggOf(nd):'count',sp=lineSpec(D0,nd,agg,N);if(!sp)return;var d=sp.data,f0=d[0].y,l0=d[d.length-1].y,mx=Math.max.apply(null,d.map(function(p){return p.y})),mean=d.reduce(function(a,p){return a+p.y},0)/d.length,ch=f0?Math.abs((l0-f0)/Math.abs(f0)):0;
   add(70+Math.min(20,ch*20)+(mx>2.5*mean?8:0)-q*6,nd?'Your dates and "'+nd.info.name+'" make a natural time trend.':'Shows how many rows arrive over time.',sp);
   var pk=d.reduce(function(a,p){return p.y>a.y?p:a},d[0]);
   if(mx>2.5*mean)insight(78,(nd?aggName(agg)+' '+nd.info.name:'Row count')+' spikes in '+pk.label+' ('+fmtN(pk.y)+', about '+Math.round(pk.y/mean)+' times the usual '+gran1(sp.gran)+').');
   else if(ch>.3&&d.length>=6&&q<2)insight(72-q*4,(nd?aggName(agg)+' '+nd.info.name:'Row count')+' is '+(l0>=f0?'up ':'down ')+Math.round(ch*100)+'% from '+d[0].label+' to '+d[d.length-1].label+'.');
   if(q===0&&nd&&agg==='sum'){var cum=0,cp=d.map(function(p){cum+=p.y;return{label:p.label,y:cum,n:p.n,t0:p.t0,t1:p.t1}});add(52,'A running total makes growth and slowdowns easy to see.',{kind:'line',dc:D0.info.idx,title:'Running total of '+nd.info.name,x:D0.info.name,y:nd.info.name,agg:'sum',gran:sp.gran,data:cp,caption:'Reached '+fmtN(cum)+' by '+cp[cp.length-1].label+'.'})}});
  /* split by a category */
  var sc=cats.filter(function(c){return c.info.distinct>=2&&c.info.distinct<=8})[0];
  if(sc){var nd2=nums[0]||null,agg2=nd2?aggOf(nd2):'count',gran=granOf(D0),cm=new Map();for(i=0;i<N;i++){var l=lbl(rows,i,sc.info.idx);if(l!==null)cm.set(l,(cm.get(l)||0)+1)}
   var topc=Array.from(cm.entries()).sort(function(a,b){return b[1]-a[1]}).slice(0,3).map(function(e){return e[0]}),per=topc.map(function(l){return trendPts(D0,nd2,agg2,N,function(r){return lbl(rows,r,sc.info.idx)===l})}),all=new Set();
   per.forEach(function(t){t.keys.forEach(function(k){all.add(k)})});var keys=trimKeys(D0,Array.from(all).sort(function(a,b){return a-b}),gran).keys;
   if(keys.length>=6&&keys.length<=400&&topc.length>=2){var series=topc.map(function(l,q){return{name:l,values:keys.map(function(k){var b=per[q].bm.get(k);return b?fin(b,agg2):(agg2==='sum'||agg2==='count'?0:null)})}});
    add(76,'Compares how each '+sc.info.name+' moves over time.',{kind:'mline',dc:D0.info.idx,t0s:keys.map(function(k){return pbounds(k,gran)[0]}),t1s:keys.map(function(k){return pbounds(k,gran)[1]}),title:aggName(agg2)+(nd2?' '+nd2.info.name:' rows')+' by '+gran+', split by '+sc.info.name,x:D0.info.name,y:nd2?nd2.info.name:'Rows',gran:gran,labels:keys.map(function(k){return plab(k,gran)}),series:series,caption:'Showing the '+topc.length+' largest groups of '+sc.info.name+'.'+(sc.info.distinct>3?' Other groups are left out.':'')})}}
  /* seasonality */
  var sn=nums[0]||null,sag=sn?aggOf(sn):'count',span=(D0.info.stats.max-D0.info.stats.min)/86400000;
  function season(kind){var bs=[],cnt=kind==='dow'?7:12,i;for(i=0;i<cnt;i++)bs.push(newB());for(i=0;i<N;i++){var t=D0.dates[i];if(t!==t)continue;var x=sn?sn.nums[i]:1;if(sn&&x!==x)continue;var dd=new Date(t);acc(bs[kind==='dow'?dd.getUTCDay():dd.getUTCMonth()],x)}
   if(bs.some(function(b){return b.n===0}))return;var vals=bs.map(function(b){return b.s/b.n});
   var m=vals.reduce(function(a,b){return a+b},0)/cnt,sd=Math.sqrt(vals.reduce(function(a,b){return a+(b-m)*(b-m)},0)/cnt),cv=m?sd/Math.abs(m):0;if(!(cv>.06))return;
   var hi=vals.indexOf(Math.max.apply(null,vals)),lo=vals.indexOf(Math.min.apply(null,vals)),names=kind==='dow'?DOWN:MOYN;
   add(48+Math.min(40,cv*140),'Checks whether '+(sn?'"'+sn.info.name+'"':'activity')+' follows a '+(kind==='dow'?'weekly':'yearly')+' pattern.',{kind:'col',title:(sn?'Average '+sn.info.name:'Rows')+' by '+(kind==='dow'?'day of week':'month of year'),x:kind==='dow'?'Day of week':'Month',y:sn?sn.info.name:'Rows',agg:sn?'mean':'count',data:names.map(function(n,q){return{label:n.slice(0,3),full:n,y:sn?vals[q]:bs[q].n}}),caption:names[hi]+' is highest ('+fmtN(vals[hi])+') and '+names[lo]+' is lowest ('+fmtN(vals[lo])+').'});
   if(cv>.12)insight(60+Math.min(20,cv*40),(sn?sn.info.name:'Row count')+' is highest on '+(kind==='dow'?names[hi]+'s':names[hi])+', about '+Math.round((vals[hi]/m-1)*100)+'% above the average '+(kind==='dow'?'day':'month')+'.')}
  if(span>=56)season('dow');if(span>=600)season('moy');
 }
 /* --- category views --- */
 cats.slice(0,3).forEach(function(cc,q){var ci=cc.info.idx,g=groups(rows,N,ci,null,'count');g.sort(function(a,b){return b.y-a.y});var tot=g.reduce(function(a,e){return a+e.y},0),t3=g.slice(0,3).reduce(function(a,e){return a+e.y},0);
  add(56-q*5+(t3/tot>.7?6:0),'Shows how rows divide across "'+cc.info.name+'".',{kind:'bar',xc:ci,title:'Rows by '+cc.info.name,x:cc.info.name,y:'Rows',agg:'count',data:g.slice(0,10),caption:g.length+' different values. The top '+Math.min(3,g.length)+' make up '+Math.round(t3/tot*100)+'% of all rows.'+(g.length>10?' Showing the 10 largest.':'')});
  if(g.length>=2&&g.length<=8&&q<2){var dom=g[0].y/tot;var sh=g.slice(0,6).map(function(e){return{label:e.label,y:e.y}}),rest=tot-sh.reduce(function(a,e){return a+e.y},0);if(rest>0)sh.push({label:'Other',y:rest,other:true});
   add(34+dom*45,'A single bar shows each share of the whole at a glance.',{kind:'share',xc:cc.info.idx,title:'Share of rows by '+cc.info.name,x:cc.info.name,data:sh,total:tot,caption:g[0].label+' is the largest at '+Math.round(dom*100)+'%.'});
   if(dom>.55)insight(66,g[0].label+' makes up '+Math.round(dom*100)+'% of all rows by '+cc.info.name+'.')}});
 var combos=0;
 cats.slice(0,2).forEach(function(cc,q){nums.slice(0,3).forEach(function(nd,r){var ci=cc.info.idx,ag=aggOf(nd),g=groups(rows,N,ci,nd,ag);if(g.length<2)return;g.sort(function(a,b){return b.y-a.y});var shown=g.slice(0,10),sumAll=g.reduce(function(a,e){return a+Math.max(0,e.y)},0),mean=g.reduce(function(a,e){return a+e.y},0)/g.length,spread=mean?(g[0].y-g[g.length-1].y)/Math.abs(mean):0;
  add(54+Math.min(24,spread*18)-q*4-r*3,nd.info.name+' differs by '+cc.info.name+'.',{kind:'bar',xc:ci,title:aggName(ag)+' '+nd.info.name+' by '+cc.info.name,x:cc.info.name,y:nd.info.name,agg:ag,data:shown,caption:(ag==='sum'?'The largest group, '+shown[0].label+', accounts for '+Math.round(Math.max(0,shown[0].y)/Math.max(1e-9,sumAll)*100)+'% of the total.':'Highest: '+shown[0].label+' ('+fmtN(shown[0].y)+'). Lowest: '+g[g.length-1].label+' ('+fmtN(g[g.length-1].y)+').')+(g.length>10?' Showing the 10 largest.':'')});
  if(ag==='sum'&&r===0&&q===0&&sumAll>0&&g[0].y/sumAll>.4)insight(70,g[0].label+' accounts for '+Math.round(g[0].y/sumAll*100)+'% of total '+nd.info.name+'.')})});
 /* --- spread by group (box plots) --- */
 cats.slice(0,4).forEach(function(cc,q){if(cc.info.distinct<2||cc.info.distinct>12)return;nums.slice(0,3).forEach(function(nd,r){var gs=groupVals(rows,N,cc.info.idx,nd,8);if(gs.length<2)return;var e=eta2(gs);if(e<.1)return;var bx=gs.map(boxOf);
  add(52+e*110-q*3-r*2,'"'+cc.info.name+'" explains '+Math.round(e*100)+'% of the differences in "'+nd.info.name+'".',{kind:'box',gc:cc.info.idx,title:'Spread of '+nd.info.name+' by '+cc.info.name,x:nd.info.name,y:cc.info.name,data:bx,caption:'Each box covers the middle half of the values, the line inside is the median, and the whiskers reach the normal range. Dots are unusual values.'});
  if(e>.1)insight(64+e*30,'"'+cc.info.name+'" explains '+Math.round(e*100)+'% of the differences in '+nd.info.name+'.')})});
 /* --- category pairs --- */
 var pairs=0;for(i=0;i<Math.min(4,cats.length)&&pairs<3;i++)for(j=i+1;j<Math.min(4,cats.length)&&pairs<3;j++){var ct=cramer(rows,N,cats[i].info.idx,cats[j].info.idx);if(!ct)continue;pairs++;
  if(ct.v>=.2&&ct.n>=50)add(46+ct.v*90,'"'+cats[i].info.name+'" and "'+cats[j].info.name+'" are linked: some combinations are far more common.',{kind:'heat',mode:'seq',rc:cats[i].info.idx,cc:cats[j].info.idx,title:cats[i].info.name+' by '+cats[j].info.name,x:cats[j].info.name,y:cats[i].info.name,rows:ct.rows,cols:ct.cols,cells:ct.cells,measure:'Rows',caption:'Darker cells mean more rows. Strength of the link (Cramér\'s V): '+ct.v.toFixed(2)+'.'});
  if(ct.v>=.25)insight(58+ct.v*30,'"'+cats[i].info.name+'" and "'+cats[j].info.name+'" are strongly linked (V = '+ct.v.toFixed(2)+').')}
 /* --- numeric relationships --- */
 var NN=nums.slice(0,8),R=[],mx=0,bestPairs=[];
 if(NN.length>=2){for(i=0;i<NN.length;i++){R.push([]);for(j=0;j<NN.length;j++)R[i].push(i===j?1:null)}
  for(i=0;i<NN.length;i++)for(j=i+1;j<NN.length;j++){var r=pearson(NN[i].nums,NN[j].nums,N);R[i][j]=R[j][i]=r;if(Math.abs(r)<.9995)bestPairs.push({i:i,j:j,r:r});mx=Math.max(mx,Math.abs(r))}
  bestPairs.sort(function(a,b){return Math.abs(b.r)-Math.abs(a.r)});
  if(NN.length>=3&&mx>=.5)add(60+mx*30,'Shows which numeric columns move together.',{kind:'corr',title:'How the number columns relate',labels:NN.map(function(d){return d.info.name}),cells:R,caption:'Blue means two columns rise together, orange means one falls as the other rises. Correlation does not show cause.'});
  var gc=cats.filter(function(c){return c.info.distinct>=2&&c.info.distinct<=3})[0];
  bestPairs.slice(0,2).forEach(function(bp,q){if(Math.abs(bp.r)<.5||N<20)return;var a=NN[bp.i],b=NN[bp.j],st=Math.max(1,Math.floor(N/1500)),pts=[];for(var t=0;t<N;t+=st){var xa=a.nums[t],yb=b.nums[t];if(xa===xa&&yb===yb)pts.push([xa,yb])}
   add(55+Math.abs(bp.r)*38-q*5,'"'+a.info.name+'" and "'+b.info.name+'" '+(bp.r>0?'rise':'move opposite')+' together (r = '+bp.r.toFixed(2)+').',{kind:'scatter',title:b.info.name+' vs '+a.info.name,x:a.info.name,y:b.info.name,data:pts,caption:'Correlation r = '+bp.r.toFixed(2)+'. Correlation does not show cause.'+(N>1500?' Showing a sample of '+pts.length.toLocaleString()+' rows.':'')});
   if(q===0&&Math.abs(bp.r)>=.5)insight(62+Math.abs(bp.r)*30,'"'+a.info.name+'" and "'+b.info.name+'" '+(bp.r>0?'rise together':'move in opposite directions')+' (r = '+bp.r.toFixed(2)+').')});
  if(gc&&bestPairs.length&&Math.abs(bestPairs[0].r)>=.5){var a2=NN[bestPairs[0].i],b2=NN[bestPairs[0].j],ci2=gc.info.idx,gm=new Map(),stp=Math.max(1,Math.floor(N/2400));for(i=0;i<N;i+=stp){var l=lbl(rows,i,ci2),xa=a2.nums[i],yb=b2.nums[i];if(l===null||xa!==xa||yb!==yb)continue;var arr=gm.get(l);if(!arr)gm.set(l,arr=[]);arr.push([xa,yb])}
   var gk=Array.from(gm.entries()).sort(function(a,b){return b[1].length-a[1].length}).slice(0,3);if(gk.length>=2)add(58+Math.abs(bestPairs[0].r)*20,'The same relationship, split by "'+gc.info.name+'".',{kind:'scatter',title:b2.info.name+' vs '+a2.info.name+', by '+gc.info.name,x:a2.info.name,y:b2.info.name,groups:gk.map(function(e){return{name:e[0],points:e[1]}}),caption:'Do the groups follow the same pattern, or does one sit apart?'})}}
 /* --- distributions --- */
 nums.slice(0,4).forEach(function(nd,q){var hv=nd.info.viz;if(!hv||hv.kind!=='hist')return;var s=nd.info.stats,iq=s.q3-s.q1,skew=iq>0?Math.abs(s.mean-s.median)/iq:0;
  add(42+Math.min(20,skew*30)+(nd.info.outliers?10:0)-q*3,'Shows the typical range of "'+nd.info.name+'" and any stragglers.',{kind:'hist',xc:nd.info.idx,title:'Distribution of '+nd.info.name,x:nd.info.name,y:'Rows',data:hv,caption:'Median '+fmtN(s.median)+', from '+fmtN(s.min)+' to '+fmtN(s.max)+'.'+(nd.info.outliers?' '+nd.info.outliers.toLocaleString()+' extreme value'+(nd.info.outliers>1?'s':'')+' sit outside the range shown.':'')});
  if(nd.info.outliers&&q<2)insight(56,nd.info.name+' has '+nd.info.outliers.toLocaleString()+' extreme value'+(nd.info.outliers>1?'s':'')+' far from the rest (the largest is '+fmtN(s.max)+').')});
 /* --- gaps --- */
 cd.forEach(function(d){if(d.info.type!=='empty'&&d.info.missingPct>=.3)insight(60,'"'+d.info.name+'" is empty in '+Math.round(d.info.missingPct*100)+'% of rows.')});
 /* select with variety */
 cand.sort(function(a,b){return b.score-a.score});
 var lim={line:1,mline:1,bar:2,col:1,share:1,box:1,heat:1,corr:1,scatter:1,hist:1},cnt={},out=[],keys={},ycnt={};
 function topic(c){var k=c.kind;if(k==='line'||k==='mline'||k==='col')return'time:'+c.y;if(k==='bar'||k==='share')return c.agg==='count'||k==='share'?'cnt:'+c.x:'grp:'+c.x+'|'+c.y;if(k==='box')return'grp:'+c.y+'|'+c.x;if(k==='scatter')return'sc:'+c.x+'|'+c.y;if(k==='hist')return'h:'+c.x;return k}
 var tf=cand.filter(function(c){return(c.kind==='line'||c.kind==='mline')&&c.score>=58})[0];if(tf){cand=[tf].concat(cand.filter(function(c){return c!==tf}))}
 cand.forEach(function(c){var kk=c.kind;if(out.length>=5||c.score<58)return;if((cnt[kk]||0)>=(lim[kk]||1))return;var tk=topic(c);if(keys[tk])return;
  var yn=(kk==='bar'&&c.agg==='count')||kk==='share'||kk==='heat'||kk==='corr'?null:(kk==='box'?c.x:c.y);if(yn&&(ycnt[yn]||0)>=2)return;
  keys[tk]=1;if(yn)ycnt[yn]=(ycnt[yn]||0)+1;cnt[kk]=(cnt[kk]||0)+1;out.push(c)});
 ins.sort(function(a,b){return b.score-a.score});var seen={},texts=[];ins.forEach(function(x){if(!seen[x.text]&&texts.length<6){seen[x.text]=1;texts.push(x.text)}});
 return{charts:out,insights:texts}}
function gran1(g){return g==='day'?'day':g==='month'?'month':'year'}
/* custom chart from the picker */
H.custom=function(m){var rows=VIEW?VIEW.rows:S.rows,N=rows.length,cd=VIEW?VIEW.cd:(LAST&&LAST.cd);if(!cd)throw new Error('Run the check first.');var X=cd[m.x],Y=m.y>=0?cd[m.y]:null,agg=m.agg||(Y&&(Y.info.type==='number'||Y.info.type==='integer')?aggOf(Y):'count'),xt=X.info.type,yt=Y?Y.info.type:null,isN=function(t){return t==='number'||t==='integer'},nm=X.info.name;
 var spec=null,YN=Y&&isN(yt)?Y:null;
 if(Y&&!YN&&Y.info.type!=='text')throw new Error('Pick a number column for the second axis, or leave it empty.');
 if(xt==='date'){if(!X.dates)throw new Error('That column has no usable dates.');spec=lineSpec(X,YN,YN?agg:'count',N);if(!spec)throw new Error('Not enough dates to draw a trend.')}
 else if(isN(xt)&&!YN&&!Y){var hv=X.info.viz;if(!hv||hv.kind!=='hist')throw new Error('Not enough numbers to chart.');var s=X.info.stats;spec={kind:'hist',xc:X.info.idx,title:'Distribution of '+nm,x:nm,y:'Rows',data:hv,caption:'Median '+fmtN(s.median)+', from '+fmtN(s.min)+' to '+fmtN(s.max)+'.'}}
 else if(isN(xt)&&YN){var st=Math.max(1,Math.floor(N/1500)),pts=[],t;for(t=0;t<N;t+=st){var a=X.nums[t],b=YN.nums[t];if(a===a&&b===b)pts.push([a,b])}if(pts.length<5)throw new Error('Not enough rows have both numbers.');var r=pearson(X.nums,YN.nums,N);spec={kind:'scatter',title:YN.info.name+' vs '+nm,x:nm,y:YN.info.name,data:pts,caption:'Correlation r = '+r.toFixed(2)+'. Correlation does not show cause.'}}
 else if(xt==='text'||xt==='integer'||xt==='number'){
  if(Y&&Y.info.type==='text'&&xt==='text'){var ct=cramer(rows,N,X.info.idx,Y.info.idx);if(!ct)throw new Error('These columns have too few matching values.');spec={kind:'heat',mode:'seq',rc:X.info.idx,cc:Y.info.idx,title:Y.info.name+' by '+nm,x:nm,y:Y.info.name,rows:ct.rows,cols:ct.cols,cells:ct.cells,measure:'Rows',caption:'Darker cells mean more rows. Link strength (Cramér\'s V): '+ct.v.toFixed(2)+'.'}}
  else{if(typeof X.info.distinct==='number'&&X.info.distinct>200)throw new Error('"'+nm+'" has too many different values for a chart. Pick a column with fewer.');
   if(agg==='box'&&YN){var gs=groupVals(rows,N,X.info.idx,YN,8);if(gs.length<2)throw new Error('Not enough groups.');spec={kind:'box',gc:X.info.idx,title:'Spread of '+YN.info.name+' by '+nm,x:YN.info.name,y:nm,data:gs.map(boxOf),caption:'Boxes cover the middle half, the line is the median.'}}
   else{var ag=YN?agg:'count',g=groups(rows,N,X.info.idx,YN,ag);if(g.length<1)throw new Error('No values to chart.');g.sort(function(a,b){return b.y-a.y});spec={kind:'bar',xc:X.info.idx,title:aggName(ag)+(YN?' '+YN.info.name:' rows')+' by '+nm,x:nm,y:YN?YN.info.name:'Rows',agg:ag,data:g.slice(0,12),caption:g.length+' different values'+(g.length>12?'. Showing the 12 largest.':'.')}}}}
 if(!spec)throw new Error('This combination does not make a clear chart. Try a different pair.');spec.custom=true;return spec};
/* ---------------- rows viewer ---------------- */
H.rows=function(m){var out=[],off=S.has?2:1;for(var k=0;k<m.idx.length;k++){var i=m.idx[k];if(S.rows[i])out.push({n:i+off,cells:S.rows[i]})}return{cols:S.cols,rows:out}};
/* ---------------- fixes ---------------- */
function mapCol(c,fn){var n=0,rows=S.rows.map(function(r){var v=r[c],nv=fn(v);if(nv===v)return r;n++;var nr=r.slice();nr[c]=nv;return nr});S.rows=rows;return n}
function pushUndo(){UNDO.push({rows:S.rows,cols:S.cols});if(UNDO.length>6)UNDO.shift()}
var CLEANSP=function(v){return v.replace(/^\s+|\s+$/g,'').replace(/[ \u00a0]{2,}/g,' ').replace(/\u00a0/g,' ')};
function applyFix(f,issueId,quiet){
 var key=f.key,c=f.col,n=0;
 if(key==='trim')n=mapCol(c,CLEANSP);
 else if(key==='blank')n=mapCol(c,function(v){var t=v.trim();return t!==''&&PH.test(t)?'':v});
 else if(key==='canon'||key==='typos'){var mp=LAST&&LAST.IS[issueId]&&LAST.IS[issueId].map;if(!mp)throw new Error('Please run the check again first.');n=mapCol(c,function(v){var t=v.trim(),r=mp[t];return r!==undefined&&r!==v?r:v})}
 else if(key==='num')n=mapCol(c,function(v){var t=v.trim();if(t===''||PH.test(t))return v;var x=numLoose(t);if(x===x&&LF===1)return String(x);return v});
 else if(key==='date'){var ord=(f.params&&f.params.order)||'mdy';n=mapCol(c,function(v){var t=v.trim();if(t===''||PH.test(t))return v;if(!dateMatch(t))return v;var ms=dateMs(ord);if(ms!==ms)return v;var out=isoOut(ms,D.H>=0);return out===v?v:out})}
 else if(key==='dedupe'){var seen=new Set(),keep=[];S.rows.forEach(function(r){var allE=true;for(var j=0;j<r.length;j++)if(r[j].trim()!==''){allE=false;break}if(allE){keep.push(r);return}var k=r.join('\u0001');if(seen.has(k)){n++;return}seen.add(k);keep.push(r)});S.rows=keep}
 else if(key==='dropBlank'){var keep2=[];S.rows.forEach(function(r){var allE=true;for(var j=0;j<r.length;j++)if(r[j].trim()!==''){allE=false;break}if(allE)n++;else keep2.push(r)});S.rows=keep2}
 else if(key==='dropCol'){S.cols=S.cols.filter(function(_,j){return j!==c});S.rows=S.rows.map(function(r){var nr=r.slice();nr.splice(c,1);return nr});n=1}
 else throw new Error('Unknown fix: '+key);
 return n}
H.fix=function(m){pushUndo();var n=applyFix(m.fix,m.issue);if(n)APPLIED++;else UNDO.pop();return H.analyze(m)};
H.fixAll=function(m){pushUndo();var order={trim:0,blank:1,num:2,date:3,canon:4,dropCol:5,dropBlank:6,dedupe:7},list=m.fixes.slice().sort(function(a,b){return(order[a.fix.key]||0)-(order[b.fix.key]||0)}),done=0,cols=[];
 /* column drops shift indexes: apply from the right */
 var drops=list.filter(function(x){return x.fix.key==='dropCol'}).sort(function(a,b){return b.fix.col-a.fix.col}),rest=list.filter(function(x){return x.fix.key!=='dropCol'});
 rest.concat(drops).forEach(function(x){done+=applyFix(x.fix,x.issue)?1:0});
 if(done)APPLIED+=done;else UNDO.pop();return H.analyze(m)};
H.undo=function(m){var u=UNDO.pop();if(u){S.rows=u.rows;S.cols=u.cols;APPLIED=Math.max(0,APPLIED-1)}return H.analyze(m)};
/* ---------------- export ---------------- */
H.export=async function(m){
 var fmt=m.fmt||'csv',N=S.rows.length,base=S.name.replace(/\.[^.]+$/,'')+'-clean',per=m.per>0?Math.floor(m.per):0,XL=Math.max(20000,Math.min(1000000,Math.floor(2500000/Math.max(1,S.cols.length)))),i,k;
 if(fmt==='xlsx'&&(!per||per>XL))per=XL;
 var parts=[];if(per&&N>per){for(i=0;i<N;i+=per)parts.push([i,Math.min(N,i+per)])}else parts.push([0,N]);
 if(parts.length>200)throw new Error('That would make '+parts.length+' files. Pick a larger number of rows per part.');
 var NR=/^-?(0|[1-9]\d{0,14})(\.\d{1,10})?$/,cols=S.cols;
 function conv(v){return v.length<17&&NR.test(v)?Number(v):v}
 function build(a,z){var rows=S.rows.slice(a,z);
  if(fmt==='xlsx'){var data=[cols];for(var r=0;r<rows.length;r++)data.push(rows[r].map(conv));var ws=XLSX.utils.aoa_to_sheet(data,{dense:true}),wb=XLSX.utils.book_new();data=null;XLSX.utils.book_append_sheet(wb,ws,'Clean data');var ab=XLSX.write(wb,{type:'array',bookType:'xlsx'});return{blob:new Blob([ab],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}),ext:'.xlsx'}}
  if(fmt==='json'){var out=[],B=20000;for(var q=0;q<rows.length;q+=B){var ch=[];for(var r2=q;r2<Math.min(rows.length,q+B);r2++){var o={},row=rows[r2];for(var c=0;c<cols.length;c++){var v=row[c];o[cols[c]]=v===''?null:conv(v)}ch.push(JSON.stringify(o))}out.push(ch.join(',\n'))}
   return{blob:new Blob(['[\n',out.join(',\n'),'\n]'],{type:'application/json'}),ext:'.json'}}
  var csv=Papa.unparse([cols].concat(rows),{newline:'\r\n'});return{blob:new Blob(['\ufeff',csv],{type:'text/csv;charset=utf-8'}),ext:'.csv'}}
 if(parts.length===1){prog(m.id,.3,'Writing the file…');var one=build(0,N);return{blob:one.blob,name:base+one.ext,rows:N,parts:1}}
 var zip=new JSZip(),w=String(parts.length).length;
 for(k=0;k<parts.length;k++){prog(m.id,.1+.8*k/parts.length,'Writing part '+(k+1)+' of '+parts.length+'…');var pt=build(parts[k][0],parts[k][1]);zip.file(base+'-part-'+String(k+1).padStart(w,'0')+'-of-'+parts.length+pt.ext,pt.blob)}
 prog(m.id,.92,'Zipping…');var zb=await zip.generateAsync({type:'blob',compression:'DEFLATE',compressionOptions:{level:3}});
 return{blob:zb,name:base+'-parts.zip',rows:N,parts:parts.length}};
H.append=async function(m){
 var kS=S,kU=UNDO,kL=LAST,kA=APPLIED,add;
 try{await H.load({file:m.file,has:kS.has!==false,id:m.id});add={cols:S.cols,rows:S.rows,name:S.name}}finally{S=kS;UNDO=kU;LAST=kL;APPLIED=kA}
 if(!add.rows.length)throw new Error('That file has no rows to add.');
 var idx={},i,j;S.cols.forEach(function(c,n){idx[c.trim().toLowerCase()]=n});
 var map=[],newCols=[],matched=0;
 add.cols.forEach(function(c,n){var key=c.trim().toLowerCase();if(idx[key]!==undefined){map[n]=idx[key];matched++}else{idx[key]=S.cols.length+newCols.length;newCols.push(c);map[n]=idx[key]}});
 if(!matched)throw new Error('None of the column names in '+add.name+' match this file, so its rows cannot be lined up. Check that both files have the same header row.');
 pushUndo();
 var W=S.cols.length+newCols.length,old=S.rows;
 if(newCols.length){var pad=new Array(newCols.length).fill('');old=old.map(function(r){return r.concat(pad)})}
 var out=old.slice(),R=add.rows;
 for(i=0;i<R.length;i++){var o=new Array(W).fill(''),r=R[i];for(j=0;j<map.length;j++)o[map[j]]=r[j]==null?'':r[j];out.push(o)}
 S.cols=S.cols.concat(newCols);S.rows=out;APPLIED++;
 var a=H.analyze(m);a.stack={added:R.length,newCols:newCols.length,name:add.name};return a};

function numInfoSub(info,arr){var vals=[],i,M=arr.length;for(i=0;i<M;i++)if(arr[i]===arr[i])vals.push(arr[i]);var cnt=vals.length,o=Object.assign({},info);o.n=cnt;if(cnt<5){o.viz=null;return o}
 var sr=Float64Array.from(vals).sort(),mn=sr[0],mx=sr[cnt-1],q1=quant(sr,.25),md=quant(sr,.5),q3=quant(sr,.75),sum=0;for(i=0;i<cnt;i++)sum+=sr[i];
 o.stats={min:mn,max:mx,median:md,mean:sum/cnt,q1:q1,q3:q3};o.distinct=new Set(sr).size;
 var iqr=q3-q1,fence=null,oc=0;if(iqr>0&&cnt>=20){var lo=q1-3*iqr,hi=q3+3*iqr;for(i=0;i<cnt;i++)if(sr[i]<lo||sr[i]>hi)oc++;fence=[lo,hi]}o.outliers=oc;o.fence=fence;
 var hlo=mn,hhi=mx;if(fence){hlo=Math.max(mn,fence[0]);hhi=Math.min(mx,fence[1])}
 var nb=info.type==='integer'&&hhi-hlo<24?(hhi-hlo+1):24;if(hhi===hlo)nb=1;var bins=new Array(nb).fill(0),w=(hhi-hlo)/nb||1,beyond=0;
 for(i=0;i<cnt;i++){var x=sr[i];if(x<hlo||x>hhi){beyond++;continue}bins[Math.min(nb-1,Math.floor((x-hlo)/w))]++}
 o.viz={kind:'hist',bins:bins,lo:hlo,hi:hhi,beyond:beyond,w:w};return o}
H.charts=function(m){var f=m.filters||[],rows=S.rows,N=rows.length,i,j;
 if(!f.length){VIEW=null;var b0=buildCharts(rows,N,LAST.cd);return{charts:b0.charts,insights:b0.insights,rows:N,total:N}}
 var keep=[];for(i=0;i<N;i++){var ok=true;for(j=0;j<f.length&&ok;j++){var q=f[j];if(q.type==='cat'){if(rows[i][q.col].trim()!==q.value)ok=false}else{var v=q.kind==='date'?LAST.cd[q.col].dates[i]:LAST.cd[q.col].nums[i];if(!(v>=q.lo&&v<=q.hi))ok=false}}if(ok)keep.push(i)}
 var M=keep.length;if(M<8)throw new Error('Only '+M+' rows match that. Remove a filter to see more.');
 var rows2=new Array(M);for(i=0;i<M;i++)rows2[i]=rows[keep[i]];
 var cd2=LAST.cd.map(function(d){var o={nums:null,dates:null,info:d.info};
  if(d.nums){o.nums=new Float64Array(M);for(i=0;i<M;i++)o.nums[i]=d.nums[keep[i]];o.info=numInfoSub(d.info,o.nums)}
  else if(d.dates){o.dates=new Float64Array(M);var mn=Infinity,mx=-Infinity,c=0;for(i=0;i<M;i++){var t=d.dates[keep[i]];o.dates[i]=t;if(t===t){c++;if(t<mn)mn=t;if(t>mx)mx=t}}o.info=Object.assign({},d.info,{n:c,stats:{min:mn,max:mx}})}
  else o.info=Object.assign({},d.info,{n:Math.round(M*(1-(d.info.missingPct||0)))});return o});
 VIEW={rows:rows2,cd:cd2};var bc=buildCharts(rows2,M,cd2);return{charts:bc.charts,insights:bc.insights,rows:M,total:N}};
