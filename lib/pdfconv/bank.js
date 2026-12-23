/* TrulyFree PDF Converter: bank statement parser with a balance check. Global: PC.bank */
(function(g){
var PC=g.PC=g.PC||{};
var MON={jan:1,feb:2,mar:3,apr:4,may:5,jun:6,jul:7,aug:8,sep:9,oct:10,nov:11,dec:12};
var MN='(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\\.?';
var DRE=[
 {re:new RegExp('^(\\d{4})[-\\/.](\\d{1,2})[-\\/.](\\d{1,2})'),f:function(m){return{y:+m[1],m:+m[2],d:+m[3]}}},
 {re:/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4}|\d{2})(?!\d)/,f:function(m){return{a:+m[1],b:+m[2],y:fixY(+m[3]),num:1}}},
 {re:new RegExp('^(\\d{1,2})(?:st|nd|rd|th)?[\\s\\-]+'+MN+'(?:[\\s,\\-]+(\\d{4}|\\d{2})(?!\\d))?','i'),f:function(m){return{d:+m[1],m:MON[m[2].toLowerCase().slice(0,3)],y:m[3]?fixY(+m[3]):null}}},
 {re:new RegExp('^'+MN+'[\\s\\-]+(\\d{1,2})(?:st|nd|rd|th)?(?:[\\s,\\-]+(\\d{4}|\\d{2})(?!\\d))?','i'),f:function(m){return{d:+m[2],m:MON[m[1].toLowerCase().slice(0,3)],y:m[3]?fixY(+m[3]):null}}},
 {re:/^(\d{1,2})[\/\-.](\d{1,2})(?![\d\/\-.])/,f:function(m){return{a:+m[1],b:+m[2],y:null,num:1}}}];
function fixY(y){return y<100?(y>60?1900+y:2000+y):y}
PC.dateAt=function(t){t=t.trim();for(var i=0;i<DRE.length;i++){var m=DRE[i].re.exec(t);if(m){var o=DRE[i].f(m);o.len=m[0].length;return o}}return null};
var CUR=/[$£€¥₹]|\b(usd|eur|gbp|cad|aud|inr|pkr|rs\.?)\b/gi;
var AMT=/^[\(\-+]?\d{1,3}(?:[,.\s']\d{3})*[.,]\d{2}\)?[-+]?\s?(?:cr|dr)?\.?$|^[\(\-+]?\d+[.,]\d{2}\)?[-+]?\s?(?:cr|dr)?\.?$/i;
PC.isAmount=function(t){t=t.replace(CUR,'').replace(/\s+/g,' ').trim();return t.length>0&&t.length<24&&AMT.test(t.replace(/^([\(\-+])\s+/,'$1'))};
PC.parseAmount=function(t,dec){t=t.replace(CUR,'').replace(/\s+/g,' ').trim();var neg=false,cr=false,dr=false,m;
 if(/^\(.*\)$/.test(t)){neg=true;t=t.slice(1,-1)}if(/-$/.test(t)){neg=true;t=t.slice(0,-1)}if(/^-/.test(t)){neg=true;t=t.slice(1)}if(/^\+/.test(t))t=t.slice(1);
 if(m=/\s?(cr|dr)\.?$/i.exec(t)){if(m[1].toLowerCase()==='cr')cr=true;else dr=true;t=t.slice(0,m.index)}
 t=t.trim();var d=dec||(/,\d{2}$/.test(t)&&!/\.\d{2}$/.test(t)?',':'.');var s=d===','?t.replace(/[.\s']/g,'').replace(',','.'):t.replace(/[,\s']/g,'');var v=parseFloat(s);if(v!==v)return null;
 return{v:v,neg:neg||dr,cr:cr,dr:dr}};
var KW={date:/^(trans(action)?\.?\s*date|post(ed|ing)?\.?\s*date|value\s*date|date)$/i,desc:/^(description|details|narration|particulars|transaction(\s*details)?|memo|payee|reference|narrative|transactions?)$/i,
 debit:/^(debit|debits|withdrawals?|withdrawn|money\s*out|paid\s*out|payments?|charges?|dr\.?|out)$/i,credit:/^(credit|credits|deposits?|money\s*in|paid\s*in|receipts?|cr\.?|in)$/i,amount:/^(amount|amt|value|transaction\s*amount)$/i,balance:/^(balance|running\s*balance|closing\s*balance|bal\.?)$/i};
function role(t){t=t.replace(/[:()$£€]/g,'').replace(/\s+/g,' ').trim();for(var r in KW)if(KW[r].test(t))return r;return null}
function headerOf(cells){var rs=[],seen={};cells.forEach(function(c){var r=role(c.text);if(r){rs.push({r:r,c:c});seen[r]=1}});return Object.keys(seen).length>=3||(Object.keys(seen).length>=2&&seen.date&&(seen.debit||seen.credit||seen.amount||seen.balance))?rs:null}
function clusterX(vals,tol){vals=vals.slice().sort(function(a,b){return a-b});var cl=[];vals.forEach(function(v){var c=cl[cl.length-1];if(c&&v-c.hi<=tol){c.n++;c.hi=v;c.sum+=v}else cl.push({lo:v,hi:v,n:1,sum:v})});return cl}
/* pages: [{no, lines, h}], returns {rows, info} */
PC.bank=function(pages,opt){
 opt=opt||{};var K=opt.k||.9,tx=[],header=null,allText=[],cur=null,lastTx=null;
 pages.forEach(function(p){lastTx=null;var prevY=null;
  p.lines.forEach(function(L){if(L.fur)return;var cells=PC.cells(L,K),first=cells[0];allText.push({L:L,cells:cells,page:p.no});
   if(!cells.length)return;var h=headerOf(cells);if(h){if(!header||h.length>header.length)header=h.map(function(x){return{r:x.r,x0:x.c.x0,x1:x.c.x1,text:x.c.text}});lastTx=null;return}
   var dIdx=-1,dt=null;for(var i=0;i<Math.min(2,cells.length);i++){var dd=PC.dateAt(cells[i].text);if(dd&&(cells[i].text.length<=24||dd.len>=cells[i].text.length*.4)){dIdx=i;dt=dd;break}}
   if(dt&&cells.length>=2){cur={page:p.no,L:L,cells:cells,dIdx:dIdx,date:dt,dateText:cells[dIdx].text.slice(0,dt.len),cont:[]};tx.push(cur);lastTx=cur;return}
   if(lastTx&&L.y-lastTx.L.y<=Math.max(L.size,lastTx.L.size)*2.1+lastTx.cont.length*0&&lastTx.cont.length<3&&!/\b(page\s*\d|continued|statement|account\s*(no|number)|opening|closing)\b/i.test(L.text)){lastTx.cont.push({L:L,cells:cells});lastTx.L2=L}
   else lastTx=null})});
 if(!tx.length)return{rows:[],info:{error:'No transaction lines with dates were found. This may be a scanned PDF, or the statement layout is unusual.'}};
 /* numeric columns by right edge */
 var edges=[],nTx=tx.length;tx.forEach(function(t){t.num=[];t.cells.forEach(function(c,ci){if(ci===t.dIdx)return;if(PC.isAmount(c.text)){t.num.push(c);edges.push(c.x1)}})});
 var cl=clusterX(edges,9).filter(function(c){return c.n>=Math.max(2,Math.round(nTx*.05))}).sort(function(a,b){return a.lo-b.lo}),cols=cl.map(function(c){return{x1:c.sum/c.n,lo:c.lo-4,hi:c.hi+4,names:[]}});
 tx.forEach(function(t){t.vals=new Array(cols.length).fill(null);t.rest=[];t.cells.forEach(function(c,ci){if(ci===t.dIdx)return;var k=-1;if(PC.isAmount(c.text))for(var q=0;q<cols.length;q++)if(c.x1>=cols[q].lo&&c.x1<=cols[q].hi){k=q;break}if(k>=0&&t.vals[k]==null)t.vals[k]=c;else t.rest.push(c)})});
 /* name columns from the header when we have one */
 var info={header:header?header.map(function(h){return h.text}):null};
 var names=new Array(cols.length).fill(null);
 if(header)cols.forEach(function(c,i){var best=null,bd=1e9;header.forEach(function(h){if(h.r!=='debit'&&h.r!=='credit'&&h.r!=='amount'&&h.r!=='balance')return;var hc=(h.x0+h.x1)/2,d=Math.min(Math.abs(h.x1-c.x1),Math.abs(hc-(c.lo+c.hi)/2));if(d<bd&&d<60){bd=d;best=h.r}});if(best)names[i]=best});
 var used={};names.forEach(function(n){if(n)used[n]=(used[n]||0)+1});
 var unresolved=names.some(function(n){return!n});
 var layouts=[];
 if(unresolved||Object.keys(used).some(function(k){return used[k]>1})){var n=cols.length;
  if(n===1)layouts=[['amount']];else if(n===2)layouts=[['amount','balance'],['debit','credit'],['credit','debit']];else if(n===3)layouts=[['debit','credit','balance'],['credit','debit','balance']];else{var a=[];for(var q=0;q<n-3;q++)a.push('extra');layouts=[a.concat(['debit','credit','balance'])]}}
 else layouts=[names];
 var dec=opt.dec||null;
 function amt(c){return c?PC.parseAmount(c.text,dec):null}
 function build(layout,order,flip){var rows=[];tx.forEach(function(t){var r={page:t.page,dateText:t.dateText,dd:t.date,debit:null,credit:null,amount:null,balance:null,desc:'',extra:{}};
   layout.forEach(function(nm,i){var p=amt(t.vals[i]);if(!p)return;if(nm==='debit')r.debit=Math.abs(p.v)*(p.cr?-1:1);else if(nm==='credit')r.credit=Math.abs(p.v)*(p.dr?-1:1);else if(nm==='amount'){var s=p.neg?-1:(p.cr?1:(p.dr?-1:1));r.amount=p.v*s;r.hasSign=p.neg||p.cr||p.dr}else if(nm==='balance')r.balance=p.neg?-p.v:p.v;else r.extra['Column '+(i+1)]=t.vals[i].text});
   var s=r.amount;if(r.debit!=null||r.credit!=null){s=(r.credit||0)-(r.debit||0)}r.signed=s==null?null:(flip?-s:s);rows.push(r)});return rows}
 function chain(rows){var asc=0,desc=0,n=0;for(var i=1;i<rows.length;i++){var r=rows[i],p=rows[i-1];if(r.balance==null||p.balance==null||r.signed==null||p.signed==null)continue;n++;if(Math.abs(r.balance-p.balance-r.signed)<.015)asc++;if(Math.abs(p.balance-r.balance-p.signed)<.015)desc++}return{asc:asc,desc:desc,n:n}}
 var best=null;
 layouts.forEach(function(lay){[false,true].forEach(function(flip){var rows=build(lay,null,flip),c=chain(rows);var sc=Math.max(c.asc,c.desc)/(c.n||1);var cand={lay:lay,flip:flip,rows:rows,c:c,score:c.n>=3?sc:-1};
   if(!best||cand.score>best.score+1e-9||(cand.score===best.score&&!flip&&best.flip))best=cand})});
 /* prefer the labelled layout when it already checks out */
 var rows=best.rows,layout=best.lay;
 if(layouts.length===1&&!unresolved){var base=build(layouts[0],null,false),bc=chain(base);if(bc.n<3||Math.max(bc.asc,bc.desc)/(bc.n||1)>=.8){rows=base;best={lay:layouts[0],flip:false,rows:base,c:bc,score:bc.n>=3?Math.max(bc.asc,bc.desc)/bc.n:-1}}}
 info.layout=best.lay;info.flipped=best.flip;
 /* description and other text columns */
 var bands=[];if(header){var hs=header.filter(function(h){return h.r==='desc'||h.r==='date'||h.r==='other'||!h.r}).sort(function(a,b){return a.x0-b.x0})}
 tx.forEach(function(t,ri){var r=rows[ri],parts=[];
  t.cells.forEach(function(c,ci){if(ci===t.dIdx){var rest=c.text.slice(t.date.len).trim();if(rest)parts.push(rest);return}if(t.rest.indexOf(c)>=0)parts.push(c.text)});
  if(parts.length){var d2=PC.dateAt(parts[0]);if(d2&&parts[0].length<=Math.max(14,d2.len+2)&&parts.length>1){r.extra['Posting date']=parts[0];parts.shift()}else if(d2&&d2.len<parts[0].length&&d2.len<=11&&!/^\d{1,2}[\/.]\d{1,2}$/.test(parts[0].slice(0,d2.len))===false){r.extra['Posting date']=parts[0].slice(0,d2.len);parts[0]=parts[0].slice(d2.len).trim()}}
  var dcol=parts.length?parts.join(' '):'';
  var dx0=t.rest.length?t.rest[0].x0:t.L.x0;
  t.cont.forEach(function(k){var keep=k.cells.filter(function(c){return!PC.isAmount(c.text)||c.x1<cols[0].lo-6});var tt=keep.map(function(c){return c.text}).join(' ');if(tt&&Math.abs(keep[0].x0-dx0)<26)dcol+=(dcol?' ':'')+tt;
   k.cells.forEach(function(c){if(PC.isAmount(c.text))for(var q=0;q<cols.length;q++)if(c.x1>=cols[q].lo&&c.x1<=cols[q].hi&&t.vals[q]==null){}})});
  r.desc=dcol.replace(/\s+/g,' ').trim()});
 /* dates */
 var dmy=0,mdy=0,years={},ctxYear=opt.year||null;allText.slice(0,14).forEach(function(l){var re=/\b(20\d{2}|19\d{2})\b/g,m;while(m=re.exec(l.L.text)){var yy=+m[1];if(info.yMin==null||yy<info.yMin)info.yMin=yy;if(info.yMax==null||yy>info.yMax)info.yMax=yy}});if(opt.year){info.yMin=info.yMax=opt.year}
 rows.forEach(function(r){var d=r.dd;if(d.num){if(d.a>12)dmy++;if(d.b>12)mdy++}if(d.y)years[d.y]=(years[d.y]||0)+1});
 allText.slice(0,80).forEach(function(l){var m=/\b(20\d{2}|19\d{2})\b/.exec(l.L.text);if(m&&!ctxYear&&!Object.keys(years).length)ctxYear=+m[1]});
 if(!ctxYear)ctxYear=Object.keys(years).length?+Object.keys(years).sort(function(a,b){return years[b]-years[a]})[0]:(new Date()).getFullYear();
 var order=opt.dateOrder&&opt.dateOrder!=='auto'?opt.dateOrder:(dmy>0&&!mdy?'dmy':mdy>0&&!dmy?'mdy':(opt.defaultOrder||'dmy'));
 info.dateOrder=order;info.dateAmbiguous=!dmy&&!mdy&&rows.some(function(r){return r.dd.num});
 var prevM=null,yr=ctxYear;
 rows.forEach(function(r,i){var d=r.dd,m,dd;if(d.num){if(d.y!=null||true){var a=d.a,b=d.b;if(order==='dmy'){dd=a;m=b}else{m=a;dd=b}}}else{dd=d.d;m=d.m}
  var y=d.y;if(y==null){y=yr}
  r.y=y;r.m=m;r.d=dd;r.noYear=d.y==null});
 /* year rollover for dates without a year: statements run in one direction; fix Dec->Jan */
 var anyNoYear=rows.some(function(r){return r.noYear});
 if(anyNoYear){var asc=0,dsc=0;for(var i=1;i<rows.length;i++){var a=rows[i-1].m*40+rows[i-1].d,b=rows[i].m*40+rows[i].d;if(b>=a)asc++;else dsc++}
  var y=asc>=dsc?(info.yMin||ctxYear):(info.yMax||ctxYear);if(asc>=dsc){for(i=0;i<rows.length;i++){if(i>0&&rows[i].noYear&&rows[i].m<rows[i-1].m&&rows[i-1].m-rows[i].m>6)y++;if(rows[i].noYear)rows[i].y=y}}
  else{for(i=0;i<rows.length;i++){if(i>0&&rows[i].noYear&&rows[i].m>rows[i-1].m&&rows[i].m-rows[i-1].m>6)y--;if(rows[i].noYear)rows[i].y=y}}
  info.yearGuessed=ctxYear}
 rows.forEach(function(r){var ok=r.m>=1&&r.m<=12&&r.d>=1&&r.d<=31;r.iso=ok?r.y+'-'+('0'+r.m).slice(-2)+'-'+('0'+r.d).slice(-2):r.dateText;r.badDate=!ok});
 /* credit-card style: charges printed as positive */
 if(!(best.c.n>=3)&&layout.length===1&&layout[0]==='amount'){var cr=/payment|refund|credit|reversal|cashback|deposit|received|thank/i,np=0,nn=0,mp=0,mn=0;rows.forEach(function(r){if(r.signed==null||r.hasSign&&false)return;if(cr.test(r.desc)){if(r.signed<0)mn++;else mp++}});var neg=rows.filter(function(r){return r.signed<0}).length,pos=rows.filter(function(r){return r.signed>0}).length;if(mn>=2&&mn>=mp*2&&pos>neg){rows.forEach(function(r){if(r.signed!=null)r.signed=-r.signed});info.cardStyle=true}}
 /* opening and closing balances from the text */
 var open=null,close=null;allText.forEach(function(l){var t=l.L.text;if(/\b(opening|beginning|previous|brought\s*forward|balance\s*b\/?f)\b.*\bbalance|balance\s*(brought|b\/?f)|opening\s*bal/i.test(t)||/^\s*(opening|beginning|previous)\s+balance/i.test(t)){var a=l.cells.filter(function(c){return PC.isAmount(c.text)});if(a.length&&open==null){var p=PC.parseAmount(a[a.length-1].text,dec);if(p)open=p.neg?-p.v:p.v}}
  if(/\b(closing|ending|new|carried\s*forward)\s*balance|balance\s*(carried|c\/?f)|closing\s*bal/i.test(t)){var a2=l.cells.filter(function(c){return PC.isAmount(c.text)});if(a2.length){var p2=PC.parseAmount(a2[a2.length-1].text,dec);if(p2)close=p2.neg?-p2.v:p2.v}}});
 /* order of the statement: oldest first or newest first, and the balance check */
 var c=best.c,newestFirst=c.desc>c.asc&&c.n>=3;info.newestFirst=newestFirst;
 var chk={rows:c.n,ok:Math.max(c.asc,c.desc),state:'none'};
 if(c.n>=3){chk.state=chk.ok===c.n?'perfect':(chk.ok/c.n>=.9?'mostly':'weak')}
 rows.forEach(function(r,i){r.flag=''});
 if(c.n>=3){for(var q=1;q<rows.length;q++){var r2=rows[q],p2=rows[q-1];if(r2.balance==null||p2.balance==null||r2.signed==null||p2.signed==null)continue;if(newestFirst){if(Math.abs(p2.balance-r2.balance-p2.signed)>=.015)p2.flag='Balance does not add up'}else if(Math.abs(r2.balance-p2.balance-r2.signed)>=.015)r2.flag='Balance does not add up'}}
 var sumIn=0,sumOut=0;rows.forEach(function(r){if(r.signed>0)sumIn+=r.signed;else if(r.signed<0)sumOut+=-r.signed});
 info.check=chk;info.open=open;info.close=close;info.sumIn=sumIn;info.sumOut=sumOut;info.n=rows.length;
 /* opening + movement = closing */
 var bal=rows.filter(function(r){return r.balance!=null});
 if(open!=null&&close!=null){var mv=rows.reduce(function(s,r){return s+(r.signed||0)},0);info.totalsOk=Math.abs(open+mv-close)<.02;info.totalsDiff=open+mv-close}
 info.hasBalance=bal.length>0;info.cols=best.lay;
 rows.forEach(function(r){r.date=r.iso});
 return{rows:rows,info:info}};
})(typeof window!=='undefined'?window:self);
