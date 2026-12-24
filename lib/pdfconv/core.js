/* TrulyFree PDF Converter core: reads positioned text, lines and images from a PDF page (pdf.js), builds lines and detects tables.
   Pure functions apart from readPage/cropImages. No network. Global: PC */
(function(g){
var PC=g.PC=g.PC||{};
function med(a){if(!a.length)return 0;var b=a.slice().sort(function(x,y){return x-y});return b[b.length>>1]}
PC.med=med;
function fontInfo(name){var n=(name||'').replace(/^[A-Z]{6}\+/,'');return{name:n,bold:/bold|black|heavy|semibold|demi|extrabold/i.test(n),italic:/italic|oblique|slanted/i.test(n),mono:/mono|courier|consolas|menlo|typewriter/i.test(n),serif:/times|serif|georgia|garamond|cambria|palatino|bookman|minion|book antiqua|century/i.test(n)&&!/sans/i.test(n)}}
/* ---- read one page: items (top-left origin, y = baseline), images, rules ---- */
PC.readPage=async function(lib,page,opt){
 opt=opt||{};var vp=page.getViewport({scale:1}),W=vp.width,H=vp.height,OPS=lib.OPS,U=lib.Util;
 var ol=null;if(!opt.noOps)try{ol=await page.getOperatorList()}catch(e){}
 var tc=await page.getTextContent({includeMarkedContent:false,disableCombineTextItems:false}),items=[],fcache={};
 tc.items.forEach(function(it){if(it.str==null||!it.str.trim())return;var t=U.transform(vp.transform,it.transform),size=Math.hypot(t[2],t[3])||Math.hypot(t[0],t[1]);if(!(size>0))return;
  var fi=fcache[it.fontName];if(!fi){var nm='';try{if(page.commonObjs.has(it.fontName))nm=page.commonObjs.get(it.fontName).name||''}catch(e){}fi=fcache[it.fontName]=fontInfo(nm)}
  var w=it.width*(Math.hypot(t[0],t[1])/(Math.hypot(it.transform[0],it.transform[1])||1));
  items.push({s:it.str,x:t[4],y:t[5],w:w,size:size,b:fi.bold,i:fi.italic,mono:fi.mono,serif:fi.serif,fn:fi.name,rot:Math.abs(t[1])>Math.abs(t[0])*.5})});
 var imgs=[],rules=[];
 if(ol){var ctm=vp.transform.slice(),stack=[],fa=ol.fnArray,aa=ol.argsArray,i,cur=null,P=[];
  var ap=function(x,y){return U.applyTransform([x,y],ctm)};
  var addBox=function(){var c=[ap(0,0),ap(1,0),ap(0,1),ap(1,1)],xs=c.map(function(p){return p[0]}),ys=c.map(function(p){return p[1]}),x0=Math.min.apply(0,xs),x1=Math.max.apply(0,xs),y0=Math.min.apply(0,ys),y1=Math.max.apply(0,ys);if(x1-x0>=10&&y1-y0>=10)imgs.push({x0:x0,y0:y0,x1:x1,y1:y1})};
  var segs=function(){return P};
  for(i=0;i<fa.length;i++){var f=fa[i],a=aa[i];
   if(f===OPS.save)stack.push(ctm.slice());else if(f===OPS.restore){if(stack.length)ctm=stack.pop()}
   else if(f===OPS.transform)ctm=U.transform(ctm,a);
   else if(f===OPS.paintImageXObject||f===OPS.paintInlineImageXObject||f===OPS.paintImageMaskXObject||f===OPS.paintJpegXObject)addBox();
   else if(f===OPS.constructPath){var ops=a[0],co=a[1],ci=0,sx=0,sy=0,px=0,py=0;
    for(var k=0;k<ops.length;k++){var o=ops[k];
     if(o===OPS.moveTo){px=sx=co[ci++];py=sy=co[ci++]}
     else if(o===OPS.lineTo){var nx=co[ci++],ny=co[ci++];P.push([px,py,nx,ny,ctm.slice()]);px=nx;py=ny}
     else if(o===OPS.rectangle){var rx=co[ci++],ry=co[ci++],rw=co[ci++],rh=co[ci++];P.push([rx,ry,rx+rw,ry,ctm.slice(),1,rw,rh]);}
     else if(o===OPS.curveTo)ci+=6;else if(o===OPS.curveTo2||o===OPS.curveTo3)ci+=4;else if(o===OPS.closePath){}}}
   else if(f===OPS.stroke||f===OPS.closeStroke||f===OPS.fill||f===OPS.eoFill||f===OPS.fillStroke||f===OPS.eoFillStroke||f===OPS.closeFillStroke){
    P.forEach(function(s){var m=s[4],p0=U.applyTransform([s[0],s[1]],m),p1=U.applyTransform([s[2],s[3]],m);
     if(s[5]){var r0=U.applyTransform([s[0],s[1]],m),r1=U.applyTransform([s[0]+s[6],s[1]+s[7]],m),x0=Math.min(r0[0],r1[0]),x1=Math.max(r0[0],r1[0]),y0=Math.min(r0[1],r1[1]),y1=Math.max(r0[1],r1[1]);
      if(y1-y0<=2.5&&x1-x0>=12)rules.push({h:1,x0:x0,x1:x1,y:(y0+y1)/2});else if(x1-x0<=2.5&&y1-y0>=12)rules.push({h:0,y0:y0,y1:y1,x:(x0+x1)/2})}
     else{var dx=Math.abs(p1[0]-p0[0]),dy=Math.abs(p1[1]-p0[1]);if(dy<1.2&&dx>=12)rules.push({h:1,x0:Math.min(p0[0],p1[0]),x1:Math.max(p0[0],p1[0]),y:(p0[1]+p1[1])/2});else if(dx<1.2&&dy>=12)rules.push({h:0,y0:Math.min(p0[1],p1[1]),y1:Math.max(p0[1],p1[1]),x:(p0[0]+p1[0])/2})}});P=[]}
   else if(f===OPS.endPath){P=[]}}}
 var chars=items.reduce(function(n,it){return n+it.s.length},0),big=imgs.some(function(b){return(b.x1-b.x0)*(b.y1-b.y0)>.8*W*H});
 return{w:W,h:H,items:items,imgs:imgs,rules:rules,chars:chars,scanLike:big&&chars<30,hasBigImg:big,rotated:page.rotate||0}};
/* ---- lines ---- */
PC.buildLines=function(items){
 var its=items.slice().sort(function(a,b){return a.y-b.y||a.x-b.x}),lines=[];
 its.forEach(function(it){var L=null;for(var k=lines.length-1;k>=0&&k>=lines.length-8;k--){var l=lines[k];if(Math.abs(l.y-it.y)<=Math.max(l.size,it.size)*.42){L=l;break}}
  if(!L){L={y:it.y,size:it.size,items:[]};lines.push(L)}L.items.push(it);if(it.size>L.size)L.size=it.size});
 lines.forEach(function(L){L.items.sort(function(a,b){return a.x-b.x});var n=L.items.length;L.x0=L.items[0].x;var e=-1e9,ys=0;L.items.forEach(function(it){var r=it.x+it.w;if(r>e)e=r;ys+=it.y});L.x1=e;L.y=ys/n;
  var sz={};L.items.forEach(function(it){sz[Math.round(it.size*2)/2]=(sz[Math.round(it.size*2)/2]||0)+it.s.length});var bs=0,bk=L.size;for(var s in sz)if(sz[s]>bs){bs=sz[s];bk=+s}L.size=bk;
  L.text=PC.joinItems(L.items)});
 lines.sort(function(a,b){return a.y-b.y||a.x0-b.x0});return lines};
PC.joinItems=function(arr){var t='',prev=null;arr.forEach(function(it){if(prev){var gap=it.x-(prev.x+prev.w);if(gap>.14*Math.max(prev.size,it.size)&&!/\s$/.test(t)&&!/^\s/.test(it.s))t+=' '}t+=it.s;prev=it});return t.replace(/\s+/g,' ').trim()};
/* split a line into cells at gaps wider than k * font size */
PC.cells=function(L,k){var out=[],cur=null,prev=null;L.items.forEach(function(it){var gap=prev?it.x-(prev.x+prev.w):0;if(!cur||gap>k*Math.max(it.size,prev.size)){cur={x0:it.x,x1:it.x+it.w,items:[],size:it.size};out.push(cur)}cur.items.push(it);cur.x1=Math.max(cur.x1,it.x+it.w);prev=it});out.forEach(function(c){c.text=PC.joinItems(c.items)});return out};
/* ---- page furniture: repeated headers/footers and page numbers ---- */
var PN=/^(page\s*)?\d+(\s*(of|\/)\s*\d+)?$|^[-\u2013\u2014]\s*\d+\s*[-\u2013\u2014]$/i;
PC.norm=function(t){return t.toLowerCase().replace(/\d+/g,'#').replace(/\s+/g,' ').trim()};
PC.furniture=function(pages){ /* pages: [{h,lines}] -> sets L.fur=true on repeated top/bottom lines; returns {header,footer,pageNum} */
 var n=pages.length,top={},bot={};var res={header:'',footer:'',pageNum:false};
 pages.forEach(function(p){var seenT={},seenB={};p.lines.forEach(function(L){var nt=PC.norm(L.text);if(!nt)return;if(L.y<p.h*.1&&!seenT[nt]){seenT[nt]=1;top[nt]=(top[nt]||0)+1}if(L.y>p.h*.9&&!seenB[nt]){seenB[nt]=1;bot[nt]=(bot[nt]||0)+1}})});
 var need=Math.max(2,Math.ceil(n*.5));if(n<2)need=99;
 pages.forEach(function(p){p.lines.forEach(function(L){var nt=PC.norm(L.text);L.fur=0;
  if(L.y<p.h*.1&&(top[nt]>=need||PN.test(L.text.trim()))){L.fur=1;if(top[nt]>=need&&!res.header)res.header=L.text;if(PN.test(L.text.trim()))res.pageNum=res.pageNum||'top'}
  else if(L.y>p.h*.9&&(bot[nt]>=need||PN.test(L.text.trim()))){L.fur=2;if(bot[nt]>=need&&!res.footer){var cl=L.text.replace(/\s*(page\s*)?\d+(\s*(of|\/)\s*\d+)?\s*$/i,'').trim();if(cl&&!/\d/.test(cl.replace(/page|of/gi,'')))res.footer=cl}if(PN.test(L.text.trim())||/page\s*#/.test(nt))res.pageNum='bottom'}})});
 return res};
/* ---- tables from text alignment ---- */
PC.tables=function(lines,opt){
 opt=opt||{};var k=opt.k||1.1,rules=opt.rules||[],out=[],rows=lines.map(function(L){return{L:L,c:PC.cells(L,k)}}),i=0,N=rows.length;
 while(i<N){
  if(rows[i].c.length<2||rows[i].L.fur){i++;continue}
  var start=i,j=i,multi=0,last=i;
  while(j<N){var r=rows[j];
   if(r.L.fur)break;
   var prevL=rows[last].L,gapY=r.L.y-prevL.y,lim=Math.max(prevL.size,r.L.size);
   if(gapY>lim*3.2&&j>start)break;
   if(r.c.length>=2){multi++;last=j;j++;continue}
   /* a single-cell line inside the table: a wrapped cell or a section row. keep it if the next line is a table row again */
   var nx=rows[j+1];if(nx&&!nx.L.fur&&nx.c.length>=2&&gapY<=lim*2.4&&multi>=1){last=j;j++;continue}
   break}
  var blockRows=rows.slice(start,last+1);
  if(multi>=3||(multi>=2&&PC.rulesIn(rules,blockRows))){var t=PC.makeTable(blockRows,k,rules);if(t&&t.cols.length>=2)out.push(t)}
  i=Math.max(last+1,start+1)}
 return out};
PC.rulesIn=function(rules,rows){var y0=rows[0].L.y-rows[0].L.size,y1=rows[rows.length-1].L.y+4,x0=Math.min.apply(0,rows.map(function(r){return r.L.x0})),x1=Math.max.apply(0,rows.map(function(r){return r.L.x1})),n=0;rules.forEach(function(r){if(r.h&&r.y>=y0-2&&r.y<=y1&&r.x1>x0&&r.x0<x1)n++});return n>=2};
PC.makeTable=function(rows,k,rules){
 var x0=1e9,x1=-1e9,multiRows=rows.filter(function(r){return r.c.length>=2});
 multiRows.forEach(function(r){r.c.forEach(function(c){if(c.x0<x0)x0=c.x0;if(c.x1>x1)x1=c.x1})});
 var X0=Math.floor(x0),n=Math.ceil(x1)-X0+2,occ=new Int16Array(n),sizes=[];
 multiRows.forEach(function(r){sizes.push(r.L.size);r.c.forEach(function(c){for(var x=Math.floor(c.x0)-X0;x<=Math.ceil(c.x1)-X0&&x<n;x++)if(x>=0)occ[x]++})});
 var tol=Math.floor(multiRows.length*.07),minG=Math.max(4,med(sizes)*.55),bands=[],x,inB=false,bs=0,gs=-1;
 for(x=0;x<n;x++){var on=occ[x]>tol;if(on&&!inB){inB=true;bs=x}if(!on&&inB){inB=false;bands.push([bs,x-1])}}
 if(inB)bands.push([bs,n-1]);
 /* merge bands separated by gaps narrower than minG */
 var mb=[];bands.forEach(function(b){if(mb.length&&b[0]-mb[mb.length-1][1]-1<minG)mb[mb.length-1][1]=b[1];else mb.push(b.slice())});
 if(mb.length<2)return null;
 var cols=mb.map(function(b){return{x0:b[0]+X0,x1:b[1]+X0}});
 /* bands that never share a row are one column whose header and values are aligned differently (left vs right) */
 var changed=true;
 while(changed&&cols.length>2){changed=false;
  var sets=cols.map(function(cc){var st=new Set();multiRows.forEach(function(r,ri){if(r.c.some(function(c){return Math.min(c.x1,cc.x1+2)-Math.max(c.x0,cc.x0-2)>0}))st.add(ri)});return st});
  for(var q=0;q<cols.length-1;q++){var both=0,either=new Set(sets[q]);sets[q+1].forEach(function(v){if(sets[q].has(v))both++;either.add(v)});
   /* two headings side by side (Money out | Money in) mean two real columns, even if no row fills both */
   var h0=multiRows[0].c.filter(function(c){return/[^\d\s.,$€£¥()%+-]/.test(c.text)}),hit=function(cc){return h0.filter(function(c){return Math.min(c.x1,cc.x1+2)-Math.max(c.x0,cc.x0-2)>0})},hl=hit(cols[q]),hr=hit(cols[q+1]);
   if(hl.length&&hr.length&&h0.length>=3&&hl[0]!==hr[0])continue;
   if(either.size>=3&&both<=either.size*.1){cols.splice(q,2,{x0:cols[q].x0,x1:cols[q+1].x1});changed=true;break}}}
 if(cols.length<2)return null;
 function colOf(c){var best=-1,bo=-1e9;cols.forEach(function(cc,ci){var o=Math.min(c.x1,cc.x1+2)-Math.max(c.x0,cc.x0-2);if(o>bo){bo=o;best=ci}});if(bo<=0){var m=(c.x0+c.x1)/2,bd=1e9;cols.forEach(function(cc,ci){var d=Math.abs(m-(cc.x0+cc.x1)/2);if(d<bd){bd=d;best=ci}})}return best}
 var grid=[];
 rows.forEach(function(r){var cells=new Array(cols.length).fill('');r.c.forEach(function(c){var ci=colOf(c);if(ci<0)ci=0;cells[ci]=cells[ci]?cells[ci]+' '+c.text:c.text});grid.push({cells:cells,y:r.L.y,L:r.L,single:r.c.length<2,x0:r.L.x0})});
 var y0=rows[0].L.y-rows[0].L.size,y1=rows[rows.length-1].L.y+rows[rows.length-1].L.size*.3;
 var rl=rules.filter(function(r){return r.h&&r.y>=y0-3&&r.y<=y1+3&&r.x1>x0&&r.x0<x1}).length;
 return{cols:cols,rows:grid,x0:x0,x1:x1,y0:y0,y1:y1,ruled:rl>=2,lines:rows.map(function(r){return r.L})}};
/* two-column prose: split lines that run across a shared gutter into a left and a right line */
PC.splitColumns=function(lines,W){
 var cand=[];lines.forEach(function(L,li){if(L.items.length<2)return;var best=null;for(var i=1;i<L.items.length;i++){var a=L.items[i-1],b=L.items[i],g=b.x-(a.x+a.w),mid=(b.x+a.x+a.w)/2;if(g>=10&&mid>W*.3&&mid<W*.7&&(!best||g>best.g))best={g:g,mid:mid,i:i}}
  if(best){var lt=0,rt=0;L.items.forEach(function(it,k){if(k<best.i)lt+=it.s.length;else rt+=it.s.length});if(lt>=26&&rt>=26)cand.push({li:li,mid:best.mid,i:best.i})}});
 if(cand.length<8||cand.length<lines.length*.3)return lines;
 var mids=cand.map(function(x){return x.mid}).sort(function(a,b){return a-b}),m=mids[mids.length>>1],near=cand.filter(function(x){return Math.abs(x.mid-m)<=14});
 if(near.length<8||near.length<cand.length*.7)return lines;
 var out=[];lines.forEach(function(L,li){var hit=null;for(var q=0;q<near.length;q++)if(near[q].li===li){hit=near[q];break}
  if(!hit){for(var i=1;i<L.items.length;i++){var a=L.items[i-1],b=L.items[i],g=b.x-(a.x+a.w),mid=(b.x+a.x+a.w)/2;if(g>=6&&Math.abs(mid-m)<=14){hit={i:i};break}}}
  if(!hit){out.push(L);return}
  var mk=function(its){var n={y:L.y,size:L.size,items:its};n.x0=its[0].x;n.x1=Math.max.apply(0,its.map(function(it){return it.x+it.w}));n.text=PC.joinItems(its);return n};
  out.push(mk(L.items.slice(0,hit.i)),mk(L.items.slice(hit.i)))});
 out.sort(function(a,b){return a.y-b.y||a.x0-b.x0});return out};
/* tables for a page: skips two-column prose and tables made of sentences */
PC.tablesFor=function(pd,k){
 var free=pd.lines.filter(function(L){return!L.fur});if(PC.gutter&&PC.gutter(free,pd.w))return[];
 return PC.tables(pd.lines,{k:k||1.1,rules:pd.rules}).filter(function(t){var cells=[],digits=0,chars=0;t.rows.forEach(function(r){r.cells.forEach(function(c){if(c){cells.push(c.length);digits+=(c.match(/\d/g)||[]).length;chars+=c.length}})});
  var m=PC.med(cells);return!(m>=36&&digits<chars*.03)})};
/* ---- crop embedded images from a rendered page ---- */
PC.cropImages=async function(page,pd,scale){
 var vp=page.getViewport({scale:scale}),cv=document.createElement('canvas');cv.width=Math.ceil(vp.width);cv.height=Math.ceil(vp.height);
 await page.render({canvasContext:cv.getContext('2d'),viewport:vp}).promise;var out=[];
 for(var i=0;i<pd.imgs.length;i++){var b=pd.imgs[i],w=Math.round((b.x1-b.x0)*scale),h=Math.round((b.y1-b.y0)*scale);if(w<8||h<8)continue;
  var c2=document.createElement('canvas');c2.width=w;c2.height=h;c2.getContext('2d').drawImage(cv,Math.round(b.x0*scale),Math.round(b.y0*scale),w,h,0,0,w,h);
  var blob=await new Promise(function(r){c2.toBlob(r,'image/png')});out.push({box:b,blob:blob,buf:new Uint8Array(await blob.arrayBuffer()),pw:w,ph:h})}
 cv.width=cv.height=1;return out};
PC.renderPage=async function(page,scale){var vp=page.getViewport({scale:scale}),cv=document.createElement('canvas');cv.width=Math.ceil(vp.width);cv.height=Math.ceil(vp.height);var ctx=cv.getContext('2d');ctx.fillStyle='#fff';ctx.fillRect(0,0,cv.width,cv.height);await page.render({canvasContext:ctx,viewport:vp}).promise;return cv};
})(typeof window!=='undefined'?window:self);
