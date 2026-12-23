/* TrulyFree PDF Converter: rebuilds structure for Word (headings, paragraphs, lists, tables, images) and writes .docx with docx.js. Global: PC.blocks, PC.makeDocx */
(function(g){
var PC=g.PC=g.PC||{};
var BUL=/^([\u2022\u25E6\u25AA\u25CF\u25CB\u25A0\u25A1\u2023\u2043\u2219\u00B7\u2013\u2014*\-])\s+(.*)$/;
var NUM=/^(\(?\d{1,3}[.)]|\(?[a-zA-Z][.)]|\(?[ivxIVX]{1,5}[.)])\s+(.*)$/;
function sty(it){return(it.b?'b':'')+(it.i?'i':'')+(it.mono?'m':'')+(it.serif?'s':'')+'|'+Math.round(it.size*2)}
function runsOf(L,from){ /* styled runs for a line */
 var out=[],prev=null,t=0;L.items.forEach(function(it,idx){var s=it.s;if(prev){var gap=it.x-(prev.x+prev.w);if(gap>.14*Math.max(prev.size,it.size)&&!/\s$/.test(out.length?out[out.length-1].text:'')&&!/^\s/.test(s))s=' '+s}
  var k=sty(it),last=out[out.length-1];if(last&&last.k===k)last.text+=s;else out.push({k:k,text:s,b:it.b,i:it.i,mono:it.mono,serif:it.serif,size:it.size,fn:it.fn});prev=it});
 return out}
function lineRuns(L){return runsOf(L)}
function stripLead(runs,n){ /* remove the first n characters from runs */
 var o=[];runs.forEach(function(r){if(n<=0){o.push(r);return}if(r.text.length<=n){n-=r.text.length;return}var c=Object.assign({},r);c.text=r.text.slice(n);n=0;o.push(c)});if(o.length)o[0].text=o[0].text.replace(/^\s+/,'');return o}
function mergeRuns(a,b,sep){var r=a.map(function(x){return Object.assign({},x)});if(!r.length)return b.slice();var last=r[r.length-1],txt=last.text;
 if(sep===''&&/[a-z\u00e0-\u00ff]-$/.test(txt)&&b.length&&/^[a-z\u00e0-\u00ff]/.test(b[0].text)){last.text=txt.slice(0,-1);sep=''}
 var bb=b.map(function(x){return Object.assign({},x)});
 if(bb.length&&bb[0].k===last.k){last.text+=sep+bb[0].text;bb.shift()}else if(bb.length)bb[0].text=sep+bb[0].text;return r.concat(bb)}
PC.blocks=function(pages,opt){
 opt=opt||{};var cnt={},i,tot=0;
 pages.forEach(function(p){p.lines.forEach(function(L){if(L.fur)return;L.items.forEach(function(it){var s=Math.round(it.size*2)/2;cnt[s]=(cnt[s]||0)+it.s.length;tot+=it.s.length})})});
 var body=12,bm=0;for(var s in cnt)if(cnt[s]>bm){bm=cnt[s];body=+s}
 var hs=Object.keys(cnt).map(Number).filter(function(s){return s>=body*1.15&&cnt[s]>=3}).sort(function(a,b){return b-a});
 function lvlOf(size){for(var q=0;q<hs.length;q++)if(Math.abs(size-hs[q])<.6)return Math.min(q+1,3);return 0}
 /* margins */
 var lefts=[],rights=[],tops=[],bots=[];pages.forEach(function(p){var ls=p.lines.filter(function(L){return!L.fur});if(!ls.length)return;lefts.push(Math.min.apply(0,ls.map(function(L){return L.x0})));rights.push(p.w-Math.max.apply(0,ls.map(function(L){return L.x1})));tops.push(ls[0].y-ls[0].size);bots.push(p.h-ls[ls.length-1].y)});
 var M={l:clamp(PC.med(lefts)||72,28,150),r:clamp(PC.med(rights)||72,28,150),t:clamp(PC.med(tops)||72,28,130),b:clamp(PC.med(bots)||72,28,130)};
 var blocks=[],stats={pages:pages.length,headings:0,paras:0,tables:0,images:0,lists:0};
 pages.forEach(function(p,pi){
  var inTab=new Set(),els=[];
  (p.tables||[]).forEach(function(t){t.lines.forEach(function(L){inTab.add(L)});els.push({y:t.y0,x:t.x0,t:'tbl',tab:t})});
  var free=p.lines.filter(function(L){return!L.fur&&!inTab.has(L)});
  (p.crops||[]).forEach(function(c){var b=c.box,area=(b.x1-b.x0)*(b.y1-b.y0);if(area>.8*p.w*p.h&&p.chars>30)return;els.push({y:b.y0,x:b.x0,t:'img',img:c})});
  /* two columns */
  var groups=[{bandY:-1,col:0,lines:free}],gut=PC.gutter(free,p.w);
  if(gut){groups=[];var band=[],flush=function(){if(!band.length)return;var by=band[0].y,Lf=band.filter(function(L){return L.x0<gut[0]}),Rt=band.filter(function(L){return L.x0>=gut[0]});groups.push({bandY:by,col:0,lines:Lf});groups.push({bandY:by,col:1,lines:Rt});band=[]};
   free.forEach(function(L){if(L.x0<gut[0]-4&&L.x1>gut[1]+4){flush();groups.push({bandY:L.y,col:0,lines:[L]})}else band.push(L)});flush()}
  var bandFor=function(y){var r=-1;groups.forEach(function(gr){if(gr.bandY<=y+.5&&gr.bandY>r)r=gr.bandY});return r};
  els.forEach(function(e){e.by=bandFor(e.y);e.col=0});
  groups.forEach(function(gr){paragraphize(gr.lines,body,lvlOf,p,gut,blocks,stats,gr,els)});
  els.sort(function(a,b){return a.by-b.by||a.col-b.col||a.y-b.y||a.x-b.x});
  els.forEach(function(e){if(e.t==='tbl'){var t=e.tab,g=t.rows.map(function(r){return r.cells});stats.tables++;blocks.push({t:'tbl',grid:g,cols:t.cols,ruled:t.ruled,w:t.x1-t.x0,hdrBold:t.lines[0].items.every(function(it){return it.b})})}
   else if(e.t==='img'){stats.images++;blocks.push({t:'img',buf:e.img.buf,w:e.img.box.x1-e.img.box.x0,h:e.img.box.y1-e.img.box.y0})}
   else blocks.push(e.blk)});
  blocks.push({t:'pb'})});
 /* join paragraphs split across pages */
 var out=[];blocks.forEach(function(b){if(b.t==='pb'){out.push(b);return}out.push(b)});
 var res=[];for(i=0;i<out.length;i++){var b2=out[i];
  if(b2.t==='pb'){var pv=res[res.length-1],nx=out[i+1];if(pv&&pv.t==='p'&&nx&&nx.t==='p'&&!/[.!?:;\u201d"')\]]\s*$/.test(rtext(pv.runs))&&/^[a-z]/.test(rtext(nx.runs))&&pv.full){pv.runs=mergeRuns(pv.runs,nx.runs,' ');pv.full=nx.full;i++;continue}continue}res.push(b2)}
 var fin=[];res.forEach(function(b){var pv=fin[fin.length-1];if(pv&&pv.t==='p'&&b.t==='p'&&pv.full&&!/[.!?:;\u201d"')\]]\s*$/.test(rtext(pv.runs))&&/^[a-z]/.test(rtext(b.runs))){pv.runs=mergeRuns(pv.runs,b.runs,' ');pv.full=b.full;pv.rights=(pv.rights||[]).concat(b.rights||[]);stats.paras--}else fin.push(b)});
 return{blocks:fin,body:body,margins:M,stats:stats}};
PC.rtext=rtext;function rtext(r){return r.map(function(x){return x.text}).join('')}
function clamp(v,a,b){return Math.max(a,Math.min(b,v))}
PC.gutter=function(lines,W){
 var nar=lines.filter(function(L){return L.x1-L.x0<.62*W});if(nar.length<12)return null;var cov=new Int16Array(Math.ceil(W)+2);
 nar.forEach(function(L){for(var x=Math.max(0,Math.floor(L.x0));x<=Math.min(cov.length-1,Math.ceil(L.x1));x++)cov[x]++});
 var lo=Math.floor(W*.3),hi=Math.ceil(W*.7),best=null,x=lo;
 while(x<=hi){if(cov[x]<=Math.max(1,nar.length*.03)){var s=x;while(x<=hi&&cov[x]<=Math.max(1,nar.length*.03))x++;if(x-s>=12&&(!best||x-s>best[1]-best[0]))best=[s,x-1]}else x++}
 if(!best)return null;
 var L=nar.filter(function(l){return l.x1<=best[0]+3}).length,R=nar.filter(function(l){return l.x0>=best[1]-3}).length;
 if(L<6||R<6||L+R<nar.length*.8)return null;return best};
function paragraphize(lines,body,lvlOf,p,gut,blocks,stats,gr,els){
 if(!lines.length)return;
 var made=[],left=PC.med(lines.map(function(L){return L.x0})),right=Math.max.apply(0,lines.map(function(L){return L.x1})),cl=Math.min.apply(0,lines.map(function(L){return L.x0})),width=right-cl,cur=null,list=null;
 function push(b,L){els.push({y:L.y,x:L.x0,by:gr.bandY,col:gr.col,t:'txt',blk:b})}
 function close(){cur=null}
 lines.forEach(function(L,idx){
  var prev=idx?lines[idx-1]:null,runs=lineRuns(L),txt=rtext(runs).trim(),lvl=lvlOf(L.size),allBold=L.items.every(function(it){return it.b}),short=txt.length<90;
  var isH=lvl>0&&short||(allBold&&short&&!/[.,;:]$/.test(txt)&&L.size>=body*.98&&(!prev||L.y-prev.y>body*1.5||true)&&txt.length>2&&txt.length<70&&idx<lines.length&&(!prev||L.y-prev.y>L.size*1.7));
  var center=(L.x0+L.x1)/2,colC=cl+width/2,isC=Math.abs(center-colC)<width*.04&&L.x0>cl+width*.05&&L.x1<right-width*.05,align=isC?'center':(L.x1>right-3&&L.x0>cl+width*.45?'right':'left');
  var bm=BUL.exec(txt),nm=!bm&&NUM.exec(txt);
  if(!bm&&!nm){var q=/^(\d{1,2})\s+(?=\S)/.exec(txt);if(q){var v=+q[1],nxt=lines[idx+1]&&/^(\d{1,2})\s/.exec(rtext(lineRuns(lines[idx+1])).trim()),pv=prev&&/^(\d{1,2})\s/.exec(rtext(lineRuns(prev)).trim());if((nxt&&+nxt[1]===v+1&&Math.abs(lines[idx+1].x0-L.x0)<4)||(pv&&+pv[1]===v-1&&Math.abs(prev.x0-L.x0)<4))nm=[txt,q[1]+'.',txt.slice(q[0].length)]}}
  if(isH&&!bm&&(!nm||lvl>0||allBold)){close();var blk={t:'h',lvl:lvl||3,runs:runs,align:align};push(blk,L);stats.headings++;cur=null;return}
  if(bm||nm){close();var m=bm||nm,lead=txt.length-m[2].length;var blk2={t:'li',kind:bm?'b':'n',mark:m[1],runs:stripLead(runs,lead),left:L.x0,full:false};blk2.runs=blk2.runs.length?blk2.runs:[{k:'',text:m[2],size:L.size}];push(blk2,L);cur=blk2;cur.isList=true;cur.lastL=L;stats.lists++;return}
  var cont=false;
  if(cur&&prev){var dy=L.y-prev.y,lim=Math.max(L.size,prev.size);
   var indent=L.x0-cur.left0;
   cont=dy<=lim*1.55&&dy>=lim*.7&&!isH;
   if(cont&&!cur.isList&&indent>lim*.8&&cur.lines>=1&&prev.x1>right-width*.12)cont=false;
   if(cont&&cur.isList&&L.x0<cur.left-lim*.4)cont=false;
   if(cont&&!cur.isList&&prev.x1<right-width*.28&&/[.!?:]$/.test(rtext(cur.runs).trim()))cont=false;
   if(cont&&align==='center'!==(cur.align==='center'))cont=false}
  if(cont){var sep=' ';cur.runs=mergeRuns(cur.runs,runs,sep);cur.lines++;cur.lastL=L;if(cur.rights)cur.rights.push(L.x1);cur.full=L.x1>right-width*.1;if(!cur.isList)cur.align=cur.align;return}
  var b3={t:'p',rights:[L.x1],runs:runs,align:align,left0:L.x0,lines:1,full:L.x1>right-width*.1,left:L.x0,indent:Math.max(0,L.x0-left)};push(b3,L);stats.paras++;cur=b3;cur.lastL=L;made.push(b3)});
 made.forEach(function(b){if(b.rights.length>=3&&b.align==='left'){var body=b.rights.slice(0,-1),ok=body.filter(function(x){return Math.abs(x-right)<=2.5}).length;if(ok>=body.length*.7)b.just=true}});
}
/* ---------------- docx ---------------- */
var FM=[[/arial|helvetica|liberation\s*sans/i,'Arial'],[/calibri|carlito/i,'Calibri'],[/times|liberation\s*serif/i,'Times New Roman'],[/cambria/i,'Cambria'],[/georgia/i,'Georgia'],[/verdana/i,'Verdana'],[/tahoma/i,'Tahoma'],[/courier|consolas|mono/i,'Courier New'],[/garamond/i,'Garamond'],[/segoe/i,'Segoe UI'],[/trebuchet/i,'Trebuchet MS'],[/palatino|book\s*antiqua/i,'Palatino Linotype'],[/century/i,'Century Schoolbook']];
function fam(r){for(var i=0;i<FM.length;i++)if(FM[i][0].test(r.fn||''))return FM[i][1];return r.mono?'Courier New':(r.serif?'Times New Roman':'Arial')}
var tw=function(pt){return Math.round(pt*20)};
function mkRuns(D,runs,defSize){return runs.map(function(r){var sz=r.size||defSize||11;return new D.TextRun({text:r.text,bold:!!r.b,italics:!!r.i,font:fam(r),size:Math.round(clamp(sz,6,72)*2)})})}
PC.makeDocx=async function(D,model,pages,fur,opt){
 opt=opt||{};var mode=opt.mode||'edit',sections=[],body=model.body;
 if(mode==='exact'){
  pages.forEach(function(p){var ch=[];
   (p.crops||[]).forEach(function(c){var b=c.box;if((b.x1-b.x0)*(b.y1-b.y0)>.8*p.w*p.h&&p.chars>30)return;
    ch.push(new D.Paragraph({spacing:{before:0,after:0},children:[new D.ImageRun({data:c.buf,transformation:{width:Math.round((b.x1-b.x0)*4/3),height:Math.round((b.y1-b.y0)*4/3)},floating:{horizontalPosition:{relative:D.HorizontalPositionRelativeFrom.PAGE,offset:Math.round(b.x0*12700)},verticalPosition:{relative:D.VerticalPositionRelativeFrom.PAGE,offset:Math.round(b.y0*12700)},behindDocument:true,allowOverlap:true,wrap:{type:D.TextWrappingType.NONE}}})]}))});
   p.lines.forEach(function(L){if(L.fur&&opt.dropFurniture)return;PC.cells(L,1.15).forEach(function(c){
    var runs=runsOf({items:c.items}),sz=L.size,top=L.y-sz*.88,w=(c.x1-c.x0)*1.1+sz*.8;
    ch.push(new D.Paragraph({frame:{type:'absolute',position:{x:tw(c.x0),y:tw(top)},width:tw(w),height:tw(sz*1.25),anchor:{horizontal:D.FrameAnchorType.PAGE,vertical:D.FrameAnchorType.PAGE},rule:D.HeightRule.AT_LEAST},spacing:{before:0,after:0,line:tw(sz*1.2),lineRule:D.LineRuleType.EXACT},children:mkRuns(D,runs,sz)}))})});
   if(!ch.length)ch.push(new D.Paragraph({children:[]}));
   sections.push({properties:{page:{size:{width:tw(p.w),height:tw(p.h)},margin:{top:0,right:0,bottom:0,left:0,header:0,footer:0}}},children:ch})});
  var doc=new D.Document({creator:'TrulyFree',sections:sections});return D.Packer.toBlob(doc)}
 /* editable */
 var ch=[],M=model.margins,W=pages[0].w,Hh=pages[0].h,textW=W-M.l-M.r,numInst=0,lastNum=null;
 model.blocks.forEach(function(b){
  if(b.t==='h'){var hl=[null,D.HeadingLevel.HEADING_1,D.HeadingLevel.HEADING_2,D.HeadingLevel.HEADING_3][b.lvl];
   ch.push(new D.Paragraph({heading:hl,alignment:b.align==='center'?D.AlignmentType.CENTER:(b.align==='right'?D.AlignmentType.RIGHT:D.AlignmentType.LEFT),spacing:{before:tw(body*.9),after:tw(body*.35)},children:mkRuns(D,b.runs,body*1.2).map(function(r,i){return r})}));lastNum=null}
  else if(b.t==='p'){var ind=b.indent>body*.8&&b.indent<body*6?tw(b.indent):0;lastNum=null;
   ch.push(new D.Paragraph({alignment:b.just?D.AlignmentType.JUSTIFIED:(b.align==='center'?D.AlignmentType.CENTER:(b.align==='right'?D.AlignmentType.RIGHT:D.AlignmentType.LEFT)),spacing:{before:0,after:tw(body*.55),line:Math.round(240*1.12)},indent:ind?{firstLine:ind}:undefined,children:mkRuns(D,b.runs,body)}))}
  else if(b.t==='li'){if(b.kind==='n'&&lastNum!=='n')numInst++;lastNum=b.kind;var lv=Math.max(0,Math.min(3,Math.round((b.left-(M.l))/(body*1.6))));if(lv<0)lv=0;
   ch.push(new D.Paragraph({numbering:{reference:b.kind==='b'?'bul':'num',level:Math.min(lv,2),instance:numInst},spacing:{before:0,after:tw(body*.25)},children:mkRuns(D,b.runs,body)}))}
  else if(b.t==='tbl'){lastNum=null;var nC=b.cols.length,tot=b.cols[nC-1].x1-b.cols[0].x0||1,widths=b.cols.map(function(c,i){var nx=b.cols[i+1],e=nx?(nx.x0+c.x1)/2:c.x1,s=i?(b.cols[i-1].x1+c.x0)/2:c.x0;return Math.max(.04,(e-s)/tot)});var ws=widths.reduce(function(a,c){return a+c},0);
   var tW=Math.min(textW,b.w+16),bd=b.ruled?{style:D.BorderStyle.SINGLE,size:4,color:'999999'}:{style:D.BorderStyle.NONE,size:0,color:'FFFFFF'};
   var rows=b.grid.map(function(r,ri){return new D.TableRow({children:r.map(function(c,ci){return new D.TableCell({width:{size:Math.round(tW*20*widths[ci]/ws),type:D.WidthType.DXA},borders:{top:bd,bottom:bd,left:bd,right:bd},margins:{top:30,bottom:30,left:70,right:70},children:[new D.Paragraph({alignment:/^[\-\(\u2212+]?[$£€]?\s?[\d,.]+\)?%?$/.test(c.trim())&&ci>0?D.AlignmentType.RIGHT:D.AlignmentType.LEFT,spacing:{before:0,after:0},children:[new D.TextRun({text:c,size:Math.round(body*2),bold:ri===0&&b.hdrBold,font:'Arial'})]})]})})})});
   ch.push(new D.Table({rows:rows,width:{size:Math.round(tW*20),type:D.WidthType.DXA},columnWidths:widths.map(function(w){return Math.round(tW*20*w/ws)})}));ch.push(new D.Paragraph({spacing:{before:0,after:tw(body*.4)},children:[]}))}
  else if(b.t==='img'){lastNum=null;var iw=Math.min(b.w,textW),ih=b.h*(iw/b.w);ch.push(new D.Paragraph({spacing:{before:0,after:tw(body*.5)},children:[new D.ImageRun({data:b.buf,transformation:{width:Math.round(iw*4/3),height:Math.round(ih*4/3)}})]}))}});
 if(!ch.length)ch.push(new D.Paragraph({children:[]}));
 var headers,footers;
 if(opt.keepFurniture&&fur){if(fur.header)headers={default:new D.Header({children:[new D.Paragraph({children:[new D.TextRun({text:fur.header,size:Math.round(body*1.6),color:'666666'})]})]})};
  if(fur.footer||fur.pageNum==='bottom'){var kids=[];if(fur.footer)kids.push(new D.TextRun({text:fur.footer+'   ',size:Math.round(body*1.6),color:'666666'}));if(fur.pageNum==='bottom')kids.push(new D.TextRun({children:[D.PageNumber.CURRENT],size:Math.round(body*1.6),color:'666666'}));footers={default:new D.Footer({children:[new D.Paragraph({alignment:fur.footer?D.AlignmentType.LEFT:D.AlignmentType.CENTER,children:kids})]})}}}
 var bulLv=[0,1,2].map(function(l){return{level:l,format:D.LevelFormat.BULLET,text:['\u2022','\u25E6','\u25AA'][l],alignment:D.AlignmentType.LEFT,style:{paragraph:{indent:{left:720+l*360,hanging:360}}}}}),numLv=[0,1,2].map(function(l){return{level:l,format:D.LevelFormat.DECIMAL,text:'%'+(l+1)+'.',alignment:D.AlignmentType.LEFT,style:{paragraph:{indent:{left:720+l*360,hanging:360}}}}});
 var doc2=new D.Document({creator:'TrulyFree',styles:{default:{document:{run:{font:'Arial',size:Math.round(body*2)}}},paragraphStyles:[1,2,3].map(function(n){return{id:'Heading'+n,name:'Heading '+n,basedOn:'Normal',next:'Normal',quickFormat:true,run:{bold:true,font:'Arial'},paragraph:{keepNext:true}}})},
  numbering:{config:[{reference:'bul',levels:bulLv},{reference:'num',levels:numLv}]},
  sections:[{properties:{page:{size:{width:tw(W),height:tw(Hh)},margin:{top:tw(M.t),bottom:tw(M.b),left:tw(M.l),right:tw(M.r),header:tw(Math.min(36,M.t/2)),footer:tw(Math.min(36,M.b/2))}}},headers:headers,footers:footers,children:ch}]});
 return D.Packer.toBlob(doc2)};
})(typeof window!=='undefined'?window:self);
