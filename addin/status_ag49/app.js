/* ============================================================
 * 進捗（AG-49）アドイン app.js — 画面（履歴・進捗・割り当て・課題対応・回次追加）
 * 画面はモック「（AG-49） 進捗管理について」と同じ。データは Store（store.js）経由でシートに記録する。
 * ============================================================ */
(function(){
"use strict";
const APP_VERSION="rev_20261228_j";
const COMMON_BASE="https://ymatsuda-cmyk.github.io/tools/addin/common";
const {STEPS,SH,str,nowText,dayText}=Store;
let DOCS=[],OWNERS=[];
let S={cells:[],rounds:[],links:[],bugs:[],view:"progress",loading:true};
const EMPTY_ROUND={no:0,ts:"",v:{},d:{}};
const LS_USER="ag49.user";
function lsGet(k){try{return localStorage.getItem(k)||"";}catch(e){return "";}}
function lsSet(k,v){try{localStorage.setItem(k,v);}catch(e){}}
function fresh(){
  return {cells:[],view:"progress",cust:"",chips:{},pf:"all",pfng:"all",sel:new Set(),af:{k:"",q:"",only:"un",ids:new Set()},pcols:new Set(),asheet:null,hround:null,hchg:false,hmet:"ng",hstep:"",htab:"round",bsel:new Set(),bug:null,newBug:false,btab:"open",bf:{k:"",q:"",ids:new Set()},bdone:false,blop:0,blq:"",blo:"",bldel:false,blex:{},bld:{},bsum:false,bsumv:"cust",bsumDone:false,bsumOpen:{},toast:"",lastResult:null,
    rounds:[],imps:[],rmeta:[],acc:{},cmp:true,bugs:[],links:[],orphans:[],imp:null,busy:0,err:"",user:lsGet(LS_USER),pick:false,dirtyBugs:new Set(),dirtyInfo:{},shown:{},pos:{}};
}

/* ---------------- 参照 ---------------- */
const cur=()=>S.rounds[S.rounds.length-1]||EMPTY_ROUND;
const lastImp=()=>S.imps[S.imps.length-1]||null;
const prevImp=()=>S.imps.length>1?S.imps[S.imps.length-2]:null;
const rlabel=x=>`回次${x.no}${x.name?` ${esc(x.name)}`:""}`;
/* アコーディオン（開閉は S.acc に覚える。最初は閉じている） */
function acc(key,title,sub,body){const open=!!S.acc[key];
  return `<div class="card"><h3 style="padding:0"><button class="acch" data-act="acc" data-k="${key}" aria-expanded="${open}"><span class="tri" aria-hidden="true">${open?"▾":"▸"}</span><span style="flex:1;text-align:left">${title}</span>${sub?`<small>${sub}</small>`:""}</button></h3>${open?body:""}</div>`;}
/* 予定の回次：名前だけ先に作った、まだ取込のない回次（今の回次より後） */
const planned=()=>{const curNo=S.rounds.length?cur().no:0;return S.rmeta.filter(m=>m.no>curNo&&!S.imps.some(x=>x.round===m.no)).sort((a,b)=>a.no-b.no);};
/* 回次ごとに、その回次の最新の取込を「回次の状態」として並べる（履歴・進捗はこれを見る） */
function rebuildRounds(){
  S.rounds=[];
  [...new Set(S.imps.map(x=>x.round))].sort((a,b)=>a-b).forEach(no=>{
    const L=S.imps.filter(x=>x.round===no),last=L[L.length-1],m=S.rmeta.find(x=>x.no===no)||{};
    const res={done:0,recur:0,left:last.res.left,newng:0,skip:last.res.skip};L.forEach(x=>{res.done+=x.res.done;res.recur+=x.res.recur;res.newng+=x.res.newng;});
    S.rounds.push(Object.assign({},last,{no,name:m.name||"",n:L.length,res}));});
}
const val=id=>cur().v[id]||"";
const cellBy=id=>S.cells.find(c=>c.id===id);
const docOf=c=>DOCS[c.g];
const stepOf=k=>STEPS.find(s=>s.k===k);
/* 状態が「削除」の課題は、割り当てが無いものとして扱う（_割当の行は残す。状態を戻せば元どおり） */
const isDel=b=>b.status==="削除";
const liveLink=l=>!isDel(bugOf(l.bug));
const linksOf=id=>S.links.filter(l=>l.cell===id&&liveLink(l));
const bugOf=id=>S.bugs.find(b=>b.id===id)||{id,title:"（「バグ」シートにありません）",status:"",owner:"",cause:""};
/* 代表課題：類似課題は代表の下に1段だけ。状態は代表に合わせる */
const repOf=b=>b.rep?bugOf(b.rep):b;
const simOf=id=>S.bugs.filter(b=>b.rep===id);
const groupOf=id=>{const r=repOf(bugOf(id));return [r].concat(simOf(r.id));};
const bugLab=id=>{const b=bugOf(id);return b.rep?`${b.rep}(${b.id})`:String(b.id);};
const bugCells=id=>new Set(S.links.filter(l=>l.bug===id).map(l=>l.cell)).size;
function setGroup(id,st){groupOf(id).forEach(b=>{if(b.status!==st){b.status=st;S.dirtyBugs.add(b.id);}});}
function markInfo(id,k){(S.dirtyInfo[id]=S.dirtyInfo[id]||{})[k]=1;}
function judgeTip(id,v,ri){const c=cellBy(id),d=(S.rounds[ri]&&S.rounds[ri].d[id])||{},L=[];
  if(c.item!==null)L.push(["名称",d.name||DOCS[c.g].items[c.item]]);
  L.push(["正解",d.ans||"—"],["結果",v?(d.res||"—"):"（判定なし）"]);
  return L.map(([k,x])=>k+"\t"+x).join("\n");}
const esc=s=>String(s??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const prodOf=c=>c.item===null?`文書内${docOf(c).items.length}商品`:docOf(c).items[c.item];
/* セルの表示状態 */
function stateOf(id){
  const v=val(id),L=linksOf(id).filter(l=>l.st!=="完了");
  if(v==="OK"){
    if(L.some(l=>l.st==="未対応"||l.st==="再発")) return {k:"left",t:"OK!"};
    if(linksOf(id).some(l=>l.st==="完了")) return {k:"done",t:"OK✓"};
    return {k:"ok",t:"OK"};
  }
  if(v==="NG"){
    const ids=L.map(l=>l.bug).sort((a,b)=>a-b).join(",");
    if(!L.length) return {k:"un",t:"NG"};
    if(L.some(l=>l.st==="再発")) return {k:"recur",t:"再発"};
    if(L.every(l=>l.st==="対応済み")) return {k:"wait",t:"NG"+ids};
    return {k:"ng",t:"NG"+ids};
  }
  return {k:"none",t:"未"};
}
const CLS={ok:"c-ok",ng:"c-ng",un:"c-un",wait:"c-wait",done:"c-done",recur:"c-recur",left:"c-left",none:""};
function counts(cust,scoped){
  const cs=S.cells.filter(c=>cust?docOf(c).cust===cust:(!scoped||custVisible(docOf(c).cust)));
  const r={all:cs.length,ok:0,ng:0,none:0,un:0,wait:0,recur:0,left:0,chg:0,ngDone:0,ngTodo:0};
  const prev=S.rounds.length>1?S.rounds[S.rounds.length-2].v:{};
  cs.forEach(c=>{const v=val(c.id),st=stateOf(c.id).k;if(v==="OK")r.ok++;else if(v==="NG")r.ng++;else r.none++;
    if(v==="NG"){if(st==="wait")r.ngDone++;else r.ngTodo++;}if(st==="un")r.un++;if(st==="wait")r.wait++;if(st==="recur")r.recur++;if(st==="left")r.left++;if((prev[c.id]||"")!==v)r.chg++;});
  return r;
}

/* ---------------- 読み込み ---------------- */
const nint=v=>{const n=parseInt(Store.str(v),10);return isNaN(n)?0:n;};
function linkFromRow(r,kidx){
  const key=Store.keyFromParts(r[1],r[2],r[3],r[4],r[5]),cell=kidx[key];
  return {bug:nint(r[0]),cell:cell||null,key,st:str(r[6])||"未対応",at:str(r[7]),by:str(r[8]),fixedAt:str(r[9]),fixedBy:str(r[10]),doneAt:str(r[11]),doneRound:nint(r[12])||"",recurRound:nint(r[13])||"",upd:str(r[14]),hist:str(r[15])};
}
function linkToRow(l){const p=l.key.split("\u0001");return [l.bug,p[0],p[1],p[2],p[3],p[4],l.st,l.at,l.by,l.fixedAt,l.fixedBy,l.doneAt,l.doneRound,l.recurRound,l.upd,l.hist||""];}
/* 対応履歴：「日時\t名前\t内容」を改行でつなぐ（新しいものが下、最大30件） */
function addHist(l,what,now,who){const x=(l.hist?l.hist.split("\n"):[]);x.push([now,who===undefined?(S.user||""):who,what].join("\t"));l.hist=x.slice(-30).join("\n");}
function histOf(l){if(l.hist)return l.hist.split("\n").map(t=>t.split("\t"));const o=[];if(l.at)o.push([l.at,l.by,"割り当て"]);if(l.fixedAt)o.push([l.fixedAt,l.fixedBy,"対応済み"]);if(l.doneAt)o.push([l.doneAt,"",l.st==="完了"?"完了（取込）":"完了"]);return o;}
/* 「バグ」シートの「代表課題ID」列：見出し（2行目）で探す。無ければ AH 以降の空いている列を使う */
function repColOf(vals){const h=vals[1]||[];for(let j=0;j<h.length;j++)if(/^代表(課題|バグ)ID$/.test(str(h[j])))return {col:j,head:true};
  let last=32;vals.forEach(v=>{for(let j=(v||[]).length-1;j>last;j--)if(str(v[j])){last=j;break;}});return {col:last+1,head:false};}
function readBugs(vals){const rc=repColOf(vals);S.pos.repCol=rc.col;S.pos.repHead=rc.head;
  const out=[];
  for(let r=Store.BUG_HEADER_ROWS;r<vals.length;r++){const v=vals[r]||[];const id=nint(v[0]);if(!id)continue;
    const cause=str(v[7]);const st=Store.stepByLabel(cause);
    out.push({id,title:str(v[1]),status:str(v[2]),owner:str(v[4]),reg:str(v[6]),docId:str(v[8]),desc:str(v[9]),cause:st?st.l:cause,why:str(v[13]),fix:str(v[17]),chk:str(v[21]),rep:rc.head?nint(v[rc.col]):0,row:r});}
  // 代表課題：無い番号・自分自身は無視し、段が重なっていたら一番上の代表にそろえる
  const by={};out.forEach(b=>by[b.id]=b);
  const top=b=>{const seen=new Set([b.id]);let x=b;while(x.rep&&by[x.rep]){if(seen.has(x.rep))return null;seen.add(x.rep);x=by[x.rep];}return x;};
  const tops=out.map(top);out.forEach((b,i)=>{b.rep=tops[i]&&tops[i]!==b&&(!isDel(b)||isDel(tops[i]))?tops[i].id:0;});
  return out;
}
async function load(){
  const keepView=S.view,keepUser=S.user;
  S=fresh();S.view=keepView&&keepView!=="import"&&keepView!=="result"?keepView:"progress";S.user=keepUser||S.user;S.loading=true;render();
  try{
    let raw=await Store.loadAll();
    if(!raw.exists.prog){S.loading=false;S.err=`「${SH.prog}」シートがありません。A〜E列（顧客名・文書ID・様式ID・行番号・名称）を準備してから開いてください。`;render();return;}
    if(Store.needsLineCol(raw.values.prog||[])){await addLineCol(raw);raw=await Store.loadAll();}
    if(raw.exists.round&&!raw.exists.imp){await upgradeImports(raw);raw=await Store.loadAll();}
    if(!raw.exists.round||!raw.exists.imp||!raw.exists.judge||!raw.exists.link||!raw.exists.op){await migrate(raw);raw=await Store.loadAll();}
    if(!raw.exists.cust){await addCustSheet();raw=await Store.loadAll();}
    apply(raw);
    S.loading=false;
    if(!S.user)S.pick=true;
    render();
  }catch(e){S.loading=false;S.err="読み込みに失敗しました："+(e&&e.message||e);render();}
}
/* 顧客シェアの管理シート（見えるシート。Excelで直接直す）：件数・含める顧客名・サマリ上位社数 */
async function addCustSheet(){
  await Excel.run(async ctx=>{
    const ws=ctx.workbook.worksheets.add(SH.cust),H=Store.HEAD.cust,n=Store.CUST_SEED.length;
    ws.getRangeByIndexes(0,0,1,H.length).values=[H];
    ws.getRangeByIndexes(0,0,1,H.length).format.font.bold=true;
    ws.getRangeByIndexes(1,0,n,4).values=Store.CUST_SEED.map(r=>r.map(x=>x===null?"":x));
    ws.getRangeByIndexes(1,5,n,1).formulas=Store.CUST_SEED.map((r,i)=>[`=IF(A${i+2}<=$L$4,"○","")`]);
    ws.getRangeByIndexes(1,7,n,2).formulas=Store.CUST_SEED.map((r,i)=>[`=IFERROR(D${i+2}/$L$2,"")`,`=IFERROR(SUM(D$2:D${i+2})/$L$2,"")`]);
    ws.getRangeByIndexes(1,7,n,2).numberFormat=Store.CUST_SEED.map(()=>["0.0%","0.0%"]);
    ws.getRange("K1:L4").values=[["設定","値"],["全体件数",Store.CUST_TOTAL],["期間・出典","2026年1〜8月の受注伝票"],["サマリ上位社数",5]];
    ws.getRange("K1:L1").format.font.bold=true;
    ws.getRange("K6").values=[["使い方：L4（サマリ上位社数）＝順位が上位N社の顧客だけを進捗に表示する（F列の○）。「含める顧客名」は、進捗_AG-49 の顧客名のうちこの顧客に数えるものを「/」で区切って書く（空なら顧客名と同じ）。件数・全体件数（L2）を直すとシェアも変わる。"]];
    await ctx.sync();
  });
}
function readCust(rows){
  rows=rows||[];const out=[];
  const topN=nint((rows[3]||[])[11])||5,t2=nint((rows[1]||[])[11]);
  for(let r=1;r<rows.length;r++){const v=rows[r]||[];const name=str(v[1]);if(!name)continue;
    const al=str(v[4]),rank=nint(v[0]);
    out.push({rank,name,br:nint(v[2]),cnt:nint(v[3]),names:al?al.split("/").map(x=>x.trim()).filter(Boolean):[name],on:rank>0&&rank<=topN,note:str(v[6])});}
  return {list:out,total:t2||out.reduce((n,c)=>n+c.cnt,0),topN};
}
function apply(raw){
  const V=raw.values;
  S.cust2=readCust(V.cust||[]);
  const model=Store.buildModel(V.prog||[]);
  S.model=model;DOCS=model.docs;S.cells=model.cells;
  /* 文書メモ：進捗_AG-49 の L列（備考）、文書の先頭行 */
  S.memo={};{const pv=V.prog||[];DOCS.forEach((d,g)=>{const t=str((pv[d.firstRow]||[])[11]);if(t)S.memo[g]=t;});}
  const kidx=Store.keyIndex(model);S.kidx=kidx;
  // 課題
  const bv=V.bug||[];S.bugs=readBugs(bv);
  const e3=str((bv[2]||[])[4]);OWNERS=e3?e3.split(/[\/／]/).map(x=>x.trim()).filter(Boolean):[];
  if(!OWNERS.length)OWNERS=[...new Set(S.bugs.map(b=>b.owner).filter(Boolean))];
  S.pos.bugNext=Math.max(Store.BUG_HEADER_ROWS,lastRowWith(bv,0)+1);
  // 回次（名前）
  const rv=V.round||[];S.rmeta=[];S.pos.roundRow={};
  for(let r=1;r<rv.length;r++){const v=rv[r]||[];const no=nint(v[0]);if(!no)continue;S.rmeta.push({no,name:str(v[1]),at:str(v[2]),by:str(v[3])});S.pos.roundRow[no]=r;}
  S.pos.roundNext=Math.max(1,lastRowWith(rv,0)+1);
  // 取込
  const iv=V.imp||[];S.imps=[];S.pos.impRow={};
  for(let r=1;r<iv.length;r++){const v=iv[r]||[];const seq=nint(v[0]);if(!seq)continue;
    S.imps.push({seq,round:nint(v[1])||1,ts:str(v[2]),at:str(v[3]),by:str(v[4]),file:str(v[5]),version:str(v[6]),re:nint(v[7]),same:str(v[8])==="○",v:{},d:{},
      res:{done:nint(v[13]),recur:nint(v[14]),left:nint(v[15]),newng:nint(v[16]),skip:nint(v[17])}});S.pos.impRow[seq]=r;}
  S.imps.sort((a,b)=>a.seq-b.seq);
  S.pos.impNext=Math.max(1,lastRowWith(iv,0)+1);
  // 判定（A列＝取込番号）
  const jv=V.judge||[];const bySeq={};S.imps.forEach(x=>bySeq[x.seq]=x);S.pos.judgeStart={};
  for(let r=1;r<jv.length;r++){const v=jv[r]||[];const no=nint(v[0]);if(!no)continue;
    if(S.pos.judgeStart[no]===undefined)S.pos.judgeStart[no]=r;
    const rd=bySeq[no];if(!rd)continue;const id=kidx[Store.keyFromParts(v[1],v[2],v[3],v[4],v[5])];if(!id)continue;
    const jj=str(v[6]).toUpperCase();rd.v[id]=jj==="OK"||jj==="NG"?jj:"";rd.d[id]={res:str(v[7]),ans:str(v[8]),name:str(v[9]),model:str(v[10])};}
  S.pos.judgeNext=Math.max(1,lastRowWith(jv,0)+1);
  rebuildRounds();
  // 割当
  const lv=V.link||[];S.links=[];S.orphans=[];S.linkHead=str((lv[0]||[])[15])==="対応履歴";
  for(let r=1;r<lv.length;r++){const v=lv[r]||[];if(!nint(v[0]))continue;const l=linkFromRow(v,kidx);if(l.cell)S.links.push(l);else S.orphans.push(l);}
  S.pos.linkCount=S.links.length+S.orphans.length;
  // 今シートにある割当の行（変わった行だけ書くため）
  S.linkShown=[];for(let r=1;r<lv.length;r++){const v=lv[r]||[];if(!str(v[0])&&!str(v[1]))continue;S.linkShown[r-1]=linkKey(v.slice(0,Store.HEAD.link.length));}
  for(let i=0;i<S.linkShown.length;i++)if(S.linkShown[i]===undefined)S.linkShown[i]="";
  // 操作
  S.pos.opNext=Math.max(1,lastRowWith(V.op||[],0)+1);
  // _log
  S.logVals=V.log||[];S.logExists=!!raw.exists.log;
  // 進捗_AG-49 の今の表示（書き込みは変わったセルだけにする）
  const pv=V.prog||[];S.shown={};S.cells.forEach(c=>{S.shown[c.id]={text:str((pv[c.r]||[])[c.c]),fill:"?"};});
  // 判定セルではない位置（商品行の様式〜納期、行番号列を入れる前の版が書いた値など）に残っている値。次の取込・クリアで消す
  const own=new Set(S.cells.map(c=>c.r+","+c.c));S.strays=[];
  DOCS.forEach(d=>d.rows.forEach(r=>{for(let c=Store.COL.first;c<=Store.COL.last;c++){if(!own.has(r+","+c)&&str((pv[r]||[])[c]))S.strays.push({r,c});}}));
}
function lastRowWith(vals,col){for(let r=vals.length-1;r>=0;r--){if(str((vals[r]||[])[col]))return r;}return 0;}
/* 行番号列（D列）を入れる：C列（様式ID）の右に1列挿入し、文書ごとに上から 1,2,3… を入れる */
async function addLineCol(raw){
  const V=raw.values,old=Store.buildModel(V.prog||[],true),now=nowText();
  await Excel.run(async ctx=>{
    const wss=ctx.workbook.worksheets,ws=wss.getItem(SH.prog);
    ws.getRange("D:D").insert("Right");
    const last=Math.max(Store.HEADER_ROWS,...old.docs.map(d=>Math.max(...d.rows)+1));
    const col=[];for(let r=Store.HEADER_ROWS;r<last;r++)col.push([""]);
    old.docs.forEach(d=>d.rows.forEach((r,i)=>{col[r-Store.HEADER_ROWS]=[i+1];}));
    ws.getRange("D2").values=[["行番号"]];
    if(col.length)ws.getRangeByIndexes(Store.HEADER_ROWS,3,col.length,1).values=col;
    if(raw.exists.op){const r=lastRowWith(V.op||[],0)+1;Store.writeRows(wss.getItem(SH.op),r,[[now,S.user||"（自動）","（自動）","行番号列を追加","","","",old.docs.length,"",(S.rounds[S.rounds.length-1]||{}).no||"","C列の右に行番号（D列）を挿入し、文書ごとに上から1,2,3…を入れた"]],Store.HEAD.op.length);}
    await ctx.sync();
  });
}
/* 回次＝1取込だった記録を、回次（名前）と取込に分ける（_回次 → _回次＋_取込） */
async function upgradeImports(raw){
  const rv=raw.values.round||[],now=nowText(),imps=[],rounds=[];
  for(let r=1;r<rv.length;r++){const v=rv[r]||[];const no=nint(v[0]);if(!no)continue;
    const x=[];for(let k=1;k<=16;k++)x.push(v[k]===undefined?"":v[k]);imps.push([no,no].concat(x));rounds.push([no,"",str(v[2])||now,str(v[3])]);}
  await Excel.run(async ctx=>{
    const wss=ctx.workbook.worksheets,H=Store.HEAD;
    const iws=Store.addHiddenSheet(ctx,"imp");Store.writeRows(iws,1,imps,H.imp.length);
    const rws=wss.getItem(SH.round);rws.getRangeByIndexes(0,0,Math.max(1,rv.length),17).clear("Contents");
    Store.writeRows(rws,0,[H.round],H.round.length);rws.getRangeByIndexes(0,0,1,H.round.length).format.font.bold=true;Store.writeRows(rws,1,rounds,H.round.length);
    if(raw.exists.judge)wss.getItem(SH.judge).getRange("A1").values=[["取込番号"]];
    if(raw.exists.link)wss.getItem(SH.link).getRange("M1:N1").values=[["完了の取込番号","再発の取込番号"]];
    if(raw.exists.op){const r=lastRowWith(raw.values.op||[],0)+1;Store.writeRows(wss.getItem(SH.op),r,[[now,S.user||"（自動）","（自動）","回次と取込を分ける","","","",imps.length,"","","これまでの回次を1回次1取込として _取込 に移し、_回次 は回次名の表にした"]],H.op.length);}
    await ctx.sync();
  });
}
/* はじめて開いたとき：今のシートの値を回次1・課題IDを割当として取り込み、見出しを新しい呼び方に */
async function migrate(raw){
  const V=raw.values,model=Store.buildModel(V.prog||[]),now=nowText(),user=S.user||"（移行）";
  await Excel.run(async ctx=>{
    const wss=ctx.workbook.worksheets,ws={};
    ["round","imp","judge","link","op"].forEach(k=>{ws[k]=raw.exists[k]?wss.getItem(SH[k]):Store.addHiddenSheet(ctx,k);});
    if(!raw.exists.log){ws.log=Store.addHiddenSheet(ctx,"log");}
    const prog=wss.getItem(SH.prog),pv=V.prog||[];
    const opRow=raw.exists.op?lastRowWith(V.op||[],0)+1:1,notes=[];
    if(!raw.exists.round&&!raw.exists.judge){
      const jr=[],lr=[];let any=false;
      model.cells.forEach(c=>{const p=Store.parseCell((pv[c.r]||[])[c.c]);const k=Store.keyOfCell(model,c).split("\u0001");
        if(p.v)any=true;jr.push([1,k[0],k[1],k[2],k[3],k[4],p.v,"","","",""]);
        if(!raw.exists.link)p.bugs.forEach(b=>lr.push([b,k[0],k[1],k[2],k[3],k[4],"未対応",now,"（移行）","","","","","",now]));});
      if(any){
        Store.writeRows(ws.judge,1,jr,Store.HEAD.judge.length);
        const ok=jr.filter(r=>r[6]==="OK").length,ng=jr.filter(r=>r[6]==="NG").length;
        Store.writeRows(ws.imp,1,[[1,1,"",now,user,"（移行：シートの値）","",0,"",ok,ng,jr.length-ok-ng,0,0,0,0,0,0]],Store.HEAD.imp.length);
        Store.writeRows(ws.round,1,[[1,"移行時のシートの値",now,user]],Store.HEAD.round.length);
        notes.push(`回次1＝シートの値（${jr.length}セル）`);
      }
      if(lr.length){Store.writeRows(ws.link,1,lr,Store.HEAD.link.length);notes.push(`割当${lr.length}件`);}
    }
    // 古い非表示列（AA〜AR：最終OK日時・OK→NG日時・解消済み課題ID）は使わないので消す
    const last=Math.max(pv.length,3);
    prog.getRange("AB1:AS"+last).clear("Contents"); // 行番号列を入れたので AA〜AR は AB〜AS にずれている
    // 見出しを新しい呼び方に
    const h1=pv[0]||[],h2=pv[1]||[];
    if(str(h1[1])==="帳票ID")prog.getRange("B1").values=[["文書ID"]];
    if(str(h2[4])==="商品名"||!str(h2[4]))prog.getRange("E2").values=[["名称"]];
    prog.getRange("F2:K2").values=[STEPS.map(s=>s.l)];
    // 「バグ」シート H3（発生起因の選択肢）
    const bv=V.bug||[];
    if(raw.exists.bug){const h3=str((bv[2]||[])[7]);if(!h3||/様式判定|取引先|出荷予定|商品名|個数/.test(h3))wss.getItem(SH.bug).getRange("H3").values=[["様式/顧客/出荷先/納期/商品/数量"]];}
    Store.writeRows(ws.op,opRow,[[now,user,"（自動）","移行","","","",model.cells.length,"",1,"新しい記録シートを作成。"+notes.join("・")+"。非表示列AA〜ARを削除、見出しを新しい呼び方に"]],Store.HEAD.op.length);
    await ctx.sync();
  });
}

/* ---------------- 記録（シートへの書き込み） ---------------- */
/* 進捗_AG-49 のセルの表示：OK / OK（2）＝要確認 / NG / NG（1,3） / 空欄 */
function displayOf(id){
  const v=val(id),st=stateOf(id).k,open=linksOf(id).filter(l=>l.st!=="完了").map(l=>l.bug).sort((a,b)=>a-b);
  const ids=[...new Set(open)].join(",");
  const text=v==="OK"?(st==="left"?`OK（${ids}）`:"OK"):v==="NG"?(ids?`NG（${ids}）`:"NG"):"";
  return {text,fill:Store.FILL[st]||"",red:st==="recur"};
}
function progChanges(all){
  const out=[];
  if(all&&S.strays&&S.strays.length){S.strays.forEach(x=>out.push({r:x.r,c:x.c,text:"",fill:"",red:false}));S.strays=[];}
  S.cells.forEach(c=>{const d=displayOf(c.id),o=S.shown[c.id]||{};
    if(all||o.text!==d.text||o.fill!==d.fill||o.red!==d.red){out.push({r:c.r,c:c.c,text:d.text,fill:d.fill,red:d.red});S.shown[c.id]=d;}});
  return out;
}
const cellKeys=ids=>ids.map(id=>Store.keyText(Store.keyOfCell(S.model,cellBy(id)))).join(";");
function opRow(m){return [nowText(),S.user,m.screen||"",m.op||"",m.bug==null?"":m.bug,m.from==null?"":m.from,m.to==null?"":m.to,m.count==null?(m.cells||[]).length:m.count,cellKeys(m.cells||[]),cur().no||"",m.note||""];}
function linkRows(){return S.links.concat(S.orphans).map(linkToRow);}
/* セルのコメント：NG のセルだけに「結果 ／ 正解」。数が多いと遅いので NG に絞る */
function commentMap(x){const map={};S.cells.forEach(c=>{if((x.v||{})[c.id]!=="NG")return;const d=(x.d||{})[c.id]||{};if(d.res||d.ans)map[c.r+","+c.c]=`結果 ${d.res||"—"} ／ 正解 ${d.ans||"—"}`;});return map;}
async function writeComments(x){
  try{return await Excel.run(async ctx=>Store.rewriteComments(ctx,ctx.workbook.worksheets.getItem(SH.prog),commentMap(x),Math.max(...S.cells.map(c=>c.r))));}catch(e){return false;}
}
/* 判定列をまとめて書くための表（全部書き直すとき） */
function progBlock(){
  const rows=S.cells.map(c=>c.r);DOCS.forEach(d=>d.rows.forEach(r=>rows.push(r)));
  const r0=Math.min(...rows),r1=Math.max(...rows),w=Store.COL.last-Store.COL.first+1;
  const matrix=[];for(let r=r0;r<=r1;r++){const a=[];for(let j=0;j<w;j++)a.push("");matrix.push(a);}
  const fills={},reds=[];
  S.cells.forEach(c=>{const d=displayOf(c.id);matrix[c.r-r0][c.c-Store.COL.first]=d.text;S.shown[c.id]=d;
    const ad=Store.A1(c.r,c.c);if(d.fill)(fills[d.fill]=fills[d.fill]||[]).push(ad);if(d.red)reds.push(ad);});
  S.strays=[];
  return {r0,matrix,fills,reds};
}
function linkKey(r){const n=Store.HEAD.link.length,o=[];for(let j=0;j<n;j++){const x=r[j];o.push(x===undefined||x===null?"":String(x).trim());}return o.join("\t");}
async function writeCommon(ctx,m,allProg){
  const wss=ctx.workbook.worksheets;
  // 割当：変わった行だけ書く（続いている行はまとめて）
  const lws=wss.getItem(SH.link),rows=linkRows(),n=Store.HEAD.link.length,old=S.linkShown||[],keys=rows.map(linkKey);
  if(!S.linkHead){lws.getRange("P1").values=[["対応履歴"]];lws.getRange("P1").format.font.bold=true;S.linkHead=true;}
  let i=0;
  while(i<rows.length){
    if(keys[i]===old[i]){i++;continue;}
    let j=i;while(j<rows.length&&keys[j]!==old[j])j++;
    await Store.writeRowsChunked(ctx,lws,1+i,rows.slice(i,j),n);
    i=j;
  }
  const oldLen=Math.max(old.length,S.pos.linkCount||0);
  if(oldLen>rows.length)Store.clearRows(lws,1+rows.length,oldLen-rows.length,n);
  S.linkShown=keys;S.pos.linkCount=rows.length;
  await ctx.sync();
  // 進捗_AG-49：全部のとき・変わったセルが多いときはまとめて、少ないときはセルごと
  const ch=allProg?null:progChanges(false);
  if(S.cells.length&&(allProg||ch.length>40)){const b=progBlock();await Store.writeProgBlock(ctx,wss.getItem(SH.prog),b.r0,b.matrix,b.fills,b.reds);}
  else if(ch&&ch.length)Store.writeProg(wss.getItem(SH.prog),ch);
  // 課題（起票・状況）
  const bws=wss.getItem(SH.bug),today=dayText();
  S.bugs.forEach(b=>{
    if(b.isNew){b.row=S.pos.bugNext++;bws.getRangeByIndexes(b.row,0,1,10).values=[[b.id,b.title,b.status,today,b.owner||"",today,S.user,b.cause,b.docId||"",b.desc||""]];bws.getCell(b.row,14).values=[[b.owner||""]];b.isNew=false;}
    else if(S.dirtyBugs.has(b.id)){bws.getCell(b.row,2).values=[[b.status]];bws.getCell(b.row,3).values=[[today]];}
    // 原因 N・対応内容 R・確認内容 V・代表課題ID：変えた項目だけ書く
    const di=S.dirtyInfo[b.id];if(!di)return;
    const put=(c,v)=>{bws.getCell(b.row,c).values=[[/^[=+\-@']/.test(v)?"'"+v:v]];};
    if(di.owner)put(4,b.owner||"");
    if(di.why)put(13,b.why||"");if(di.fix)put(17,b.fix||"");if(di.chk)put(21,b.chk||"");
    if(di.rep){if(!S.pos.repHead){bws.getCell(1,S.pos.repCol).values=[["代表課題ID"]];S.pos.repHead=true;}bws.getCell(b.row,S.pos.repCol).values=[[b.rep||""]];}
    bws.getCell(b.row,3).values=[[today]];
  });
  S.dirtyBugs.clear();S.dirtyInfo={};
  // 操作
  if(m){Store.writeRows(wss.getItem(SH.op),S.pos.opNext,[opRow(m)],Store.HEAD.op.length);S.pos.opNext++;}
}
let chain=Promise.resolve();
function commit(m,extra){
  if(!S.user){S.pick=true;render();}
  S.busy++;render();
  chain=chain.then(()=>Excel.run(async ctx=>{if(extra)extra(ctx);await writeCommon(ctx,m,false);await ctx.sync();}))
    .catch(e=>{S.err="シートへの書き込みに失敗しました："+(e&&e.message||e)+"。「再読み込み」でシートの内容に戻してください。";})
    .then(()=>{S.busy--;render();});
  return chain;
}
function needUser(){if(S.user)return false;S.pick=true;render();return true;}

/* ---------------- 描画 ---------------- */
const pane=document.getElementById("pane");
const ICON={menu:'<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" aria-hidden="true"><path d="M2 4h12M2 8h12M2 12h12" stroke-linecap="round"/></svg>',
  reload:'<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" aria-hidden="true"><path d="M13.5 8a5.5 5.5 0 1 1-1.6-3.9M13.5 1.5v3h-3" stroke-linecap="round" stroke-linejoin="round"/></svg>'};
/* 日本語の変換中とドラッグ中は描き直さない（入力やドラッグが途切れるため）。終わったら描き直す */
const hold={ime:false,drag:0,wait:false};
function release(){if(!hold.ime&&!hold.drag&&hold.wait)render();}
function render(){
  if(hold.ime||hold.drag){hold.wait=true;return;}
  hold.wait=false;
  const ae=document.activeElement,fid=ae&&ae.id&&pane.contains(ae)&&/^(aq|bq|bl-)/.test(ae.id)?ae.id:"",fs=fid?[ae.selectionStart,ae.selectionEnd,ae.scrollTop]:null;
  render0();
  if(fid){const el=document.getElementById(fid);if(el&&el!==document.activeElement){el.focus({preventScroll:true});try{if(fs[0]!=null)el.setSelectionRange(fs[0],fs[1]);}catch(_){}el.scrollTop=fs[2];}}
}
function render0(){
  if(S.loading||!S.model){pane.innerHTML=(S.err?`<div class="msg err">${esc(S.err)}</div><div class="sec"><button class="btn" data-act="reload">再読み込み</button></div>`:`<div class="empty">読み込み中…</div>`)+`<div class="ver">${APP_VERSION}</div>`;return;}
  const v=S.view;
  let h="";
  if(v==="history")h=vHistory();else if(v==="progress")h=vProgress();else if(v==="import")h=vImport();else if(v==="result")h=vResult();else if(v==="assign")h=vAssign();else if(v==="blist")h=vBugList();else h=vBugs();
  const un=counts("").un, open=S.links.filter(l=>liveLink(l)&&(l.st==="未対応"||l.st==="再発")&&val(l.cell)!=="OK").length;
  const tab=(k,l,n)=>`<button data-act="tab" data-v="${k}" aria-current="${(v===k)||(k==="history"&&(v==="import"||v==="result"))}">${l}${n?`<span class="cnt">${n}</span>`:""}</button>`;
  // 同じ画面の再描画ではスクロール位置を保つ（画面やタブが変わったときだけ先頭へ）
  const key=v+"|"+(v==="bugs"?S.btab:v==="history"?S.htab:""),same=key===render.key;
  const keep=same?[...pane.querySelectorAll(".body,.bl-fix,.blist,.bpick,.sheet>div")].map(el=>el.scrollTop):[];
  render.key=key;
  const err=S.err?`<div class="msg err" role="alert" style="margin:6px 12px">${esc(S.err)} <button class="btn" data-act="errclose" style="height:26px;margin-left:6px">閉じる</button></div>`:"";
  pane.innerHTML=(S.busy?`<div class="busy" aria-label="保存中"></div>`:"")+h+err+`<nav class="tabbar">${tab("history","履歴")}${tab("progress","進捗")}${tab("assign","割り当て",un)}${tab("bugs","課題対応",open)}${tab("blist","課題一覧")}</nav>`+(S.asheet?vAsheet():"")+(S.pick?vPick():"")+(S.sum?vSummary():"")+(S.bsum?vBugSum():"")+(S.stepbar?vStepBar():"")+(S.memoEdit!=null?vMemo():"")+(S.confirm?vConfirm():"")+(S.toast?`<div class="toast" role="status" style="display:flex;gap:8px;align-items:center"><span style="flex:1">${esc(S.toast)}</span>${S.toastUndo&&S.undo?`<button data-act="undo" style="background:none;border:1px solid #fff6;color:#fff;border-radius:6px;padding:4px 10px;font:inherit;cursor:pointer">元に戻す</button>`:""}</div>`:"");
  stickyTops();
  if(same)pane.querySelectorAll(".body,.bl-fix,.blist,.bpick,.sheet>div").forEach((el,i)=>{if(keep[i]!=null)el.scrollTop=keep[i];});
}
/* 一覧の固定行の位置：見出し・顧客・様式の行の高さを測る */
function stickyTops(){pane.querySelectorAll("table.t").forEach(t=>{
  const h=sel=>{const el=t.querySelector(sel);return el?el.getBoundingClientRect().height:0;};
  t.style.setProperty("--h0",h("thead tr")+"px");t.style.setProperty("--h1",h("tr.cu")+"px");t.style.setProperty("--h2",h("tr.fm")+"px");});}
function head(t,sub,back){
  const right=`<div class="ibs"><button class="who${S.user?"":" none"}" data-act="who" title="操作者（シートに記録する名前）">${S.user?esc(S.user):"担当者を選ぶ"}</button><button class="ib" data-act="reload" title="再読み込み" aria-label="再読み込み">${ICON.reload}</button></div>`;
  return `<div class="ph">${back?`<button class="ib" data-act="tab" data-v="${back}" aria-label="戻る">‹</button>`:`<button class="ib" data-act="menu" aria-label="メニュー" title="メニュー">${ICON.menu}</button>`}<div class="t"><b>${t}</b><small>${sub}</small></div>${right}</div>`;}
/* 操作者の選択（「バグ」シート E3 を「/」で区切った名前） */
function vPick(){
  return `<div class="sheet" data-act="closepick"><div data-stop="1"><div style="display:flex;gap:8px;align-items:center"><b style="flex:1">操作者を選んでください</b>${S.user?`<button class="ib" data-act="closepick" aria-label="閉じる">✕</button>`:""}</div>
   <small style="color:var(--sub)">割り当て・対応済み・取込などの記録に残す名前です（「バグ」シート E3 の担当者）。次回からはこの名前を使います。</small>
   <div class="blist" role="listbox" aria-label="操作者">${OWNERS.length?OWNERS.map(n=>`<button role="option" aria-selected="${S.user===n}" data-act="setuser" data-k="${esc(n)}"><span style="flex:1">${esc(n)}</span></button>`).join(""):`<div class="empty">「バグ」シートの E3 に担当者がありません（例：紺谷/小川）</div>`}</div></div></div>`;
}
/* 共通メニュー（☰） */
let menuReady=null;
function openMenu(){
  if(!menuReady){menuReady=new Promise((resolve,reject)=>{const s=document.createElement("script");s.src=COMMON_BASE+"/slide-menu.js";
    s.onload=()=>{try{SlideMenu.init({appName:"進捗（AG-49）",version:APP_VERSION,currentId:"status_ag49",menuUrl:COMMON_BASE+"/menu.json",
      localItems:[{section:"操作"},{label:"再読み込み",icon:"🔄",onClick:()=>load()},{label:"回次追加",icon:"📥",onClick:()=>{S.view="import";S.add=null;S.imp=null;render();}},{label:"操作者を変える",icon:"👤",onClick:()=>{S.pick=true;render();}}]});resolve();}catch(e){reject(e);}};
    s.onerror=e=>{menuReady=null;reject(e);};document.head.appendChild(s);});}
  menuReady.then(()=>SlideMenu.open()).catch(()=>{menuReady=null;toast("メニューの読み込みに失敗しました。通信環境をご確認ください。");});
}

/* 一覧（顧客 → 様式ID → 文書ID → 商品）。進捗・割り当て・課題対応で共通
   o = { cols, hit(id)→bool, td(id)→html, cust, form, allItems } */
/* 一覧（顧客 → 様式ID → 文書ID → 商品）。進捗・割り当て・課題対応で共通
   o = { cols, hit(id)→bool, td(id)→html, cust, form, allItems } */
function grid(o){
  const cols=o.cols,custs=[...new Set(DOCS.map(d=>d.cust))];
  /* 見出し行の工程ごとのOK率（その顧客／様式の、その工程のセルのうちOKの割合） */
  const rt=(s,pred,low)=>{const z=S.cells.filter(c=>c.step===s.k&&pred(docOf(c)));const ok=z.filter(c=>val(c.id)==="OK").length;const p=z.length?Math.round(ok/z.length*100):null;
    return `<th class="rt" title="${esc(s.l)}：OK ${ok}／${z.length}" style="text-align:center;font-weight:600;${p!==null&&p<80?"color:"+(low||"#fca5a5"):""}">${p===null?"－":p+"%"}</th>`;};
  let body="";
  custs.filter(cu=>!o.cust||cu===o.cust).filter(cu=>!o.vis||o.vis(cu)).forEach(cu=>{
    let cpart="";
    const forms=[...new Set(DOCS.filter(d=>d.cust===cu).map(d=>d.form))].sort((a,b)=>(+a-+b)||String(a).localeCompare(String(b)));
    forms.filter(f=>!o.form||f===o.form).forEach(fm=>{
      let fpart="";
      DOCS.forEach((d,gi)=>{
        if(d.cust!==cu||d.form!==fm)return;
        const ids=S.cells.filter(c=>c.g===gi&&cols.some(s=>s.k===c.step)).map(c=>c.id);
        if(!ids.some(o.hit))return;
        fpart+=`<tr class="dc"><th class="nm" scope="row" data-act="gorow" data-r="${d.firstRow}" data-memo="${gi}" style="cursor:pointer" title="Excelの該当行へ移動（右クリックでメモ）">文書${esc(d.doc)}${memoMark(gi)}<small style="color:var(--sub);font-weight:400"> ・ ${d.items.length}商品</small></th>${cols.map(s=>s.doc?o.td(`${d.key}-${s.k}`):"<td></td>").join("")}</tr>`;
        const itemCols=cols.filter(s=>!s.doc);
        if(itemCols.length)d.items.forEach((it,ii)=>{
          if(!o.allItems&&!itemCols.some(s=>o.hit(`${d.key}-${s.k}${ii}`)))return;
          fpart+=`<tr class="it"><th class="nm" scope="row" data-act="gorow" data-r="${d.rows[ii]}" data-memo="${gi}" style="cursor:pointer" title="${esc(it)}（クリックでExcelの該当行へ）">${esc(it)}</th>${cols.map(s=>s.doc?"<td></td>":o.td(`${d.key}-${s.k}${ii}`)).join("")}</tr>`;
        });
      });
      if(fpart)cpart+=`<tr class="fm"><th${o.rate?"":` colspan="${cols.length+1}"`}>様式${fm}</th>${o.rate?cols.map(s=>rt(s,d=>d.cust===cu&&d.form===fm,"var(--recur)")).join(""):""}</tr>`+fpart;
    });
    if(cpart){const sh=shareOf(cu);body+=`<tr class="cu"><th${o.rate?"":` colspan="${cols.length+1}"`}>${custLabel(cu)}${sh&&!sh.c.on?` <small style="font-weight:400;opacity:.85">（対象外）</small>`:""}</th>${o.rate?cols.map(s=>rt(s,d=>d.cust===cu)).join(""):""}</tr>`+cpart;}
  });
  if(!body)return `<div class="empty">条件に合うものはありません</div>`;
  return `<table class="t"><thead><tr><th class="nm" style="width:${cols.length<=2?50:37}%">文書／名称</th>${cols.map(s=>`<th>${s.s}</th>`).join("")}</tr></thead><tbody>${body}</tbody></table>`;
}
function stepChips(set){
  return `<div style="font-size:11px;color:var(--sub);margin-top:2px">工程（1つ選ぶとその工程だけ表示）</div><div style="display:flex;flex-wrap:wrap;gap:4px"><button class="chip" data-act="scol" data-k="" aria-pressed="${!set.size}">すべて</button>${STEPS.map(s=>`<button class="chip" data-act="scol" data-k="${s.k}" aria-pressed="${set.has(s.k)}">${s.l}</button>`).join("")}</div>`;
}
/* 進捗シートの顧客名 → 顧客シェアの行（顧客名か「含める顧客名」に一致） */
/* 進捗に出す顧客：シェア表にあって上位N社の外のものだけ隠す（表にない顧客は出す） */
function custVisible(cu){const s=shareOf(cu);return !s||s.c.on;}
/* 顧客の表示名：順位 顧客名（シェア率） */
/* 文書メモ：印（✎）＋マウスオーバーで参照、右クリックで編集 */
const memoMark=g=>S.memo&&S.memo[g]?` <span class="memo" data-tip="${esc("文書メモ（右クリックで編集）\n"+S.memo[g].replace(/\t/g," "))}" style="color:#d97706;font-weight:700;cursor:help">✎</span>`:"";
function vMemo(){const g=S.memoEdit,d=DOCS[g];if(!d)return "";
  return `<div class="sheet" data-act="memoclose"><div data-stop="1"><div style="display:flex;gap:8px;align-items:center"><b style="flex:1">文書メモ</b><button class="ib" data-act="memoclose" aria-label="閉じる">✕</button></div>`+
   `<small style="color:var(--sub)">${esc(d.cust)} ・ 文書${esc(d.doc)} ・ 様式${esc(d.form)}（Excel「${SH.prog}」の L列 備考・文書の先頭行に保存）</small>`+
   `<textarea id="memo-text" rows="5" placeholder="例：商品コードが手書きで読みにくい。再送を依頼済み" style="width:100%;box-sizing:border-box;font:inherit;font-size:13px;padding:6px 8px;border:1px solid var(--line);border-radius:6px;resize:vertical;background:var(--bg);color:var(--ink)">${esc(S.memo[g]||"")}</textarea>`+
   `<div style="display:flex;gap:8px"><button class="btn" data-act="memodel" style="color:var(--recur);border-color:var(--recur)"${S.memo[g]?"":" disabled"}>メモを消す</button><span style="flex:1"></span><button class="btn p big" data-act="memosave">保存</button></div></div></div>`;}
function custText(name){const s=shareOf(name);return s?`${s.c.rank||"－"} ${name}（${(s.share*100).toFixed(1)}%）`:name;}
/* 顧客の並び：シェア表の順位順、表にない顧客は最後 */
function custSort(list){const rk=n=>{const s=shareOf(n);return s&&s.c.rank?s.c.rank:1e9;};return list.map((x,i)=>[x,i]).sort((p,q)=>(rk(p[0])-rk(q[0]))||(p[1]-q[1])).map(p=>p[0]);}
/* 選択欄に載せる顧客：順位のあるものだけ（順位のない顧客は載せない。順位のある顧客が1社もなければ全部） */
function custOpts(list){const r=custSort(list).filter(x=>{const s=shareOf(x);return s&&s.c.rank;});return r.length?r:custSort(list);}
function custLabel(name){const s=shareOf(name);return s?`${s.c.rank||"－"} ${esc(name)}（${(s.share*100).toFixed(1)}%）`:esc(name);}
function shareOf(name){const c=(S.cust2&&S.cust2.list||[]).find(x=>x.name===name||x.names.includes(name));if(!c)return null;
  const tot=S.cust2.total||0;return {c,share:tot?c.cnt/tot:0};}
/* グラフをクリック：全工程のOK／NG／未を棒グラフ1つで */
function vStepBar(){
  const cs=S.cells.filter(c=>S.cust?docOf(c).cust===S.cust:custVisible(docOf(c).cust));
  const stat=z=>{const o={ok:0,ngDone:0,ngTodo:0,none:0,n:z.length};z.forEach(c=>{const v=val(c.id);if(v==="OK")o.ok++;else if(v==="NG"){if(stateOf(c.id).k==="wait")o.ngDone++;else o.ngTodo++;}else o.none++;});return o;};
  const COL=[["ok","OK","var(--done)","#fff"],["ngDone","NG（済）","var(--wait)","#fff"],["ngTodo","NG（未）","var(--ng)","#fff"],["none","未","var(--line)","var(--sub)"]];
  const row=(k,l,z,bold)=>{const o=stat(z),t=o.n||1;
    return `<button data-act="stepsel" data-k="${k}" style="all:unset;display:contents;cursor:pointer"><span style="font-size:13px;${bold?"font-weight:600":""}">${esc(l)}</span><span style="display:flex;height:${bold?18:16}px;border-radius:4px;overflow:hidden;background:var(--line)" role="img" aria-label="${esc(l)}：OK ${o.ok}、NG（済）${o.ngDone}、NG（未）${o.ngTodo}、未 ${o.none}">${COL.map(([f,,bg,fg])=>o[f]?`<span style="width:${(o[f]/t*100).toFixed(1)}%;background:${bg};color:${fg};font-size:11px;display:flex;align-items:center;justify-content:center;overflow:hidden">${o[f]/t>0.06?o[f]:""}</span>`:"").join("")}</span><b style="text-align:right;font-size:13px">${o.n?Math.round(o.ok/o.n*100)+"%":"－"}</b></button>`;};
  const title=S.cust?custText(S.cust):"すべての顧客";
  return `<div class="sheet" data-act="stepbarclose"><div data-stop="1"><div style="display:flex;gap:8px;align-items:center"><b style="flex:1">工程別の進み具合（${esc(title)}）</b><button class="ib" data-act="stepbarclose" aria-label="閉じる">✕</button></div>`+
   `<div style="display:flex;gap:12px;flex-wrap:wrap;font-size:11px;color:var(--sub)">${COL.map(([,l,bg])=>`<span><i style="display:inline-block;width:10px;height:10px;background:${bg};border-radius:2px;margin-right:4px"></i>${l}</span>`).join("")}</div>`+
   `<div style="display:grid;grid-template-columns:56px minmax(0,1fr) 40px;gap:8px;align-items:center">${row("","全体",cs,true)}${STEPS.map(s=>row(s.k,s.l,cs.filter(c=>c.step===s.k))).join("")}</div>`+
   `<div style="font-size:11px;color:var(--sub)">棒の中は件数。工程の行を押すと、その工程だけに絞って一覧に戻ります（「全体」で絞り込みを解除）。</div></div></div>`;
}
function vSummary(){
  const L=S.cust2&&S.cust2.list||[];if(!L.length)return "";
  const tot=S.cust2.total||0,N=S.cust2.topN,pct=v=>(v*100).toFixed(1)+"%",pc0=(o,t)=>t?Math.round(o/t*100)+"%":"－";
  const cellsOf=x=>S.cells.filter(c=>{const cu=docOf(c).cust;return x.names.includes(cu)||cu===x.name;});
  const stat=cs=>{const o={all:cs.length,ok:cs.filter(c=>val(c.id)==="OK").length,by:{}};STEPS.forEach(s=>{const z=cs.filter(c=>c.step===s.k);o.by[s.k]=[z.filter(c=>val(c.id)==="OK").length,z.length];});return o;};
  const all=L.map(x=>({x,share:tot?x.cnt/tot:0,st:stat(cellsOf(x))}));
  const rows=all.filter(r=>r.x.on);
  // サンプリング対象（上位N社）
  const cum=rows.reduce((n,r)=>n+r.share,0),inR=rows.filter(r=>r.st.all),wsum=inR.reduce((n,r)=>n+r.share,0),wok=inR.reduce((n,r)=>n+r.share*r.st.ok/r.st.all,0),mx=Math.max(0,...rows.map(z=>z.share))||1;
  const tip=r=>esc((r.x.names.length>1||r.x.names[0]!==r.x.name?"含める顧客名："+r.x.names.join("／")+"\n":"")+(r.x.br?"支店数 "+r.x.br+"\n":"")+r.x.note);
  const sam=`<div style="display:flex;gap:8px;align-items:center;font-size:13px;padding:4px 0">上位<button class="ib" data-act="topn" data-k="-1" aria-label="減らす">−</button><b>${N}</b><button class="ib" data-act="topn" data-k="1" aria-label="増やす">＋</button>社をサンプリング対象にする（進捗の表示対象・Excel L4 に保存）</div>`+
   `<div style="font-size:13px;padding:2px 0 6px"><b>累計シェア ${pct(cum)}</b>${wsum?` ・ シェア加重OK率 <b>${pct(wok/wsum)}</b>`:""}</div>`+
   `<div style="display:grid;grid-template-columns:minmax(0,1.3fr) minmax(0,2fr) 44px 44px;gap:4px 8px;align-items:center;font-size:12px"><small style="color:var(--sub)">順位 顧客名（シェア率）</small><small style="color:var(--sub)">シェア</small><small style="color:var(--sub);text-align:right">件数</small><small style="color:var(--sub);text-align:right">OK率</small>`+
   rows.map(r=>`<span title="${tip(r)}">${r.x.rank} ${esc(r.x.name)}（${pct(r.share)}）${r.st.all?"":` <small style="color:var(--sub)">（シートに無し）</small>`}</span><span style="display:flex;align-items:center;gap:6px"><span style="flex:1;height:8px;background:var(--line);border-radius:4px;overflow:hidden"><i style="display:block;height:100%;width:${(r.share*100/mx).toFixed(1)}%;background:var(--jba)"></i></span><b style="min-width:42px;text-align:right">${pct(r.share)}</b></span><span style="text-align:right">${r.x.cnt}</span><span style="text-align:right">${pc0(r.st.ok,r.st.all)}</span>`).join("")+`</div>`;
  // 顧客別の変換率（全顧客。サンプリング対象は赤枠）
  const known=new Set();L.forEach(x=>{known.add(x.name);x.names.forEach(n=>known.add(n));});
  const extra=[...new Set(DOCS.map(d=>d.cust))].filter(cu=>!known.has(cu)).map(cu=>({x:{rank:0,name:cu,names:[cu],on:false,br:0,cnt:0,note:""},share:0,st:stat(S.cells.filter(c=>docOf(c).cust===cu)),extra:true}));
  const list=all.concat(extra);
  const cntMode=S.convMode==="cnt";
  const rate=(o,t)=>{const bad=t&&o/t<0.8?"color:var(--recur);font-weight:700":"";return `<td style="text-align:right;white-space:nowrap;${bad}">${t?(cntMode?`${o}/${t}`:Math.round(o/t*100)+"%"):"－"}</td>`;};
  const lastTop=Math.max(-1,...list.map((r,i)=>r.x.on?i:-1));
  const RED="2px solid #e53935";
  const body=list.map((r,i)=>{const on=r.x.on,first=on&&!list.slice(0,i).some(z=>z.x.on),last=i===lastTop;
    const edge=(k,n)=>on?`border-${"left"}:${k===0?RED:"0"};border-right:${k===n-1?RED:"0"};`+(first?`border-top:${RED};`:"")+(last?`border-bottom:${RED};`:""):"";
    const cells=[`<td style="text-align:left;white-space:nowrap;${on?"font-weight:600":""}" title="${tip(r)}"><div style="width:190px;overflow:hidden;text-overflow:ellipsis">${r.extra?"－":r.x.rank} ${esc(r.x.name)}${r.extra?"":`（${pct(r.share)}）`}</div></td>`,rate(r.st.ok,r.st.all)].concat(STEPS.map(s=>rate(r.st.by[s.k][0],r.st.by[s.k][1])));
    return `<tr>${cells.map((c,k)=>c.replace("<td ",`<td data-e="1" `).replace(/style="/,`style="${edge(k,cells.length)}padding:4px 6px;`)).join("")}</tr>`;}).join("");
  const conv=`<div style="display:flex;gap:6px;align-items:center;padding:2px 0 4px"><small style="color:var(--sub)">表示</small><button class="chip" data-act="convmode" data-k="pct" aria-pressed="${!cntMode}">率（%）</button><button class="chip" data-act="convmode" data-k="cnt" aria-pressed="${cntMode}">件数（OK/総数）</button></div><div style="font-size:11px;color:var(--sub);padding:4px 0"><span style="display:inline-block;width:12px;height:12px;border:2px solid #e53935;border-radius:3px;vertical-align:-2px"></span> 今回のサンプリング対象（上位${N}社） ・ OK率＝OKのセル／全セル。80%未満は赤字（件数表示でも率で判定）</div>`+
   `<div style="overflow-x:auto"><table class="t" style="font-size:12px;min-width:560px;table-layout:auto"><thead><tr><th style="text-align:left">順位 顧客名（シェア率）</th><th>全体</th>${STEPS.map(s=>`<th>${s.s}</th>`).join("")}</tr></thead><tbody>${body}</tbody></table></div>`;
  return `<div class="sheet" data-act="sumclose"><div data-stop="1"><div style="display:flex;gap:8px;align-items:center"><b style="flex:1">サマリ</b><button class="ib" data-act="sumclose" aria-label="閉じる">✕</button></div>`+
   acc("sam","サンプリング対象",`上位${N}社 ・ 累計${pct(cum)}`,`<div class="body" style="padding:6px 10px">${sam}</div>`)+
   acc("conv","顧客別の変換率",`全${list.length}社`,`<div class="body" style="padding:6px 10px">${conv}</div>`)+
   `<div style="font-size:11px;color:var(--sub)">件数・含める顧客名・上位社数は Excel の「${SH.cust}」シートで管理（全体 ${tot.toLocaleString()}件）。</div></div></div>`;
}
function vProgress(){
  const r=cur(),c=counts(S.cust,true),k=counts("");
  const custs=[...new Set(DOCS.map(d=>d.cust))].filter(custVisible);
  const rate=c.all?Math.round(c.ok/c.all*100):0;
  const w=n=>(c.all?n/c.all*100:0).toFixed(1)+"%";
  const pchip=(act,key,l,n,on)=>`<button class="chip" data-act="${act}" data-k="${key}" aria-pressed="${on}">${l}${n==null?"":" "+n}</button>`;
  let h=head("進捗（AG-49）",`シート：${SH.prog} ・ ${APP_VERSION}`)+
   `<div class="round"><div class="r"><small>回次</small>${S.rounds.length?`<b>${rlabel(r)}（最新）</b><small>更新日時 ${tsLong(r.ts)} ・ この回次の取込 ${r.n}回${r.re?` ・ 再反映 ${r.re}回`:""}${r.same?" ・ ＝前回と同じ内容":""}</small>`:`<b>まだありません</b><small>判定結果のJSONを取り込んでください</small>`}</div><button class="btn j" data-act="upd" title="判定結果のJSONを選び、今の回次に反映します（ファイルを画面にドラッグしても反映できます）">更新</button><button class="btn" data-act="sumopen" style="background:transparent;color:#fff;border-color:#fff8" title="顧客シェアとOK率のサマリ">サマリ</button><input type="file" id="upd-file" accept=".json,application/json" data-act="updfile" hidden></div>`+
   `<div class="sum"><label>顧客名<select data-act="cust"><option value="">すべて</option>${custOpts(custs).map(x=>`<option value="${esc(x)}"${x===S.cust?" selected":""}>${esc(custText(x))}</option>`).join("")}</select></label>`+
   `<div class="g" data-act="stepbar" role="button" tabindex="0" style="cursor:pointer" title="クリックすると工程別の内訳を表示"><div class="l"><b>OK ${rate}%</b><span>全${c.all}</span></div><div class="bar" role="img" aria-label="OK ${c.ok}、NG（済）${c.ngDone}、NG（未）${c.ngTodo}、未 ${c.none}"><div style="width:${w(c.ok)};background:var(--done)"></div><div style="width:${w(c.ngDone)};background:var(--wait)"></div><div style="width:${w(c.ngTodo)};background:var(--ng)"></div><div style="width:${w(c.none)};background:var(--line)"></div></div>`+
   `<div class="gl"><span><i style="background:var(--done)"></i>OK ${c.ok}</span><span><i style="background:var(--wait)"></i>NG（済）${c.ngDone}</span><span><i style="background:var(--ng)"></i>NG（未）${c.ngTodo}</span><span><i style="background:var(--line)"></i>未 ${c.none}</span></div></div></div>`+
   `<div class="chips" role="group" aria-label="絞り込み">${pchip("pf","all","すべて",c.all,S.pf==="all")}${pchip("pf","ng","NG",c.ng,S.pf==="ng")}${pchip("pf","none","未",c.none,S.pf==="none")}<span style="flex:1"></span><button class="chip" data-act="cmp" aria-pressed="${S.cmp}">前回と比較</button></div>`+
   (S.pf==="ng"?`<div class="chips sub" role="group" aria-label="NGの絞り込み"><small style="color:var(--sub);align-self:center">NGのうち</small>${pchip("pfng","all","すべて",c.ng,S.pfng==="all")}${pchip("pfng","done","対応済み",c.ngDone,S.pfng==="done")}${pchip("pfng","todo","未対応",c.ngTodo,S.pfng==="todo")}</div>`:"");
  const pi=prevImp(),prev=pi?pi.v:{};
  const keep=id=>{const v=val(id);if(S.pf==="all")return true;if(S.pf==="none")return v!=="OK"&&v!=="NG";if(v!=="NG")return false;
    if(S.pfng==="all")return true;const done=stateOf(id).k==="wait";return S.pfng==="done"?done:!done;};
  const td=id=>{if(!keep(id))return `<td></td>`;const st=stateOf(id),hasPrev=!!pi,b=prev[id]||"",v=val(id),ch=hasPrev&&b!==v;
    const mark=!S.cmp||!hasPrev?"":ch?"●":"<span style='color:var(--sub);font-weight:400'>＝</span>";
    const tip=hasPrev?(ch?`前回の取込：${b||"未"} → 今回：${v||"未"}`:"前回の取込と同じ"):"";
    return `<td><span class="cell ${CLS[st.k]}" data-act="gorow" data-r="${cellBy(id).r}" title="${esc((tip?tip+" ・ ":"")+"クリックでExcelの該当行へ")}" style="display:block;cursor:pointer;${S.cmp&&ch?"box-shadow:inset 0 0 0 2px #7c3aed":""}">${mark}${st.t}</span></td>`;};
  h+=`<div style="font-size:11px;color:var(--sub);padding:0 12px 6px">判定結果のJSONは「更新」で選ぶか、この画面にドラッグすると今の回次に反映します。</div>`;
  h+=`<div style="padding:0 12px 6px">${stepChips(S.pcols)}</div>`;
  h+=grid({cols:STEPS.filter(s=>!S.pcols.size||S.pcols.has(s.k)),hit:keep,td,cust:S.cust,allItems:S.pf==="all",vis:custVisible,rate:true});
  h+=`<div class="legend"><span><i class="c-un">NG</i>未割当</span><span><i class="c-ng">NG3</i>未対応</span><span><i class="c-wait">NG3</i>対応済み＝再確認待ち</span><span><i class="c-done">OK✓</i>完了</span><span><i class="c-recur">再発</i>対応済みなのにNG</span><span><i class="c-left">OK!</i>要確認（対応していないのにOK）</span><span><i style="box-shadow:inset 0 0 0 2px #7c3aed">●OK</i>前回の取込から変わった</span><span><i>＝OK</i>前回の取込と同じ</span></div>`;
  return `<div class="body">${h}</div>`;
}
function plan(next,reNo,baseV){
  const p={done:[],recur:[],left:[],newng:[],same:0,chg:0},bv=baseV||cur().v;
  const eff=l=>reNo&&(l.doneRound===reNo||l.recurRound===reNo)?"対応済み":l.st;
  S.cells.forEach(c=>{
    const before=bv[c.id]||"",after=next[c.id]||"",L=linksOf(c.id).filter(l=>eff(l)!=="完了");
    if(before!==after)p.chg++;else p.same++;
    L.forEach(l=>{const st=eff(l);if(st==="対応済み"){if(after==="OK")p.done.push(l);else if(after==="NG")p.recur.push(l);}
      else if((st==="未対応"||st==="再発")&&after==="OK")p.left.push(l);});
    if(after==="NG"&&before!=="NG"&&!L.length)p.newng.push(c.id);
  });
  return p;
}
const tsShort=ts=>{const m=String(ts||"").match(/^\d+\/(\d+)\/(\d+) (\d+:\d+)/);return m?`${+m[1]}/${+m[2]} ${m[3]}`:String(ts||"");};
const tsLong=ts=>{if(!ts)return "（移行時のシートの値）";const m=ts.match(/(\d+)-(\d+)-(\d+)T(\d+:\d+:\d+\.\d+)/);return m?`${m[1]}/${m[2]}/${m[3]} ${m[4]}`:ts;};
const tsShow=ts=>{if(!ts)return "移行時";const m=ts.match(/\d+-(\d+)-(\d+)T(\d+:\d+:\d+\.\d+)/);return m?`${m[1]}/${m[2]} ${m[3]}`:ts;};
/* ---------------- 回次追加（次の回次に JSON を取り込む／今の回次をコピー） ---------------- */
/* S.imp = {name, text, p:parseImport結果} */
function impPlan(){
  const p=S.imp&&S.imp.p;if(!p||p.fatal.length||!p.ts)return null;
  const last=lastImp();
  let mode=!last||p.ts>last.ts?"new":p.ts===last.ts?"re":"old";
  // 同じ日時でも、予定の回次・新しい回次へなら「新しい取込」として扱う（中身が同じでも回次を分けられる）
  const sameTs=mode==="re",pl0=planned()[0];
  let target=sameTs?(S.imp.target&&S.imp.target!=="update"?S.imp.target:"re"):(S.imp.target||(S.rounds.length?"update":pl0?"planned":"newround"));
  if(target==="planned"&&!pl0)target=sameTs?"re":S.rounds.length?"update":"newround";
  if(target==="update"&&!S.rounds.length)target=pl0?"planned":"newround";
  if(sameTs&&target!=="re")mode="new";
  const base=mode==="re"?(prevImp()||EMPTY_ROUND):(last||EMPTY_ROUND);
  const next={},det={};let missing=0;
  S.cells.forEach(c=>{const x=p.set[c.id];
    if(x){next[c.id]=x.v;det[c.id]={res:x.res,ans:x.ans,name:x.name,model:x.model};}
    else{missing++;next[c.id]=base.v[c.id]||"";det[c.id]=base.d[c.id]||{res:"",ans:"",name:"",model:""};}});
  const identical=!!last&&S.cells.every(c=>(next[c.id]||"")===(last.v[c.id]||""));
  return {ts:p.ts,mode,sameTs,next,det,identical,missing,base,target};
}
const nextRoundNo=()=>Math.max(0,...S.rmeta.map(x=>x.no),...S.rounds.map(x=>x.no))+1;
function vImport(){
  const r=cur(),last=lastImp(),pl1=planned()[0],nn=pl1?pl1.no:nextRoundNo();
  const A=S.add||(S.add={mode:"json",rname:pl1?pl1.name:""});
  if(A.mode==="copy"&&!last)A.mode="json";
  if(S.imp){S.imp.target=pl1?"planned":"newround";S.imp.rname=A.rname;}
  const im=S.imp,p=im&&im.p,ip=A.mode==="json"?impPlan():null;
  const pl=ip&&ip.mode!=="old"?plan(ip.next,0,ip.base.v):null;
  const opt=(v,html,sub,dis)=>`<label style="display:flex;gap:8px;align-items:flex-start${dis?";opacity:.5":""}"><input type="radio" name="amode" data-act="amode" value="${v}"${A.mode===v?" checked":""}${dis?" disabled":""}><span>${html}<br><small style="color:var(--sub)">${sub}</small></span></label>`;
  let h=`<div class="body">${head("回次追加",`次の回次（回次${nn}）を作って判定結果を入れます`,"history")}<div class="sec">`+
   `<div class="card"><h3><span>1 次の回次</span><small>${pl1?"予定の回次から":"新しく作る"}</small></h3><div style="padding:8px 10px;display:flex;flex-direction:column;gap:4px;font-size:13px">
     <b>回次${nn}</b><label style="display:flex;flex-direction:column;gap:3px"><small style="color:var(--sub)">名前（あとで履歴タブの ✎ でも変えられます）</small><input type="text" id="rn-new" data-act="tgtname" value="${esc(A.rname||"")}" placeholder="例：フェーズ2" maxlength="40" style="height:34px;border:1px solid var(--line);border-radius:6px;padding:0 8px"></label></div></div>`+
   `<div class="card"><h3><span>2 中身</span></h3><div style="padding:8px 10px;display:flex;flex-direction:column;gap:8px;font-size:13px">`+
     opt("json","<b>JSONを取り込む</b>","判定結果のJSONを回次"+nn+"に入れます。今の回次との違い（完了・再発・新しいNG）もここで反映します")+
     opt("copy",last?`<b>今の回次（${rlabel(r)}）をそのままコピー</b>`:"<b>今の回次をそのままコピー</b>",last?`最新の取込（更新日時 ${tsLong(last.ts)}）の判定をそのまま回次${nn}に写します。課題の状態は変えません`:"まだ取り込んだ回次がないので使えません",!last)+`</div></div>`;
  if(A.mode==="copy"){
    const k=counts("");
    h+=`<div class="card"><h3><span>コピーする内容</span></h3><div class="stat"><b style="color:var(--done)">${k.ok}</b><span>OK</span><small></small></div><div class="stat"><b style="color:var(--ng)">${k.ng}</b><span>NG</span><small></small></div><div class="stat"><b style="color:var(--sub)">${k.none}</b><span>未</span><small></small></div></div>`+
      `<button class="btn j big" data-act="docopy"${S.busy?" disabled":""}>回次${nn}としてコピーする</button>`;
  }else{
    h+=`<div class="card"><h3><span>3 ファイル</span></h3><div style="padding:8px 10px;display:flex;flex-direction:column;gap:6px"><div class="drop" data-drop="1"><b>ここにJSONファイルをドラッグ</b><small>または</small><input type="file" accept=".json,application/json" data-act="impfile" aria-label="判定結果のJSONファイル"></div>`+
     (im?`<small style="color:var(--sub)">${esc(im.name)}${p&&p.ts?` ・ 更新日時 <b style="color:var(--ink)">${p.ts}</b>`:""}${p&&p.version?` ・ version ${esc(p.version)}`:""}</small>`:`<small style="color:var(--sub)">判定結果のJSON（JSON定義に沿ったもの）を選んでください。</small>`)+`</div></div>`;
    if(p&&p.fatal.length)h+=`<div class="msg err"><b>このファイルは取り込めません</b><br>${p.fatal.map(esc).join("<br>")}</div>`;
    if(ip){
      const cmpTxt=ip.mode==="old"?`<b style="color:var(--recur)">古い</b> → 取り込めません（最新の取込より前の結果）`:ip.sameTs?`<b style="color:var(--jba)">同じ日時</b>です。回次${nn}として取り込めます`:`<b style="color:var(--done)">新しい</b>結果です`;
      const sign=ip.sameTs?"＝":ip.mode==="old"?"＜":"＞";
      h+=`<div class="card" style="border:2px solid ${ip.mode==="old"?"var(--recur)":"var(--jba)"}"><h3><span>日時の比較</span></h3>
       <div style="display:grid;grid-template-columns:1fr auto 1fr;gap:6px;align-items:center;padding:10px;text-align:center">
         <div><small style="color:var(--sub)">JSON</small><br><b>${tsShow(ip.ts)}</b></div><b style="font-size:22px">${sign}</b><div><small style="color:var(--sub)">${last?`最新の取込（${rlabel(r)}）`:"取込なし"}</small><br><b>${last?tsShow(last.ts):"—"}</b></div></div>
       <div style="padding:0 10px 10px;font-size:13px">${cmpTxt}</div>
       ${ip.identical&&ip.mode!=="old"?`<div style="margin:0 10px 10px;padding:8px;border-radius:6px;background:light-dark(#f3f4f6,#1b2134);font-size:12px">＝ 中身は最新の取込と<b>まったく同じ</b>です（全${S.cells.length}セル変化なし）。</div>`:""}</div>`;
    const nw=newSummary(p);
    if(nw.docs||nw.items)h+=`<div class="card" style="border-color:var(--jba)"><h3><span>新しく見つかったもの</span><small>シートにない</small></h3>`+
      (nw.custs.length?`<div class="stat"><b style="color:var(--jba)">${nw.custs.length}</b><span>新しい顧客</span><small>${esc(nw.custs.join("・"))}</small></div>`:"")+
      (nw.forms.length?`<div class="stat"><b style="color:var(--jba)">${nw.forms.length}</b><span>新しい様式</span><small>${esc(nw.forms.join("・"))}</small></div>`:"")+
      (nw.docs?`<div class="stat"><b style="color:var(--jba)">${nw.docs}</b><span>新しい文書</span><small>商品${nw.docItems}行</small></div>`:"")+
      (nw.items?`<div class="stat"><b style="color:var(--jba)">${nw.items}</b><span>今の文書に新しい商品</span><small>行番号がシートにない</small></div>`:"")+
      `<label style="display:flex;gap:8px;align-items:center;padding:8px 10px;border-top:1px solid var(--line);font-size:13px"><input type="checkbox" data-act="addnew"${S.imp.addNew===false?"":" checked"}><span><b>進捗_AG-49 に行を追加してから取り込む</b><br><small style="color:var(--sub)">顧客ごとに、その顧客の最後の行の下（新しい顧客はいちばん下）に足します。A〜E列（顧客名・文書ID・様式ID・行番号・名称）を書きます</small></span></label></div>`;
    if(p.issues.length||ip.missing)h+=`<div class="card"><h3><span>取り込まないもの</span><small>${p.skipped-(S.imp.addNew===false?0:nw.docs+nw.items)}件</small></h3>`+
      (ip.missing?`<div class="stat"><b style="color:var(--sub)">${ip.missing}</b><span>JSONに無いセル</span><small>前回の取込の値を残す</small></div>`:"")+
      (p.issues.length?`<div class="issues">${p.issues.map(x=>`<div><b>${esc(x.kind)}</b> ${esc(x.msg)}</div>`).join("")}</div>`:"")+`</div>`;
    if(pl)h+=`<div class="card"><h3><span>プレビュー（${S.imps.length?(ip.mode==="re"?"1つ前の取込との比較":"前回の取込との比較"):"最初の取込"}）</span></h3>
     <div class="stat"><b style="color:var(--done)">${pl.done.length}</b><span>対応済み → OK</span><small>完了</small></div>
     <div class="stat"><b style="color:var(--recur)">${pl.recur.length}</b><span>対応済み → NG</span><small>再発</small></div>
     <div class="stat"><b style="color:var(--wait)">${pl.left.length}</b><span>未対応のまま OK</span><small>要確認</small></div>
     <div class="stat"><b style="color:var(--ng)">${pl.newng.length}</b><span>新しいNG</span><small>割り当て</small></div>
     <div class="stat"><b style="color:#7c3aed">${pl.chg}</b><span>● 値が変わる</span><small></small></div>
     <div class="stat"><b style="color:var(--sub)">${pl.same}</b><span>＝ 前回と同じ</span><small></small></div></div>`;
    h+=`<button class="btn j big" data-act="doimport"${ip.mode==="old"||S.busy?" disabled":""}>${ip.mode==="old"?"取り込めません":`回次${nn}に取り込む`}</button>`;
    }
  }

  const ni=S.imps.length;
  h+=acc("clear","クリア","押すと開きます",`<div style="padding:8px 10px;display:flex;flex-direction:column;gap:6px">
    <small style="color:var(--sub)">取り込みのクリア</small>
    <button class="btn" data-act="clr" data-k="last"${ni?"":" disabled"}>最新の取込${ni?`（${rlabel(r)}・取込番号${lastImp().seq}）`:""}を取り消す</button>
    <button class="btn" data-act="clr" data-k="rounds"${ni?"":" disabled"}>取り込んだ回次をすべて消す</button>
    <small style="color:var(--sub);margin-top:4px">履歴のクリア</small>
    <button class="btn" data-act="clr" data-k="all" style="color:var(--recur);border-color:var(--recur)">すべて初期化</button></div>`);
  return h+`</div></div>`;
}
/* 回次の名前の管理（履歴タブの「回次」欄）：取込のある回次・予定の回次の名前を変える、予定を足す・消す */
function rnEdit(x){return `<div style="display:flex;gap:6px;align-items:center;padding:8px 10px;border-top:1px solid var(--line)"><b style="font-size:13px">回次${x.no}</b><input type="text" id="rn-input" value="${esc(x.name)}" placeholder="例：フェーズ2" maxlength="40" style="flex:1;min-width:0;height:32px;border:1px solid var(--line);border-radius:6px;padding:0 8px"><button class="btn" data-act="rnsave" data-k="${x.no}">保存</button><button class="btn" data-act="rncancel">やめる</button></div>`;}
const rnBtn=x=>`<button class="ib" data-act="rname" data-k="${x.no}" aria-label="回次${x.no}の名前を変える" title="名前を変える" style="width:28px;height:28px;flex:0 0 28px">✎</button>`;
function plannedRows(){
  return planned().map(x=>S.rename===x.no?rnEdit(x):`<div class="row" style="cursor:default;background:none"><div class="x"><span><b>${rlabel(x)}</b> <span style="color:var(--jba);font-size:11px">予定</span></span><small>まだ取り込んでいない回次</small></div>${rnBtn(x)}<button class="ib" data-act="rdel" data-k="${x.no}" aria-label="回次${x.no}（予定）を消す" title="予定の回次を消す" style="width:28px;height:28px;flex:0 0 28px">✕</button></div>`).join("")+
    (S.radd?`<div style="display:flex;gap:6px;align-items:center;padding:8px 10px;border-top:1px solid var(--line)"><b style="font-size:13px">回次${nextRoundNo()}</b><input type="text" id="ra-input" placeholder="例：フェーズ3" maxlength="40" style="flex:1;min-width:0;height:32px;border:1px solid var(--line);border-radius:6px;padding:0 8px"><button class="btn" data-act="raddsave">追加</button><button class="btn" data-act="raddcancel">やめる</button></div>`
      :`<div style="padding:8px 10px;border-top:1px solid var(--line)"><button class="btn" data-act="radd" style="width:100%">＋ この先の回次を追加（回次${nextRoundNo()}）</button></div>`);
}
/* 後続の回次を予定として追加・予定の回次を消す */
function addRound(){
  if(needUser())return;
  const el=document.getElementById("ra-input"),v=el?el.value.trim():"",no=nextRoundNo(),now=nowText();
  const m={no,name:v,at:now,by:S.user};S.rmeta.push(m);S.radd=false;
  const row=S.pos.roundNext++;S.pos.roundRow[no]=row;
  commit({screen:"履歴",op:"回次を追加（予定）",to:v,count:0,note:`回次${no}`},ctx=>{Store.writeRows(ctx.workbook.worksheets.getItem(SH.round),row,[[no,v,now,S.user]],Store.HEAD.round.length);});
  toast(`回次${no}${v?" "+v:""}を予定として追加しました`);
}
function delRound(no){
  if(needUser())return;
  const m=S.rmeta.find(x=>x.no===no);if(!m||S.imps.some(x=>x.round===no))return;
  S.rmeta=S.rmeta.filter(x=>x!==m);const row=S.pos.roundRow[no];delete S.pos.roundRow[no];
  commit({screen:"履歴",op:"回次を削除（予定）",from:m.name,count:0,note:`回次${no}`},ctx=>{if(row!==undefined)Store.clearRows(ctx.workbook.worksheets.getItem(SH.round),row,1,Store.HEAD.round.length);});
  toast(`回次${no}（予定）を消しました`);
}
/* 回次の名前を変える */
function renameRound(no){
  if(needUser())return;
  const el=document.getElementById("rn-input"),v=el?el.value.trim():"",m=S.rmeta.find(x=>x.no===no);
  S.rename=null;if(!m||m.name===v){render();return;}
  const old=m.name;m.name=v;rebuildRounds();
  const row=S.pos.roundRow[no];
  commit({screen:"履歴",op:"回次名を変更",from:old,to:v,count:0,note:`回次${no}`},ctx=>{if(row!==undefined)Store.writeRows(ctx.workbook.worksheets.getItem(SH.round),row,[[no,v,m.at,m.by]],Store.HEAD.round.length);});
  toast(`回次${no}の名前を「${v||"（なし）"}」にしました`);
}
/* ---------------- 更新（今の回次に JSON を反映） ---------------- */
/* 進捗タブの「更新」またはドラッグ：JSON を読み、確認なしで今の回次に反映する（回次がまだ無ければ予定の回次か回次1） */
function quickUpdate(f){
  if(!f||needUser()||S.busy)return;
  const rd=new FileReader();
  rd.onload=async()=>{
    const text=String(rd.result);
    S.imp={name:f.name,text,p:Store.parseImport(text,S.model),target:"update",quick:true};
    const ip=impPlan();
    if(!ip){S.err=`${f.name} は取り込めません：${(S.imp.p.fatal||[]).join(" ／ ")||"形が違います"}`;S.imp=null;render();return;}
    if(ip.mode==="old"){S.err=`${f.name} は最新の取込（${tsLong(lastImp().ts)}）より古いので反映しませんでした。`;S.imp=null;render();return;}
    await doImport();
  };
  rd.onerror=()=>{S.err="ファイルを読めませんでした";render();};
  rd.readAsText(f,"utf-8");
}
/* 回次追加：今の回次（最新の取込）をそのまま次の回次にコピーする */
async function doCopy(){
  const last=lastImp();if(!last||needUser())return;
  const nameEl=document.getElementById("rn-new");const rname=nameEl?nameEl.value.trim():((S.add&&S.add.rname)||"");
  S.imp={name:`（${rlabel(cur()).replace(/<[^>]*>/g,"")} をコピー）`,text:"",copy:true,target:planned()[0]?"planned":"newround",rname,
    p:{fatal:[],issues:[],ts:last.ts,version:last.version,set:{},docsIn:0,skipped:0,newDocs:[],newItems:[]}};
  await doImport();
}
/* 進捗タブの上にファイルを持ってきたら、真ん中に「ここにドロップ」を出す */
const dropOv=document.getElementById("dropov");
let dragDepth=0;
const hasFiles=e=>e.dataTransfer&&[...(e.dataTransfer.types||[])].includes("Files");
function showDrop(on){if(!dropOv)return;if(on){dropOv.querySelector("b").textContent=S.rounds.length?`${cur().name?`回次${cur().no} ${cur().name}`:`回次${cur().no}`} に反映`:"回次を作って反映";}dropOv.hidden=!on;}
document.addEventListener("dragenter",e=>{if(S.view!=="progress"||!hasFiles(e)||S.busy)return;dragDepth++;showDrop(true);});
document.addEventListener("dragleave",e=>{if(S.view!=="progress")return;dragDepth=Math.max(0,dragDepth-1);if(!dragDepth)showDrop(false);});
document.addEventListener("dragover",e=>{if(S.view==="progress"&&hasFiles(e))e.preventDefault();});
document.addEventListener("drop",e=>{if(S.view!=="progress"||!hasFiles(e))return;e.preventDefault();dragDepth=0;showDrop(false);
  const f=e.dataTransfer.files&&e.dataTransfer.files[0];if(f)quickUpdate(f);});
/* ---------------- クリア ---------------- */
const CLR={
  last:{t:"最新の取込を取り消す",m:()=>{const l=lastImp(),r=cur();return `取込番号${l.seq}（${r.name?`回次${r.no} ${r.name}`:`回次${r.no}`}・更新日時 ${tsLong(l.ts)}）を消し、F〜K列を1つ前の取込の値に戻します。この取込で付いた完了・再発は「対応済み」に戻します。${S.imps.filter(x=>x.round===l.round).length===1?`回次${l.round}の取込はこれだけなので、回次${l.round}は名前を残して「予定」に戻ります。`:""}課題の割り当てはそのまま残ります。`;}},
  rounds:{t:"取り込んだ回次をすべて消す",m:()=>`回次${S.rounds.map(x=>x.no).join("・")}（取込${S.imps.length}件）と判定の記録をすべて消し、F〜K列を空欄にします。回次の名前（予定として残ります）、課題の割り当て・対応状況（_割当）と「バグ」シートはそのまま残ります。`},
  all:{t:"すべて初期化",m:()=>`回次・取込・判定・割り当て・操作の記録（_回次・_取込・_判定・_割当・_操作）と日ごとの件数（_log）をすべて消し、F〜K列を空欄にします。「バグ」シートの行は残ります。元に戻せません。`},
};
function vConfirm(){const c=CLR[S.confirm];
  return `<div class="sheet" data-act="clrno"><div data-stop="1"><b>${c.t}</b><div style="font-size:13px;line-height:1.7">${esc(c.m())}</div>
    <div style="display:flex;gap:8px"><button class="btn big" style="flex:1" data-act="clrno">やめる</button><button class="btn big" style="flex:1;background:var(--recur);border-color:var(--recur);color:#fff" data-act="clrdo">${c.t}</button></div></div></div>`;}
async function doClear(kind){
  if(needUser())return;
  const now=nowText(),l=lastImp(),nImps=S.imps.length,nRounds=S.rounds.length;
  let note="",dropRound=null;
  if(kind==="last"){
    // この取込で全セルが完了になっていた課題は「修正」に戻す
    const back=[...new Set(S.links.filter(x=>x.doneRound===l.seq).map(x=>x.bug))].filter(id=>{const g=new Set(groupOf(id).map(b=>b.id));return S.links.filter(x=>g.has(x.bug)).every(x=>x.st==="完了");});
    S.links.forEach(x=>{if(x.doneRound===l.seq||x.recurRound===l.seq){x.st="対応済み";x.doneRound="";x.recurRound="";x.doneAt="";x.upd=now;}});
    S.imps.pop();
    if(!S.imps.some(x=>x.round===l.round))dropRound=l.round;
    rebuildRounds();bugReopen(back);note=`取込番号${l.seq}（回次${l.round}・${l.ts||"移行"}）を取り消し${dropRound?`。回次${dropRound}は予定に戻った`:""}`;
  }else{S.imps=[];if(kind==="all")S.rmeta=[];S.rounds=[];note=kind==="all"?"すべて初期化":`回次${nRounds}件・取込${nImps}件を消去`;}
  if(kind==="all"){S.links=[];S.orphans=[];}
  S.confirm=null;S.acc.clear=false;S.busy++;S.view="history";render();
  try{
    await (chain=chain.then(()=>Excel.run(async ctx=>{
      const wss=ctx.workbook.worksheets,H=Store.HEAD;
      const jws=wss.getItem(SH.judge),iws=wss.getItem(SH.imp),rws=wss.getItem(SH.round);
      if(kind==="last"){
        const st=S.pos.judgeStart[l.seq];
        if(st!==undefined){Store.clearRows(jws,st,S.pos.judgeNext-st,H.judge.length);S.pos.judgeNext=st;delete S.pos.judgeStart[l.seq];}
        const ir=S.pos.impRow[l.seq];if(ir!==undefined){Store.clearRows(iws,ir,1,H.imp.length);S.pos.impNext=ir;delete S.pos.impRow[l.seq];}
      }else{
        Store.clearRows(jws,1,Math.max(0,S.pos.judgeNext-1),H.judge.length);S.pos.judgeNext=1;S.pos.judgeStart={};
        Store.clearRows(iws,1,Math.max(0,S.pos.impNext-1),H.imp.length);S.pos.impNext=1;S.pos.impRow={};
        if(kind==="all"){Store.clearRows(rws,1,Math.max(0,S.pos.roundNext-1),H.round.length);S.pos.roundNext=1;S.pos.roundRow={};}
      }
      if(kind==="all"){
        Store.clearRows(wss.getItem(SH.op),1,Math.max(0,S.pos.opNext-1),H.op.length);S.pos.opNext=1;
        const lv=S.logVals||[];Store.clearRows(wss.getItem(SH.log),1,Math.max(0,lv.length-1),H.log.length);S.logVals=[lv[0]||H.log];
      }
      await writeCommon(ctx,{screen:"回次追加",op:CLR[kind].t,count:kind==="last"?S.cells.length:nImps,note},true);
      await ctx.sync();
    })));
    await (chain=chain.then(()=>writeComments(cur())));
    toast(`${CLR[kind].t}：完了しました`);
  }catch(e){S.err="クリアに失敗しました："+(e&&e.message||e)+"。「再読み込み」でシートの内容を確かめてください。";}
  S.busy--;render();
}
/* 新しく見つかったもののまとめ */
function newSummary(p){
  const custs=new Set(DOCS.map(d=>d.cust)),forms=new Set(DOCS.map(d=>d.cust+"\u0001"+d.form));
  const nc=[...new Set(p.newDocs.map(x=>x.cust).filter(c=>!custs.has(c)))];
  const nf=[...new Set(p.newDocs.filter(x=>x.form&&!forms.has(x.cust+"\u0001"+x.form)).map(x=>`${x.cust} 様式${x.form}`))];
  return {custs:nc,forms:nf,docs:p.newDocs.length,docItems:p.newDocs.reduce((n,x)=>n+Math.max(1,x.items.length),0),items:p.newItems.length};
}
/* 進捗_AG-49 に新しい文書・商品の行を足す（行を挿入するので、下のメモ書きは下へずれる） */
async function addRowsToSheet(p){
  const num=v=>/^\d+$/.test(String(v))?Number(v):v;
  const ins=[];let seq=0;
  const byG={};p.newItems.forEach(x=>(byG[x.g]=byG[x.g]||[]).push(x));
  Object.keys(byG).forEach(g=>{const d=DOCS[g];ins.push({after:Math.max(...d.rows),seq:seq++,rows:byG[g].sort((a,b)=>a.line-b.line).map(x=>["","","",x.line,x.name])});});
  const lastRow=Math.max(Store.HEADER_ROWS-1,...DOCS.map(d=>Math.max(...d.rows)));
  const byC={};p.newDocs.forEach(x=>(byC[x.cust]=byC[x.cust]||[]).push(x));
  const known=Object.keys(byC).filter(c=>DOCS.some(d=>d.cust===c)),fresh=Object.keys(byC).filter(c=>!DOCS.some(d=>d.cust===c));
  known.concat(fresh).forEach(cu=>{
    const mine=DOCS.filter(d=>d.cust===cu),after=mine.length?Math.max(...mine.map(d=>Math.max(...d.rows))):lastRow;
    const rows=[];
    byC[cu].sort((a,b)=>(+a.form-+b.form)||String(a.form).localeCompare(String(b.form))||(+a.doc-+b.doc)||String(a.doc).localeCompare(String(b.doc))).forEach((nd,k)=>{
      const its=nd.items.length?nd.items:[{line:"",name:""}];
      its.forEach((it,i)=>rows.push([!mine.length&&k===0&&i===0?cu:"",i===0?num(nd.doc):"",i===0?num(nd.form):"",it.line,it.name]));});
    ins.push({after,seq:seq++,rows});});
  ins.sort((a,b)=>(b.after-a.after)||(b.seq-a.seq));
  await Excel.run(async ctx=>{
    const ws=ctx.workbook.worksheets.getItem(SH.prog);
    ins.forEach(x=>{const n=x.rows.length;ws.getRange(`${x.after+2}:${x.after+1+n}`).insert("Down");
      ws.getRangeByIndexes(x.after+1,0,n,5).values=x.rows;ws.getRangeByIndexes(x.after+1,5,n,6).format.fill.clear();});
    await ctx.sync();
  });
  return newSummary(p);
}
async function doImport(){
  if(needUser())return;
  let ip=impPlan();if(!ip||ip.mode==="old")return;
  // 新しい文書・商品があれば、先にシートへ行を足して読み直す
  let added=null;
  if(S.imp.addNew!==false&&(S.imp.p.newDocs.length||S.imp.p.newItems.length)){
    const nameEl0=document.getElementById("rn-new");if(nameEl0)S.imp.rname=nameEl0.value.trim();
    S.busy++;render();
    try{
      added=await addRowsToSheet(S.imp.p);
      const keep=S.imp,raw=await Store.loadAll();apply(raw);
      keep.p=Store.parseImport(keep.text,S.model);S.imp=keep;
      await (chain=chain.then(()=>Excel.run(async ctx=>{Store.writeRows(ctx.workbook.worksheets.getItem(SH.op),S.pos.opNext,[opRow({screen:"進捗",op:"シートに追加",count:added.docs+added.items,
        note:`新しい文書${added.docs}件（顧客${added.custs.length}・様式${added.forms.length}）・今の文書に商品${added.items}行${added.custs.length?" ・ 顧客："+added.custs.join("・"):""}`})],Store.HEAD.op.length);S.pos.opNext++;await ctx.sync();})));
    }catch(e){S.busy--;S.err="シートに行を追加できませんでした："+(e&&e.message||e)+"。「再読み込み」でシートを確かめてください。";render();return;}
    S.busy--;
    ip=impPlan();if(!ip||ip.mode==="old"){render();return;}
  }
  const last=lastImp(),now=nowText(),p=S.imp.p;
  const nameEl=document.getElementById("rn-new");if(nameEl)S.imp.rname=nameEl.value.trim();
  const undoLinks=S.links.map(l=>Object.assign({},l)),undoImps=S.imps.slice(),undoMeta=S.rmeta.slice(),undoBugs=S.bugs.map(b=>[b,b.status]);
  let seq,roundNo,newRound=false;
  if(ip.mode==="re"){seq=last.seq;roundNo=last.round;
    // 再反映：この取込で行った完了・再発をいったん戻す
    S.links.forEach(l=>{if(l.doneRound===seq||l.recurRound===seq){l.st="対応済み";l.doneRound="";l.recurRound="";l.doneAt="";l.upd=now;}});}
  let toPlanned=false;
  if(ip.mode!=="re"){seq=(last?last.seq:0)+1;if(ip.target==="update"){roundNo=cur().no;}else if(ip.target==="planned"){roundNo=planned()[0].no;toPlanned=true;}else{roundNo=nextRoundNo();newRound=true;}}
  // 予定の回次の名前を回次追加の画面で変えたとき
  let renamed=null;
  if(toPlanned&&S.imp.rname!==undefined){const m=S.rmeta.find(x=>x.no===roundNo);if(m&&m.name!==S.imp.rname){renamed={from:m.name,to:S.imp.rname};m.name=S.imp.rname;}}
  const rname=newRound?(S.imp.rname||""):"";
  // コピー：判定はそのまま写すだけ。課題の状態（完了・再発）は変えない
  const pl=S.imp.copy?{done:[],recur:[],left:[],newng:[],same:S.cells.length,chg:0}:plan(ip.next,0,ip.base.v);
  pl.done.forEach(l=>{l.st="完了";l.doneAt=now;l.doneRound=seq;l.upd=now;addHist(l,`完了（取込${seq}でOK）`,now);});
  pl.recur.forEach(l=>{l.st="再発";l.recurRound=seq;l.upd=now;addHist(l,`再発（取込${seq}でNG）`,now);});
  const prevV=ip.base.v;
  let ok=0,ng=0,none=0,chg=0,flip=0;S.cells.forEach(c=>{const v=ip.next[c.id]||"";if(v==="OK")ok++;else if(v==="NG")ng++;else none++;const b=prevV[c.id]||"";if(S.imps.length&&b!==v)chg++;if(v==="NG"&&b==="OK")flip++;});
  const imp={seq,round:roundNo,ts:ip.ts,at:now,by:S.user,file:S.imp.name,version:p.version,re:ip.mode==="re"?(last.re||0)+1:0,same:ip.identical,v:ip.next,d:ip.det,
    res:{done:pl.done.length,recur:pl.recur.length,left:pl.left.length,newng:pl.newng.length,skip:p.skipped}};
  if(ip.mode==="re")S.imps[S.imps.length-1]=imp;else S.imps.push(imp);
  if(newRound)S.rmeta.push({no:roundNo,name:rname,at:now,by:S.user});
  rebuildRounds();bugAutoDone(pl.done.map(l=>l.bug));bugReopen(pl.recur.map(l=>l.bug));
  S.busy++;S.view="result";S.lastResult=Object.assign(pl,{newRound,toPlanned,mode:ip.mode,added});S.hround=null;render();
  try{
    await (chain=chain.then(()=>Excel.run(async ctx=>{
      const wss=ctx.workbook.worksheets,H=Store.HEAD;
      // 判定：取込×セル
      const jws=wss.getItem(SH.judge),jn=H.judge.length;
      const rows=S.cells.map(c=>{const k=Store.keyOfCell(S.model,c).split("\u0001"),d=imp.d[c.id]||{};return [seq,k[0],k[1],k[2],k[3],k[4],imp.v[c.id]||"",d.res||"",d.ans||"",d.name||"",d.model||""];});
      let start=S.pos.judgeNext;
      if(ip.mode==="re"&&S.pos.judgeStart[seq]!==undefined){start=S.pos.judgeStart[seq];const oldEnd=S.pos.judgeNext;await Store.writeRowsChunked(ctx,jws,start,rows,jn);if(start+rows.length<oldEnd)Store.clearRows(jws,start+rows.length,oldEnd-start-rows.length,jn);}
      else await Store.writeRowsChunked(ctx,jws,start,rows,jn);
      S.pos.judgeStart[seq]=start;S.pos.judgeNext=start+rows.length;
      // 取込
      const iws=wss.getItem(SH.imp),ir=S.pos.impRow[seq]!==undefined?S.pos.impRow[seq]:S.pos.impNext++;S.pos.impRow[seq]=ir;
      Store.writeRows(iws,ir,[[seq,roundNo,imp.ts,now,S.user,imp.file,imp.version,imp.re,imp.same?"○":"",ok,ng,none,chg,imp.res.done,imp.res.recur,imp.res.left,imp.res.newng,imp.res.skip]],H.imp.length);
      // 回次（新しく作るとき）
      if(newRound){const rr=S.pos.roundNext++;S.pos.roundRow[roundNo]=rr;Store.writeRows(wss.getItem(SH.round),rr,[[roundNo,rname,now,S.user]],H.round.length);}
      if(renamed){const m=S.rmeta.find(x=>x.no===roundNo),rr=S.pos.roundRow[roundNo];if(m&&rr!==undefined)Store.writeRows(wss.getItem(SH.round),rr,[[roundNo,m.name,m.at,m.by]],H.round.length);}
      // _log：その日の件数
      const lws=wss.getItem(SH.log),day=dayText(),lv=S.logVals;let lr=-1;
      for(let i=1;i<lv.length;i++){const a=(lv[i]||[])[0];const t=typeof a==="number"?Store.serialToDay(a):str(a);if(t===day){lr=i;break;}}
      if(lr<0){lr=Math.max(1,lastRowWith(lv,0)+1);}
      const lrow=[day,S.cells.length,ok,ng,none,flip];lv[lr]=lrow;
      Store.writeRows(lws,lr,[lrow],6);
      lws.getRangeByIndexes(lr,1,1,5).numberFormat=[["0","0","0","0","0"]];lws.getRangeByIndexes(lr,1,1,5).values=[lrow.slice(1)];
      await writeCommon(ctx,{screen:newRound||toPlanned?"回次追加":"進捗",op:S.imp.copy?"回次追加（コピー）":ip.mode==="re"?"JSON再反映":newRound||toPlanned?"回次追加（JSON）":"更新（今の回次にJSON）",count:S.cells.length-ip.missing,
        note:`回次${roundNo}${rname?" "+rname:""}・取込番号${seq} ・ ${imp.file} ・ 更新日時 ${imp.ts} ・ 完了${imp.res.done} 再発${imp.res.recur} 要確認${imp.res.left} 新しいNG${imp.res.newng} ・ 取り込まなかった${p.skipped}件`},true);
      await ctx.sync();
    })));
    S.imp=null;
    // コメント（NG のセルだけ、結果／正解）は別に書く。失敗しても取込は済んでいる
    await (chain=chain.then(()=>writeComments(imp)).then(ok=>{if(!ok)S.lastResult.noComment=true;}));
  }catch(e){
    S.links=undoLinks;S.imps=undoImps;S.rmeta=undoMeta;rebuildRounds();undoBugs.forEach(([b,st])=>b.status=st);
    S.err="取り込みに失敗しました："+(e&&e.message||e)+"。「再読み込み」でシートの内容を確かめてから、もう一度取り込んでください。";S.view="import";
  }
  S.busy--;render();
}

function vResult(){
  const p=S.lastResult; if(!p)return vProgress();
  const blk=(color,n,t,d,btn,act)=>`<div class="card" style="border-color:${color}"><div class="stat" style="border-top:none"><b style="color:${color}">${n}</b><span><b>${t}</b><br><small>${d}</small></span></div>${btn?`<div style="padding:0 10px 10px"><button class="btn" style="width:100%;border-color:${color};color:${color}" data-act="tab" data-v="${act}">${btn}</button></div>`:""}</div>`;
  return `<div class="body">${head(`${p.mode==="re"?"再反映しました":p.newRound?"新しい回次を作りました":p.toPlanned?"次の回次に進みました":"取り込みました"}：${rlabel(cur())}`,`${esc(cur().at)} ・ 取込番号${lastImp().seq} ・ 変化 ${p.chg}件`,"history")}<div class="sec">
   ${p.added?`<div class="msg" style="margin:0">シートに追加しました：新しい文書 ${p.added.docs}件${p.added.custs.length?`（新しい顧客 ${esc(p.added.custs.join("・"))}）`:""}・今の文書に商品 ${p.added.items}行</div>`:""}
   ${blk("var(--done)",p.done.length,"⑥ 完了（対応済み → OK）","該当の課題×セルを完了にしました。全セル完了の課題は完了扱いになります。","課題対応タブ（完了）を見る","bugsdone")}
   ${blk("var(--recur)",p.recur.length,"再発（対応済み → NG）","もう一度対応が必要です。","課題対応タブ（再発）で見る","bugsrecur")}
   ${blk("var(--wait)",p.left.length,"要確認（対応していないのにOK）","課題は未対応のまま、判定はOKになったセル。","課題対応タブ（要確認）で確認","bugs7")}
   ${blk("var(--ng)",p.newng.length,"新しいNG（未割当）","この回次で初めてNGになったセル。","② 課題IDを割り当てる","assign")}
   <div style="font-size:11px;color:var(--sub)">記録先：進捗_AG-49（F〜K列${p.noComment?"":"・コメント"}）・_回次・_取込・_判定・_割当・_操作・_log・課題${p.noComment?"<br>このExcelではコメントを書けませんでした（結果／正解は _判定 シートにあります）":""}</div>
   <div style="display:flex;gap:8px"><button class="btn big" style="flex:1" data-act="tab" data-v="history">履歴タブに戻る</button><button class="btn big" style="flex:1" data-act="tab" data-v="progress">進捗タブを見る</button></div></div></div>`;
}
/* 割り当て：進捗と同じ一覧（NGのみ）。セルは常に複数選択（同じ工程だけ）。割り当てボタンで課題を設定 */
function aMatch(c){
  if(val(c.id)!=="NG")return false;
  const L=linksOf(c.id).filter(l=>l.st!=="完了");
  if(S.af.only==="un"&&L.length)return false;
  return L.length?L.some(l=>findHit(S.af,c,bugOf(l.bug))):findHit(S.af,c,null);
}
function vAssign(){
  const hits=S.cells.filter(aMatch),hitSet=new Set(hits.map(c=>c.id));
  S.sel=new Set([...S.sel].filter(id=>hitSet.has(id)));
  const selStep=S.sel.size?cellBy([...S.sel][0]).step:"";
  const allNg=S.cells.filter(c=>val(c.id)==="NG").length,un=S.cells.filter(c=>stateOf(c.id).k==="un").length;
  const cols=STEPS;
  const f=S.af;
  let h=head("課題ID割り当て",`NG ${allNg}件 ・ 未割当 ${un}件 ・ 回次${cur().no}`)+`<div class="body">`+
   `<div class="sec" style="gap:6px;background:light-dark(#fff,#151a2b);border-bottom:1px solid var(--line)">`+
   findBox("a",S.af,()=>S.links.filter(l=>liveLink(l)&&l.st!=="完了"&&val(l.cell)==="NG"))+
   `<div style="font-size:11px;color:var(--sub);margin-top:2px">対象（1つ選ぶ）</div><div style="display:flex;flex-wrap:wrap;gap:4px">${[["un","未割当のNGだけ"],["all","NGすべて"]].map(([k,l])=>`<button class="chip" data-act="afonly" data-k="${k}" aria-pressed="${f.only===k}">${l}</button>`).join("")}</div>`+
   `<div style="display:flex;gap:6px;align-items:center;margin-top:2px"><span style="flex:1;font-size:11px;color:var(--sub)">条件に合うNG ${hits.length}件${selStep?` ・ 選択中の工程：<b style="color:var(--rtm)">${stepOf(selStep).l}</b>`:""}</span></div>`+`</div>`;
  const tdA=id=>{const c=cellBy(id);const st=stateOf(id);
    if(!hitSet.has(id))return `<td><span class="cell" style="opacity:.35;display:block;padding:4px 0;cursor:default">${val(id)==="NG"?st.t:val(id)||"未"}</span></td>`;
    const on=S.sel.has(id),other=selStep&&c.step!==selStep;
    return `<td><button class="cell ${CLS[st.k]}" data-act="acell" data-id="${id}" aria-pressed="${on}"${other?` aria-disabled="true" title="列をまたいだ選択はできません"`:""} style="${on?"outline:3px solid var(--rtm);outline-offset:-1px":""}${other?"opacity:.4;cursor:not-allowed":""}" aria-label="${esc(stepOf(c.step).l)} ${esc(st.t)}">${on?"✓":""}${st.t}</button></td>`;};
  const body=grid({cols,hit:id=>hitSet.has(id),td:tdA,cust:"",form:""});
  h+=body+
     `<div class="legend"><span><i class="c-un">NG</i>未割当</span><span><i class="c-ng">NG3</i>割当済み</span><span style="grid-column:1/-1">セルを押すたびに選択／解除。選べるのは1つの工程（列）だけ。選んだら「割り当て」で課題を選んで設定。</span></div></div>`;
  if(S.sel.size){const eb=editBugs([...S.sel]);
    h+=`<div class="foot"><div style="display:flex;gap:8px;align-items:center"><b style="flex:1">${stepOf(selStep).l}を${S.sel.size}件選択中</b><button class="btn" data-act="aclear">選択を解除</button></div>`+
     `<div style="display:flex;gap:8px"><button class="btn big" style="flex:1" data-act="aedit"${eb.length?"":" disabled"} title="${eb.length?`今の課題（${eb.join(",")}）を別の課題に変える`:"選んだセルの課題IDがすべて同じときに使えます"}">修正${eb.length?`（課題${eb.join(",")}）`:""}</button><button class="btn p big" style="flex:1" data-act="aopen">割り当て（${S.sel.size}件）</button></div>`+
     (eb.length?"":`<small style="color:var(--sub)">修正は、選んだセルの課題IDがすべて同じときに使えます。</small>`)+`</div>`;}
  return h;
}
/* 割り当てシート（1件／選択／一括） */
/* 選んだセルの課題ID（完了以外）がすべて同じならその一覧、違えば空 */
function editBugs(ids){let key=null,list=[];
  for(const id of ids){const L=[...new Set(linksOf(id).filter(l=>l.st!=="完了").map(l=>l.bug))].sort((a,b)=>a-b),k=L.join(",");
    if(!L.length)return [];if(key===null){key=k;list=L;}else if(key!==k)return [];}
  return list;}
function vAsheet(){
  const ids=S.asheet.ids,one=ids.length===1,c0=cellBy(ids[0]);
  const edit=S.asheet.kind==="edit",eb=edit?editBugs(ids):[];if(edit&&!eb.includes(S.efrom))S.efrom=eb[0];
  const steps=[...new Set(ids.map(id=>cellBy(id).step))],cause=steps.length===1?stepOf(steps[0]).l:"";
  const open=S.bugs.filter(b=>b.status!=="完了"&&!isDel(b)),m=open.filter(b=>b.cause===cause),o=open.filter(b=>b.cause!==cause);
  const it=b=>`<button role="option" aria-selected="${S.bug===b.id}" data-act="pickbug" data-id="${b.id}"><span class="id">${b.id}</span><span style="flex:1">${esc(b.title)}</span><small style="color:var(--sub)">${b.status}・${esc(b.owner)}</small></button>`;
  const title=edit?`課題IDの修正（${ids.length}件）`:one?`${esc(stepOf(c0.step).l)} ・ ${esc(docOf(c0).cust)} 文書${esc(docOf(c0).doc)}`:`選んだ${ids.length}件にまとめて割り当て`;
  const sub=one?esc(prodOf(c0)):(cause?`工程：${cause}`:`工程：${steps.map(k=>stepOf(k).l).join("・")}`);
  const cur1=one?linksOf(c0.id).filter(l=>l.st!=="完了"):[];
  return `<div class="sheet" data-act="closeas"><div data-stop="1"><div style="display:flex;gap:8px"><div style="flex:1;display:flex;flex-direction:column"><b>${title}</b><small style="color:var(--sub)">${sub}</small></div><button class="ib" data-act="closeas" aria-label="閉じる">✕</button></div>`+
   (edit?`<div class="card"><h3><span>変更前の課題</span></h3><div style="padding:8px 10px;display:flex;flex-wrap:wrap;gap:6px">${eb.map(id=>{const b=bugOf(id);return `<button class="chip" data-act="efrom" data-k="${id}" aria-pressed="${S.efrom===id}">${id} ${esc(b.title)}</button>`;}).join("")}</div>${eb.length>1?`<div style="padding:0 10px 8px;font-size:11px;color:var(--sub)">変える課題を1つ選んでください</div>`:""}</div><div style="font-size:12px;color:var(--sub)">変更後の課題を選んで付け替えるか、「外す」で削除します。付け替えた状況は「未対応」、すべて外したセルは未割当に戻ります。</div>`:
   one?`<div class="card"><h3><span>今付いている課題</span></h3>${cur1.length?cur1.map(l=>{const b=bugOf(l.bug);return `<div class="row" style="cursor:default"><div class="x"><span>課題${b.id} ${esc(b.title)}</span><small>${l.st}</small></div>${l.st==="未対応"?`<button class="btn" data-act="unlink" data-k="${l.bug}:${l.cell}">外す</button>`:""}</div>`;}).join(""):`<div class="empty" style="padding:10px">まだありません</div>`}</div>`:
     `<div style="font-size:12px;color:var(--sub)">今の課題IDは残したまま、選んだ課題を追加します。</div>`)+
   `<div class="blist" role="listbox" aria-label="追加する課題">${m.length?`<div class="grp">発生起因＝${cause}</div>`+m.map(it).join(""):""}${o.length?`<div class="grp">${m.length?"その他":"未完了の課題"}</div>`+o.map(it).join(""):""}</div>`+
   (S.newBug?`<div style="display:flex;flex-direction:column;gap:6px;border:1px dashed var(--rtm);border-radius:8px;padding:8px"><label style="font-size:11px;color:var(--sub)">新しい課題のタイトル<input type="text" id="nb-title" placeholder="例：名称の全角数字が変換されない"></label><label style="font-size:11px;color:var(--sub)">事象内容（「バグ」シートの再現手順に記録）<textarea id="nb-desc" rows="4" placeholder="例：様式3の文書12で、名称「ＡＢＣ１２３」が全角のまま出力される" style="width:100%;box-sizing:border-box;font:inherit;font-size:13px;padding:6px 8px;border:1px solid var(--line);border-radius:6px;resize:vertical;background:var(--bg);color:var(--ink)"></textarea></label><label style="font-size:11px;color:var(--sub)">担当者<select id="nb-owner">${(OWNERS.length?OWNERS:[S.user||""]).map(o=>`<option value="${esc(o)}"${o===S.user?" selected":""}>${esc(o)}</option>`).join("")}</select></label><small style="color:var(--sub)">発生起因：${cause||"（工程が1つのとき自動）"} ・ ID ${Math.max(0,...S.bugs.map(b=>b.id))+1}（自動採番）・ 状況：新規</small><button class="btn p" data-act="createbug">起票して${ids.length}件に割り当て</button></div>`:`<button class="btn" data-act="newbug" style="border-style:dashed;color:var(--rtm);border-color:var(--rtm)">＋ 新しい課題を起票して割り当て</button>`)+
   (edit?`<button class="btn big" data-act="aeditdel" style="color:var(--recur);border-color:var(--recur)">課題${S.efrom}を外す（${ids.length}件）</button><button class="btn p big" data-act="aeditdo"${S.bug&&S.bug!==S.efrom?"":" disabled"}>${S.bug&&S.bug!==S.efrom?`課題${S.efrom} → 課題${S.bug} に修正（${ids.length}件）`:"変更後の課題を選んでください"}</button>`:
   `<button class="btn p big" data-act="assign"${S.bug?"":" disabled"}>${S.bug?`課題${S.bug}を${ids.length}件に割り当て`:"課題を選んでください"}</button>`)+`</div></div>`;
}
function bTab(l){if(!liveLink(l))return false;const v=val(l.cell),t=S.btab;
  if(t==="open")return l.st==="未対応"&&v!=="OK";
  if(t==="recur")return l.st==="再発"&&v!=="OK";
  if(t==="fixed")return l.st==="対応済み";
  if(t==="left")return (l.st==="未対応"||l.st==="再発")&&v==="OK";
  return l.st==="完了";}
/* 検索：上のボタンで選んだ項目だけを探す（選ばなければまとめて探す）。様式ID・課題IDは同じ番号、ほかは一部が合えば出す */
const BFK=[["cust","顧客名"],["form","様式ID"],["doc","帳票ID"],["bug","課題ID"],["owner","担当者"],["reg","起票者"]];
const nrm=x=>String(x==null?"":x).normalize("NFKC").toLowerCase().trim();
/* F＝{k:項目,q:文字}、c＝セル、b＝課題（未割当なら null）。割り当てと課題対応で共通 */
function findHit(F,c,b){if(F.k==="bug"&&F.ids.size)return !!b&&F.ids.has(b.id);const q=nrm(F.q);if(!q)return true;
  const d=docOf(c),has=x=>nrm(x).includes(q),k=F.k;
  if(k==="cust")return has(d.cust);
  if(k==="form")return nrm(d.form)===q;
  if(k==="doc")return has(d.doc);
  if(k==="bug")return !!b&&(nrm(b.id)===q||(!!b.rep&&(nrm(b.rep)===q||nrm(bugLab(b.id))===q))||(!/^[\d()]+$/.test(q)&&has(b.title)));
  if(k==="owner")return !!b&&has(b.owner);
  if(k==="reg")return !!b&&has(b.reg);
  return [d.cust,d.doc].concat(b?[b.id,b.title,b.desc,b.cause,b.owner,b.reg]:[],c.item===null?d.items:[d.items[c.item]]).some(has);}
/* 検索欄：項目のボタン＋入力。w＝"a"（割り当て）／"b"（課題対応） */
function findBox(w,F,links){
  return `<div style="display:flex;flex-wrap:wrap;gap:4px" role="group" aria-label="検索する項目">${BFK.map(([k,l])=>`<button class="chip" data-act="bfk" data-w="${w}" data-k="${k}" aria-pressed="${F.k===k}" style="height:26px;padding:0 9px;font-size:11px">${l}</button>`).join("")}</div>`+
   `<input type="search" id="${w}q" data-act="bq" data-w="${w}" value="${esc(F.q)}" placeholder="${F.k?`${BFK.find(x=>x[0]===F.k)[1]}${F.k==="bug"?"・タイトル":""}で検索`:"検索（顧客名・帳票ID・課題・商品名・事象など）"}" aria-label="検索" style="width:100%">`+(F.k==="bug"?vBugPick(w,F,links()):"");}
/* 課題対応：「課題対応済のみ」＝未対応のセルのうち、課題の状態が完了のもの */
const bBase=l=>bTab(l)&&(S.btab!=="open"||!S.bdone||bugOf(l.bug).status==="完了");
const bMatch=l=>bBase(l)&&findHit(S.bf,cellBy(l.cell),bugOf(l.bug));
/* 課題IDで探すとき：対象のセルがある課題を「ID タイトル」で並べる。いくつでも選べる（選ぶ間、文字は一覧を絞るだけ） */
function vBugPick(w,F,links){
  const q=nrm(F.q),n=new Map();links.forEach(l=>n.set(l.bug,(n.get(l.bug)||0)+1));
  F.ids.forEach(id=>{if(!S.bugs.some(b=>b.id===id&&!isDel(b)))F.ids.delete(id);});
  const ids=new Set([...n.keys(),...F.ids]);[...ids].forEach(id=>ids.add(repOf(bugOf(id)).id));
  const hit=b=>F.ids.has(b.id)||!q||nrm(b.id).startsWith(q)||nrm(b.rep||"").startsWith(q)&&!!b.rep||nrm(bugLab(b.id)).startsWith(q)||(!/^[\d()]+$/.test(q)&&nrm(b.title).includes(q));
  const L=[...ids].map(bugOf).filter(b=>n.get(b.id)||!b.rep).filter(hit).sort((a,b)=>(a.rep||a.id)-(b.rep||b.id)||(a.rep?1:0)-(b.rep?1:0)||a.id-b.id);
  return `<div class="bpick" role="group" aria-label="課題を選ぶ（複数可）">${L.length?L.map(b=>{const on=F.ids.has(b.id);return `<button data-act="bpick" data-w="${w}" data-k="${b.id}" aria-pressed="${on}" title="${esc(b.title)}"><em aria-hidden="true">${on?"✓":""}</em><b>${esc(bugLab(b.id))}</b><span>${esc(b.title)}</span><i>${n.get(b.id)||0}件</i></button>`;}).join(""):`<div>合う課題がありません</div>`}</div>`+
   (F.ids.size?`<div style="display:flex;gap:8px;align-items:center;font-size:11px;color:var(--sub)"><span style="flex:1">課題を${L.filter(b=>F.ids.has(b.id)).length}件選択中</span><button data-act="bpickclr" data-w="${w}" style="all:unset;cursor:pointer;color:var(--rtm);padding:2px 4px">選択を解除</button></div>`:"");}
function bHitLinks(id){return linksOf(id).filter(bMatch);}

/* 課題対応のサマリ：顧客別・プレフィックス別（課題名の先頭【】）に、課題×セルの件数 */
const bugPre=t=>{const m=/^\s*【([^】]*)】/.exec(t||"");return m?`【${m[1]}】`:"（なし）";};
function vBugSum(){
  const v=S.bsumv==="pre"?"pre":"cust",done=S.bsumDone,PAL=["#7F77DD","#1D9E75","#D85A30","#378ADD","#BA7517","#D4537E"],GRY="#B3B3B3";
  const rows=S.links.filter(l=>liveLink(l)&&(done||l.st!=="完了")&&cellBy(l.cell)).map(l=>({cu:docOf(cellBy(l.cell)).cust,pre:bugPre(bugOf(l.bug).title)}));
  const pri=v==="cust"?"cu":"pre",sec=v==="cust"?"pre":"cu";
  const cnt=(a,k)=>{const m=new Map();a.forEach(x=>m.set(x[k],(m.get(x[k])||0)+1));return m;};
  const rk=n=>{const x=shareOf(n);return x&&x.c.rank||999;};
  const prim=[...cnt(rows,pri)].sort((a,b)=>v==="cust"?(rk(a[0])-rk(b[0])||String(a[0]).localeCompare(String(b[0]),"ja")):(b[1]-a[1]));
  const top=[...cnt(rows,sec)].sort((a,b)=>b[1]-a[1]).slice(0,PAL.length).map(x=>x[0]);
  const nm=(k,x)=>k==="cu"?custLabel(x):esc(x);
  const bar=m=>{const t=[...m.values()].reduce((a,b)=>a+b,0)||1,segs=top.map((k,i)=>[m.get(k)||0,PAL[i]]);const oth=t-segs.reduce((a,b)=>a+b[0],0);if(oth>0)segs.push([oth,GRY]);
    return `<div style="display:flex;height:8px;border-radius:4px;overflow:hidden;background:var(--line);margin:4px 0">${segs.filter(x=>x[0]).map(x=>`<span style="width:${x[0]/t*100}%;background:${x[1]}"></span>`).join("")}</div>`;};
  const legend=`<div style="display:flex;flex-wrap:wrap;gap:2px 10px;font-size:11px;color:var(--sub);padding:2px 0 6px">${top.map((k,i)=>`<span><i style="display:inline-block;width:8px;height:8px;border-radius:2px;margin-right:3px;background:${PAL[i]}"></i>${nm(sec,k)}</span>`).join("")}${top.length<new Set(rows.map(x=>x[sec])).size?`<span><i style="display:inline-block;width:8px;height:8px;border-radius:2px;margin-right:3px;background:${GRY}"></i>その他</span>`:""}</div>`;
  const list=prim.map(([p,n])=>{const sub=rows.filter(x=>x[pri]===p),m=cnt(sub,sec),key=v+"|"+p,open=!!S.bsumOpen[key];
    const det=open?`<div style="padding:2px 0 0 16px;font-size:12px">${[...m].sort((a,b)=>b[1]-a[1]).map(([k,c])=>`<div style="display:flex;justify-content:space-between;gap:8px;padding:1px 0"><span>${nm(sec,k)}</span><span>${c}件</span></div>`).join("")}</div>`:"";
    return `<div style="border-top:1px solid var(--line);padding:6px 0"><button data-act="bsumrow" data-k="${esc(key)}" aria-expanded="${open}" style="all:unset;display:flex;gap:6px;align-items:center;width:100%;cursor:pointer;font-size:13px"><span style="color:var(--sub)">${open?"▾":"▸"}</span><span style="flex:1;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;font-weight:600">${nm(pri,p)}</span><span style="font-size:12px;color:var(--sub)">${n}件</span></button>${bar(m)}${det}</div>`;}).join("");
  return `<div class="sheet" data-act="bsumclose"><div data-stop="1"><div style="display:flex;gap:8px;align-items:center"><b style="flex:1">課題のサマリ</b><button class="ib" data-act="bsumclose" aria-label="閉じる">✕</button></div>`+
   `<div style="display:flex;gap:6px;align-items:center;flex-wrap:wrap"><button class="chip" data-act="bsumv" data-k="cust" aria-pressed="${v==="cust"}">顧客別</button><button class="chip" data-act="bsumv" data-k="pre" aria-pressed="${v==="pre"}">プレフィックス別</button><button class="chip" data-act="bsumdone" aria-pressed="${done}" style="margin-left:auto">完了も含める</button></div>`+
   (rows.length?legend+`<div>${list}</div>`:`<div style="padding:16px;text-align:center;color:var(--sub);font-size:13px">紐づいている課題がありません</div>`)+
   `<small style="color:var(--sub)">件数＝課題に紐づいたセルの数${done?"":"（完了を除く）"}。課題名の先頭の【】の文字をプレフィックスとします（無いものは「（なし）」）。</small></div></div>`;}
/* 履歴：回次ごとの結果 */
function roundDiff(i){
  const r=S.rounds[i],p=i>0?S.rounds[i-1].v:null;
  const d={ok:0,ng:0,none:0,toOk:0,toNg:0,chg:0};
  S.cells.forEach(c=>{const v=r.v[c.id]||"";if(v==="OK")d.ok++;else if(v==="NG")d.ng++;else d.none++;
    if(p){const b=p[c.id]||"";if(b!==v){d.chg++;if(v==="OK"&&b==="NG")d.toOk++;if(v==="NG"&&b!=="NG")d.toNg++;}}});
  return d;
}
function vHistory(){
  const n=S.rounds.length,all=S.cells.length;
  const ibar=`<div class="round"><div class="r"><small>回次</small>${n?`<b>${rlabel(cur())}（最新）</b><small>更新日時 ${tsLong(cur().ts)} ・ この回次の取込 ${cur().n}回</small>`:`<b>まだありません</b><small>判定結果のJSONを取り込んでください</small>`}</div><button class="btn j" data-act="tab" data-v="import">回次追加</button></div>`;
  if(!n)return head("履歴","回次ごとの判定結果")+ibar+`<div class="body"><div class="sec"><div class="card"><h3><span>回次</span><small>この先の回次も名前を付けて管理できます</small></h3><div class="empty">まだ取り込んだ回次がありません。「回次追加」で判定結果を取り込んでください。</div>${plannedRows()}</div></div></div>`;
  if(S.hround==null||S.hround>=n)S.hround=n-1;
  const i=S.hround,r=S.rounds[i],p=i>0?S.rounds[i-1].v:null,d=roundDiff(i);
  const tabs=`<div class="rtabs" role="tablist"><button role="tab" aria-selected="${S.htab==="round"}" data-act="htab" data-k="round">回次別</button><button role="tab" aria-selected="${S.htab==="step"}" data-act="htab" data-k="step">工程別</button></div>`;
  let h=head("履歴","回次ごとの判定結果")+ibar+tabs+`<div class="body"><div class="sec">`;
  const shown=S.rounds.map((x,k)=>k).slice(-4);
  const stepVal=(k,ri)=>{const cs=S.cells.filter(c=>c.step===k),v=S.rounds[ri].v;const ng=cs.filter(c=>v[c.id]==="NG").length,ok=cs.filter(c=>v[c.id]==="OK").length;return {ng,ok,all:cs.length,rate:Math.round(ok/cs.length*100)};};
  const valCell=(v,ch,tip,hasPrev)=>{const cls=v==="OK"?"c-ok":v==="NG"?"c-ng":"";return `<td><span class="cell ${cls}" tabindex="0" style="display:block;padding:4px 0;cursor:default;${ch?"box-shadow:inset 0 0 0 2px #7c3aed":""}" data-tip="${esc(tip)}">${ch?"●":hasPrev?"<span style='color:var(--sub);font-weight:400'>＝</span>":""}${v||"未"}</span></td>`;};
  if(S.htab==="round"){
    h+=`<div class="card"><h3><span>回次</span><small>押すと下に結果・✎ で名前</small></h3>`+S.rounds.map((x,k)=>{const dd=roundDiff(k),rate=Math.round((dd.ok+dd.ng)/all*100);
      if(S.rename===x.no)return rnEdit(x);
      return `<div class="row${k===i?" on":""}" style="padding:0;gap:0"><button data-act="hpick" data-i="${k}" style="flex:1;min-width:0;display:flex;gap:8px;align-items:center;padding:8px 4px 8px 10px;border:none;background:none;color:inherit;text-align:left;font:inherit;cursor:pointer"><div class="x"><span><b>${rlabel(x)}</b>${k===n-1?"（最新）":""} ・ ${tsLong(x.ts)}${x.re?` ・ 再反映${x.re}回`:""}${x.same?` ・ <b style="color:var(--sub)">＝前回と同じ</b>`:""}</span><small>OK ${dd.ok}・NG ${dd.ng}・未 ${dd.none}${k?` ・ 変化 ${dd.chg}`:""}</small></div><span style="width:64px"><span class="bar" style="display:flex"><span style="width:${dd.ok/all*100}%;background:var(--done)"></span><span style="width:${dd.ng/all*100}%;background:var(--ng)"></span></span><small style="color:var(--sub)">${rate}%</small></span></button><span style="padding-right:8px">${rnBtn(x)}</span></div>`;}).join("")+plannedRows()+`</div>`;
    const res=r.res;
    h+=acc("hres",`${rlabel(r)}の結果`,`NG→OK ${d.toOk} ・ →NG ${d.toNg}`,""+
     `<div class="stat"><b style="color:var(--done)">${d.toOk}</b><span>NG → OK</span><small>前の回次から</small></div>`+
     `<div class="stat"><b style="color:var(--ng)">${d.toNg}</b><span>→ NG</span><small>前の回次から</small></div>`+
     (res?`<div class="stat"><b style="color:var(--done)">${res.done}</b><span>⑥ 完了（対応済み→OK）</span><small></small></div><div class="stat"><b style="color:var(--recur)">${res.recur}</b><span>再発（対応済み→NG）</span><small></small></div><div class="stat"><b style="color:var(--wait)">${res.left}</b><span>要確認（対応していないのにOK）</span><small></small></div><div class="stat"><b style="color:var(--ng)">${res.newng}</b><span>新しいNG</span><small></small></div>`:`<div class="stat"><span style="color:var(--sub)">${i?"この回次は課題対応の判定前（サンプル）":"最初の回次"}</span></div>`));
    h+=`<div style="display:flex;gap:6px;align-items:center"><button class="chip" data-act="hchg" aria-pressed="${S.hchg}"${i?"":" disabled"}>前の回次から変わったセルだけ</button></div></div>`;
    const td=id=>{const v=r.v[id]||"",b=p?(p[id]||""):v,ch=p&&b!==v;return valCell(v,ch,judgeTip(id,v,i),!!p);};
    h+=grid({cols:STEPS,hit:id=>!S.hchg||!p||(p[id]||"")!==(r.v[id]||""),td,allItems:!S.hchg});
  } else {
    if(!S.hstep){const last=S.rounds[n-1].v;S.hstep=(STEPS.find(st=>S.cells.some(c=>c.step===st.k&&last[c.id]==="NG"))||STEPS[0]).k;}
    const met=S.hmet;
    h+=`<div class="card"><h3><span>工程ごとの推移</span><span style="flex:0 0 auto;display:flex;gap:4px"><button class="chip" style="height:26px" data-act="hmet" data-k="ng" aria-pressed="${met==="ng"}">NG件数</button><button class="chip" style="height:26px" data-act="hmet" data-k="rate" aria-pressed="${met==="rate"}">OK率</button></span></h3>`+
     `<div class="scroll"><table class="t" style="font-size:12px"><thead><tr><th class="nm" style="width:28%">工程</th>${shown.map(k=>`<th>回次${S.rounds[k].no}</th>`).join("")}</tr></thead><tbody>`+
     STEPS.map(st=>{const on=S.hstep===st.k;return `<tr${on?' style="background:light-dark(#e3f1ec,#10372b)"':""}><th class="nm" scope="row"><button data-act="hstep" data-k="${st.k}" aria-pressed="${on}" style="border:none;background:none;color:inherit;font:inherit;font-weight:${on?700:400};cursor:pointer;padding:6px 0">${on?"▶ ":""}${st.l}</button></th>`+shown.map((k,j)=>{
       const x=stepVal(st.k,k),pv=j>0?stepVal(st.k,shown[j-1]):null;
       const val=met==="ng"?x.ng:x.rate,pval=pv?(met==="ng"?pv.ng:pv.rate):null;
       const better=pval==null||val===pval?0:(met==="ng"?(val<pval?1:-1):(val>pval?1:-1));
       const arrow=better>0?`<span style="color:var(--done)">${met==="ng"?"↓":"↑"}</span>`:better<0?`<span style="color:var(--recur)">${met==="ng"?"↑":"↓"}</span>`:"";
       const w=met==="ng"?Math.min(100,x.ng/Math.max(1,x.all)*100*3):x.rate;
       return `<td style="text-align:left;padding:4px 6px"><div style="display:flex;justify-content:space-between;gap:2px"><b>${met==="ng"?x.ng:x.rate+"%"}</b>${arrow}</div><div style="height:4px;border-radius:2px;background:var(--line)"><div style="height:4px;border-radius:2px;width:${w}%;background:${met==="ng"?"var(--ng)":"var(--done)"}"></div></div></td>`;}).join("")+`</tr>`;}).join("")+
     `</tbody></table></div><div style="padding:6px 10px;font-size:11px;color:var(--sub)">工程を押すと、下にその工程のセルを回次ごとに並べます。緑の矢印＝良くなった、赤＝悪くなった。${n>4?"直近4回次を表示。":""}</div></div>`;
    h+=`<div style="display:flex;gap:6px;align-items:center"><b style="font-size:13px;flex:1">${stepOf(S.hstep).l}：回次ごとの判定</b><button class="chip" data-act="hchg" aria-pressed="${S.hchg}">変化のあったセルだけ</button></div></div>`;
    // 行：文書（文書単位の工程）または商品、列：回次
    const st=stepOf(S.hstep),cs=S.cells.filter(c=>c.step===st.k);
    const changed=id=>shown.some((k,j)=>j>0&&(S.rounds[k].v[id]||"")!==(S.rounds[shown[j-1]].v[id]||""));
    let body="";const custs=[...new Set(DOCS.map(x=>x.cust))];
    custs.forEach(cu=>{let cp="";
      [...new Set(DOCS.filter(x=>x.cust===cu).map(x=>x.form))].sort((a,b)=>+a-+b).forEach(fm=>{let fp="";
        DOCS.forEach((dd,gi)=>{if(dd.cust!==cu||dd.form!==fm)return;
          cs.filter(c=>c.g===gi&&(!S.hchg||changed(c.id))).forEach(c=>{
            fp+=`<tr class="${st.doc?"dc":"it"}"><th class="nm" scope="row" data-memo="${gi}" title="${esc(prodOf(c))}（右クリックでメモ）">${st.doc?`文書${dd.doc}${memoMark(gi)}`:`文書${dd.doc}・${esc(dd.items[c.item])}`}</th>`+shown.map((k,j)=>{const v=S.rounds[k].v[c.id]||"",b=j>0?(S.rounds[shown[j-1]].v[c.id]||""):v;return valCell(v,j>0&&b!==v,judgeTip(c.id,v,k),j>0);}).join("")+`</tr>`;});
        });
        if(fp)cp+=`<tr class="fm"><th colspan="${shown.length+1}">様式${fm}</th></tr>`+fp;});
      if(cp)body+=`<tr class="cu"><th colspan="${shown.length+1}">${esc(cu)}</th></tr>`+cp;});
    h+=body?`<table class="t"><thead><tr><th class="nm" style="width:46%">${st.doc?"文書":"文書・商品"}</th>${shown.map(k=>`<th>回次${S.rounds[k].no}</th>`).join("")}</tr></thead><tbody>${body}</tbody></table>`:`<div class="empty">変化のあったセルはありません</div>`;
  }
  h+=`<div class="legend"><span style="grid-column:1/-1"><i style="box-shadow:inset 0 0 0 2px #7c3aed;width:22px">●</i>前の回次から変わったセル ・ ＝ 前回と同じ ・ 判定にマウスを重ねると正解と結果（商品明細は名称も）</span></div></div>`;
  return h;
}
/* 課題対応：タブごとに、セルを押したときの変更 */
const BACT={open:{st:"対応済み",to:"対応済みにする"},recur:{st:"対応済み",to:"対応済みにする"},fixed:{st:"未対応",to:"未対応に戻す"},left:{st:"完了",to:"完了にする"}};
function bApply(ids){if(needUser())return;const t=S.btab,A=BACT[t];if(!A)return;const undo=[],now=nowText(),cells=[];
  ids.forEach(id=>bHitLinks(id).forEach(l=>{undo.push([l,Object.assign({},l)]);cells.push(id);l.st=A.st;l.upd=now;
    addHist(l,A.st==="未対応"?"未対応に戻す":A.st,now);if(A.st==="対応済み"){l.fixedAt=now;l.fixedBy=S.user;}else if(A.st==="未対応"){l.fixedAt="";l.fixedBy="";}else if(A.st==="完了"){l.doneAt=now;}}));
  if(!undo.length)return;const bs=S.bugs.map(b=>[b,b.status]);bugAutoDone(undo.map(([l])=>l.bug));
  const lab=A.st==="対応済み"?"対応済みにしました（進捗タブで青表示）":A.st==="未対応"?"未対応に戻しました":"完了にしました";
  S.undo={links:undo,bugs:bs,label:A.to};
  const bugsTouched=[...new Set(undo.map(([l])=>l.bug))];
  commit({screen:"課題対応",op:A.to,bug:bugsTouched.join(","),from:t==="open"?"未対応":t==="recur"?"再発":t==="fixed"?"対応済み":"要確認",to:A.st,cells:[...new Set(cells)],count:undo.length});
  toast(`${undo.length}件を${lab}`,true);}

function vBugs(){
  const t=S.btab;
  const tabN=k=>{const o=S.btab;S.btab=k;const n=S.links.filter(bTab).length;S.btab=o;return n;};
  const TABTIP={open:"課題対応待ち",recur:"対応済みにしたのに再確認でNGになったもの",fixed:"再確認でOKになれば完了",left:"対応していないのにOKになったので確認すること",done:"再確認でOKになったもの"};
  const tb=(k,l)=>`<button role="tab" aria-selected="${t===k}" data-act="btab" data-k="${k}" data-tip="${TABTIP[k]}" aria-description="${TABTIP[k]}">${l} ${tabN(k)}</button>`;
  const hits=S.cells.filter(c=>bHitLinks(c.id).length),hitSet=new Set(hits.map(c=>c.id));
  const nLinks=hits.reduce((n,c)=>n+bHitLinks(c.id).length,0);
  const cols=STEPS;
  const CLS_T={open:"c-ng",recur:"c-recur",fixed:"c-wait",left:"c-left",done:"c-done"};
  const ACT=BACT;
  const td=id=>{
    const L=bHitLinks(id);
    if(!L.length){const st=stateOf(id);return `<td><span class="cell" style="opacity:.35;display:block;padding:4px 0;cursor:default">${st.t}</span></td>`;}
    const recur=L.some(l=>l.st==="再発");
    const lab=(t==="done"||t==="left"?"OK ":"")+L.map(l=>(bugOf(l.bug).status==="完了"&&t!=="done"?"✓":"")+bugLab(l.bug)).join(",");
    const allDone=L.every(l=>bugOf(l.bug).status==="完了");
    const tip=L.map(l=>{const b=bugOf(l.bug);return `課題${b.id} ${b.title}（${l.st}・${b.owner}${b.status==="完了"?"・課題は完了":""}）`;}).join("／");
    const dtip=L.map(l=>{const b=bugOf(l.bug),n=S.links.filter(x=>x.bug===b.id&&x.st!=="完了").length,one=x=>String(x).replace(/[\t\r\n]+/g," ");return [`課題${b.id} ${b.title}`].concat(b.rep?[`代表課題\t${b.rep} ${repOf(b).title}`]:[],[`課題の状態\t${b.status||"—"}`,`状況\t${l.st}`,`担当者\t${b.owner||"—"}${b.reg?`（登録：${b.reg}）`:""}`,`発生起因\t${b.cause||"—"}`],b.desc?[`事象内容\t${one(b.desc).slice(0,160)}`]:[],[`対象\t${n}セル`],histOf(l).map(([w,u,x])=>`${tsShort(w)}\t${u?u+" ":""}${x}`)).join("\n");}).join("\n")+(ACT[t]?`\n押すと${ACT[t].to}`:"");
    return `<td><button class="cell ${allDone?"c-done":recur?"c-recur":CLS_T[t]}" data-act="bcell" data-id="${id}" data-tip="${esc(dtip)}" aria-label="${esc(tip+(ACT[t]?`。押すと${ACT[t].to}`:""))}"${t==="done"?" disabled":""}>${lab}</button></td>`;};
  let h=head("課題対応","課題（1事象）ごとに、該当セルを横並びで対応")+`<div class="rtabs" role="tablist">${tb("open","未対応")}${tb("recur","再発")}${tb("fixed","対応済み")}${tb("left","要確認")}${tb("done","完了")}</div><div class="body">`+
   `<div class="sec" style="gap:6px;background:light-dark(#fff,#151a2b);border-bottom:1px solid var(--line)">`+
   findBox("b",S.bf,()=>S.links.filter(bBase))+
   `<div style="display:flex;gap:6px;align-items:center"><span style="flex:1;font-size:11px;color:var(--sub)">該当 ${hits.length}セル（課題×セル ${nLinks}件）</span>${t==="open"?`<button class="btn" data-act="bdone" aria-pressed="${S.bdone}" data-tip="課題の状態が完了で、まだ未対応のセルだけを表示"${S.bdone?` style="border-color:var(--rtm);color:var(--rtm);font-weight:700;background:light-dark(#e4f2ed,#17352c)"`:""}>課題対応済のみ</button>`:""}<button class="btn" data-act="bsumopen">サマリ</button></div></div>`;
  h+=`${grid({cols,hit:id=>hitSet.has(id),td,cust:"",form:""})}<div class="legend"><span style="grid-column:1/-1">セルの数字＝課題ID。2(5) は代表課題2にまとめた課題5、緑の✓は課題が完了。押すとすぐに「${ACT[t]?ACT[t].to:"—"}」になります（トーストの「元に戻す」で取り消し）。</span></div></div>`;
  return h;
}

/* 課題一覧：代表課題1行、類似課題はアコーディオン。編集は代表課題だけ */
const BST=["新規","解析","修正","確認","完了","削除"],BLF=[["why","原因"],["fix","処置内容"],["chk","確認内容"]];
function vBugList(){
  const all=S.bugs.filter(b=>!b.rep),reps=all.filter(b=>!isDel(b)),dels=all.filter(isDel),withSim=reps.filter(b=>simOf(b.id).length),allOpen=withSim.length>0&&withSim.every(b=>S.blex[b.id]);
  const cls=x=>x==="削除"?"bl-x":x==="完了"?"c-done":x==="新規"?"c-ng":"c-wait";
  const grip=`<span class="bl-g" aria-hidden="true">⠿</span>`;
  let h=head("課題一覧","類似課題を代表課題にまとめ、原因・処置・確認を記録")+`<div class="bl-top"><span>⠿ をつかんで代表課題に重ねるとまとまります。名前を押すと編集</span>${withSim.length?`<button class="btn" data-act="blall">${allOpen?"すべて閉じる":"すべて開く"}</button>`:""}</div>`;
  // 検索：番号の先頭か、文字の一部。代表課題は類似課題が合っても出す。編集中の課題は隠さない
  const qt=nrm(S.blq),q=qt||S.blo,hitB=b=>(!S.blo||(S.blo==="-"?!b.owner:b.owner===S.blo))&&(!qt||nrm(b.id).startsWith(qt)||[b.title,b.desc,b.owner,b.reg,b.status,b.cause,b.why,b.fix,b.chk].some(x=>nrm(x).includes(qt)));
  const hitG=b=>!q||hitB(b)||simOf(b.id).some(hitB),show=L=>q?L.filter(b=>hitG(b)||b.id===S.blop):L,cntL=L=>q?`${L.filter(hitG).length}／${L.length}`:L.length;
  if(all.length)h+=`<div class="bl-find"><input type="search" id="bl-q" data-act="blq" value="${esc(S.blq)}" placeholder="検索（課題ID・タイトル・事象・原因・担当者など）" aria-label="課題を検索"><select id="bl-who" data-act="blo" aria-label="担当者で絞る"><option value="">担当者：すべて</option>${[...new Set(OWNERS.concat(S.bugs.map(b=>b.owner).filter(Boolean)))].map(o=>`<option value="${esc(o)}"${o===S.blo?" selected":""}>${esc(o)}</option>`).join("")}<option value="-"${S.blo==="-"?" selected":""}>（担当者なし）</option></select></div>`;
  if(!all.length)return h+`<div class="body"><div class="empty">課題はまだありません</div></div>`;
  const solo=reps.filter(b=>!simOf(b.id).length),colH=`<div class="bl-r bl-h"><span></span><span>類似</span><span>課題</span><span class="n">件数</span><span class="n">累計</span><span style="text-align:center">状態</span><span>担当者</span></div>`;
  const line=b=>{const del=isDel(b),k=simOf(b.id),n=bugCells(b.id),sum=k.reduce((a,x)=>a+bugCells(x.id),n),op=S.blop===b.id,ex=!!S.blex[b.id]||(!!q&&k.some(hitB));
    h+=`<div class="bl-r${q&&hitB(b)&&k.length?" bl-hit":""}"${del?"":` draggable="true" data-bug="${b.id}"`}>${del?"<span></span>":grip}${k.length?`<button class="bl-a" data-act="blex" data-k="${b.id}" aria-expanded="${ex}" aria-label="課題${b.id}の類似課題 ${k.length}件">${ex?"▾":"▸"} ${k.length}</button>`:"<span></span>"}<button class="bl-t" data-act="blop" data-k="${b.id}" aria-expanded="${op}" title="${esc(b.title)}">${b.id} ${esc(b.title)}${S.bld[b.id]?`<small>（未保存）</small>`:""}</button><span class="n">${n}</span><span class="n"><b>${sum}</b></span><span class="bl-s ${cls(b.status)}">${esc(b.status||"—")}</span><span class="bl-o" title="${esc(b.owner)}">${esc(b.owner||"—")}</span></div>`;
    if(op){const d=S.bld[b.id]||{},v=f=>d[f]!==undefined?d[f]:b[f]||"",sts=BST.includes(v("status"))?BST:[v("status")].concat(BST),ow=v("owner"),ows=[""].concat(OWNERS.includes(ow)||!ow?OWNERS:[ow].concat(OWNERS));
      h+=`<div class="bl-e"><div class="bl-2"><label>状態<select id="bl-status" data-act="bled" data-k="status">${sts.map(x=>`<option value="${esc(x)}"${x===v("status")?" selected":""}>${esc(x||"—")}</option>`).join("")}</select></label><label>担当者<select id="bl-owner" data-act="bled" data-k="owner">${ows.map(x=>`<option value="${esc(x)}"${x===ow?" selected":""}>${esc(x||"（なし）")}</option>`).join("")}</select></label></div>`+
       `<div class="bl-l">事象内容<div class="bl-desc">${b.desc?esc(b.desc):`<span>（記入なし）</span>`}</div></div>`+
       BLF.map(([f,l])=>`<label>${l}<textarea id="bl-${f}" rows="2" data-act="bled" data-k="${f}">${esc(v(f))}</textarea></label>`).join("")+
       `<div style="display:flex;gap:8px;justify-content:flex-end"><button class="btn" data-act="blcancel" data-k="${b.id}">やめる</button><button class="btn p" data-act="blsave" data-k="${b.id}">保存</button></div></div>`;}
    if(ex)k.forEach(x=>{h+=`<div class="bl-r bl-c${q&&hitB(x)?" bl-hit":""}"${del?"":` draggable="true" data-bug="${x.id}"`}><span></span>${del?"<span></span>":grip}<span class="bl-t" title="${esc(x.title)}">${x.id} ${esc(x.title)}</span><span class="n">${bugCells(x.id)}</span><button class="btn" data-act="blout" data-k="${x.id}" aria-label="課題${x.id}を代表課題から外す">外す</button><span class="bl-o" title="${esc(x.owner)}">${esc(x.owner||"—")}</span></div>`;});
  };
  // 代表課題（類似課題を持つもの）は上に固定。下の一覧だけがスクロールする
  // 検索しても代表課題は隠さず、合うものを先頭に出す（下で見つけた課題をドラッグして重ねられるように）
  const pins=q?withSim.filter(hitG).concat(withSim.filter(b=>!hitG(b))):withSim;
  if(withSim.length){h+=`<div class="bl-fix${withSim.some(b=>b.id===S.blop)?" ed":""}" role="region" aria-label="代表課題">${colH}<div class="bl-sec">代表課題 ${withSim.length}${q?`（合うもの ${withSim.filter(hitG).length}）`:""}</div>`;pins.forEach(line);h+=`</div>`;}
  h+=`<div class="body">${withSim.length?`<div class="bl-sec bl-st">まとめていない課題 ${cntL(solo)}</div>`:colH}`;
  show(solo).forEach(line);
  if(q&&solo.length&&!show(solo).length)h+=`<div class="empty">合う課題がありません</div>`;
  if(dels.length){h+=`<div class="bl-d"><button class="bl-a" data-act="bldel" aria-expanded="${S.bldel}">${S.bldel?"▾":"▸"} 削除した課題 ${cntL(dels)}</button></div>`;if(S.bldel)show(dels).forEach(line);}
  return h+`<div class="legend"><span style="grid-column:1/-1">件数＝その課題が付いたセルの数（完了を含む）。累計＝類似課題の分を足した数。類似課題の状態は代表課題に合わせます。</span></div></div>`;
}
/* 類似課題を代表課題にまとめる（p=0 で外す）。類似課題を持つ代表を重ねたときは、その類似課題も一緒に移す */
function bugJoin(id,p){
  const b=bugOf(id);let r=p?repOf(bugOf(p)):null;
  if(!S.bugs.includes(b)||(r&&(r.id===b.id||r.id===b.rep||!S.bugs.includes(r)))||(!r&&!b.rep)){release();return;}
  if(needUser())return;
  if(r&&S.bld[id]){toast(`課題${id}に未保存の入力があります。保存するか、やめてからまとめてください`);return;}
  const from=b.rep,mv=r?[b].concat(simOf(id)):[b];
  mv.forEach(x=>{x.rep=r?r.id:0;markInfo(x.id,"rep");if(r&&x.status!==r.status){x.status=r.status;S.dirtyBugs.add(x.id);}});
  if(r){S.blex[r.id]=1;if(S.blop===id)S.blop=0;}
  commit({screen:"課題一覧",op:r?"代表課題にまとめる":"代表課題から外す",bug:mv.map(x=>x.id).join(","),from:from?"代表"+from:"",to:r?"代表"+r.id:"",count:mv.length});
  toast(r?`課題${mv.map(x=>x.id).join("・")}を代表課題${r.id}にまとめました`:`課題${id}を代表課題${from}から外しました`);
}
function bugSave(id){
  const b=bugOf(id),d=S.bld[id];if(!d||!S.bugs.includes(b)){delete S.bld[id];S.blop=0;render();return;}
  if(needUser())return;
  const ch=[],was=b.status;
  BLF.forEach(([f,l])=>{if(d[f]===undefined)return;const v=d[f].trim();if(v===(b[f]||""))return;b[f]=v;markInfo(id,f);ch.push(l);});
  if(d.owner!==undefined&&d.owner!==(b.owner||"")){b.owner=d.owner;markInfo(id,"owner");ch.unshift("担当者");}
  if(d.status!==undefined&&d.status!==was){setGroup(id,d.status);ch.unshift("状態");}
  delete S.bld[id];S.blop=0;
  if(!ch.length){render();return;}
  const st=b.status!==was,sim=simOf(id).length,g=new Set(groupOf(id).map(x=>x.id)),left=st&&b.status==="完了"?S.links.filter(l=>g.has(l.bug)&&(l.st==="未対応"||l.st==="再発")).length:0;
  commit({screen:"課題一覧",op:"課題を編集",bug:id,from:st?was:"",to:st?b.status:"",count:g.size,note:ch.join("・")});
  if(st&&isDel(b)){const n=new Set(S.links.filter(l=>g.has(l.bug)&&l.st!=="完了"&&val(l.cell)==="NG"&&!linksOf(l.cell).some(x=>x.st!=="完了")).map(l=>l.cell)).size;
    toast(`課題${id}を削除にしました${sim?`（類似課題${sim}件も）`:""}${n?`。NGのセル${n}件は未割当に戻りました`:""}`);return;}
  toast(`課題${id}を保存しました${st&&sim?`（類似課題${sim}件も「${b.status}」に）`:""}${left?`。未対応・再発のセルが${left}件残っています`:""}`);
}

/* ---------------- 操作 ---------------- */
let tt=null;
function toast(m,canUndo){S.toast=m;S.toastUndo=!!canUndo;if(!canUndo)S.undo=null;render();clearTimeout(tt);tt=setTimeout(()=>{S.toast="";S.undo=null;render();},canUndo?6000:2600);}
/* 代表課題と類似課題の全セルが完了になったら、まとめて完了にする */
function bugAutoDone(ids){[...new Set(ids.map(id=>repOf(bugOf(id)).id))].forEach(r=>{const g=new Set(groupOf(r).map(b=>b.id)),ls=S.links.filter(l=>g.has(l.bug));
  if(ls.length&&ls.every(l=>l.st==="完了"))setGroup(r,"完了");});}
/* 完了にした課題が取込で再発したら、代表課題ごと「修正」に戻す（手で完了にした課題は、未対応のセルが残っていても戻さない） */
function bugReopen(ids){[...new Set(ids)].forEach(id=>{if(groupOf(id).some(b=>b.status==="完了"))setGroup(id,"修正");});}
function newLink(bug,cellId,now,what){const l=newLink0(bug,cellId,now);addHist(l,what||"割り当て",now);return l;}
function newLink0(bug,cellId,now){return {bug,cell:cellId,key:Store.keyOfCell(S.model,cellBy(cellId)),st:"未対応",at:now,by:S.user,fixedAt:"",fixedBy:"",doneAt:"",doneRound:"",recurRound:"",upd:now,hist:""};}
pane.addEventListener("contextmenu",e=>{const th=e.target.closest("[data-memo]");if(!th)return;e.preventDefault();S.memoEdit=+th.dataset.memo;S.memoOld=!!S.memo[S.memoEdit];render();const t=document.getElementById("memo-text");if(t)t.focus();});
pane.addEventListener("click",e=>{
  const t=e.target.closest("[data-act]"); if(!t)return;
  if(t.dataset.stop)return;
  const a=t.dataset.act;
  if(a==="menu"){openMenu();return;}
  if(a==="reload"){load();return;}
  if(a==="who"){S.pick=true;render();return;}
  if(a==="setuser"){S.user=t.dataset.k;lsSet(LS_USER,S.user);S.pick=false;render();return;}
  if(a==="closepick"){if(e.target.closest("[data-stop]")&&t.classList.contains("sheet"))return;S.pick=false;render();return;}
  if(a==="errclose"){S.err="";render();return;}
  if(a==="tab"){const v=t.dataset.v;if(v==="import"){S.acc.clear=false;S.add=null;S.imp=null;}
    if(v==="bugs7"){S.view="bugs";S.btab="left";}else if(v==="bugsrecur"){S.view="bugs";S.btab="recur";}else if(v==="bugsdone"){S.view="bugs";S.btab="done";}else if(v==="bugs"){S.view="bugs";if(e.target.closest(".tabbar"))S.btab=S.btab||"open";else S.btab="open";}else S.view=v;render();return;}
  if(a==="cmp"){S.cmp=!S.cmp;render();return;}
  if(a==="pf"){S.pf=t.dataset.k;if(S.pf!=="ng")S.pfng="all";render();return;}
  if(a==="pfng"){S.pfng=t.dataset.k;render();return;}
  if(a==="closeas"){if(e.target.closest("[data-stop]")&&t.classList.contains("sheet"))return;S.asheet=null;S.newBug=false;render();return;}
  if(a==="scol"){const set=S.pcols,k=t.dataset.k,was=set.has(k);set.clear();if(k&&!was)set.add(k);render();return;}
  if(a==="aclear"){S.sel.clear();render();return;}
  if(a==="acell"){const id=t.dataset.id,st=cellBy(id).step;
    if(S.sel.size&&cellBy([...S.sel][0]).step!==st){toast(`列をまたいだ選択はできません（${stepOf(cellBy([...S.sel][0]).step).l}を選択中）`);return;}
    S.sel.has(id)?S.sel.delete(id):S.sel.add(id);render();return;}
  if(a==="aopen"){if(!S.sel.size)return;S.asheet={ids:[...S.sel],kind:S.sel.size===1?"one":"sel"};S.bug=null;S.newBug=false;render();return;}
  if(a==="unlink"){if(needUser())return;const [b,c]=t.dataset.k.split(":");S.links=S.links.filter(l=>!(String(l.bug)===b&&l.cell===c));
    commit({screen:"割り当て",op:"外す",bug:+b,cells:[c]});toast(`課題${b}を外しました`);return;}
  if(a==="doimport"){const el=document.getElementById("rn-new");if(el&&S.imp){S.imp.rname=el.value.trim();if(S.add)S.add.rname=S.imp.rname;}doImport();return;}
  if(a==="docopy"){doCopy();return;}
  if(a==="memoclose"){S.memoEdit=null;render();return;}
  if(a==="memosave"||a==="memodel"){if(needUser())return;const g=S.memoEdit,d=DOCS[g];if(!d)return;
    const txt=a==="memodel"?"":(document.getElementById("memo-text").value||"").trim();if((S.memo[g]||"")===txt){S.memoEdit=null;render();return;}
    if(txt)S.memo[g]=txt;else delete S.memo[g];S.memoEdit=null;
    commit({screen:"メモ",op:txt?(S.memoOld?"メモを直す":"メモを書く"):"メモを消す",count:1,note:`${d.cust} 文書${d.doc}：${txt.slice(0,60)}`},ctx=>{const c=ctx.workbook.worksheets.getItem(SH.prog).getCell(d.firstRow,11);c.numberFormat=[["@"]];c.values=[[txt]];});return;}
  if(a==="afonly"){S.af.only=t.dataset.k;if(S.af.only==="un"&&["bug","owner","reg"].includes(S.af.k)){S.af.k="";S.af.q="";S.af.ids.clear();}render();return;}
  if(a==="bdone"){S.bdone=!S.bdone;render();return;}
  if(a==="gorow"){const r=+t.dataset.r;if(!(r>=0))return;
    Excel.run(async ctx=>{const ws=ctx.workbook.worksheets.getItem(SH.prog);ws.activate();const rg=ws.getRange(`${r+1}:${r+1}`);rg.select();await ctx.sync();}).catch(e=>toast("Excelの行に移動できませんでした："+(e&&e.message||e)));return;}
  if(a==="stepbar"){S.stepbar=true;render();return;}
  if(a==="stepbarclose"){S.stepbar=false;render();return;}
  if(a==="stepsel"){S.pcols.clear();if(t.dataset.k)S.pcols.add(t.dataset.k);S.stepbar=false;render();return;}
  if(a==="convmode"){S.convMode=t.dataset.k;render();return;}
  if(a==="bsumopen"){S.bsum=true;render();return;}
  if(a==="bsumclose"){S.bsum=false;render();return;}
  if(a==="bsumv"){S.bsumv=t.dataset.k;render();return;}
  if(a==="bsumdone"){S.bsumDone=!S.bsumDone;render();return;}
  if(a==="bsumrow"){const k=t.dataset.k;S.bsumOpen[k]=!S.bsumOpen[k];render();return;}
  if(a==="blex"){const k=t.dataset.k;S.blex[k]=!S.blex[k];render();return;}
  if(a==="bldel"){S.bldel=!S.bldel;render();return;}
  if(a==="blall"){const w=S.bugs.filter(b=>!b.rep&&!isDel(b)&&simOf(b.id).length),v=!w.every(b=>S.blex[b.id]);w.forEach(b=>{S.blex[b.id]=v;});render();return;}
  if(a==="blop"){const k=+t.dataset.k;S.blop=S.blop===k?0:k;render();return;}
  if(a==="blcancel"){delete S.bld[t.dataset.k];S.blop=0;render();return;}
  if(a==="blsave"){bugSave(+t.dataset.k);return;}
  if(a==="blout"){bugJoin(+t.dataset.k,0);return;}
  if(a==="bpick"){const F=t.dataset.w==="a"?S.af:S.bf,id=+t.dataset.k,on=F.ids.has(id);
    // 代表課題を押すと類似課題も一緒に付け外しする（類似課題は1つずつ外せる）
    [id].concat(simOf(id).filter(b=>!isDel(b)).map(b=>b.id)).forEach(x=>on?F.ids.delete(x):F.ids.add(x));render();return;}
  if(a==="bpickclr"){(t.dataset.w==="a"?S.af:S.bf).ids.clear();render();return;}
  if(a==="bfk"){const w=t.dataset.w,F=w==="a"?S.af:S.bf;F.k=F.k===t.dataset.k?"":t.dataset.k;F.ids.clear();
    // 課題の項目で探すときは、未割当だけだと何も出ないので「NGすべて」にする
    if(w==="a"&&["bug","owner","reg"].includes(F.k))F.only="all";
    render();const el=document.getElementById(w+"q");if(el){el.focus();el.select();}return;}
  if(a==="sumopen"){S.sum=true;render();return;}
  if(a==="sumclose"){S.sum=false;render();return;}
  if(a==="topn"){const n=Math.max(1,Math.min(S.cust2.list.length||30,S.cust2.topN+(+t.dataset.k)));if(n===S.cust2.topN)return;S.cust2.topN=n;S.cust2.list.forEach(c=>{c.on=c.rank>0&&c.rank<=n;});render();
    Excel.run(async ctx=>{ctx.workbook.worksheets.getItem(SH.cust).getRange("L4").values=[[n]];await ctx.sync();}).catch(()=>{toast("上位社数をシートに書けませんでした");});return;}
  if(a==="upd"){const el=document.getElementById("upd-file");if(el){el.value="";el.click();}return;}
  if(a==="acc"){const k=t.dataset.k;S.acc[k]=!S.acc[k];render();return;}
  if(a==="radd"){S.radd=true;render();const el=document.getElementById("ra-input");if(el)el.focus();return;}
  if(a==="raddcancel"){S.radd=false;render();return;}
  if(a==="raddsave"){addRound();return;}
  if(a==="rdel"){delRound(+t.dataset.k);return;}
  if(a==="rname"){S.rename=+t.dataset.k;render();const el=document.getElementById("rn-input");if(el){el.focus();el.select();}return;}
  if(a==="rncancel"){S.rename=null;render();return;}
  if(a==="rnsave"){renameRound(+t.dataset.k);return;}
  if(a==="clr"){S.confirm=t.dataset.k;S.toast="";S.undo=null;render();return;}
  if(a==="clrno"){if(e.target.closest("[data-stop]")&&t.classList.contains("sheet"))return;S.confirm=null;render();return;}
  if(a==="clrdo"){doClear(S.confirm);return;}
  if(a==="pickbug"){S.bug=+t.dataset.id;render();return;}
  if(a==="aedit"){const ids=[...S.sel];if(!editBugs(ids).length)return;S.asheet={ids,kind:"edit"};S.efrom=editBugs(ids)[0];S.bug=null;S.newBug=false;render();return;}
  if(a==="efrom"){S.efrom=+t.dataset.k;if(S.bug===S.efrom)S.bug=null;render();return;}
  if(a==="aeditdel"){if(needUser())return;const ids=S.asheet.ids,from=S.efrom;let n=0;
    S.links=S.links.filter(l=>{if(ids.includes(l.cell)&&l.bug===from&&l.st!=="完了"){n++;return false;}return true;});
    S.asheet=null;S.sel.clear();S.bug=null;commit({screen:"割り当て",op:"外す",bug:from,cells:ids,count:n});toast(`${n}件から課題${from}を外しました`);return;}
  if(a==="aeditdo"){if(needUser())return;const ids=S.asheet.ids,from=S.efrom,to=S.bug,now=nowText();let n=0;
    ids.forEach(c=>{const has=S.links.some(l=>l.bug===to&&l.cell===c&&l.st!=="完了");
      S.links=S.links.filter(l=>{if(l.cell===c&&l.bug===from&&l.st!=="完了"){n++;return false;}return true;});
      if(!has)S.links.push(newLink(to,c,now,`課題${from}から修正`));});
    S.asheet=null;S.sel.clear();S.bug=null;commit({screen:"割り当て",op:"修正",bug:to,from:"課題"+from,to:"課題"+to,cells:ids,count:n});toast(`${n}件を課題${from} → 課題${to}に修正しました`);return;}
  if(a==="newbug"){S.newBug=true;render();const el=document.getElementById("nb-title");if(el)el.focus();return;}
  if(a==="createbug"){if(needUser())return;const ti=document.getElementById("nb-title").value.trim();if(!ti){document.getElementById("nb-title").focus();return;}const desc=(document.getElementById("nb-desc")||{value:""}).value.trim(),own=(document.getElementById("nb-owner")||{value:S.user}).value||S.user||"";
    const ids=S.asheet?S.asheet.ids:[];const st=[...new Set(ids.map(id=>cellBy(id).step))];const id=Math.max(0,...S.bugs.map(b=>b.id))+1,now=nowText();
    const docs=[...new Set(ids.map(x=>docOf(cellBy(x)).doc))];
    S.bugs.push({id,title:ti,status:"新規",owner:own,reg:S.user||"",desc,cause:st.length===1?stepOf(st[0]).l:"",isNew:true,docId:docs.length===1?docs[0]:""});
    const edit=S.asheet&&S.asheet.kind==="edit",from=S.efrom;
    if(edit)S.links=S.links.filter(l=>!(ids.includes(l.cell)&&l.bug===from&&l.st!=="完了"));
    ids.forEach(c=>{if(!S.links.some(l=>l.bug===id&&l.cell===c))S.links.push(newLink(id,c,now));});
    S.asheet=null;S.newBug=false;S.sel.clear();S.bug=null;
    commit({screen:"割り当て",op:edit?"起票して修正":"起票して割り当て",bug:id,from:edit?"課題"+from:"",to:"課題"+id,cells:ids,note:ti});toast(`課題${id}を起票して${ids.length}件に割り当てました`);return;}
  if(a==="assign"){if(needUser())return;const ids=S.asheet?S.asheet.ids:[],now=nowText();let n=0;ids.forEach(c=>{if(!S.links.some(l=>l.bug===S.bug&&l.cell===c&&l.st!=="完了")){S.links.push(newLink(S.bug,c,now));n++;}});
    const bg=S.bug;S.asheet=null;S.sel.clear();S.bug=null;commit({screen:"割り当て",op:"割り当て",bug:bg,to:"課題"+bg,cells:ids,count:n});
    toast(`課題${bg}を${n}件に割り当てました${n<ids.length?`（${ids.length-n}件は割当済み）`:""}`);return;}
  if(a==="hpick"){S.hround=+t.dataset.i;render();return;}
  if(a==="hmet"){S.hmet=t.dataset.k;render();return;}
  if(a==="hstep"){S.hstep=t.dataset.k;render();return;}
  if(a==="htab"){S.htab=t.dataset.k;S.hchg=false;render();return;}
  if(a==="hchg"){S.hchg=!S.hchg;render();return;}
  if(a==="btab"){S.btab=t.dataset.k;S.bsel.clear();render();return;}
  if(a==="bcell"){bApply([t.dataset.id]);return;}
  if(a==="undo"){if(S.undo){const u=S.undo;u.links.forEach(([l,snap])=>Object.assign(l,snap));u.bugs.forEach(([b,st])=>{if(b.status!==st){b.status=st;S.dirtyBugs.add(b.id);}});S.undo=null;
      commit({screen:"課題対応",op:"元に戻す",note:u.label,cells:[...new Set(u.links.map(([l])=>l.cell))],count:u.links.length});}
    S.toast="";render();return;}
});
pane.addEventListener("change",e=>{
  const t=e.target,a=t.dataset.act;
  if(a==="blo"){S.blo=t.value;render();}
  else if(a==="cust"){S.cust=t.value;render();}
  else if(a==="tgt"){if(S.imp){const el=document.getElementById("rn-new");if(el)S.imp.rname=el.value;S.imp.target=t.value;render();}}
  else if(a==="tgtname"){if(S.add)S.add.rname=t.value.trim();if(S.imp)S.imp.rname=t.value.trim();}
  else if(a==="amode"){const el=document.getElementById("rn-new");if(el&&S.add)S.add.rname=el.value.trim();if(S.add)S.add.mode=t.value;render();}
  else if(a==="addnew"){if(S.imp){S.imp.addNew=t.checked;render();}}
  else if(a==="impfile"){readImportFile(t.files&&t.files[0]);}
  else if(a==="updfile"){quickUpdate(t.files&&t.files[0]);}
});
pane.addEventListener("compositionstart",()=>{hold.ime=true;});
pane.addEventListener("compositionend",()=>{hold.ime=false;setTimeout(release,0);});
/* 課題一覧：ドラッグで代表課題にまとめる */
const blRow=e=>S.view==="blist"&&e.target.closest?e.target.closest("[data-bug]"):null;
const blClear=()=>pane.querySelectorAll(".bl-over").forEach(x=>x.classList.remove("bl-over"));
pane.addEventListener("dragstart",e=>{const r=blRow(e);if(!r)return;hold.drag=+r.dataset.bug;e.dataTransfer.effectAllowed="move";e.dataTransfer.setData("text/plain",r.dataset.bug);});
pane.addEventListener("dragover",e=>{const r=blRow(e);blClear();if(!r||!hold.drag||+r.dataset.bug===hold.drag)return;e.preventDefault();r.classList.add("bl-over");});
pane.addEventListener("drop",e=>{const r=blRow(e),id=hold.drag;if(!r||!id)return;e.preventDefault();blClear();hold.drag=0;bugJoin(id,+r.dataset.bug);});
document.addEventListener("dragend",()=>{hold.drag=0;blClear();release();});
pane.addEventListener("input",e=>{const t=e.target;if(t.dataset.act==="bled"){(S.bld[S.blop]=S.bld[S.blop]||{})[t.dataset.k]=t.value;return;}if(t.dataset.act==="blq"){S.blq=t.value;render();return;}if(t.dataset.act!=="bq")return;(t.dataset.w==="a"?S.af:S.bf).q=t.value;render();});
/* JSONファイルのドラッグ＆ドロップ */
function readImportFile(f){if(!f)return;const rd=new FileReader();
  rd.onload=()=>{S.imp={name:f.name,text:String(rd.result),p:Store.parseImport(String(rd.result),S.model)};render();};
  rd.onerror=()=>{S.err="ファイルを読めませんでした";render();};rd.readAsText(f,"utf-8");}
pane.addEventListener("dragover",e=>{const z=e.target.closest("[data-drop]");if(!z)return;e.preventDefault();z.classList.add("over");});
pane.addEventListener("dragleave",e=>{const z=e.target.closest("[data-drop]");if(z&&!z.contains(e.relatedTarget))z.classList.remove("over");});
pane.addEventListener("drop",e=>{const z=e.target.closest("[data-drop]");if(!z)return;e.preventDefault();z.classList.remove("over");
  const f=e.dataTransfer&&e.dataTransfer.files&&e.dataTransfer.files[0];if(f)readImportFile(f);});
pane.addEventListener("keydown",e=>{
  if(e.key==="Enter"&&e.target.id==="rn-input"){renameRound(S.rename);return;}
  if(e.key==="Enter"&&e.target.id==="ra-input"){addRound();return;}
  if(e.key==="Escape"&&S.rename){S.rename=null;render();return;}if(e.key==="Escape"&&(S.asheet||S.pick||S.confirm)){S.asheet=null;S.pick=false;S.confirm=null;render();}});

/* ---------------- 吹き出し ---------------- */

(()=>{const tip=document.getElementById("jtip");let cur=null;const esc=t=>String(t??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
  const show=el=>{const t=el.dataset.tip;if(!t)return;cur=el;
    tip.innerHTML=t.split("\n").map(l=>{const [k,...v]=l.split("\t");return v.length?`<div><span>${esc(k)}</span><b>${esc(v.join(" "))}</b></div>`:`<div><b>${esc(k)}</b></div>`;}).join("");
    tip.hidden=false;const r=el.getBoundingClientRect(),w=tip.offsetWidth,h=tip.offsetHeight;
    let x=r.left+r.width/2-w/2;x=Math.max(6,Math.min(x,innerWidth-w-6));
    let y=r.top-h-10,below=false;if(y<6){y=r.bottom+10;below=true;}
    tip.style.left=x+"px";tip.style.top=y+"px";tip.classList.toggle("below",below);
    tip.style.setProperty("--ax",(r.left+r.width/2-x)+"px");};
  const hide=()=>{tip.hidden=true;cur=null;};
  document.addEventListener("mouseover",e=>{const el=e.target.closest("[data-tip]");if(el&&el!==cur)show(el);else if(!el&&cur)hide();});
  document.addEventListener("focusin",e=>{const el=e.target.closest("[data-tip]");el?show(el):hide();});
  addEventListener("scroll",hide,true);
})();


/* ---------------- 起動 ---------------- */
Office.onReady(()=>{load().catch(e=>{S.loading=false;S.err="起動に失敗しました："+(e&&e.message||e);render();});});
})();
