<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>SharePoint 複数JSON 横断検索・速度テスト</title>
<!-- 設定1：ID取得用JavaScriptの出力から各ファイルの { ... } を取り出し、下の配列内にカンマ区切りで並べてください。1ファイルでも利用できます。実際の拡張子（推奨 .txt）を fileName に指定してください。不要なサンプル設定は削除してください。 -->
<script type="application/json" class="ka-livedata-manifest">
[
  {
    "spItemUrl": "https://YOUR-TENANT.sharepoint.com/_api/v2.0/drives/DRIVE_ID/items/ITEM_ID",
    "fileName": "search_data_001.txt"
  },
  {
    "spItemUrl": "https://YOUR-TENANT.sharepoint.com/_api/v2.0/drives/DRIVE_ID/items/ITEM_ID_2",
    "fileName": "search_data_002.txt"
  }
]
</script>
<!-- 設定2：リンク生成。空文字なら各 spItemUrl のホストを使用します。
     pathEncoding は decoded（通常の日本語・空白を含むパス）または encoded（既にURLエンコード済みのパス）。 -->
<script type="application/json" id="link-settings">
{
  "sharepointBaseUrl": "",
  "pathEncoding": "decoded"
}
</script>
<style>
*{box-sizing:border-box}body{margin:0;background:#f3f6fa;color:#24364a;font:15px/1.6 "Yu Gothic UI",Meiryo,system-ui,sans-serif}main{max-width:1500px;margin:auto;padding:24px}h1{font-size:25px;color:#153c60;margin:0}h2{font-size:17px;margin:0 0 12px}p{margin:8px 0}.muted{color:#526579;font-size:13px}.panel{background:#fff;border:1px solid #dce4ec;border-radius:9px;padding:18px;margin:16px 0}#status{padding:12px;background:#edf2f7;border-left:4px solid #526579;overflow-wrap:anywhere}.ok{color:#17603d!important;border-color:#23834e!important;background:#edf7f1!important}.err{color:#a12424!important;border-color:#a12424!important;background:#fff1f1!important}.warn{color:#805400!important;border-color:#bc871f!important;background:#fff7e5!important}button{font:inherit;padding:8px 16px;border-radius:5px;border:1px solid #245780;background:#245780;color:white;cursor:pointer}button:disabled{opacity:.5;cursor:default}pre{font-size:13px;white-space:pre-wrap;overflow-wrap:anywhere;background:#f5f7fa;padding:12px;border:1px solid #dce4ec;max-height:300px;overflow:auto}table{border-collapse:collapse;width:100%;font-size:14px;text-align:left}th,td{border:1px solid #dce4ec;padding:8px;vertical-align:top;overflow-wrap:anywhere;min-width:85px;max-width:360px}th{background:#eaf0f6}.scroll{overflow:auto}.metrics{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:10px;margin:12px 0}.metric{background:#f3f6fa;border-radius:5px;padding:10px}.metric strong{display:block;font-size:19px;color:#153c60;overflow-wrap:anywhere}[hidden]{display:none!important}@media(max-width:600px){main{padding:12px}}
.search-fields{display:flex;flex-wrap:wrap;gap:12px;align-items:end}.search-fields label{display:block;font-weight:600}.search-fields input,.search-fields select{display:block;font:inherit;padding:9px;border:1px solid #9cabbc;border-radius:5px;background:#fff;color:#24364a;max-width:100%}.search-fields .keyword{flex:1;min-width:220px}.keyword input{width:100%}.actions{display:flex;gap:8px;flex-wrap:wrap;margin:12px 0}.secondary{background:white;color:#245780}.pager{display:flex;gap:12px;align-items:center;justify-content:flex-end;flex-wrap:wrap;margin-top:12px}#searchTable td:last-child{max-width:none;word-break:break-all}#searchTable td:first-child{width:100px;min-width:80px}#searchNotice{white-space:pre-wrap;overflow-wrap:anywhere}input:focus-visible,select:focus-visible,button:focus-visible{outline:3px solid #8dbce5;outline-offset:2px}

#searchTable td:last-child{max-width:460px;word-break:normal}#searchTable td:first-child{width:auto;min-width:120px}.source-list{display:flex;gap:8px 16px;flex-wrap:wrap;margin:12px 0}.source-list label{display:flex;gap:7px;align-items:flex-start;border:1px solid #dce4ec;padding:8px 12px;border-radius:5px;background:#f8fafc;overflow-wrap:anywhere}.source-list input{margin-top:5px;accent-color:#245780}.source-list small{display:block;color:#526579}.file-ok{color:#17603d}.file-fail{color:#a12424}.file-warn{color:#805400}#fileTable{min-width:720px}#searchTable th,#searchTable td{min-width:110px;max-width:460px;white-space:pre-wrap}#searchTable th{position:sticky;top:0}#searchTable td:nth-child(2){min-width:80px;text-align:right}#searchTable{width:max-content;min-width:100%}#warning{white-space:pre-wrap;color:#805400}select{font:inherit;max-width:100%}.scroll{max-width:100%}#preview{max-height:200px}
a{color:#245780;text-decoration:underline;text-underline-offset:2px}a:hover{color:#123c65}#searchTable td:nth-child(3){min-width:100px}
</style>
</head>
<body>
<main>
<h1>SharePoint 複数JSON 横断検索・速度テスト</h1>
<p class="muted">LiveData方式 / 複数JSON / 部分一致検索 / 全列表示 / 読み取り専用</p>
<section class="panel">
<h2>1. 接続結果</h2>
<div id="status" role="status">データを確認しています。</div><p id="detail"></p>
<button id="refresh" type="button" disabled>最新データを再取得</button>
<p class="muted">SharePointが事前取得したデータを検査します。チェックボックスは取得済みデータの検索対象を選ぶもので、通信量を制御するものではありません。先頭の設定に指定した全ファイルが事前取得の対象になります。</p>
<div class="scroll"><table id="fileTable"><thead><tr><th>JSONファイル</th><th>取得・解析結果</th><th>行数</th><th>列数</th><th>UTF-8換算容量</th><th>解析時間</th><th>備考</th></tr></thead><tbody id="fileBody"></tbody></table></div>
</section>
<section class="panel" id="result" hidden>
<h2>2. 取得データの概要</h2>
<div class="metrics">
<div class="metric">読み込み成功ファイル数<strong id="files">—</strong></div>
<div class="metric">データ行数<strong id="count">—</strong></div>
<div class="metric">統合見出しの列数<strong id="cols">—</strong></div>
<div class="metric">受信テキストのUTF-8換算容量<strong id="size">—</strong></div>
<div class="metric">JSON解析・構造検証時間（合計）<strong id="elapsed">—</strong></div>
</div>
<p class="muted">解析時間にSharePoint側の事前取得・通信時間は含まれません。容量は元ファイルのサイズや実メモリ使用量ではありません。</p><p id="warning" hidden></p>
</section>
<section class="panel" id="searchPanel" hidden>
<h2>3. ファイルパス検索・速度計測</h2>
<p><strong>検索対象JSON</strong></p>
<div class="actions"><button id="selectAll" type="button" class="secondary">すべて選択</button><button id="selectNone" type="button" class="secondary">すべて解除</button></div>
<div id="sources" class="source-list"></div>
<div class="search-fields">
<label>検索対象列<select id="pathColumn" disabled></select></label>
<label class="keyword">検索キーワード<input id="keyword" type="search" placeholder="例：会計 / 令和８年度" disabled></label>
<label>検索方式<select id="mode"><option value="literal">文字列の部分一致</option><option value="and">空白区切り AND</option></select></label>
</div>
<div class="actions"><button id="search" type="button" disabled>検索する</button><button id="clear" type="button" class="secondary">クリア</button></div>
<p class="muted">全角・半角、大文字・小文字を統一。部分一致では入力中の空白も含めて照合します。検索時の再通信はありません。検索結果は選択JSONの全列を復元して表示します。ファイルパスはファイルリンク、保存先はフォルダリンクです。</p>
<p id="searchNotice" role="status"></p>
<div class="metrics">
<div class="metric">検索対象行数<strong id="searchCount">—</strong></div>
<div class="metric">検索用文字列の準備時間<strong id="prepTime">—</strong></div>
<div class="metric">該当件数<strong id="hitCount">—</strong></div>
<div class="metric">検索処理時間<strong id="searchTime">—</strong></div>
<div class="metric">結果表の生成時間<strong id="renderTime">—</strong></div>
</div>
<p class="muted">検索処理時間は辞書照合・全対象行の照合・該当行番号の収集時間です。結果表の生成時間は該当行の全列復元・DOM更新まで（画面描画完了は含みません）。列準備時間・通信時間は別です。</p>
<div id="searchResults" hidden><div class="scroll"><table id="searchTable"><thead><tr id="searchHeader"></tr></thead><tbody id="searchBody"></tbody></table></div>
<div class="pager"><button id="prev" class="secondary" type="button">前へ</button><span id="pageInfo"></span><button id="next" class="secondary" type="button">次へ</button></div></div>
</section>
<section class="panel" id="previewPanel" hidden>
<h2>4. JSONプレビュー（先頭10データ行・最大30列）</h2>
<label>プレビューするJSON <select id="previewFile"></select></label>
<div class="scroll"><table id="table"></table></div>
<p class="muted">プレビューのみ1セル最大300文字。検索結果は省略せず全列・全文字列を表示します。Pythonで出力した version: 1 の重複排除型JSONに対応します。</p>
<details><summary>受信テキストの先頭2,000文字</summary><pre id="preview"></pre></details>
</section>
<section class="panel"><h2>診断情報</h2><pre id="diagnostics">—</pre><p class="muted">外部通信・書き込み・IndexedDBへの保存は行いません。リンクはクリック時のみ開きます。診断情報には取得先の名称を表示します。</p></section>
</main>
<script>
(function(){
'use strict';
const $=id=>document.getElementById(id);
const fmt=n=>n.toLocaleString('ja-JP');
const ms=n=>n.toFixed(2)+' ms';
const mib=n=>(n/1048576).toFixed(3)+' MiB';
const status=(cls,msg,detail='')=>{$('status').className=cls;$('status').textContent=msg;$('detail').textContent=detail;};
const diag=[];
function log(s){diag.push(s);$('diagnostics').textContent=diag.join('\n');}
const normalize=v=>String(v??'').normalize('NFKC').toLowerCase();
// Python export_search_data(df) の version 1 専用。値は表示時だけ復元する。
const has=(obj,k)=>Object.prototype.hasOwnProperty.call(obj,k);
function validId(v,arr){return Number.isInteger(v)&&v>=0&&v<arr.length;}
function parseData(text){
 const data=JSON.parse(text.charCodeAt(0)===0xFEFF?text.slice(1):text);
 if(!data||data.version!==1)throw new Error('未対応のJSONバージョンです（version: 1 が必要）。');
 const {columns:headers,path_column,folders,dictionaries,rows}=data;
 if(!Array.isArray(headers)||!headers.length||headers.some(h=>typeof h!=='string')||new Set(headers).size!==headers.length)throw new Error('columns が不正、または列名が重複しています。');
 const target=headers.indexOf(path_column);
 if(target<0||typeof path_column!=='string')throw new Error('path_column が columns にありません。');
 if(!Array.isArray(folders)||folders.some(v=>typeof v!=='string'||(v!==''&&!v.endsWith('/'))))throw new Error('folders の形式が不正です。');
 if(!dictionaries||typeof dictionaries!=='object'||Array.isArray(dictionaries))throw new Error('dictionaries が不正です。');
 const dictCols=new Map();
 for(const [name,values] of Object.entries(dictionaries)){
  const col=headers.indexOf(name);
  if(col<0||col===target||!Array.isArray(values)||values.some(v=>typeof v!=='string'))throw new Error('辞書が不正です：'+name);
  dictCols.set(col,values);
 }
 if(!Array.isArray(rows))throw new Error('rows がありません。');
 for(let i=0;i<rows.length;i++){
  const row=rows[i];
  if(!Array.isArray(row)||row.length!==headers.length)throw new Error('列数不一致：データ行 '+(i+1));
  for(let j=0;j<headers.length;j++){
   const v=row[j];
   const valid=j===target?Array.isArray(v)&&v.length===2&&validId(v[0],folders)&&typeof v[1]==='string'&&!v[1].includes('/'):
    dictCols.has(j)?validId(v,dictCols.get(j)):typeof v==='string';
   if(!valid)throw new Error('値または辞書IDが不正：データ行 '+(i+1)+'、列 '+headers[j]);
  }
 }
 return {headers,target,folders,dictCols,rows,count:rows.length};
}
function decodeValue(f,i,j){
 const v=f.rows[i][j];
 if(j===f.target)return f.folders[v[0]]+v[1];
 return f.dictCols.has(j)?f.dictCols.get(j)[v]:v;
}
function decodeRow(f,i){return f.headers.map((_,j)=>decodeValue(f,i,j));}
// URLは100件の表示時のみ組み立てる。相対パスを同一ホスト内に限定する。
let linkSettings;
function getBase(key){
 const u=new URL(linkSettings.sharepointBaseUrl||key);
 if(u.protocol!=='https:'||u.username||u.password)throw new Error('リンク用のSharePoint URLはHTTPSのホストを指定してください。');
 if(linkSettings.sharepointBaseUrl&&(u.pathname!=='/'||u.search||u.hash))throw new Error('sharepointBaseUrl はホスト名まで指定してください。');
 return u.origin;
}
function makeUrl(f,path){
 if(!path.startsWith('/')||path.startsWith('//'))return '';
 try{
  const parts=path.split('/').map(p=>linkSettings.pathEncoding==='encoded'?decodeURIComponent(p):p);
  if(parts.some(p=>p==='.'||p==='..'||p.includes('\\')||p.includes('/')||/[\u0000-\u001f\u007f]/.test(p)))return '';
  return f.base+parts.map(encodeURIComponent).join('/');
 }catch(e){return '';}
}
function addLink(td,href,label){
 if(!href){td.textContent=label;return;}
 const a=document.createElement('a');a.href=href;a.textContent=label;td.appendChild(a);
}
function columnDefs(headers,maxCols){
 const seen=new Map(),out=[];
 for(let i=0;i<maxCols;i++){
  if(i>=headers.length){out.push({key:JSON.stringify(['extra',i+1]),label:'（見出し外 '+(i+1)+'列目）',index:i});continue;}
  const name=headers[i],n=(seen.get(name)||0)+1;seen.set(name,n);
  out.push({key:JSON.stringify(['header',name,n]),label:(name||'（見出しなし）')+(n>1?'（'+n+'）':''),index:i});
 }return out;
}
function unionCols(files){const cols=new Map();for(const f of files)for(const c of f.columns)if(!cols.has(c.key))cols.set(c.key,c);return [...cols.values()];}
function utf8Size(s){let n=0;for(let i=0;i<s.length;i++){const c=s.charCodeAt(i);if(c<128)n++;else if(c<2048)n+=2;else if(c>=0xD800&&c<=0xDBFF&&s.charCodeAt(i+1)>=0xDC00&&s.charCodeAt(i+1)<=0xDFFF){n+=4;i++;}else n+=3;}return n;}
const files=[],checks=new Map(),pageSize=100;
let selectedFiles=[],searchable=[],displayCols=[],matchGroups=[],hitTotal=0,page=0;
function cell(tr,tag,text){const el=document.createElement(tag);el.textContent=String(text??'');if(tag==='th')el.scope='col';tr.appendChild(el);return el;}
function fileRow(name,state,count='—',cols='—',size='—',elapsed='—',note='',cls=''){const tr=document.createElement('tr');[name,state,count,cols,size,elapsed,note].forEach((v,i)=>{const td=cell(tr,'td',v);if(i===1)td.className=cls;});$('fileBody').appendChild(tr);}
function resetResults(){matchGroups=[];hitTotal=0;page=0;$('searchResults').hidden=true;$('searchBody').replaceChildren();$('searchHeader').replaceChildren();for(const id of ['hitCount','searchTime','renderTime'])$(id).textContent='—';}
function selectedColumn(f){const value=$('pathColumn').value;return value==='auto'?f.target:(f.columnMap.get(value)??-1);}
// フルパスを全件連結して保持しない。辞書は辞書のまま正規化する。
function ensureKeys(f,col){
 if(f.keyCol===col&&f.keys)return;
 f.keys=null;f.keyCol=-1;
 if(col===f.target){
  const folderKeys=f.folders.map(normalize),names=new Array(f.count);
  for(let i=0;i<f.count;i++)names[i]=normalize(f.rows[i][col][1]);
  f.keys={kind:'path',folderKeys,names};
 }else if(f.dictCols.has(col)){
  f.keys={kind:'dictionary',values:f.dictCols.get(col).map(normalize)};
 }else{
  const values=new Array(f.count);for(let i=0;i<f.count;i++)values[i]=normalize(f.rows[i][col]);
  f.keys={kind:'plain',values};
 }
 f.keyCol=col;
}
function prepare(){
 resetResults();selectedFiles=files.filter(f=>checks.get(f.id).checked);displayCols=unionCols(selectedFiles);searchable=[];
 const start=performance.now(),skipped=[];let count=0;
 for(const f of files){if(!selectedFiles.includes(f)){f.keys=null;f.keyCol=-1;}}
 for(const f of selectedFiles){const col=selectedColumn(f);if(col<0){skipped.push(f.name);continue;}ensureKeys(f,col);searchable.push(f);count+=f.count;}
 $('prepTime').textContent=ms(performance.now()-start);$('searchCount').textContent=fmt(count)+' 件';
 const enabled=searchable.length>0&&count>0;$('keyword').disabled=!enabled;$('search').disabled=!enabled;
 const notes=[];if(!selectedFiles.length)notes.push('検索対象JSONを選択してください。');else if(!enabled)notes.push('検索対象列にデータがありません。列やJSONを変更してください。');else notes.push('検索準備完了。キーワードを入力してください。');
 if(skipped.length)notes.push('選択した検索列がないため対象外：'+skipped.join('、'));
 $('searchNotice').textContent=notes.join('\n');
}
function setup(){
 const select=$('pathColumn');select.replaceChildren();
 function opt(v,label){const o=document.createElement('option');o.value=v;o.textContent=label;select.appendChild(o);}
 opt('auto','ファイルパス（自動判定）');
 for(const [i,c] of unionCols(files).entries())opt(c.key,(i+1)+'. '+c.label);
 select.disabled=false;
 if(!files.some(f=>f.target>=0)&&select.options.length>1)select.value=select.options[1].value;
 for(const f of files){
  const l=document.createElement('label'),c=document.createElement('input'),span=document.createElement('span'),small=document.createElement('small');
  c.type='checkbox';c.checked=true;checks.set(f.id,c);span.textContent=f.name;small.textContent=fmt(f.count)+' 件';span.appendChild(small);l.append(c,span);$('sources').appendChild(l);c.addEventListener('change',prepare);
  const o=document.createElement('option');o.value=String(f.id);o.textContent=f.name;$('previewFile').appendChild(o);
 }
 $('searchPanel').hidden=false;$('previewPanel').hidden=false;prepare();renderPreview();
}
function renderPreview(){const f=files.find(x=>String(x.id)===$('previewFile').value);if(!f)return;const table=$('table');table.replaceChildren();const head=document.createElement('tr');for(const c of f.columns.slice(0,30))cell(head,'th',c.label);table.appendChild(head);for(let i=0;i<Math.min(10,f.count);i++){const row=decodeRow(f,i),tr=document.createElement('tr');for(let j=0;j<Math.min(30,f.columns.length);j++){const v=row[j]??'';cell(tr,'td',v.length>300?v.slice(0,300)+'…':v);}table.appendChild(tr);}$('preview').textContent=f.text.slice(0,2000)||'（空）';}
function findMatches(f,terms){
 const k=f.keys,result=[];const col=f.keyCol;
 if(k.kind==='dictionary'){
  const ok=k.values.map(v=>terms.every(t=>v.includes(t)));
  for(let i=0;i<f.count;i++)if(ok[f.rows[i][col]])result.push(i);
 }else if(k.kind==='path'){
  // フォルダ側の照合は辞書単位。境界をまたぐ語も見落とさない。
  const folderHits=k.folderKeys.map(v=>terms.map(t=>v.includes(t)));
  const crosses=terms.map(t=>t.includes('/'));
  for(let i=0;i<f.count;i++){
   const id=f.rows[i][col][0],name=k.names[i],hits=folderHits[id];let ok=true,full;
   for(let j=0;j<terms.length;j++){
    const t=terms[j];
    if(hits[j]||name.includes(t))continue;
    if(crosses[j]){if(full===undefined)full=k.folderKeys[id]+name;if(full.includes(t))continue;}
    ok=false;break;
   }
   if(ok)result.push(i);
  }
 }else{
  const values=k.values;
  if(terms.length===1){const t=terms[0];for(let i=0;i<values.length;i++)if(values[i].includes(t))result.push(i);}
  else for(let i=0;i<values.length;i++)if(terms.every(t=>values[i].includes(t)))result.push(i);
 }
 return result;
}
function renderResults(){
 const start=performance.now(),body=$('searchBody'),header=$('searchHeader');body.replaceChildren();header.replaceChildren();
 cell(header,'th','取得元JSON');cell(header,'th','データ行番号');cell(header,'th','保存先フォルダ');for(const c of displayCols)cell(header,'th',c.label);
 const from=page*pageSize,to=Math.min(from+pageSize,hitTotal),frag=document.createDocumentFragment();let base=0;
 for(const group of matchGroups){const end=base+group.rows.length;if(end>from&&base<to){const f=group.file;for(let i=Math.max(0,from-base);i<Math.min(group.rows.length,to-base);i++){const index=group.rows[i],row=decodeRow(f,index),tr=document.createElement('tr');cell(tr,'td',f.name);cell(tr,'td',fmt(index+1));const folder=f.folders[f.rows[index][f.target][0]],folderCell=cell(tr,'td','');const folderUrl=makeUrl(f,folder);addLink(folderCell,folderUrl,folderUrl?'フォルダを開く':'—');for(const c of displayCols){const j=f.columnMap.get(c.key),v=j===undefined?'':row[j]??'';if(j===f.target){const td=cell(tr,'td','');addLink(td,makeUrl(f,v),v);}else cell(tr,'td',v);}frag.appendChild(tr);}}base=end;if(base>=to)break;}
 body.appendChild(frag);$('searchResults').hidden=hitTotal===0;$('pageInfo').textContent=hitTotal?fmt(from+1)+' ～ '+fmt(to)+' / '+fmt(hitTotal)+' 件':'';$('prev').disabled=page===0;$('next').disabled=to>=hitTotal;$('renderTime').textContent=ms(performance.now()-start);
}
function searchPaths(){
 if(!searchable.length)return;const q=normalize($('keyword').value).trim();if(!q){resetResults();$('searchNotice').textContent='キーワードを入力してください。';return;}
 const terms=$('mode').value==='and'?q.split(/\s+/).filter(Boolean):[q];matchGroups=[];hitTotal=0;page=0;
 const start=performance.now();let checked=0;
 for(const f of searchable){const rows=findMatches(f,terms);matchGroups.push({file:f,rows});hitTotal+=rows.length;checked+=f.count;}
 $('searchTime').textContent=ms(performance.now()-start);$('hitCount').textContent=fmt(hitTotal)+' 件';
 const skipped=selectedFiles.filter(f=>selectedColumn(f)<0).map(f=>f.name);$('searchNotice').textContent=(hitTotal?'検索完了':'該当するデータはありません')+'（'+fmt(searchable.length)+' JSON・全 '+fmt(checked)+' 行を照合）。'+(skipped.length?'\n検索列がないため対象外：'+skipped.join('、'):'');renderResults();
}
$('pathColumn').addEventListener('change',prepare);$('selectAll').addEventListener('click',()=>{for(const c of checks.values())c.checked=true;prepare();});$('selectNone').addEventListener('click',()=>{for(const c of checks.values())c.checked=false;prepare();});
$('search').addEventListener('click',searchPaths);$('keyword').addEventListener('keydown',e=>{if(e.key==='Enter'&&!e.isComposing&&e.keyCode!==229&&!$('search').disabled){e.preventDefault();searchPaths();}});$('clear').addEventListener('click',()=>{$('keyword').value='';resetResults();$('searchNotice').textContent='キーワードを入力してください。';$('keyword').focus();});$('prev').addEventListener('click',()=>{if(page>0){page--;renderResults();}});$('next').addEventListener('click',()=>{if((page+1)*pageSize<hitTotal){page++;renderResults();}});$('previewFile').addEventListener('change',renderPreview);
$('refresh').disabled=parent===window;$('refresh').addEventListener('click',()=>{if(parent===window)return;$('refresh').disabled=true;status('','再取得を要求しました。','更新されない場合はSharePointのページを再読み込みしてください。');parent.postMessage({type:'ka-html-viewer-refresh'},'*');});
try{
 const manifest=JSON.parse(document.querySelector('.ka-livedata-manifest').textContent);
 linkSettings=JSON.parse($('link-settings').textContent);
 if(!linkSettings||typeof linkSettings.sharepointBaseUrl!=='string'||!['decoded','encoded'].includes(linkSettings.pathEncoding))throw new Error('リンク設定を確認してください。');
 if(!Array.isArray(manifest)||!manifest.length)throw new Error('manifestに1ファイル以上指定してください。');
 if(manifest.length>32)throw new Error('LiveDataの設定は32ファイル以内にしてください。');
 const results=window.__LD_RESULTS__;log('設定ファイル数：'+manifest.length);log('LiveData結果：'+(results&&typeof results==='object'?'あり（'+Object.keys(results).length+'件）':'なし'));
 const seen=new Set();let failed=0,totalSize=0,totalElapsed=0,warnings=0;
 for(const [id,cfg] of manifest.entries()){
  const name=typeof cfg?.fileName==='string'?cfg.fileName:'設定 '+(id+1);const key=cfg?.spItemUrl;
  let bytes=0,parseTime=0;
  try{
   if(typeof key!=='string'||typeof cfg?.fileName!=='string'||/YOUR-TENANT|DRIVE_ID|ITEM_ID/.test(key))throw new Error('未設定：spItemUrlとfileNameを設定してください。');
   if(!/^https:\/\/[^/]+\/[^?#]*drives\/[^/?#]+\/items\/[^/?#]+\/?$/i.test(key)||!/\.(txt|json)$/i.test(name))throw new Error('spItemUrlの形式とfileName（.txt または .json）を確認してください。');
   if(seen.has(key))throw new Error('同じspItemUrlが重複しています。');seen.add(key);
   if(!results||!Object.prototype.hasOwnProperty.call(results,key)||!results[key])throw new Error('LiveData取得結果なし。公開ページ・ID・権限を確認してください。');
   const entry=results[key];log('【'+name+'】 format：'+(entry.format??'未設定')+' / errorCode：'+(entry.errorCode??'なし')+' / error：'+(entry.error??'なし')+' / warning：'+(entry.warning??'なし'));
   if(entry.error||entry.errorCode||typeof entry.content!=='string')throw new Error([entry.errorCode,entry.error].filter(Boolean).join(' / ')||'contentがありません。');
   if(entry.format!=='text')throw new Error('想定外のデータ形式：'+entry.format+'（.txt のテキスト形式を推奨）');
   bytes=utf8Size(entry.content);const start=performance.now();const parsed=parseData(entry.content);parseTime=performance.now()-start;
   const columns=columnDefs(parsed.headers,parsed.headers.length),columnMap=new Map(columns.map(c=>[c.key,c.index]));
   const f={id,name,base:getBase(key),text:entry.content,...parsed,columns,columnMap,keys:null,keyCol:-1};
   files.push(f);totalSize+=bytes;totalElapsed+=parseTime;
   const notes=[];if(entry.warning)notes.push(String(entry.warning));if(entry.content.includes('\uFFFD'))notes.push('文字化けの可能性');if(notes.length)warnings++;
   fileRow(name,notes.length?'成功（注意）':'成功',fmt(f.count),fmt(parsed.headers.length),mib(bytes),ms(parseTime),notes.join(' / '),notes.length?'file-warn':'file-ok');log('解析成功：'+fmt(f.count)+'行 / フォルダ '+fmt(f.folders.length)+'件 / 辞書列 '+fmt(f.dictCols.size)+'列 / 検索列 '+parsed.headers[f.target]);
  }catch(e){failed++;fileRow(name,'取得・解析失敗','—','—',bytes?mib(bytes):'—',parseTime?ms(parseTime):'—',e.message,'file-fail');log('【'+name+'】失敗：'+e.message);}
 }
 if(!files.length){status('err','読み込めるJSONがありません。','接続結果を確認してください。LiveDataは公開されたSharePoint HTMLページで実行してください。');return;}
 $('result').hidden=false;$('files').textContent=fmt(files.length)+' / '+fmt(manifest.length)+' 個';$('count').textContent=fmt(files.reduce((a,f)=>a+f.count,0));$('cols').textContent=fmt(unionCols(files).length);$('size').textContent=mib(totalSize);$('elapsed').textContent=ms(totalElapsed);
 if(failed||warnings){$('warning').hidden=false;$('warning').textContent='一部のJSONに取得失敗または注意事項があります。接続結果を確認してください。取得に失敗したJSONは検索対象になりません。';}
 status(failed||warnings?'warn':'ok','読み込み成功：'+fmt(files.length)+' / '+fmt(manifest.length)+' ファイル','取得失敗：'+fmt(failed)+' 個。取得件数を元のデータと照合してください。');
 const prepStart=performance.now();setup();const setupTime=performance.now()-prepStart;
 log('初期検索用文字列準備：'+$('prepTime').textContent);log('画面初期設定・プレビュー（参考）：'+ms(setupTime));
}catch(e){status('err','設定または処理エラー',e.message);log('例外：'+e.message);}
})();
</script>
</body>
</html>
