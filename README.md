<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>SharePoint ファイル横断検索・速度テスト</title>
<!-- 設定1：ID取得用JavaScriptの出力から各ファイルの { ... } を取り出し、下の配列内にカンマ区切りで並べてください。1ファイルでも利用できます。実際の拡張子（推奨 .txt）を fileName に指定してください。不要なサンプル設定は削除してください。ライブラリ名はJSONの「ライブラリ名」列から自動取得します。 -->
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
.search-fields{display:flex;flex-wrap:wrap;gap:12px;align-items:end}.search-fields label{display:block;font-weight:600}.search-fields input,.search-fields select{display:block;font:inherit;padding:9px;border:1px solid #9cabbc;border-radius:5px;background:#fff;color:#24364a;max-width:100%}.search-fields .keyword{flex:1;min-width:220px}.keyword input{width:100%}.actions{display:flex;gap:8px;flex-wrap:wrap;margin:12px 0}.secondary{background:white;color:#245780}.pager{display:flex;gap:12px;align-items:center;justify-content:flex-end;flex-wrap:wrap;margin-top:12px}#searchNotice{white-space:pre-wrap;overflow-wrap:anywhere}input:focus-visible,select:focus-visible,button:focus-visible{outline:3px solid #8dbce5;outline-offset:2px}

.source-list{display:flex;gap:8px 16px;flex-wrap:wrap;margin:12px 0}.source-list label{display:flex;gap:7px;align-items:flex-start;border:1px solid #dce4ec;padding:8px 12px;border-radius:5px;background:#f8fafc;overflow-wrap:anywhere}.source-list input{margin-top:5px;accent-color:#245780}.source-list small{display:block;color:#526579}.file-ok{color:#17603d}.file-fail{color:#a12424}.file-warn{color:#805400}#fileTable{min-width:720px}#searchTable th,#searchTable td{min-width:110px;max-width:460px;white-space:pre-wrap}#searchTable th{position:sticky;top:0}#searchTable{width:max-content;min-width:100%}#warning{white-space:pre-wrap;color:#805400}select{font:inherit;max-width:100%}.scroll{max-width:100%}
a{color:#245780;text-decoration:underline;text-underline-offset:2px}a:hover{color:#123c65}
.field-label{display:block;font-weight:600}.search-fields .editor-field{flex:.65;min-width:160px}.date-range{display:flex;gap:8px;align-items:end;flex-wrap:wrap}.date-range label span{font-size:12px;font-weight:400;color:#526579}.date-separator{padding-bottom:9px}.date-range input{min-width:145px}#searchTable th:last-child,#searchTable td:last-child{white-space:nowrap;min-width:140px}#searchTable td.path-cell{min-width:280px;max-width:600px;overflow-wrap:anywhere}.source-list label{min-width:150px}summary{cursor:pointer;font-weight:600}
.diagnostic-block{margin-top:16px;padding-top:16px;border-top:1px solid #dce4ec}.diagnostic-block details{margin-top:12px}
</style>
</head>
<body>
<main>
<h1>SharePoint ファイル横断検索・速度テスト</h1>
<p class="muted">LiveData方式 / ライブラリ別検索 / 部分一致・期間指定 / 読み取り専用</p>
<section class="panel" id="searchPanel" hidden>
<h2>検索条件</h2>
<p><strong>検索対象ライブラリ</strong></p>
<div class="actions"><button id="selectAll" type="button" class="secondary">すべて選択</button><button id="selectNone" type="button" class="secondary">すべて解除</button></div>
<div id="sources" class="source-list"></div>
<div class="search-fields">
<label class="keyword">ファイルパス<input id="keyword" type="search" placeholder="例：会計 令和８年度" disabled></label>
<label class="keyword editor-field">最終更新者<input id="editor" type="search" placeholder="例：山田" disabled></label>
<div class="date-field"><span class="field-label">最終更新日時（期間指定）</span><div class="date-range"><label><span>開始日</span><input id="dateFrom" type="date" disabled></label><span class="date-separator">～</span><label><span>終了日</span><input id="dateTo" type="date" disabled></label></div></div>
</div>
<div class="actions"><button id="search" type="button" disabled>検索する</button><button id="clear" type="button" class="secondary">クリア</button></div>
<p class="muted">ファイルパス・最終更新者は部分一致（空白区切りAND固定）。入力された条件同士もAND。日付は日本時間で開始日・終了日を含み、片方だけの指定も可能です。検索時の再通信はありません。</p>
<p id="searchNotice" role="status"></p>
<div class="metrics">
<div class="metric">検索対象行数<strong id="searchCount">—</strong></div>
<div class="metric">検索用文字列の準備時間<strong id="prepTime">—</strong></div>
<div class="metric">該当件数<strong id="hitCount">—</strong></div>
<div class="metric">検索処理時間<strong id="searchTime">—</strong></div>
<div class="metric">結果表の生成時間<strong id="renderTime">—</strong></div>
</div>
<p class="muted">検索処理時間は検索条件の照合・該当行の収集時間です。検索用文字列・日付の初回準備時間は別に表示します。結果表の生成時間は全列復元・DOM更新まで（画面描画完了は含みません）。通信時間は含みません。</p>
<div id="searchResults" hidden><div class="scroll"><table id="searchTable"><thead><tr id="searchHeader"></tr></thead><tbody id="searchBody"></tbody></table></div>
<div class="pager"><button id="prev" class="secondary" type="button">前へ</button><span id="pageInfo"></span><button id="next" class="secondary" type="button">次へ</button></div></div>
</section>
<section class="panel"><details id="diagnosticPanel"><summary>診断情報</summary>
<div class="diagnostic-block">
<h2>接続結果</h2>
<div id="status" role="status">データを確認しています。</div><p id="detail"></p>
<button id="refresh" type="button" disabled>最新データを再取得</button>
<p class="muted">SharePointが事前取得したデータを検査します。チェックボックスは取得済みデータの検索対象を選ぶもので、通信量を制御するものではありません。先頭の設定に指定した全ファイルが事前取得の対象になります。</p>
<details><summary>ファイル別の取得・解析結果</summary><div class="scroll"><table id="fileTable"><thead><tr><th>JSONファイル</th><th>取得・解析結果</th><th>行数</th><th>列数</th><th>UTF-8換算容量</th><th>解析時間</th><th>備考</th></tr></thead><tbody id="fileBody"></tbody></table></div></details>
</div>
<div class="diagnostic-block" id="result" hidden>
<h2>取得データの概要</h2>
<div class="metrics">
<div class="metric">読み込み成功ファイル数<strong id="files">—</strong></div>
<div class="metric">データ行数<strong id="count">—</strong></div>
<div class="metric">統合見出しの列数<strong id="cols">—</strong></div>
<div class="metric">受信テキストのUTF-8換算容量<strong id="size">—</strong></div>
<div class="metric">JSON解析・構造検証時間（合計）<strong id="elapsed">—</strong></div>
</div>
<p class="muted">解析時間にSharePoint側の事前取得・通信時間は含まれません。容量は元ファイルのサイズや実メモリ使用量ではありません。</p><p id="warning" hidden></p>
</div>
<div class="diagnostic-block"><h2>詳細ログ</h2><pre id="diagnostics">—</pre><p class="muted">外部通信・書き込み・IndexedDBへの保存は行いません。リンクはクリック時のみ新しいタブで開きます。診断情報には取得先の名称を表示します。</p></div></details></section>
</main>
<script>
(function(){
'use strict';
const $=id=>document.getElementById(id);
const fmt=n=>n.toLocaleString('ja-JP');
const ms=n=>n.toFixed(2)+' ms';
const mib=n=>(n/1048576).toFixed(3)+' MiB';
const status=(cls,msg,detail='')=>{$('status').className=cls;$('status').textContent=msg;$('detail').textContent=detail;if(cls==='err'||cls==='warn')$('diagnosticPanel').open=true;};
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
 const a=document.createElement('a');a.href=href;a.target='_blank';a.rel='noopener noreferrer';a.textContent=label;td.appendChild(a);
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
const files=[],checks=new Map(),libraries=new Map(),pageSize=100;
let selectedFiles=[],searchable=[],displayCols=[],matchGroups=[],hitTotal=0,page=0;
function cell(tr,tag,text){const el=document.createElement(tag);el.textContent=String(text??'');if(tag==='th')el.scope='col';tr.appendChild(el);return el;}
function fileRow(name,state,count='—',cols='—',size='—',elapsed='—',note='',cls=''){const tr=document.createElement('tr');[name,state,count,cols,size,elapsed,note].forEach((v,i)=>{const td=cell(tr,'td',v);if(i===1)td.className=cls;});$('fileBody').appendChild(tr);}
function resetResults(){matchGroups=[];hitTotal=0;page=0;$('searchResults').hidden=true;$('searchBody').replaceChildren();$('searchHeader').replaceChildren();for(const id of ['hitCount','searchTime','renderTime'])$(id).textContent='—';}
// Python側のライブラリ名列からグループ化する。ファイル名には依存しない。
const LIBRARY_COL='ライブラリ名', PATH_COL='ファイルパス', EDITOR_COL='最終更新者', DATE_COL='最終更新日時';
function classifyFile(f){
 const col=f.headers.indexOf(LIBRARY_COL);
 f.editorCol=f.headers.indexOf(EDITOR_COL);f.dateCol=f.headers.indexOf(DATE_COL);
 if(f.headers[f.target]!==PATH_COL||col<0||f.editorCol<0||f.dateCol<0)throw new Error('必要な列がありません。ファイルパス・ライブラリ名・最終更新者・最終更新日時を確認してください。');
 if(!f.count)throw new Error('データ行がありません。');
 const name=decodeValue(f,0,col);
 if(!name.trim())throw new Error('ライブラリ名が空欄です。');
 for(let i=1;i<f.count;i++)if(decodeValue(f,i,col)!==name)throw new Error('1ファイルに複数のライブラリ名があります。Pythonでライブラリ別に分割してください。');
 f.library=name;
}
// 日本時間の日付を整数化する。時差が明示されていない時刻は日本時間とみなす。
// ISO 8601 (Z/±hh:mm)、yyyy/mm/dd、yyyy-mm-dd、日本語年月日、秒以下にも対応。
function dayKey(value){
 const v=String(value??'').trim();if(!v)return 0;
 const m=/^(\d{4})[-/年](\d{1,2})[-/月](\d{1,2})日?(?:[Tt\s]+(\d{1,2}):(\d{2})(?::(\d{2})(?:[.,]\d+)?)?\s*(Z|[+-]\d{2}:?\d{2})?)?$/i.exec(v);
 if(!m)return 0;
 const y=+m[1],mo=+m[2],d=+m[3],h=+(m[4]||0),mi=+(m[5]||0),sec=+(m[6]||0),tz=m[7];
 const leap=y%4===0&&(y%100!==0||y%400===0),days=[31,leap?29:28,31,30,31,30,31,31,30,31,30,31];
 if(y<1000||mo<1||mo>12||d<1||d>days[mo-1]||h>23||mi>59||sec>59)return 0;
 if(!tz)return y*10000+mo*100+d;
 let offset=0;
 if(tz.toUpperCase()!=='Z'){
  const off=tz.slice(1).replace(':',''),oh=+off.slice(0,2),om=+off.slice(2);
  if(oh>23||om>59)return 0;
  offset=(oh*60+om)*(tz[0]==='-'?-1:1);
 }
 const jst=new Date(Date.UTC(y,mo-1,d,h,mi,sec)+(540-offset)*60000);
 return jst.getUTCFullYear()*10000+(jst.getUTCMonth()+1)*100+jst.getUTCDate();
}
const terms=v=>normalize(v).trim().split(/\s+/).filter(Boolean);
const conditionIds=['keyword','editor','dateFrom','dateTo'];
function prepare(){
 resetResults();selectedFiles=files.filter(f=>checks.get(f.library)?.checked);searchable=selectedFiles;
 displayCols=unionCols(selectedFiles).filter(c=>!['取得元JSON','データ行番号'].includes(c.label));
 for(const f of files)if(!checks.get(f.library)?.checked)f.keys={};
 const count=selectedFiles.reduce((a,f)=>a+f.count,0),enabled=count>0;
 $('searchCount').textContent=fmt(count)+' 件';$('prepTime').textContent='—';
 for(const id of [...conditionIds,'search'])$(id).disabled=!enabled;
 $('searchNotice').textContent=enabled?'検索条件を入力してください。':'検索対象ライブラリを選択してください。';
}
function setup(){
 for(const f of files){if(!libraries.has(f.library))libraries.set(f.library,[]);libraries.get(f.library).push(f);}
 for(const [name,group] of libraries){
  const l=document.createElement('label'),c=document.createElement('input'),span=document.createElement('span'),small=document.createElement('small');
  c.type='checkbox';c.checked=true;checks.set(name,c);span.textContent=name;
  small.textContent=fmt(group.reduce((a,f)=>a+f.count,0))+' 件（'+fmt(group.length)+' ファイル）';
  span.appendChild(small);l.append(c,span);$('sources').appendChild(l);c.addEventListener('change',prepare);
 }
 $('searchPanel').hidden=false;prepare();
}
// 条件が指定された列のみ準備し、同じライブラリ内の再検索で再利用する。
function ensureKeys(f,cond){
 const k=f.keys;
 if(cond.path.length&&!k.path){
  const folderKeys=f.folders.map(normalize),names=new Array(f.count);
  for(let i=0;i<f.count;i++)names[i]=normalize(f.rows[i][f.target][1]);
  k.path={folderKeys,names};
 }
 if(cond.editor.length&&!k.editor){
  const col=f.editorCol;
  k.editor=f.dictCols.has(col)?{dictionary:true,values:f.dictCols.get(col).map(normalize)}:{dictionary:false,values:f.rows.map(r=>normalize(r[col]))};
 }
 if(cond.dateActive&&!k.dates){
  const col=f.dateCol,dict=f.dictCols.get(col),values=dict?dict.map(dayKey):null,dates=new Uint32Array(f.count);
  let invalid=0;
  for(let i=0;i<f.count;i++){const v=f.rows[i][col],day=values?values[v]:dayKey(v);dates[i]=day;if(!day)invalid++;}
  k.dates=dates;k.invalidDates=invalid;
 }
}
function findMatches(f,cond){
 const result=[],k=f.keys,path=k.path,editor=k.editor;
 const folderHits=cond.path.length?path.folderKeys.map(v=>cond.path.map(t=>v.includes(t))):null;
 const crosses=cond.path.map(t=>t.includes('/'));
 const editorHits=cond.editor.length&&editor.dictionary?editor.values.map(v=>cond.editor.every(t=>v.includes(t))):null;
 for(let i=0;i<f.count;i++){
  if(cond.dateActive){const d=k.dates[i];if(!d||d<cond.from||d>cond.to)continue;}
  if(cond.editor.length){if(editorHits?!editorHits[f.rows[i][f.editorCol]]:!cond.editor.every(t=>editor.values[i].includes(t)))continue;}
  if(cond.path.length){
   const id=f.rows[i][f.target][0],name=path.names[i],hits=folderHits[id];let ok=true,full;
   for(let j=0;j<cond.path.length;j++){
    const t=cond.path[j];if(hits[j]||name.includes(t))continue;
    if(crosses[j]){if(full===undefined)full=path.folderKeys[id]+name;if(full.includes(t))continue;}
    ok=false;break;
   }
   if(!ok)continue;
  }
  result.push(i);
 }
 return result;
}
function renderResults(){
 const start=performance.now(),body=$('searchBody'),header=$('searchHeader');body.replaceChildren();header.replaceChildren();
 for(const c of displayCols)cell(header,'th',c.label);cell(header,'th','保存先フォルダ');
 const from=page*pageSize,to=Math.min(from+pageSize,hitTotal),frag=document.createDocumentFragment();let base=0;
 for(const group of matchGroups){
  const end=base+group.rows.length;
  if(end>from&&base<to){const f=group.file;
   for(let i=Math.max(0,from-base);i<Math.min(group.rows.length,to-base);i++){
    const index=group.rows[i],row=decodeRow(f,index),tr=document.createElement('tr');
    for(const c of displayCols){const j=f.columnMap.get(c.key),v=j===undefined?'':row[j]??'';if(j===f.target){const td=cell(tr,'td','');td.className='path-cell';addLink(td,makeUrl(f,v),v);}else cell(tr,'td',v);}
    const folder=f.folders[f.rows[index][f.target][0]],td=cell(tr,'td',''),url=makeUrl(f,folder);addLink(td,url,url?'フォルダを開く':'—');
    frag.appendChild(tr);
   }
  }
  base=end;if(base>=to)break;
 }
 body.appendChild(frag);$('searchResults').hidden=hitTotal===0;$('pageInfo').textContent=hitTotal?fmt(from+1)+' ～ '+fmt(to)+' / '+fmt(hitTotal)+' 件':'';$('prev').disabled=page===0;$('next').disabled=to>=hitTotal;$('renderTime').textContent=ms(performance.now()-start);
}
function searchPaths(){
 if(!searchable.length)return;
 const rawFrom=$('dateFrom').value,rawTo=$('dateTo').value;
 const cond={path:terms($('keyword').value),editor:terms($('editor').value),dateActive:!!(rawFrom||rawTo),from:rawFrom?dayKey(rawFrom):0,to:rawTo?dayKey(rawTo):99991231};
 resetResults();$('prepTime').textContent='—';
 if($('dateFrom').validity.badInput||$('dateTo').validity.badInput||(rawFrom&&!cond.from)||(rawTo&&!cond.to)||cond.from>cond.to){$('searchNotice').textContent='最終更新日時の開始日・終了日を確認してください（開始日 ≦ 終了日）。';return;}
 if(!cond.path.length&&!cond.editor.length&&!cond.dateActive){$('searchNotice').textContent='ファイルパス・最終更新者・最終更新日時のいずれかを指定してください。';return;}
 const prep=performance.now();for(const f of searchable)ensureKeys(f,cond);$('prepTime').textContent=ms(performance.now()-prep);
 const start=performance.now();let checked=0,invalid=0;
 for(const f of searchable){const rows=findMatches(f,cond);matchGroups.push({file:f,rows});hitTotal+=rows.length;checked+=f.count;if(cond.dateActive)invalid+=f.keys.invalidDates;}
 $('searchTime').textContent=ms(performance.now()-start);$('hitCount').textContent=fmt(hitTotal)+' 件';
 const n=new Set(searchable.map(f=>f.library)).size;
 $('searchNotice').textContent=(hitTotal?'検索完了':'該当するデータはありません')+'（'+fmt(n)+' ライブラリ・全 '+fmt(checked)+' 行を照合）。'+(invalid?'\n最終更新日時が空欄または解析できない '+fmt(invalid)+' 行は期間検索の対象外です。':'');
 renderResults();
}
$('selectAll').addEventListener('click',()=>{for(const c of checks.values())c.checked=true;prepare();});$('selectNone').addEventListener('click',()=>{for(const c of checks.values())c.checked=false;prepare();});
$('search').addEventListener('click',searchPaths);
for(const id of conditionIds)$(id).addEventListener('keydown',e=>{if(e.key==='Enter'&&!e.isComposing&&e.keyCode!==229&&!$('search').disabled){e.preventDefault();searchPaths();}});
$('clear').addEventListener('click',()=>{for(const id of conditionIds)$(id).value='';resetResults();$('prepTime').textContent='—';$('searchNotice').textContent=searchable.length?'検索条件を入力してください。':'検索対象ライブラリを選択してください。';if(!$('keyword').disabled)$('keyword').focus();});
$('prev').addEventListener('click',()=>{if(page>0){page--;renderResults();}});$('next').addEventListener('click',()=>{if((page+1)*pageSize<hitTotal){page++;renderResults();}});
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
   const f={id,name,base:getBase(key),...parsed,columns,columnMap,keys:{}};
   classifyFile(f);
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
 log('ライブラリ数：'+fmt(libraries.size));log('画面初期設定（参考）：'+ms(setupTime));
}catch(e){status('err','設定または処理エラー',e.message);log('例外：'+e.message);}
})();
</script>
</body>
</html>
