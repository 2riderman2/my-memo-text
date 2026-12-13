<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>SharePoint ファイル横断検索</title>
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
<!-- 設定2：allowedHosts に実際のSharePointホスト名を指定（必須、https:// やパスは不要）。複数指定可。
     リンク生成。空文字なら各 spItemUrl のホストを使用します。
     pathEncoding は decoded（通常の日本語・空白を含むパス）または encoded（既にURLエンコード済みのパス）。 -->
<script type="application/json" id="link-settings">
{
  "allowedHosts": ["your-tenant.sharepoint.com"],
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
.search-actions{align-items:center}.search-counts{margin-left:auto;display:flex;align-items:baseline;justify-content:flex-end;gap:8px 24px;flex-wrap:wrap;font-size:13px;color:#526579;font-variant-numeric:tabular-nums}.search-counts strong{font-size:16px;color:#153c60;margin-left:6px;white-space:nowrap}.search-counts span{white-space:nowrap}@media(max-width:650px){.search-counts{flex:1 0 100%;justify-content:flex-end}}
#searchTable mark.search-hit{background:#ffe36b;color:#263238;font-weight:600;padding:0;border-radius:2px}#searchTable a mark.search-hit{text-decoration:underline;text-underline-offset:2px}

/* Ver.10: 操作性・一覧性 */
main{padding:20px 24px}.panel{padding:16px 20px;margin:12px 0;box-shadow:0 2px 7px #153c6009}h1{font-size:24px}button{padding:6px 13px}.topline,.sectionline,.resultbar{display:flex;align-items:center;justify-content:space-between;gap:10px;flex-wrap:wrap}.topline{margin-bottom:5px}.version{font-size:12px;color:#526579}.load-summary{display:flex;align-items:center;gap:8px;flex-wrap:wrap;font-size:13px;color:#526579;margin:6px 0 12px}.load-summary[data-state=ok]{color:#17603d}.load-summary[data-state=err]{color:#a12424}.load-summary[data-state=warn]{color:#805400}.load-summary button{margin-left:auto}.compact{font-size:13px;padding:4px 10px}.sectionline h2{margin:0}.source-list{margin:8px 0 14px;gap:6px}.source-list label{padding:5px 10px;min-width:0;align-items:center}.source-list input{margin:0}.source-list small{font-size:11px}.filters{display:grid;grid-template-columns:1fr;gap:10px;margin-top:12px}.choice-line{display:flex;align-items:center;gap:6px;flex-wrap:wrap}.choice-line .field-label{min-width:110px;font-size:14px}.choice-line button{font-size:13px;padding:5px 10px;background:white;color:#245780;border-color:#b7c6d5}.choice-line button[aria-pressed=true]{background:#245780;color:white;border-color:#245780}.date-range input{font:inherit;padding:5px 8px;border:1px solid #9cabbc;border-radius:5px}.date-range input:disabled{background:#f3f6fa;color:#526579}.date-range label{font-size:13px}.search-actions{border-top:1px solid #e1e8ef;padding-top:12px;margin-bottom:5px}.resultbar{border-top:1px solid #dce4ec;padding-top:10px;margin:10px 0 4px}.resultbar h2{margin:0}.result-controls{display:flex;gap:8px;align-items:center;flex-wrap:wrap}.result-controls select,.pager input{border:1px solid #a9bacb;border-radius:5px;background:white;padding:5px 8px;color:#24364a;font:inherit;font-size:13px}.pager{margin:8px 0;gap:5px}.pager button{font-size:13px;padding:4px 9px}.pager input{width:70px;text-align:center}.pager .range{margin-right:auto;font-size:13px;color:#526579}.result-scroll{max-height:65vh;min-height:100px;overflow:auto;border:1px solid #dce4ec;border-radius:6px}#searchTable{border-collapse:separate;border-spacing:0;width:100%;min-width:100%}#searchTable th,#searchTable td{border:0;border-bottom:1px solid #dce4ec;border-right:1px solid #e7edf3;padding:9px 10px;max-width:460px;min-width:110px;white-space:normal}#searchTable th{z-index:1;background:#eaf0f6;box-shadow:0 1px 0 #dce4ec}#searchTable tbody tr:nth-child(even){background:#f6f9fc}#searchTable tbody tr:hover{background:#e8f1fa}#searchTable td.path-cell{min-width:300px;max-width:680px;width:52%;white-space:normal}.file-line{display:flex;gap:9px;align-items:flex-start}.file-icon{flex:0 0 32px;height:32px;display:grid;place-items:center;border-radius:5px;background:#65758a;color:#fff;font-size:10px;font-weight:700}.file-text{min-width:0;flex:1;overflow-wrap:anywhere}.file-name{font-size:15px;font-weight:650}.folder-path{font-size:12px;color:#526579;margin-top:3px;overflow-wrap:anywhere;white-space:pre-wrap}.sort-head{font:inherit;font-weight:650;padding:0;color:#24364a;background:none;border:0;text-align:left}.sort-head:disabled{opacity:1;cursor:default}.column-control{position:relative}.column-control summary{font-size:13px;border:1px solid #a9bacb;border-radius:5px;padding:5px 8px;background:#fff}.column-options{position:absolute;right:0;z-index:4;background:white;border:1px solid #a9bacb;box-shadow:0 4px 16px #153c6020;border-radius:6px;padding:10px;min-width:190px;max-height:250px;overflow:auto}.column-options label{display:block;font-size:13px;white-space:nowrap}.copy-actions{display:flex;gap:5px;flex-wrap:wrap;margin-top:5px}.copy-actions button{padding:2px 6px;font-size:11px}.copy-panel{margin:8px 0;padding:10px;border:1px solid #a9bacb;background:#f6f9fc;border-radius:6px}.copy-panel textarea{display:block;width:100%;font:13px/1.4 monospace;margin:5px 0}.notice-stale{color:#805400}.search-help{font-size:13px;color:#526579;margin:5px 0}.search-notice{font-size:13px}.sort-notice{font-size:13px;color:#526579;margin:4px 0}.diagnostic-block{margin-top:12px;padding-top:12px}#searchPanel[aria-busy=true]{cursor:progress}@media(max-width:650px){main{padding:10px}.panel{padding:12px}.result-scroll{max-height:60vh}.choice-line .field-label{width:100%}.source-list{gap:5px}.resultbar{align-items:flex-start}.pager .range{width:100%}.load-summary button{margin-left:0}}
/* Ver.10: 収録データの最新更新日と取得状況 */
.header-meta{display:flex;align-items:baseline;justify-content:flex-end;gap:12px;flex-wrap:wrap;margin-left:auto}.latest-date{font-size:13px;color:#526579;font-variant-numeric:tabular-nums}.load-summary[data-state=info]{color:#245780}.file-info{color:#245780}#openHint{margin:3px 0 8px}#searchNotice{margin-bottom:3px}.info{color:#245780!important;border-color:#347ba8!important;background:#eff6fc!important}
/* Ver.10: 条件変更時は前回の結果を保持し、操作のみ停止する。 */
#searchResults.is-stale{opacity:.45;pointer-events:none;user-select:none;transition:opacity .12s ease}
#searchNotice.notice-stale{background:#fff7e5;border-left:3px solid #bc871f;padding:8px 10px;border-radius:3px;color:#805400}
.search-counts .previous-count{color:#805400}
@media(prefers-reduced-motion:reduce){#searchResults.is-stale{transition:none}}
/* Ver.10: 固定列と任意拡張子 */
.other-extensions{display:flex;align-items:center;gap:8px;flex-wrap:wrap;padding:0 0 0 116px}.other-extensions label{font-size:13px;font-weight:600}.other-extensions input{font:inherit;font-size:14px;padding:5px 8px;border:1px solid #9cabbc;border-radius:5px;min-width:180px;max-width:100%;color:#24364a}.other-extensions .muted{font-size:12px}#searchTable th.ext-col,#searchTable td.ext-col{min-width:70px;max-width:90px;width:75px}#searchTable th.size-col,#searchTable td.size-col{min-width:90px;max-width:120px;width:100px}#searchTable td.size-col{text-align:right;font-variant-numeric:tabular-nums}#searchTable td.path-cell{width:auto;min-width:300px;max-width:680px}.file-icon.mail-icon svg{width:22px;height:22px}@media(max-width:650px){.other-extensions{padding-left:0}}
</style>
</head>
<body>
<main>
<div class="topline"><h1>SharePoint ファイル横断検索</h1><div class="header-meta"><span id="latestDate" class="latest-date" hidden></span><span class="version">Ver.10</span></div></div>
<div id="loadSummary" class="load-summary" role="status"><span id="loadText">データを確認しています…</span><button id="refreshTop" class="secondary compact" type="button" disabled>データ再取得</button></div>
<section class="panel" id="searchPanel" aria-busy="false">
<div class="sectionline"><h2>検索条件</h2><div><button id="selectAll" type="button" class="secondary compact" disabled>すべて選択</button> <button id="selectNone" type="button" class="secondary compact" disabled>すべて解除</button></div></div>
<span class="field-label">検索対象ライブラリ</span><div id="sources" class="source-list"></div>
<div class="search-fields">
<label class="keyword">ファイル名・フォルダ名<input id="keyword" type="search" placeholder="例：会計 令和８年度 -旧版" disabled></label>
<label class="keyword editor-field">最終更新者<input id="editor" type="search" placeholder="例：山田 -太郎" disabled></label>
</div>
<p class="search-help">空白区切りでAND検索。除外するキーワードの先頭に「-」を付けてください（例：会計 -旧版）。</p>
<div class="filters">
<div class="choice-line" id="periodChoices"><span class="field-label">最終更新日時</span><button type="button" data-period="all" aria-pressed="true" disabled>指定なし</button><button type="button" data-period="current" aria-pressed="false" disabled>今事務年度</button><button type="button" data-period="previous" aria-pressed="false" disabled>前事務年度</button><button type="button" data-period="older" aria-pressed="false" disabled>前々事務年度</button><button type="button" data-period="custom" aria-pressed="false" disabled>期間指定</button></div>
<div class="date-range" id="dateRange" hidden><label>開始日 <input id="dateFrom" type="date" disabled></label><span>～</span><label>終了日 <input id="dateTo" type="date" disabled></label><span class="muted">日本時間・両端を含む（事務年度：7/1～翌6/30）</span></div>
<div class="choice-line" id="typeChoices"><span class="field-label">ファイル形式</span><button type="button" data-type="all" aria-pressed="true" disabled>すべて</button><button type="button" data-type="Excel" aria-pressed="false" disabled>Excel</button><button type="button" data-type="Word" aria-pressed="false" disabled>Word</button><button type="button" data-type="PowerPoint" aria-pressed="false" disabled>PowerPoint</button><button type="button" data-type="PDF" aria-pressed="false" disabled>PDF</button><button type="button" data-type="メール" aria-pressed="false" disabled>メール</button><button type="button" data-type="画像" aria-pressed="false" disabled>画像</button><button type="button" data-type="その他" aria-pressed="false" disabled>その他</button></div>
<div id="otherExtensionsRow" class="other-extensions" hidden><label for="otherExtensions">拡張子を指定</label><input id="otherExtensions" type="search" placeholder="例：csv txt zip html" disabled><span class="muted">空白区切りでOR検索（完全一致・先頭の . は省略可）。空欄ならその他の形式すべて。</span></div></div>
<div class="actions search-actions"><button id="search" type="button" disabled>検索する</button><button id="clear" type="button" class="secondary" disabled>クリア</button><div class="search-counts" role="status" aria-live="polite"><span>検索対象行数<strong id="searchCount">—</strong></span><span><span id="hitLabel">該当件数</span><strong id="hitCount">—</strong></span></div></div>
<p id="searchNotice" class="search-notice" role="status">データを確認しています…</p>
<p id="openHint" class="muted" hidden>ファイル名をクリックして開きます。別タブで開く場合は右クリックから「新しいタブでリンクを開く」を選択してください。</p>
<div id="searchResults" hidden>
<div class="resultbar"><h2 id="resultTitle">検索結果</h2><div class="result-controls"><label>並べ替え <select id="sortSelect" disabled></select></label><label>表示 <select id="pageSize"><option value="25">25件</option><option value="50">50件</option><option value="100" selected>100件</option></select></label><details class="column-control" id="columnControl"><summary>表示列</summary><div class="column-options" id="columnOptions"></div></details></div></div>
<p id="sortNotice" class="sort-notice" role="status" hidden></p>
<div class="pager" id="pagerTop"></div>
<div class="result-scroll" id="resultScroll"><table id="searchTable"><thead><tr id="searchHeader"></tr></thead><tbody id="searchBody"></tbody></table></div>
<div class="pager" id="pagerBottom"></div>
<div id="copyPanel" class="copy-panel" hidden><label for="copyValue">コピー用文字列（Ctrl+C でコピーできます）</label><textarea id="copyValue" rows="2" readonly></textarea><button id="copyClose" type="button" class="secondary compact">閉じる</button></div><p id="copyStatus" class="muted" role="status"></p>
</div>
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
<div class="diagnostic-block"><h2>詳細ログ</h2><pre id="diagnostics">—</pre><p class="muted">外部通信・書き込み・IndexedDBへの保存は行いません。リンクには新しいタブの指定を設定していますが、SharePoint側の制御により同じタブで開く場合があります。診断情報には取得先の名称を表示します。</p></div></details></section>
</main>
<script>
(function(){
'use strict';
// 設定3：並べ替え上限（検索結果の全件数で判定）
const MAX_SORT_COUNT=5000;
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
 // 既存の行検証に最新更新日の集計を組み込む。追加の走査・配列生成なし。
 const dateCol=headers.indexOf('最終更新日時'),dateDict=dictCols.get(dateCol);let latestDay=0;
 for(let i=0;i<rows.length;i++){
  const row=rows[i];
  if(!Array.isArray(row)||row.length!==headers.length)throw new Error('列数不一致：データ行 '+(i+1));
  for(let j=0;j<headers.length;j++){
   const v=row[j];
   const valid=j===target?Array.isArray(v)&&v.length===2&&validId(v[0],folders)&&typeof v[1]==='string'&&!v[1].includes('/'):
    dictCols.has(j)?validId(v,dictCols.get(j)):typeof v==='string';
   if(!valid)throw new Error('値または辞書IDが不正：データ行 '+(i+1)+'、列 '+headers[j]);
  }
  if(dateCol>=0&&dateCol!==target){const value=dateDict?dateDict[row[dateCol]]:row[dateCol];latestDay=advanceLatestDay(value,latestDay);}
 }
 return {headers,target,folders,dictCols,rows,count:rows.length,latestDay};
}
function decodeValue(f,i,j){
 const v=f.rows[i][j];
 if(j===f.target)return f.folders[v[0]]+v[1];
 return f.dictCols.has(j)?f.dictCols.get(j)[v]:v;
}
function decodeRow(f,i){return f.headers.map((_,j)=>decodeValue(f,i,j));}
// URLは100件の表示時のみ組み立てる。相対パスを同一ホスト内に限定する。
let linkSettings,allowedHosts=new Set();
function checkedUrl(value){
 const u=new URL(value);
 if(u.protocol!=='https:'||u.username||u.password||u.port||!allowedHosts.has(u.hostname.toLowerCase()))throw new Error('許可されていないSharePointホストです。allowedHosts を確認してください。');
 return u;
}
function getBase(key){
 checkedUrl(key);
 const u=checkedUrl(linkSettings.sharepointBaseUrl||key);
 if(u.protocol!=='https:'||u.username||u.password)throw new Error('リンク用のSharePoint URLはHTTPSのホストを指定してください。');
 if(linkSettings.sharepointBaseUrl&&(u.pathname!=='/'||u.search||u.hash))throw new Error('sharepointBaseUrl はホスト名まで指定してください。');
 return u.origin;
}
function makeUrl(f,path){
 if(!path.startsWith('/')||path.startsWith('//'))return '';
 try{
  const parts=path.split('/').map(p=>linkSettings.pathEncoding==='encoded'?decodeURIComponent(p):p);
  if(parts.some(p=>p==='.'||p==='..'||p.includes('\\')||p.includes('/')||/[\u0000-\u001f\u007f]/.test(p)))return '';
  return checkedUrl(f.base+parts.map(encodeURIComponent).join('/')).href;
 }catch(e){return '';}
}
// 表示対象の行だけ強調する。検索時のNFKC・小文字化と同じ条件で照合し、
// 元の表記（全角・半角など）を変えずに、対応する文字範囲をマークする。
const graphemes=typeof Intl.Segmenter==='function'?new Intl.Segmenter('ja',{granularity:'grapheme'}):null;
function highlightRanges(value,words){
 if(!value||!words.length)return [];
 const normalized=normalize(value),hits=[];
 for(const word of new Set(words)){
  if(!word)continue;
  for(let pos=normalized.indexOf(word);pos!==-1;pos=normalized.indexOf(word,pos+1))hits.push([pos,pos+word.length]);
 }
 if(!hits.length)return [];
 const pieces=graphemes?graphemes.segment(value):Array.from(value.matchAll(/[^\p{M}][\p{M}ﾞﾟ]*|[\p{M}]/gu),m=>({segment:m[0],index:m.index}));
 const starts=[],ends=[];
 for(const {segment,index} of pieces){
  const length=normalize(segment).length;
  for(let j=0;j<length;j++){starts.push(index);ends.push(index+segment.length);}
 }
 // 特殊なUnicode文字の組合せで対応関係が取れないときは誤強調を避ける。
 if(starts.length!==normalized.length)return [];
 const ranges=hits.map(([a,b])=>[starts[a],ends[b-1]]).sort((a,b)=>a[0]-b[0]||a[1]-b[1]);
 const merged=[];
 for(const r of ranges){const last=merged[merged.length-1];if(last&&r[0]<=last[1])last[1]=Math.max(last[1],r[1]);else merged.push(r);}
 return merged;
}
function setHighlightedText(el,value,words=[]){
 const text=String(value??'');
 const ranges=highlightRanges(text,words);
 if(!ranges.length){el.textContent=text;return;}
 let pos=0;
 for(const [start,end] of ranges){
  if(start>pos)el.appendChild(document.createTextNode(text.slice(pos,start)));
  const mark=document.createElement('mark');mark.className='search-hit';mark.textContent=text.slice(start,end);el.appendChild(mark);pos=end;
 }
 if(pos<text.length)el.appendChild(document.createTextNode(text.slice(pos)));
}
function addLink(td,href,label,words=[]){
 if(!href){setHighlightedText(td,label,words);return;}
 const a=document.createElement('a');a.href=href;a.target='_blank';a.rel='noopener noreferrer';a.title='新しいタブで開く場合は右クリックから「新しいタブでリンクを開く」を選択';setHighlightedText(a,label,words);td.appendChild(a);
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
const files=[],checks=new Map(),libraries=new Map();
let pageSize=100,sortedRefs=null,sortMode='date-desc',hiddenColumns=new Set(),busy=false,searched=false,partialLoad=false,periodMode='all',selectedTypes=new Set();
const sortFields=[['date','最終更新日時'],['name','ファイル名'],['path','ファイルパス'],['library','ライブラリ名'],['editor','最終更新者'],['extension','拡張子'],['size','サイズ_MiB']];
const collator=new Intl.Collator('ja',{numeric:true,sensitivity:'base'});
for(const [key,label] of sortFields)for(const dir of ['asc','desc']){const option=document.createElement('option');option.value=key+'-'+dir;option.textContent=label+'（'+(key==='date'?(dir==='asc'?'古い順':'新しい順'):(dir==='asc'?'昇順':'降順'))+'）';$('sortSelect').append(option);}
{const opt=document.createElement('option');opt.value='none';opt.textContent='並べ替えなし（元の順序）';$('sortSelect').append(opt);$('sortSelect').value=sortMode;}
const fileTypes={Excel:{ext:'xls xlsx xlsm xlsb xlt xltx xltm xla xlam',icon:'X',color:'#217346'},Word:{ext:'doc docx docm dot dotx dotm rtf',icon:'W',color:'#2859a5'},PowerPoint:{ext:'ppt pptx pptm pps ppsx ppsm pot potx potm',icon:'P',color:'#b7472a'},PDF:{ext:'pdf',icon:'PDF',color:'#b83232'},'メール':{ext:'msg',icon:'M',color:'#0078d4'},'画像':{ext:'png jpg jpeg gif bmp tif tiff webp svg heic ico',icon:'IMG',color:'#79579e'},'その他':{ext:'',icon:'FILE',color:'#65758a'}};
const extMap=new Map();for(const [type,info] of Object.entries(fileTypes))for(const ext of info.ext.split(' ').filter(Boolean))extMap.set(ext,type);
function extensionKey(value){return normalize(value).trim().replace(/^\./,'');}
function fileExtension(name){const i=name.lastIndexOf('.');return i<0?'':extensionKey(name.slice(i+1));}
function fileType(name){return extMap.get(fileExtension(name))||'その他';}
function customExtensions(){return [...new Set(normalize($('otherExtensions').value).trim().split(/\s+/).map(extensionKey).filter(Boolean))].sort();}
function matchesFileType(name,cond){const ext=fileExtension(name),type=extMap.get(ext)||'その他';
 // 入力がある「その他」は任意の拡張子を完全一致で指定できる。
 if(type!=='その他'&&cond.types.has(type))return true;
 return cond.types.has('その他')&&(cond.extensions.size?cond.extensions.has(ext):type==='その他');
}
let selectedFiles=[],searchable=[],displayCols=[],matchGroups=[],hitTotal=0,page=0;
let highlightTerms={path:[],editor:[]};
let lastSignature=null,lastNotice='',stale=false,copyEpoch=0;
const disabledBefore=new Map(),hrefBefore=new Map();
function cell(tr,tag,text){const el=document.createElement(tag);el.textContent=String(text??'');if(tag==='th')el.scope='col';tr.appendChild(el);return el;}
function fileRow(name,state,count='—',cols='—',size='—',elapsed='—',note='',cls=''){const tr=document.createElement('tr');[name,state,count,cols,size,elapsed,note].forEach((v,i)=>{const td=cell(tr,'td',v);if(i===1)td.className=cls;});$('fileBody').appendChild(tr);}
function resetResults(){setStale(false);lastSignature=null;lastNotice='';copyEpoch++;$('openHint').hidden=true;searched=false;sortedRefs=null;$('copyPanel').hidden=true;$('copyStatus').textContent='';$('sortSelect').disabled=true;highlightTerms={path:[],editor:[]};matchGroups=[];hitTotal=0;page=0;$('searchResults').hidden=true;$('searchBody').replaceChildren();$('searchHeader').replaceChildren();$('hitCount').textContent='—';}
// Python側のライブラリ名列からグループ化する。ファイル名には依存しない。
const LIBRARY_COL='ライブラリ名', PATH_COL='ファイルパス', EDITOR_COL='最終更新者', DATE_COL='最終更新日時', EXT_COL='拡張子', SIZE_COL='サイズ_MiB';
const RESULT_COLUMNS=[LIBRARY_COL,PATH_COL,EXT_COL,SIZE_COL,DATE_COL,EDITOR_COL];
function classifyFile(f){
 const col=f.headers.indexOf(LIBRARY_COL);
 f.editorCol=f.headers.indexOf(EDITOR_COL);f.dateCol=f.headers.indexOf(DATE_COL);
 if(f.headers[f.target]!==PATH_COL||col<0||f.editorCol<0||f.dateCol<0)throw new Error('必要な列がありません。ファイルパス・ライブラリ名・最終更新者・最終更新日時を確認してください。');
 if(!f.count)throw new Error('データ行がありません。');
 const name=decodeValue(f,0,col);
 if(!name.trim())throw new Error('ライブラリ名が空欄です。');
 for(let i=1;i<f.count;i++)if(decodeValue(f,i,col)!==name)throw new Error('1ファイルに複数のライブラリ名があります。Pythonでライブラリ別に分割してください。');
 f.library=name;f.extCol=f.headers.indexOf(EXT_COL);f.sizeCol=f.headers.indexOf(SIZE_COL);
}
function rowExtension(f,i){const raw=f.extCol<0?'':decodeValue(f,i,f.extCol);return raw.trim()?raw:fileExtension(f.rows[i][f.target][1]);}
function rowSize(f,i){return f.sizeCol<0?'':decodeValue(f,i,f.sizeCol);}
function numericSize(f,i){const raw=normalize(rowSize(f,i)).trim();if(!/^(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?(?:\s*mib)?$/.test(raw))return null;const n=Number(raw.replace(/,/g,'').replace(/\s*mib$/,''));return Number.isFinite(n)?n:null;

}
// 日本時間の日付を整数化する。時差が明示されていない時刻は日本時間とみなす。
// ISO 8601 (Z/±hh:mm)、yyyy/mm/dd、yyyy-mm-dd、日本語年月日、秒以下にも対応。
function dateParts(value,dayOnly=false){
 const v=String(value??'').trim();if(!v)return 0;
 const m=/^(\d{4})[-/年](\d{1,2})[-/月](\d{1,2})日?(?:[Tt\s]+(\d{1,2}):(\d{2})(?::(\d{2})(?:[.,]\d+)?)?\s*(Z|[+-]\d{2}:?\d{2})?)?$/i.exec(v);
 if(!m)return 0;
 const y=+m[1],mo=+m[2],d=+m[3],h=+(m[4]||0),mi=+(m[5]||0),sec=+(m[6]||0),tz=m[7];
 const leap=y%4===0&&(y%100!==0||y%400===0),days=[31,leap?29:28,31,30,31,30,31,31,30,31,30,31];
 if(y<1000||mo<1||mo>12||d<1||d>days[mo-1]||h>23||mi>59||sec>59)return 0;
 if(dayOnly&&!tz)return y*10000+mo*100+d;
 let offset=tz?0:540;
 if(tz&&tz.toUpperCase()!=='Z'){
  const off=tz.slice(1).replace(':',''),oh=+off.slice(0,2),om=+off.slice(2);
  if(oh>23||om>59)return 0;
  offset=(oh*60+om)*(tz[0]==='-'?-1:1);
 }
 const frac=Number(/[:][0-9]{2}[.,](\d+)/.exec(v)?.[1]?.slice(0,3).padEnd(3,'0')||0);
 const time=Date.UTC(y,mo-1,d,h,mi,sec,frac)-offset*60000;
 const jst=new Date(time+540*60000);
 const day=jst.getUTCFullYear()*10000+(jst.getUTCMonth()+1)*100+jst.getUTCDate();
 return dayOnly?day:{time,day};
}
function dayKey(value){return dateParts(value,true)||0;}
// 固定桁の日本時間表記は、日付候補が最大値を超える場合だけ詳細解析する。
// ISO時差付き・可変桁・その他の表記は既存の日付解析で日本時間へ変換する。
const localFixedDate=/^(?:\d{4}\/\d{2}\/\d{2}|\d{4}-\d{2}-\d{2})(?:[ T]\d{2}:\d{2}(?::\d{2}(?:[.,]\d+)?)?)?$/;
function advanceLatestDay(value,max){
 if(!value)return max;
 if(localFixedDate.test(value)){
  const candidate=+value.slice(0,4)*10000+ +value.slice(5,7)*100+ +value.slice(8,10);
  if(candidate<=max)return max;
 }
 return Math.max(max,dayKey(value));
}
function showLatestDate(day){const el=$('latestDate');el.hidden=!day;const v=String(day);el.textContent=day?'収録データの最新更新日：'+v.slice(0,4)+'/'+v.slice(4,6)+'/'+v.slice(6,8):'';}
function timeKey(value){return dateParts(value)?.time??null;}
// 半角・全角ハイフンをNFKCで統一。単独の「-」は無視する。
// 通常語を先に判定し、該当行だけ除外語を判定する。
function terms(v){
 const include=[],exclude=[];
 for(const word of normalize(v).trim().split(/\s+/)){
  if(!word||word==='-')continue;
  if(word.startsWith('-'))exclude.push({text:word.slice(1),exclude:true});
  else include.push({text:word,exclude:false});
 }
 return include.concat(exclude);
}
function matchesTerms(value,words){return words.every(t=>value.includes(t.text)!==t.exclude);}
const conditionIds=['keyword','editor','dateFrom','dateTo','otherExtensions'];
const periodButtons=[...document.querySelectorAll('[data-period]')],typeButtons=[...document.querySelectorAll('[data-type]')];
function setPeriod(mode){
 periodMode=mode;const now=new Date(Date.now()+9*3600000),year=now.getUTCFullYear()-(now.getUTCMonth()<6?1:0);
 if(mode==='all'){ $('dateFrom').value='';$('dateTo').value=''; }
 else if(mode!=='custom'){const y=year-({current:0,previous:1,older:2}[mode]);$('dateFrom').value=y+'-07-01';$('dateTo').value=(y+1)+'-06-30';}
 $('dateRange').hidden=mode==='all';for(const b of periodButtons)b.setAttribute('aria-pressed',String(b.dataset.period===mode));
 updateEnabled();
}
function updateEnabled(){const enabled=searchable.length>0&&!busy;for(const id of ['keyword','editor','search'])$(id).disabled=!enabled;for(const id of ['dateFrom','dateTo'])$(id).disabled=!enabled||periodMode!=='custom';$('otherExtensions').disabled=!enabled||!selectedTypes.has('その他');for(const b of [...periodButtons,...typeButtons])b.disabled=!enabled;for(const c of checks.values())c.disabled=busy;for(const id of ['selectAll','selectNone','clear'])$(id).disabled=busy||!files.length;}
// 比較対象は入力条件だけ。データ行・検索結果を再走査しない。
function conditionSignature(){return JSON.stringify([
 ...conditionIds.filter(id=>id!=='otherExtensions').map(id=>[$(id).value,$(id).validity.badInput]),periodMode,selectedTypes.has('その他')?customExtensions():[],
 [...selectedTypes].sort(),[...checks].filter(([,c])=>c.checked).map(([name])=>name)
]);}
function setStale(value){
 if(stale!==value){
  stale=value;const results=$('searchResults');results.classList.toggle('is-stale',value);results.inert=value;
  if(value){
   copyEpoch++;$('copyPanel').hidden=true;$('copyStatus').textContent='';$('copyValue').value='';$('columnControl').open=false;
   // inert に加えてリンク先を外し、右クリック・別タブ操作も停止する。
   for(const a of results.querySelectorAll('a[href]')){hrefBefore.set(a,a.getAttribute('href'));a.removeAttribute('href');}
   for(const el of results.querySelectorAll('button,input,select,textarea')){disabledBefore.set(el,el.disabled);el.disabled=true;}
  }else{
   for(const [el,wasDisabled] of disabledBefore)el.disabled=wasDisabled;disabledBefore.clear();
   for(const [a,href] of hrefBefore)a.setAttribute('href',href);hrefBefore.clear();
  }
 }
 $('search').textContent=value?'再検索する':'検索する';
 $('hitLabel').textContent=value?'前回の該当件数':'該当件数';$('hitLabel').classList.toggle('previous-count',value);
 $('resultTitle').textContent=value?'検索結果（前回）':'検索結果';
}
function invalidate(){
 if(!searched||busy)return;
 const changed=conditionSignature()!==lastSignature;setStale(changed);
 $('searchNotice').className='search-notice'+(changed?' notice-stale':'');
 $('searchNotice').textContent=changed?'検索条件が変更されました。現在は前回の検索結果を表示しています。'+(searchable.length?'再検索してください。':'検索対象ライブラリを選択して再検索してください。'):lastNotice;
 $('openHint').hidden=changed||hitTotal===0;
}
function updateTypes(){for(const b of typeButtons)b.setAttribute('aria-pressed',String(b.dataset.type==='all'?!selectedTypes.size:selectedTypes.has(b.dataset.type)));$('otherExtensionsRow').hidden=!selectedTypes.has('その他');updateEnabled();}
function buildColumnOptions(){const el=$('columnOptions');el.replaceChildren();for(const c of displayCols){if(c.label===PATH_COL)continue;const l=document.createElement('label'),input=document.createElement('input');input.type='checkbox';input.checked=!hiddenColumns.has(c.key);input.addEventListener('change',()=>{if(input.checked)hiddenColumns.delete(c.key);else hiddenColumns.add(c.key);if(searched&&hitTotal&&!stale&&!busy)renderResults();});l.append(input,document.createTextNode(' '+c.label));el.append(l);}}

function syncDisplayColumns(){displayCols=columnDefs(RESULT_COLUMNS,RESULT_COLUMNS.length);buildColumnOptions();}
function prepare(){
 selectedFiles=files.filter(f=>checks.get(f.library)?.checked);searchable=selectedFiles;
 for(const f of files)if(!checks.get(f.library)?.checked)f.keys={};
 const count=selectedFiles.reduce((a,f)=>a+f.count,0),enabled=count>0;
 $('searchCount').textContent=fmt(count)+' 件';
 updateEnabled();
 if(searched){invalidate();return;}
 syncDisplayColumns();$('searchNotice').className='search-notice';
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
 const folderHits=cond.path.length?path.folderKeys.map(v=>cond.path.map(t=>v.includes(t.text))):null;
 const crosses=cond.path.map(t=>t.text.includes('/'));
 const editorHits=cond.editor.length&&editor.dictionary?editor.values.map(v=>matchesTerms(v,cond.editor)):null;
 for(let i=0;i<f.count;i++){
  if(cond.types.size&&!matchesFileType(f.rows[i][f.target][1],cond))continue;
  if(cond.dateActive){const d=k.dates[i];if(!d||d<cond.from||d>cond.to)continue;}
  if(cond.editor.length){if(editorHits?!editorHits[f.rows[i][f.editorCol]]:!matchesTerms(editor.values[i],cond.editor))continue;}
  if(cond.path.length){
   const id=f.rows[i][f.target][0],name=path.names[i],hits=folderHits[id];let ok=true,full;
   for(let j=0;j<cond.path.length;j++){
    const t=cond.path[j];let found=hits[j]||name.includes(t.text);
    // フォルダ末尾とファイル名をまたぐ一致も、通常語・除外語ともに判定。
    if(!found&&crosses[j]){if(full===undefined)full=path.folderKeys[id]+name;found=full.includes(t.text);}
    if(found===t.exclude){ok=false;break;}
   }
   if(!ok)continue;
  }
  result.push(i);
 }
 return result;
}
function canSort(){return hitTotal>=2&&hitTotal<=MAX_SORT_COUNT;}
function sortResults(){
 sortedRefs=null;if(!canSort()||sortMode==='none')return;
 const [field,dir]=sortMode.split('-'),sign=dir==='asc'?1:-1,refs=[];
 for(const group of matchGroups)for(const index of group.rows){const f=group.file,p=f.rows[index][f.target];let key;
  if(field==='date')key=timeKey(decodeValue(f,index,f.dateCol));else if(field==='name')key=normalize(p[1]);else if(field==='path')key=normalize(f.folders[p[0]]+p[1]);else if(field==='library')key=normalize(f.library);else if(field==='extension')key=extensionKey(rowExtension(f,index));else if(field==='size')key=numericSize(f,index);else key=normalize(decodeValue(f,index,f.editorCol));
  refs.push({f,index,key,order:refs.length});}
 refs.sort((a,b)=>{if(a.key===null||b.key===null)return a.key===b.key?a.order-b.order:a.key===null?1:-1;const cmp=field==='date'||field==='size'?a.key-b.key:collator.compare(a.key,b.key);return sign*cmp||a.order-b.order;});sortedRefs=refs;
}
function updateSortUI(){ $('sortSelect').disabled=!canSort();$('sortSelect').value=canSort()?sortMode:'none';$('sortNotice').hidden=hitTotal<=MAX_SORT_COUNT;$('sortNotice').textContent=hitTotal>MAX_SORT_COUNT?'検索結果が多いため、並べ替えできません。検索条件を追加して '+fmt(MAX_SORT_COUNT)+' 件以下に絞り込んでください（元のデータ順で表示）。':''; }
function applySort(mode){if(!canSort()||busy||stale)return;sortMode=mode;sortResults();page=0;renderResults(true);}
function sortHeader(tr,label,field){const th=cell(tr,'th','');if(!field){th.textContent=label;return th;}const b=document.createElement('button');b.type='button';b.className='sort-head';const active=canSort()&&sortMode.startsWith(field+'-');b.textContent=label+(active?(sortMode.endsWith('-asc')?' ▲':' ▼'):canSort()?' ↕':'');b.disabled=!canSort();if(active)th.setAttribute('aria-sort',sortMode.endsWith('-asc')?'ascending':'descending');b.addEventListener('click',()=>applySort(field+'-'+(active&&sortMode.endsWith('-asc')?'desc':'asc')));th.append(b);return th;}
function paintSlice(el,text,ranges,offset){let pos=0;for(const [a,b] of ranges){const x=Math.max(0,a-offset),y=Math.min(text.length,b-offset);if(y<=x)continue;if(x>pos)el.append(document.createTextNode(text.slice(pos,x)));const m=document.createElement('mark');m.className='search-hit';m.textContent=text.slice(x,y);el.append(m);pos=y;}if(pos<text.length)el.append(document.createTextNode(text.slice(pos)));}
function pathCell(tr,f,index){const [id,name]=f.rows[index][f.target],folder=f.folders[id],full=folder+name,td=cell(tr,'td','');td.className='path-cell';const line=document.createElement('div');line.className='file-line';const icon=document.createElement('span'),info=fileTypes[fileType(name)];icon.className='file-icon';icon.textContent=info.icon;if(fileType(name)==='メール'){icon.classList.add('mail-icon');icon.textContent='';const svg=document.createElementNS('http://www.w3.org/2000/svg','svg');svg.setAttribute('viewBox','0 0 24 24');svg.setAttribute('fill','none');svg.setAttribute('stroke','white');svg.setAttribute('stroke-width','1.8');svg.setAttribute('stroke-linejoin','round');const rect=document.createElementNS(svg.namespaceURI,'rect');rect.setAttribute('x','3');rect.setAttribute('y','5');rect.setAttribute('width','18');rect.setAttribute('height','14');rect.setAttribute('rx','2');const path=document.createElementNS(svg.namespaceURI,'path');path.setAttribute('d','M3 7l9 6 9-6');svg.append(rect,path);icon.append(svg);}icon.style.background=info.color;icon.setAttribute('aria-hidden','true');const wrap=document.createElement('div');wrap.className='file-text';const href=makeUrl(f,full),label=document.createElement(href?'a':'span');label.className='file-name';if(href){label.href=href;label.target='_blank';label.rel='noopener noreferrer';}label.title=full;const ranges=highlightRanges(full,highlightTerms.path);paintSlice(label,name,ranges,folder.length);const sub=document.createElement('div');sub.className='folder-path';paintSlice(sub,folder,ranges,0);wrap.append(label,sub);line.append(icon,wrap);td.append(line);}
async function copyValue(value){if(!value||stale||busy)return;const epoch=++copyEpoch;$('copyStatus').textContent='';$('copyPanel').hidden=true;try{if(!navigator.clipboard?.writeText)throw new Error('clipboard unavailable');await navigator.clipboard.writeText(value);if(epoch!==copyEpoch)return;$('copyStatus').textContent='コピーしました。';}catch(e){if(epoch!==copyEpoch)return;$('copyPanel').hidden=false;$('copyValue').value=value;$('copyValue').focus();$('copyValue').select();$('copyStatus').textContent='自動コピーできないため、選択した文字列を Ctrl+C でコピーしてください。';}}
function addCopyButton(el,label,value){const b=document.createElement('button');b.type='button';b.className='secondary';b.textContent=label;b.disabled=!value;b.addEventListener('click',()=>copyValue(value));el.append(b);}
function renderRow(f,index,frag){const tr=document.createElement('tr');for(const c of displayCols){if(hiddenColumns.has(c.key)&&c.label!==PATH_COL)continue;const j=f.columnMap.get(c.key);if(j===f.target){pathCell(tr,f,index);continue;}const v=c.label===EXT_COL?rowExtension(f,index):c.label===SIZE_COL?rowSize(f,index):j===undefined?'':decodeValue(f,index,j);const td=cell(tr,'td','');if(c.label===EXT_COL)td.className='ext-col';if(c.label===SIZE_COL)td.className='size-col';if(j===f.editorCol)setHighlightedText(td,v,highlightTerms.editor);else td.textContent=v;}
 const folder=f.folders[f.rows[index][f.target][0]],full=decodeValue(f,index,f.target),td=cell(tr,'td',''),url=makeUrl(f,folder);addLink(td,url,url?'フォルダを開く':'—');const actions=document.createElement('div');actions.className='copy-actions';addCopyButton(actions,'パスコピー',full);addCopyButton(actions,'URLコピー',makeUrl(f,full));td.append(actions);frag.append(tr);}
function renderPager(id,from,to){const el=$(id),pages=Math.max(1,Math.ceil(hitTotal/pageSize));el.replaceChildren();const range=document.createElement('span');range.className='range';range.textContent=fmt(from+1)+'～'+fmt(to)+' / '+fmt(hitTotal)+' 件';el.append(range);
 function go(p){if(stale||busy)return;page=Math.max(0,Math.min(p,pages-1));renderResults(true);}
 function btn(label,p,disabled,title){const b=document.createElement('button');b.type='button';b.className='secondary';b.textContent=label;b.title=title;b.setAttribute('aria-label',title);b.disabled=disabled;b.addEventListener('click',()=>go(p));el.append(b);}
 btn('«',0,page===0,'先頭ページ');btn('‹',page-1,page===0,'前のページ');const input=document.createElement('input');input.type='number';input.min='1';input.max=String(pages);input.step='1';input.value=String(page+1);input.setAttribute('aria-label','移動先ページ');const jump=()=>{const n=Number(input.value);if(Number.isInteger(n)&&n>=1&&n<=pages)go(n-1);else input.value=String(page+1);};input.addEventListener('keydown',e=>{if(e.key==='Enter'){e.preventDefault();jump();}});const label=document.createElement('span');label.textContent='/ '+fmt(pages);el.append(input,label);const move=document.createElement('button');move.type='button';move.className='secondary';move.textContent='移動';move.addEventListener('click',jump);el.append(move);btn('›',page+1,page>=pages-1,'次のページ');btn('»',pages-1,page>=pages-1,'末尾ページ');}
function renderResults(scrollTop=false){
 const body=$('searchBody'),header=$('searchHeader');body.replaceChildren();header.replaceChildren();updateSortUI();
 $('copyPanel').hidden=true;$('copyStatus').textContent='';$('searchResults').hidden=hitTotal===0;if(!hitTotal)return;
 for(const c of displayCols){if(hiddenColumns.has(c.key)&&c.label!==PATH_COL)continue;if(c.label===PATH_COL){const th=sortHeader(header,'ファイル名','name');const sep=document.createElement('span');sep.textContent=' / ';th.append(sep);const b=document.createElement('button');b.type='button';b.className='sort-head';const active=canSort()&&sortMode.startsWith('path-');b.textContent='ファイルパス'+(active?(sortMode.endsWith('-asc')?' ▲':' ▼'):canSort()?' ↕':'');b.disabled=!canSort();b.addEventListener('click',()=>applySort('path-'+(active&&sortMode.endsWith('-asc')?'desc':'asc')));th.append(b);if(active)th.setAttribute('aria-sort',sortMode.endsWith('-asc')?'ascending':'descending');}else {const th=sortHeader(header,c.label,({[LIBRARY_COL]:'library',[EDITOR_COL]:'editor',[DATE_COL]:'date',[EXT_COL]:'extension',[SIZE_COL]:'size'})[c.label]);if(c.label===EXT_COL)th.className='ext-col';if(c.label===SIZE_COL)th.className='size-col';}}cell(header,'th','保存先フォルダ');
 const from=page*pageSize,to=Math.min(from+pageSize,hitTotal),frag=document.createDocumentFragment();
 if(sortedRefs){for(let i=from;i<to;i++)renderRow(sortedRefs[i].f,sortedRefs[i].index,frag);}else{let base=0;for(const group of matchGroups){const end=base+group.rows.length;if(end>from&&base<to)for(let i=Math.max(0,from-base);i<Math.min(group.rows.length,to-base);i++)renderRow(group.file,group.rows[i],frag);base=end;if(base>=to)break;}}
 body.append(frag);renderPager('pagerTop',from,to);renderPager('pagerBottom',from,to);if(scrollTop)$('resultScroll').scrollTop=0;
}
function setBusy(v){busy=v;$('searchPanel').setAttribute('aria-busy',String(v));updateEnabled();}
async function searchPaths(){
 if(busy||!searchable.length)return;
 if(periodMode!=='all'&&periodMode!=='custom')setPeriod(periodMode);
 const rawFrom=$('dateFrom').value,rawTo=$('dateTo').value;
 const cond={path:terms($('keyword').value),editor:terms($('editor').value),dateActive:!!(rawFrom||rawTo),from:rawFrom?dayKey(rawFrom):0,to:rawTo?dayKey(rawTo):99991231,types:new Set(selectedTypes),extensions:new Set(selectedTypes.has('その他')?customExtensions():[])};
 if(searched)invalidate();
 if($('dateFrom').validity.badInput||$('dateTo').validity.badInput||(rawFrom&&!cond.from)||(rawTo&&!cond.to)||cond.from>cond.to){$('searchNotice').textContent='最終更新日時の開始日・終了日を確認してください（開始日 ≦ 終了日）。'+(stale?' 現在は前回の検索結果を表示しています。':'');return;}
 if(!cond.path.length&&!cond.editor.length&&!cond.dateActive&&!cond.types.size){$('searchNotice').textContent='ファイル名・フォルダ名、最終更新者、最終更新日時、ファイル形式のいずれかを指定してください。'+(stale?' 現在は前回の検索結果を表示しています。':'');return;}
 resetResults();syncDisplayColumns();$('searchNotice').className='search-notice';
 const signature=conditionSignature();setBusy(true);$('searchNotice').textContent='検索中…';const start=performance.now();
 // 先に検索中の表示を描画する。以後はファイル単位でイベントループへ戻す。
 try{await new Promise(r=>setTimeout(r,30));highlightTerms={path:cond.path.filter(t=>!t.exclude).map(t=>t.text),editor:cond.editor.filter(t=>!t.exclude).map(t=>t.text)};let invalid=0;
 for(const f of searchable){ensureKeys(f,cond);const rows=findMatches(f,cond);matchGroups.push({file:f,rows});hitTotal+=rows.length;if(cond.dateActive)invalid+=f.keys.invalidDates;await new Promise(r=>setTimeout(r,0));}
 const searchMs=performance.now()-start;const sortStart=performance.now();sortResults();const sortMs=performance.now()-sortStart;searched=true;$('hitCount').textContent=fmt(hitTotal)+' 件';
 $('searchNotice').textContent=(hitTotal?'検索完了。':'取得済みデータ内に該当するファイルがありません。キーワードや除外条件を減らす、検索対象ライブラリを増やす、期間を広げるなど、条件を変更してください。')+(partialLoad?' 一部未取得のため、取得できたデータのみ検索しています。':'')+(invalid?'\n最終更新日時が空欄または解析できない '+fmt(invalid)+' 行は期間検索の対象外です。':'');
 lastSignature=signature;lastNotice=$('searchNotice').textContent;
 $('openHint').hidden=hitTotal===0;
 const renderStart=performance.now();renderResults(true);log('検索：'+fmt(hitTotal)+' 件 / 検索 '+ms(searchMs)+' / 並べ替え '+ms(sortMs)+' / 描画 '+ms(performance.now()-renderStart));
 }catch(e){resetResults();$('searchNotice').textContent='検索処理に失敗しました。診断情報を確認してください。';log('検索エラー：'+e.message);}finally{setBusy(false);}
}
$('selectAll').addEventListener('click',()=>{for(const c of checks.values())c.checked=true;prepare();});$('selectNone').addEventListener('click',()=>{for(const c of checks.values())c.checked=false;prepare();});
$('search').addEventListener('click',searchPaths);
for(const id of conditionIds){$(id).addEventListener('input',invalidate);$(id).addEventListener('change',invalidate);$(id).addEventListener('keydown',e=>{if(e.key==='Enter'&&!e.isComposing&&e.keyCode!==229&&!$('search').disabled){e.preventDefault();searchPaths();}});}
for(const b of periodButtons)b.addEventListener('click',()=>{setPeriod(b.dataset.period);invalidate();});
for(const b of typeButtons)b.addEventListener('click',()=>{const t=b.dataset.type;if(t==='all')selectedTypes.clear();else if(selectedTypes.has(t))selectedTypes.delete(t);else selectedTypes.add(t);updateTypes();invalidate();});
$('clear').addEventListener('click',()=>{for(const id of conditionIds)$(id).value='';setPeriod('all');selectedTypes.clear();updateTypes();resetResults();syncDisplayColumns();$('searchNotice').className='search-notice';$('searchNotice').textContent=searchable.length?'検索条件を入力してください。':'検索対象ライブラリを選択してください。';if(!$('keyword').disabled)$('keyword').focus();});
$('sortSelect').addEventListener('change',()=>applySort($('sortSelect').value));$('pageSize').addEventListener('change',()=>{if(stale||busy)return;pageSize=Number($('pageSize').value);page=0;renderResults(true);});$('copyClose').addEventListener('click',()=>{$('copyPanel').hidden=true;$('copyStatus').textContent='';});
function loadState(state,message){$('loadSummary').dataset.state=state;$('loadText').textContent=message;}
function refreshData(){if(parent===window)return;$('refresh').disabled=true;$('refreshTop').disabled=true;loadState('','再取得を要求しました。更新されない場合はページを再読み込みしてください。');status('','再取得を要求しました。','更新されない場合はSharePointのページを再読み込みしてください。');parent.postMessage({type:'ka-html-viewer-refresh'},'*');}
for(const id of ['refresh','refreshTop']){$(id).disabled=parent===window;$(id).addEventListener('click',refreshData);}
try{
 const manifest=JSON.parse(document.querySelector('.ka-livedata-manifest').textContent);
 linkSettings=JSON.parse($('link-settings').textContent);
 if(!linkSettings||typeof linkSettings.sharepointBaseUrl!=='string'||!['decoded','encoded'].includes(linkSettings.pathEncoding))throw new Error('リンク設定を確認してください。');
 if(!Array.isArray(linkSettings.allowedHosts)||!linkSettings.allowedHosts.length||linkSettings.allowedHosts.some(h=>typeof h!=='string'||! /^[a-z0-9](?:[a-z0-9.-]*[a-z0-9])?$/i.test(h)))throw new Error('allowedHosts に実際のSharePointホスト名を指定してください。');
 allowedHosts=new Set(linkSettings.allowedHosts.map(h=>h.toLowerCase()));
 if(!Array.isArray(manifest)||!manifest.length)throw new Error('manifestに1ファイル以上指定してください。');
 if(manifest.length>32)throw new Error('LiveDataの設定は32ファイル以内にしてください。');
 const results=window.__LD_RESULTS__;log('設定ファイル数：'+manifest.length);log('LiveData結果：'+(results&&typeof results==='object'?'あり（'+Object.keys(results).length+'件）':'なし'));
 const seen=new Set();let failed=0,restricted=0,totalSize=0,totalElapsed=0,warnings=0,latestDay=0;
 for(const [id,cfg] of manifest.entries()){
  const name=typeof cfg?.fileName==='string'?cfg.fileName:'設定 '+(id+1);const key=cfg?.spItemUrl;
  let bytes=0,parseTime=0,restrictedEntry=false;
  try{
   if(typeof key!=='string'||typeof cfg?.fileName!=='string'||/YOUR-TENANT|DRIVE_ID|ITEM_ID/.test(key))throw new Error('未設定：spItemUrlとfileNameを設定してください。');
   if(!/^https:\/\/[^/]+\/[^?#]*drives\/[^/?#]+\/items\/[^/?#]+\/?$/i.test(key)||!/\.(txt|json)$/i.test(name))throw new Error('spItemUrlの形式とfileName（.txt または .json）を確認してください。');
   checkedUrl(key);
   if(seen.has(key))throw new Error('同じspItemUrlが重複しています。');seen.add(key);
   if(!results||!Object.prototype.hasOwnProperty.call(results,key)||!results[key])throw new Error('LiveData取得結果なし。公開ページ・ID・権限を確認してください。');
   const entry=results[key];log('【'+name+'】 format：'+(entry.format??'未設定')+' / errorCode：'+(entry.errorCode??'なし')+' / error：'+(entry.error??'なし')+' / warning：'+(entry.warning??'なし'));
   if(entry.error||entry.errorCode||typeof entry.content!=='string'){
    // 明示された閲覧制限コードのみを正常な制限として扱う。原因不明は警告のまま。
    restrictedEntry=['access-denied','protected'].includes(String(entry.errorCode??'').trim().toLowerCase());
    throw new Error([entry.errorCode,entry.error].filter(Boolean).join(' / ')||'contentがありません。');
   }
   if(entry.format!=='text')throw new Error('想定外のデータ形式：'+entry.format+'（.txt のテキスト形式を推奨）');
   bytes=utf8Size(entry.content);const start=performance.now();const parsed=parseData(entry.content);parseTime=performance.now()-start;
   const columns=columnDefs(parsed.headers,parsed.headers.length),columnMap=new Map(columns.map(c=>[c.key,c.index]));
   const f={id,name,base:getBase(key),...parsed,columns,columnMap,keys:{}};
   classifyFile(f);
   files.push(f);latestDay=Math.max(latestDay,f.latestDay);totalSize+=bytes;totalElapsed+=parseTime;
   const notes=[];if(entry.warning)notes.push(String(entry.warning));if(entry.content.includes('\uFFFD'))notes.push('文字化けの可能性');if(notes.length)warnings++;
   fileRow(name,notes.length?'成功（注意）':'成功',fmt(f.count),fmt(parsed.headers.length),mib(bytes),ms(parseTime),notes.join(' / '),notes.length?'file-warn':'file-ok');log('解析成功：'+fmt(f.count)+'行 / フォルダ '+fmt(f.folders.length)+'件 / 辞書列 '+fmt(f.dictCols.size)+'列 / 検索列 '+parsed.headers[f.target]);
  }catch(e){failed++;if(restrictedEntry)restricted++;fileRow(name,restrictedEntry?'閲覧制限':'取得・解析失敗','—','—',bytes?mib(bytes):'—',parseTime?ms(parseTime):'—',e.message,restrictedEntry?'file-info':'file-fail');log('【'+name+'】'+(restrictedEntry?'閲覧制限：':'失敗：')+e.message);}
 }
 const otherFailures=failed-restricted;
 log('閲覧制限：'+fmt(restricted)+' / その他の取得失敗：'+fmt(otherFailures)+' / 取得時の注意：'+fmt(warnings));
 if(!files.length){
  if(restricted===manifest.length){status('info','閲覧制限により検索可能なデータがありません。','閲覧制限：'+fmt(restricted)+' ファイル。');loadState('info','閲覧制限により検索可能なデータがありません。');$('searchNotice').textContent='検索可能なデータがありません。必要な場合は管理者に閲覧権限をご確認ください。';}
  else{status('err','読み込めるJSONがありません。','接続結果を確認してください。LiveDataは公開されたSharePoint HTMLページで実行してください。');loadState('err','検索データを取得できませんでした。');$('searchNotice').textContent='ページの再読み込み、または管理者への連絡が必要です。診断情報を確認してください。';}
  return;
 }
 $('result').hidden=false;$('files').textContent=fmt(files.length)+' / '+fmt(manifest.length)+' 個';$('count').textContent=fmt(files.reduce((a,f)=>a+f.count,0));$('cols').textContent=fmt(unionCols(files).length);$('size').textContent=mib(totalSize);$('elapsed').textContent=ms(totalElapsed);
 if(failed||warnings){$('warning').hidden=false;$('warning').textContent='閲覧制限：'+fmt(restricted)+' ファイル。その他の取得失敗：'+fmt(otherFailures)+' ファイル。取得時の注意：'+fmt(warnings)+' ファイル。取得できなかったJSONは検索対象になりません。';}
 status(otherFailures||warnings?'warn':restricted?'info':'ok','読み込み成功：'+fmt(files.length)+' / '+fmt(manifest.length)+' ファイル','閲覧制限：'+fmt(restricted)+' 個。その他の取得失敗：'+fmt(otherFailures)+' 個。');
 const prepStart=performance.now();setup();const setupTime=performance.now()-prepStart;
 partialLoad=otherFailures>0;
 const summary=fmt(libraries.size)+' ライブラリ・'+fmt(files.reduce((a,f)=>a+f.count,0))+' 件 読込済み';
 const state=otherFailures||warnings?'warn':restricted?'info':'ok';
 const note=otherFailures?' ｜ 一部のデータを正常に取得できませんでした。診断情報をご確認ください。':warnings?' ｜ 取得時の注意事項あり：診断情報を確認':restricted?' ｜ 閲覧権限のあるデータを検索対象としています。':'';
 loadState(state,summary+note);showLatestDate(latestDay);
 log('収録データの最新更新日：'+(latestDay?$('latestDate').textContent.split('：')[1]:'算出不可'));
 log('ライブラリ数：'+fmt(libraries.size));log('画面初期設定（参考）：'+ms(setupTime));
}catch(e){showLatestDate(0);status('err','設定または処理エラー',e.message);log('例外：'+e.message);loadState('err','検索データを取得できませんでした。');$('searchNotice').textContent='設定または処理エラー：'+e.message;}
})();
</script>
</body>
</html>
