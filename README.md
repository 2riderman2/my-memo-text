<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>SharePoint CSV 読み込み・検索速度テスト</title>
<!-- 設定：直前のID取得用JavaScriptが出力した「HTML設定用JSON」で、下の [ ... ] 全体を置き換えてください。 -->
<script type="application/json" class="ka-livedata-manifest">
[
  {
    "spItemUrl": "https://YOUR-TENANT.sharepoint.com/_api/v2.0/drives/DRIVE_ID/items/ITEM_ID",
    "fileName": "sample.csv"
  }
]
</script>
<style>
*{box-sizing:border-box}body{margin:0;background:#f3f6fa;color:#24364a;font:15px/1.6 "Yu Gothic UI",Meiryo,system-ui,sans-serif}main{max-width:1100px;margin:auto;padding:24px}h1{font-size:25px;color:#153c60;margin:0}h2{font-size:17px;margin:0 0 12px}p{margin:8px 0}.muted{color:#526579;font-size:13px}.panel{background:#fff;border:1px solid #dce4ec;border-radius:9px;padding:18px;margin:16px 0}#status{padding:12px;background:#edf2f7;border-left:4px solid #526579;overflow-wrap:anywhere}.ok{color:#17603d!important;border-color:#23834e!important;background:#edf7f1!important}.err{color:#a12424!important;border-color:#a12424!important;background:#fff1f1!important}.warn{color:#805400!important;border-color:#bc871f!important;background:#fff7e5!important}button{font:inherit;padding:8px 16px;border-radius:5px;border:1px solid #245780;background:#245780;color:white;cursor:pointer}button:disabled{opacity:.5;cursor:default}pre{font-size:13px;white-space:pre-wrap;overflow-wrap:anywhere;background:#f5f7fa;padding:12px;border:1px solid #dce4ec;max-height:300px;overflow:auto}table{border-collapse:collapse;width:100%;font-size:14px;text-align:left}th,td{border:1px solid #dce4ec;padding:8px;vertical-align:top;overflow-wrap:anywhere;min-width:85px;max-width:360px}th{background:#eaf0f6}.scroll{overflow:auto}.metrics{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:10px;margin:12px 0}.metric{background:#f3f6fa;border-radius:5px;padding:10px}.metric strong{display:block;font-size:19px;color:#153c60;overflow-wrap:anywhere}[hidden]{display:none!important}@media(max-width:600px){main{padding:12px}}
.search-fields{display:flex;flex-wrap:wrap;gap:12px;align-items:end}.search-fields label{display:block;font-weight:600}.search-fields input,.search-fields select{display:block;font:inherit;padding:9px;border:1px solid #9cabbc;border-radius:5px;background:#fff;color:#24364a;max-width:100%}.search-fields .keyword{flex:1;min-width:220px}.keyword input{width:100%}.actions{display:flex;gap:8px;flex-wrap:wrap;margin:12px 0}.secondary{background:white;color:#245780}.pager{display:flex;gap:12px;align-items:center;justify-content:flex-end;flex-wrap:wrap;margin-top:12px}#searchTable td:last-child{max-width:none;word-break:break-all}#searchTable td:first-child{width:100px;min-width:80px}#searchNotice{white-space:pre-wrap;overflow-wrap:anywhere}input:focus-visible,select:focus-visible,button:focus-visible{outline:3px solid #8dbce5;outline-offset:2px}
</style>
</head>
<body>
<main>
<h1>SharePoint CSV 読み込み・検索速度テスト</h1>
<p class="muted">LiveData方式 / CSV 1ファイル / ファイルパス部分一致検索 / 読み取り専用</p>
<section class="panel">
<h2>1. 接続結果</h2>
<div id="status" role="status">データを確認しています。</div>
<p id="detail"></p>
<button id="refresh" type="button" disabled>最新データを再取得</button>
<p class="muted">SharePointで事前取得されたデータを検査します。再取得時はページが再読み込みされます。</p>
</section>
<section class="panel" id="result" hidden>
<h2>2. 取得データの概要</h2>
<div class="metrics">
<div class="metric">データ行数（見出しを除く）<strong id="count">—</strong></div>
<div class="metric">見出しの列数<strong id="cols">—</strong></div>
<div class="metric">受信テキストのUTF-8換算容量<strong id="size">—</strong></div>
<div class="metric">CSV解析・対象列抽出時間<strong id="elapsed">—</strong></div>
</div>
<p class="muted">解析時間にSharePoint側の事前取得・通信時間は含まれません。容量は元ファイルのサイズや実メモリ使用量ではありません。</p>
<p id="warning" hidden></p>
<section id="searchPanel" hidden aria-label="ファイルパス検索">
<h2>3. ファイルパス検索・速度計測</h2>
<div class="search-fields">
 <label>検索対象列<select id="pathColumn" disabled></select></label>
 <label class="keyword">検索キーワード<input id="keyword" type="search" placeholder="例：会計 / 令和８年度" disabled></label>
 <label>検索方式<select id="mode"><option value="literal">文字列の部分一致</option><option value="and">空白区切り AND</option></select></label>
</div>
<div class="actions"><button id="search" type="button" disabled>検索する</button><button id="clear" type="button" class="secondary" disabled>クリア</button></div>
<p class="muted">全角・半角、大文字・小文字を統一して検索します。部分一致では入力中の空白も含めて照合します。検索時の再通信はありません。</p>
<p id="searchNotice" role="status"></p>
<div class="metrics">
 <div class="metric">検索対象行数<strong id="searchCount">—</strong></div>
 <div class="metric">検索用文字列の準備時間<strong id="prepTime">—</strong></div>
 <div class="metric">該当件数<strong id="hitCount">—</strong></div>
 <div class="metric">検索処理時間<strong id="searchTime">—</strong></div>
 <div class="metric">結果表の生成時間<strong id="renderTime">—</strong></div>
</div>
<p class="muted">検索処理時間は全対象行の照合・該当行番号の収集に要した時間です。結果表の生成時間はDOM更新まで（実画面の描画完了は含みません）。検索用文字列の準備時間と通信時間は別です。</p>
<div id="searchResults" hidden><div class="scroll"><table id="searchTable"><thead><tr><th>データ行番号</th><th id="pathHeader">ファイルパス</th></tr></thead><tbody id="searchBody"></tbody></table></div>
<div class="pager"><button id="prev" class="secondary" type="button">前へ</button><span id="pageInfo"></span><button id="next" class="secondary" type="button">次へ</button></div></div>
</section>
<h2>4. CSVプレビュー（先頭10データ行・最大30列）</h2>
<div class="scroll"><table id="table"></table></div>
<p class="muted">プレビューのみ1セル最大300文字。検索には対象列の全文字列を使用します。1行目を列見出しとして扱います。</p>
<details><summary>受信テキストの先頭2,000文字</summary><pre id="preview"></pre></details>
</section>
<section class="panel">
<h2>診断情報</h2>
<pre id="diagnostics">—</pre>
<p class="muted">エラー時は接続結果と診断情報をご確認ください。外部通信・書き込み・IndexedDBへの保存は行いません。</p>
</section>
</main>
<script>
(function(){
'use strict';
const $=id=>document.getElementById(id);
const fmt=n=>n.toLocaleString('ja-JP');
const status=(cls,msg,detail='')=>{$('status').className=cls;$('status').textContent=msg;$('detail').textContent=detail;};
const diag=[];
function log(s){diag.push(s);$('diagnostics').textContent=diag.join('\n');}
// CSV全体を検査し、検索対象列のみを完全な文字列で保持する。
// 見出しは全列保持。プレビュー以外の他列は展開しない。
const normalize=v=>v.normalize('NFKC').toLowerCase();
function detectPath(headers){
 const aliases=['ファイルパス','ファイルのパス','ファイルフルパス','フルパス','filepath','serverrelativeurl','serverrelativepath','fileref','path','ファイルurl','ファイルのurl','fileurl','weburl','url','パス'];
 const names=headers.map(h=>normalize(h).replace(/[\s_\-]/g,''));
 for(const alias of aliases){const i=names.indexOf(alias);if(i>=0)return i;}return -1;
}
function scanCSV(text,requestedCol=null){
 let i=text.charCodeAt(0)===0xFEFF?1:0, fieldStart=i;
 let quoted=false, closed=false, fieldStarted=false, recordStarted=false, wasQuoted=false, quoteEnd=0;
 let cells=[], headers=[], col=0, records=0, headerCols=0, mismatch=0, blank=0, target=-1, rowPath='';
 const preview=[], paths=[];
 function endField(end){
  const keep=records===0||(records<11&&col<30)||col===target;
  if(keep){
   const value=wasQuoted?text.slice(fieldStart+1,quoteEnd).replace(/""/g,'"'):text.slice(fieldStart,end);
   if(records===0)headers.push(value);
   if(records<11&&col<30)cells.push(value.length>300?value.slice(0,300)+'…':value);
   if(records>0&&col===target)rowPath=value;
  }
  col++;fieldStarted=false;closed=false;wasQuoted=false;
 }
 function endRecord(end){
  if(!recordStarted&&col===0&&!fieldStarted){blank++;return;}
  endField(end);
  if(records===0){headerCols=col;target=requestedCol===null?detectPath(headers):requestedCol;if(target<0||target>=headerCols)target=-1;}
  else {if(col!==headerCols)mismatch++;if(target>=0)paths.push(rowPath);}
  if(records<11)preview.push(cells);
  records++;cells=[];col=0;recordStarted=false;rowPath='';
 }
 for(;i<text.length;i++){
  const c=text[i];
  if(quoted){if(c==='"'){if(text[i+1]==='"'){i++;}else{quoted=false;closed=true;quoteEnd=i;}}continue;}
  if(c===','){recordStarted=true;endField(i);fieldStart=i+1;continue;}
  if(c==='\r'||c==='\n'){endRecord(i);if(c==='\r'&&text[i+1]==='\n')i++;fieldStart=i+1;continue;}
  if(closed)throw new Error('閉じ引用符の後に区切り文字以外の文字があります（レコード '+(records+1)+'）。');
  if(c==='"'){if(fieldStarted)throw new Error('引用符の位置が不正です（レコード '+(records+1)+'）。');quoted=true;wasQuoted=true;fieldStarted=true;recordStarted=true;continue;}
  fieldStarted=true;recordStarted=true;
 }
 if(quoted)throw new Error('引用符が閉じられていません（レコード '+(records+1)+'）。');
 if(recordStarted||col>0||fieldStarted)endRecord(text.length);
 return {records,headerCols,mismatch,blank,preview,headers,target,paths};
}
let csvText='',paths=[],keys=[],matches=[],page=0,activeColumn=-1;
const pageSize=100, ms=n=>n.toFixed(2)+' ms';
function resetResults(){matches=[];page=0;$('searchResults').hidden=true;$('searchBody').replaceChildren();for(const id of ['hitCount','searchTime','renderTime'])$(id).textContent='—';}
function prepare(parsed){
 resetResults();activeColumn=parsed.target;paths=parsed.paths;keys=[];
 $('searchCount').textContent=activeColumn<0?'—':fmt(paths.length)+' 件';
 $('pathColumn').value=String(activeColumn);
 const enabled=activeColumn>=0;
 for(const id of ['keyword','search','clear'])$(id).disabled=!enabled;
 if(!enabled){$('prepTime').textContent='—';$('searchNotice').textContent='ファイルパスに該当する列を選択してください。';return;}
 const start=performance.now();keys=paths.map(normalize);$('prepTime').textContent=ms(performance.now()-start);
 $('pathHeader').textContent=parsed.headers[activeColumn];
 $('searchNotice').textContent='検索準備完了。キーワードを入力してください。';
}
function setupSearch(parsed,text){
 csvText=text;
 $('pathColumn').replaceChildren();
 const empty=document.createElement('option');empty.value='-1';empty.textContent='列を選択';$('pathColumn').appendChild(empty);
 parsed.headers.forEach((h,i)=>{const o=document.createElement('option');o.value=String(i);o.textContent=(i+1)+'. '+(h||'（見出しなし）');$('pathColumn').appendChild(o);});
 $('pathColumn').disabled=parsed.headers.length===0;$('searchPanel').hidden=false;prepare(parsed);
}
function renderResults(){
 const start=performance.now(),body=$('searchBody');body.replaceChildren();
 const from=page*pageSize,to=Math.min(from+pageSize,matches.length),frag=document.createDocumentFragment();
 for(let i=from;i<to;i++){const tr=document.createElement('tr'),a=document.createElement('td'),b=document.createElement('td');a.textContent=fmt(matches[i]+1);b.textContent=paths[matches[i]];tr.append(a,b);frag.appendChild(tr);}
 body.appendChild(frag);$('searchResults').hidden=matches.length===0;
 $('pageInfo').textContent=matches.length?fmt(from+1)+' ～ '+fmt(to)+' / '+fmt(matches.length)+' 件':'';
 $('prev').disabled=page===0;$('next').disabled=to>=matches.length;$('renderTime').textContent=ms(performance.now()-start);
}
function findMatches(values,terms){const result=[];if(terms.length===1){const term=terms[0];for(let i=0;i<values.length;i++)if(values[i].includes(term))result.push(i);}else{for(let i=0;i<values.length;i++)if(terms.every(t=>values[i].includes(t)))result.push(i);}return result;}
function searchPaths(){
 if(activeColumn<0)return;
 const q=normalize($('keyword').value).trim();
 if(!q){resetResults();$('searchNotice').textContent='キーワードを入力してください。';return;}
 const terms=$('mode').value==='and'?q.split(/\s+/).filter(Boolean):[q];
 matches=[];page=0;const start=performance.now();matches=findMatches(keys,terms);const elapsed=performance.now()-start;
 $('searchTime').textContent=ms(elapsed);$('hitCount').textContent=fmt(matches.length)+' 件';
 $('searchNotice').textContent=matches.length?'検索完了（全 '+fmt(keys.length)+' 行を照合）':'該当するファイルパスはありません（全 '+fmt(keys.length)+' 行を照合）。';renderResults();
}
$('pathColumn').addEventListener('change',()=>{try{resetResults();paths=[];keys=[];const start=performance.now();const parsed=scanCSV(csvText,Number($('pathColumn').value));$('elapsed').textContent=ms(performance.now()-start);prepare(parsed);}catch(e){activeColumn=-1;paths=[];keys=[];$('search').disabled=true;$('keyword').disabled=true;$('clear').disabled=true;$('searchNotice').textContent='検索準備エラー：'+e.message;}});
$('search').addEventListener('click',searchPaths);
$('keyword').addEventListener('keydown',e=>{if(e.key==='Enter'&&!e.isComposing&&e.keyCode!==229&&!$('search').disabled){e.preventDefault();searchPaths();}});
$('clear').addEventListener('click',()=>{$('keyword').value='';resetResults();$('searchNotice').textContent='キーワードを入力してください。';$('keyword').focus();});
$('prev').addEventListener('click',()=>{if(page>0){page--;renderResults();}});
$('next').addEventListener('click',()=>{if((page+1)*pageSize<matches.length){page++;renderResults();}});
// 受信済み文字列からUTF-8換算容量を計算（巨大な追加バッファを生成しない）。
function utf8Size(s){let n=0;for(let i=0;i<s.length;i++){const c=s.charCodeAt(i);if(c<128)n++;else if(c<2048)n+=2;else if(c>=0xD800&&c<=0xDBFF&&s.charCodeAt(i+1)>=0xDC00&&s.charCodeAt(i+1)<=0xDFFF){n+=4;i++;}else n+=3;}return n;}
$('refresh').disabled=parent===window;
$('refresh').addEventListener('click',()=>{if(parent===window)return;$('refresh').disabled=true;status('','再取得を要求しました。','更新されない場合はSharePointのページを再読み込みしてください。');parent.postMessage({type:'ka-html-viewer-refresh'},'*');});
try{
 const manifest=JSON.parse(document.querySelector('.ka-livedata-manifest').textContent);
 if(!Array.isArray(manifest)||manifest.length!==1)throw new Error('このテストではmanifestに1ファイルだけ指定してください。');
 const cfg=manifest[0];
 if(!cfg||typeof cfg.spItemUrl!=='string'||typeof cfg.fileName!=='string')throw new Error('spItemUrl と fileName を指定してください。');
 log('ファイル名：'+cfg.fileName);
 const key=cfg.spItemUrl;
 if(/YOUR-TENANT|DRIVE_ID|ITEM_ID/.test(key)){status('err','未設定：CSVのIDを設定してください。','HTML冒頭のmanifestをID取得用JavaScriptの出力で置き換えてください。');return;}
 if(!/^https:\/\/[^/]+\/[^?#]*drives\/[^/?#]+\/items\/[^/?#]+\/?$/i.test(key)||!(/\.csv$/i.test(cfg.fileName)))throw new Error('spItemUrlの形式とfileNameの拡張子（.csv）を確認してください。');
 const results=window.__LD_RESULTS__;
 log('LiveData結果：'+(results&&typeof results==='object'?'あり（'+Object.keys(results).length+'件）':'なし'));
 if(!results||typeof results!=='object'){status('err','LiveDataが受信できません。','図書検索と同様にSharePointのHTMLページとして公開して開いてください。');return;}
 if(!Object.prototype.hasOwnProperty.call(results,key)||!results[key]){status('err','指定CSVの取得結果がありません。','manifestのspItemUrlやSharePointのLiveData処理を確認してください。');return;}
 const entry=results[key];
 log('format：'+(entry.format??'未設定'));log('errorCode：'+(entry.errorCode??'なし'));log('error：'+(entry.error??'なし'));log('warning：'+(entry.warning??'なし'));
 if(entry.error||entry.errorCode||typeof entry.content!=='string'){status('err','CSVの取得に失敗しました。',[entry.errorCode,entry.error].filter(Boolean).join(' / ')||'contentがありません。');return;}
 if(!['csv','text'].includes(entry.format)){status('warn','データは受信しましたがCSV形式ではありません。','受信形式：'+entry.format);return;}
 $('result').hidden=false;$('preview').textContent=entry.content.slice(0,2000)||'（空）';
 $('size').textContent=(utf8Size(entry.content)/1048576).toFixed(3)+' MiB';
 let parsed;const start=performance.now();
 try{parsed=scanCSV(entry.content);}catch(e){status('warn','データ取得成功・CSV解析失敗',e.message);log('CSV解析エラー：'+e.message);return;}
 $('elapsed').textContent=(performance.now()-start).toFixed(1)+' ms';
 $('count').textContent=fmt(Math.max(0,parsed.records-1));$('cols').textContent=fmt(parsed.headerCols);
 const table=$('table');table.replaceChildren();
 parsed.preview.forEach((row,i)=>{const tr=document.createElement('tr');for(const v of row){const cell=document.createElement(i===0?'th':'td');if(i===0)cell.scope='col';cell.textContent=v;tr.appendChild(cell);}table.appendChild(tr);});
 const notices=[];
 if(entry.warning)notices.push(String(entry.warning));
 if(entry.format!=='csv')notices.push('受信形式がtextです。');
 if(parsed.mismatch)notices.push('見出しと列数が異なるデータ行：'+fmt(parsed.mismatch)+'件');
 if(parsed.blank)notices.push('空の物理行（引用符外）を除外：'+fmt(parsed.blank)+'行');
 if(!parsed.records)notices.push('CSVが空です。');
 if(parsed.headerCols===1)notices.push('1列のみです。カンマ区切りか確認してください。');
 if(entry.content.includes('\uFFFD'))notices.push('文字化けの可能性があります。UTF-8のCSVで再確認してください。');
 if(notices.length){$('warning').hidden=false;$('warning').textContent=notices.join(' / ');}
 status(notices.length?'warn':'ok','成功：CSVを読み込みました'+(notices.length?'（注意事項あり）':''),'取得件数と内容を元のCSVと照合してください。');
 log('CSV解析：成功');
 setupSearch(parsed,entry.content);
 log('検索対象列：'+(parsed.target>=0?parsed.headers[parsed.target]:'未選択'));
}catch(e){status('err','設定または処理エラー',e.message);log('例外：'+e.message);}
})();
</script>
</body>
</html>
