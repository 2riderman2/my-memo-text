<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>SharePoint CSV 読み込みテスト</title>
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
</style>
</head>
<body>
<main>
<h1>SharePoint CSV 読み込みテスト</h1>
<p class="muted">LiveData方式 / CSV 1ファイル / 読み取り専用</p>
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
<div class="metric">CSV解析時間<strong id="elapsed">—</strong></div>
</div>
<p class="muted">解析時間にSharePoint側の事前取得・通信時間は含まれません。容量は元ファイルのサイズや実メモリ使用量ではありません。</p>
<p id="warning" hidden></p>
<h2>3. CSVプレビュー（先頭10データ行・最大30列）</h2>
<div class="scroll"><table id="table"></table></div>
<p class="muted">1セル最大300文字。1行目を列見出しとして扱います。</p>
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
// CSVの全レコードを数えるが、プレビュー以外の行は配列に保存しない。
// 引用符内のカンマ・改行、二重引用符、CRLF/LF/CR、BOMに対応。
function scanCSV(text){
 let i=text.charCodeAt(0)===0xFEFF?1:0;
 let quoted=false, closed=false, fieldStarted=false, recordStarted=false;
 let field='', cells=[], col=0, records=0, headerCols=0, mismatch=0, blank=0;
 const preview=[];
 function append(c){if(records<11&&col<30&&field.length<301)field+=c;}
 function endField(){if(records<11&&col<30)cells.push(field.length>300?field.slice(0,300)+'…':field);col++;field='';fieldStarted=false;closed=false;}
 function endRecord(){
  if(!recordStarted&&col===0&&!fieldStarted){blank++;return;}
  endField();if(records===0)headerCols=col;else if(col!==headerCols)mismatch++;
  if(records<11)preview.push(cells);
  records++;cells=[];col=0;recordStarted=false;
 }
 for(;i<text.length;i++){
  const c=text[i];
  if(quoted){if(c==='"'){if(text[i+1]==='"'){append('"');i++;}else{quoted=false;closed=true;}}else append(c);continue;}
  if(c===','){recordStarted=true;endField();continue;}
  if(c==='\r'||c==='\n'){endRecord();if(c==='\r'&&text[i+1]==='\n')i++;continue;}
  if(closed)throw new Error('閉じ引用符の後に区切り文字以外の文字があります（レコード '+(records+1)+'）。');
  if(c==='"'){if(fieldStarted)throw new Error('引用符の位置が不正です（レコード '+(records+1)+'）。');quoted=true;fieldStarted=true;recordStarted=true;continue;}
  fieldStarted=true;recordStarted=true;append(c);
 }
 if(quoted)throw new Error('引用符が閉じられていません（レコード '+(records+1)+'）。');
 if(recordStarted||col>0||fieldStarted)endRecord();
 return {records,headerCols,mismatch,blank,preview};
}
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
}catch(e){status('err','設定または処理エラー',e.message);log('例外：'+e.message);}
})();
</script>
</body>
</html>
