<!doctype html>
<html lang="ja">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>SharePoint CSV 読み込みテスト</title>
<style>
*{box-sizing:border-box} body{margin:0;background:#f3f6fa;color:#203047;font:15px/1.65 "Yu Gothic UI",Meiryo,sans-serif} main{max-width:1000px;margin:28px auto;padding:0 16px} h1{font-size:25px;margin:0 0 4px} h2{font-size:18px;margin:0 0 12px} .intro{color:#536477;margin:0 0 20px}.panel{background:white;border:1px solid #d7dfe8;border-radius:9px;padding:20px;margin-bottom:16px} label{display:block;font-weight:bold;margin:12px 0 5px} input,select{font:inherit;border:1px solid #aebdcb;border-radius:5px;padding:9px;width:100%;color:inherit;background:white} .hint{font-size:13px;color:#536477;margin:5px 0 10px;overflow-wrap:anywhere} .actions{display:flex;flex-wrap:wrap;gap:10px;margin-top:18px} button{font:inherit;font-weight:bold;background:#165a94;color:white;border:1px solid #165a94;border-radius:5px;padding:9px 15px;cursor:pointer} button.secondary{background:white;color:#165a94} button:disabled{opacity:.5;cursor:default} #status{padding:12px;background:#eef2f6;border-radius:5px;font-weight:bold;overflow-wrap:anywhere} #status.ok{background:#e8f5ed;color:#176237} #status.err{background:#fcecec;color:#a32424} pre{font:13px/1.6 Consolas,monospace;white-space:pre-wrap;overflow-wrap:anywhere;margin:12px 0 0} .scroll{overflow:auto} table{border-collapse:collapse;width:100%;margin-top:12px;font-size:14px} th,td{border:1px solid #d6dfe7;text-align:left;padding:7px 10px;white-space:pre-wrap;overflow-wrap:anywhere} th{background:#eaf1f7} tr:nth-child(even){background:#f8fafc} .foot{font-size:13px;color:#536477} </style>
</head>
<body><main>
<h1>SharePoint CSV 読み込みテスト</h1>
<p class="intro">別のライブラリ・フォルダーにあるCSVの内容を、HTMLから取得できるか確認します。</p>
<section class="panel">
<h2>1. 接続先</h2>
<label for="fileUrl">CSVファイルのURL（必須）</label>
<input id="fileUrl" type="url" placeholder="https://example.sharepoint.com/sites/Test/Shared%20Documents/sample.csv" autocomplete="off" spellcheck="false">
<p class="hint">共有リンクやプレビュー画面ではなく、末尾が .csv の実ファイルURLを入力してください。クエリ文字列（? 以降）は不要です。</p>
<label for="siteUrl">CSVが置かれているSharePointサイトのURL（REST方式用）</label>
<input id="siteUrl" type="url" placeholder="https://example.sharepoint.com/sites/Test" autocomplete="off" spellcheck="false">
<p class="hint">空欄なら /sites/サイト名 または /teams/サイト名 から推定します。サブサイトの場合は明示してください。直接取得方式では不要です。</p>
<label for="encoding">CSVの文字コード</label>
<select id="encoding"><option value="utf-8">UTF-8（BOMあり・なし）</option><option value="shift_jis">Shift-JIS（Windows CP932）</option></select>
<div class="actions"><button id="direct" type="button">① URLから直接読み込む</button><button id="rest" class="secondary" type="button">② SharePoint REST APIで読み込む</button></div>
<p class="hint">まず①を試し、失敗した場合は②を試してください。試験用の小さなCSV（最大5 MiB）専用です。</p>
</section>
<section class="panel">
<h2>2. テスト結果</h2>
<div id="status" role="status" aria-live="polite">未実行（JavaScriptが動作すると「準備完了」に変わります）</div>
<pre id="log"></pre>
<div class="scroll" id="preview"></div>
</section>
<p class="foot">読み取り専用のテストです。SharePointのデータを書き換えません。IndexedDB・localStorage・外部ライブラリは使用せず、入力URLと結果はプログラムから永続保存しません（通常のブラウザーのキャッシュ等は環境に依存します）。</p>
</main>
<script>
(function(){
  'use strict';
  // 設定：固定URLで試したい場合は、下の空文字を実際のURLに置き換えてください。
  const DEFAULT_FILE_URL = '';
  const DEFAULT_SITE_URL = '';
  const LIMIT = 5 * 1024 * 1024;
  const $ = id => document.getElementById(id);
  $('fileUrl').value = DEFAULT_FILE_URL;
  $('siteUrl').value = DEFAULT_SITE_URL;
  function status(message, kind='') { $('status').textContent=message; $('status').className=kind; }
  function log(message) { $('log').textContent += message+'\n'; }
  function httpsUrl(value) {
    const u = new URL(value.trim());
    if(u.protocol !== 'https:' || u.username || u.password) throw new Error('HTTPSのSharePoint URLを入力してください。');
    return u;
  }
  function getFileUrl() {
    const u = httpsUrl($('fileUrl').value);
    const path = decodeURIComponent(u.pathname);
    if(!/\.csv$/i.test(path) || /^\/:/i.test(path) || /\/_layouts\//i.test(path)) throw new Error('共有リンクではなく、CSVの実ファイルURL（末尾 .csv）を入力してください。');
    if(u.search || u.hash) throw new Error('URLの ? 以降や # 以降を除いた実ファイルURLを指定してください。');
    return u;
  }
  function getRestUrl(file) {
    const input=$('siteUrl').value.trim();
    const match=file.pathname.match(/^\/(sites|teams)\/[^/]+/i);
    const site=input ? httpsUrl(input) : new URL(file.origin+(match ? match[0] : ''));
    const base=site.pathname.replace(/\/+$/, '');
    if(site.origin!==file.origin || site.search || site.hash || (base && !file.pathname.toLowerCase().startsWith(base.toLowerCase()+'/'))) throw new Error('CSVの保存先サイトURLを確認してください。');
    // ResourcePath API：デコード済みのサーバー相対パスをOData文字列として渡す。
    const path=decodeURIComponent(file.pathname).replace(/'/g,"''");
    const encoded=path.split('/').map(s=>encodeURIComponent(s).replace(/'/g,'%27')).join('/');
    return site.origin+base+"/_api/web/GetFileByServerRelativePath(decodedUrl='"+encoded+"')/$value";
  }
  // RFC 4180形式の一般的なCSV（引用符・カンマ・改行・二重引用符）を処理する。
  function parseCsv(text) {
    text=text.replace(/^\uFEFF/,'');
    const rows=[]; let row=[], field='', quoted=false;
    function endRow(){ row.push(field); rows.push(row); row=[]; field=''; }
    for(let i=0;i<text.length;i++) {
      const c=text[i];
      if(quoted){ if(c==='"'){ if(text[i+1]==='"'){field+='"';i++;}else{quoted=false;} }else field+=c; }
      else if(c==='"' && field==='') quoted=true;
      else if(c===','){row.push(field);field='';}
      else if(c==='\r'||c==='\n'){if(c==='\r'&&text[i+1]==='\n')i++;endRow();}
      else field+=c;
    }
    if(quoted) throw new Error('CSVの引用符が閉じていません。');
    if(field!==''||row.length||text.endsWith('"'))endRow();
    return rows;
  }
  function render(rows) {
    const table=document.createElement('table');
    for(const [i,fields] of rows.slice(0,11).entries()){
      const tr=document.createElement('tr');
      for(const value of fields){const cell=document.createElement(i===0?'th':'td');cell.textContent=value;tr.appendChild(cell);}
      table.appendChild(tr);
    }
    $('preview').appendChild(table);
  }
  async function readLimited(response){
    if(Number(response.headers.get('content-length'))>LIMIT){if(response.body)await response.body.cancel();throw new Error('5 MiBを超えるため試験を中止しました。小さいCSVを使用してください。');}
    if(!response.body){throw new Error('レスポンス本文をストリームで取得できません。');}
    const reader=response.body.getReader(); const chunks=[]; let total=0;
    try{while(true){const {done,value}=await reader.read();if(done)break;total+=value.byteLength;if(total>LIMIT){await reader.cancel();throw new Error('5 MiBを超えるため試験を中止しました。');}chunks.push(value);}}finally{reader.releaseLock();}
    const data=new Uint8Array(total);let offset=0;for(const chunk of chunks){data.set(chunk,offset);offset+=chunk.byteLength;}return data;
  }
  async function run(mode) {
    $('direct').disabled=$('rest').disabled=true;
    $('log').textContent=''; $('preview').textContent=''; status('読み込み中…');
    const start=performance.now(); let timer; const controller=new AbortController();
    try{
      const file=getFileUrl();
      const request=mode==='rest'?getRestUrl(file):file.href;
      log('方式: '+(mode==='rest'?'SharePoint REST API':'直接取得'));
      log('HTMLのオリジン: '+self.origin);
      log('リクエスト先: '+request);
      timer=setTimeout(()=>controller.abort(),30000);
      const response=await fetch(request,{method:'GET',credentials:'include',cache:'no-store',signal:controller.signal});
      log('HTTPステータス: '+response.status+' '+response.statusText);
      log('最終URL: '+(response.url||'取得不可'));
      const type=response.headers.get('content-type')||'不明';log('Content-Type: '+type);
      if(!response.ok) throw new Error('HTTP '+response.status+'：'+(response.status===401||response.status===403?'認証・閲覧権限を確認してください。':response.status===404?'サイトURL・保存先パスを確認してください。':'SharePointの応答を確認してください。'));
      const data=await readLimited(response);
      log('取得サイズ: '+data.byteLength.toLocaleString()+' バイト');
      const text=new TextDecoder($('encoding').value).decode(data);
      if(/text\/html|application\/xhtml\+xml/i.test(type)||/^\s*(?:<!doctype\s+html|<html\b|<head\b|<body\b)/i.test(text)) throw new Error('CSVではなくHTMLページが返りました。共有リンク、プレビュー、サインイン画面などの可能性があります。');
      if(/application\/(?:json|xml)/i.test(type)||/^\s*(?:<\?xml|\{\s*"(?:error|d|odata\.error)"\s*:)/i.test(text)) throw new Error('CSVではなくJSONまたはXML応答が返りました。');
      if(!text.trim()) throw new Error('ファイルの内容が空です。');
      const rows=parseCsv(text);
      if(rows.length===0||rows[0].length<2)throw new Error('2列以上のカンマ区切りCSVとして確認できません。試験用CSVを使用してください。');
      if(rows.some(r=>r.length!==rows[0].length)) throw new Error('行ごとの列数が一致しません。CSVの形式を確認してください。');
      render(rows);
      log('列数: '+rows[0].length+' / データ行数（見出し除く）: '+(rows.length-1));
      log('処理時間: '+((performance.now()-start)/1000).toFixed(2)+' 秒');
      if(text.includes('\uFFFD'))log('注意: 文字化けの可能性があります。文字コードを変更して再試行してください。');
      status('成功：CSVの内容を取得しました（先頭10データ行まで表示）','ok');
    }catch(e){
      status('失敗：'+(e.name==='AbortError'?'30秒でタイムアウトしました。':e.message),'err');
      log('エラー種別: '+e.name);
      if(e.name==='TypeError')log('通信制限（CORS・CSP・HTML実行環境の制限）、認証、URLまたはネットワークなどが原因の可能性があります。エラーだけでは特定できません。');
      log('可能なら開発者ツール（F12）の Console / Network も確認してください。');
    }finally{clearTimeout(timer);$('direct').disabled=$('rest').disabled=false;}
  }
  $('direct').addEventListener('click',()=>run('direct'));
  $('rest').addEventListener('click',()=>run('rest'));
  status('準備完了：CSVのURLを入力してください。');
})();
</script>
</body>
</html>
