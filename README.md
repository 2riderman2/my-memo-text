<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>図書台帳 接続テスト</title>
<!-- 下記の webUrl と listId と spItemUrl を実際の値に変更してください。 -->
<script type="application/json" class="ka-livedata-manifest">
[
  {
    "kind": "list",
    "spItemUrl": "list:https://YOURTENANT.sharepoint.com/sites/YOURSITE/00000000-0000-0000-0000-000000000000",
    "webUrl": "https://YOURTENANT.sharepoint.com/sites/YOURSITE",
    "listId": "00000000-0000-0000-0000-000000000000",
    "select": ["ID", "Title"],
    "top": 100000
  }
]
</script>
<style>
*{box-sizing:border-box}body{font:15px/1.6 'Yu Gothic UI',Meiryo,system-ui,sans-serif;color:#253243;background:#f4f7fa;margin:0;padding:24px}main{max-width:1000px;margin:auto}h1{font-size:25px;margin:0 0 3px;color:#183d5e}p{margin:6px 0 14px}.sub{color:#526478}.panel{background:#fff;border:1px solid #d9e1e9;border-radius:9px;padding:18px;margin:16px 0}.stats{display:flex;gap:40px;flex-wrap:wrap}.number{font-size:27px;font-weight:700;font-variant-numeric:tabular-nums}.small{font-size:13px;color:#536576}.error{color:#9d2424;white-space:pre-wrap;overflow-wrap:anywhere}.warn{color:#805600;white-space:pre-wrap;overflow-wrap:anywhere}label{font-weight:bold}input{border:1px solid #9daebc;border-radius:5px;padding:10px;font:inherit;min-width:0;flex:1}button{background:#20577f;color:white;border:1px solid #20577f;border-radius:5px;padding:9px 15px;font:inherit;cursor:pointer}button.secondary{background:#fff;color:#20577f}button:disabled{opacity:.45;cursor:default}.controls{display:flex;gap:8px;flex-wrap:wrap;margin:8px 0}.tablewrap{overflow:auto}table{width:100%;border-collapse:collapse}th,td{text-align:left;padding:9px 12px;border-bottom:1px solid #e0e5eb;overflow-wrap:anywhere}th{background:#e9f0f5}td:first-child{white-space:nowrap}#page{align-self:center} [hidden]{display:none!important}
</style>
</head>
<body>
<main>
<h1>図書台帳 接続テスト</h1><p class="sub">SharePoint LiveData ／ 読み取り専用 ／ 取得行数と検索動作の検証</p>
<section class="panel" aria-label="接続状況">
<div class="stats"><div><div class="small">取得件数（Listsの総件数とは要照合）</div><div class="number" id="count">—</div></div><div><div class="small">取得列数</div><div class="number" id="cols">—</div></div></div>
<p id="status" role="status">接続を確認しています。</p><p id="warning" class="warn" hidden></p>
<p class="small" id="fields"></p><button type="button" id="refresh" class="secondary">最新データを再取得</button>
</section>
<section class="panel" aria-label="検索">
<label for="q">キーワード（取得した全列を対象・空白区切りAND）</label>
<div class="controls"><input id="q" type="search" placeholder="キーワードを入力" disabled><button type="button" id="search" disabled>検索</button><button type="button" id="clear" class="secondary" disabled>クリア</button></div>
<p id="result" role="status">検索条件を入力してください。</p>
<div class="tablewrap"><table id="table" hidden><thead id="head"></thead><tbody id="body"></tbody></table></div>
<div class="controls" id="pager" hidden><button type="button" id="prev" class="secondary">前へ</button><span id="page" class="small"></span><button type="button" id="next" class="secondary">次へ</button></div>
</section>
</main>
<script>
(function(){
'use strict';
const $=id=>document.getElementById(id);
const fmt=n=>n.toLocaleString('ja-JP');
const normalize=v=>String(v==null?'':v).normalize('NFKC').toLowerCase();
const pageSize=100;
let headers=[], rows=[], indexed=[], matches=[], page=0;
function error(msg){$('status').className='error';$('status').textContent=msg;}
function cell(tag,value){const node=document.createElement(tag);node.textContent=String(value==null?'':value);return node;}
function render(){
 $('body').replaceChildren();
 $('table').hidden=matches.length===0;$('pager').hidden=matches.length===0;
 if(!matches.length)return;
 const start=page*pageSize, end=Math.min(start+pageSize,matches.length), frag=document.createDocumentFragment();
 for(let i=start;i<end;i++){const tr=document.createElement('tr');for(const v of matches[i])tr.appendChild(cell('td',v));frag.appendChild(tr);}
 $('body').appendChild(frag);$('page').textContent=fmt(start+1)+' ～ '+fmt(end)+' / '+fmt(matches.length)+' 件';$('prev').disabled=page===0;$('next').disabled=end>=matches.length;
}
function search(){
 const terms=normalize($('q').value).trim().split(/\s+/).filter(Boolean);
 page=0;matches=terms.length?rows.filter((_,i)=>terms.every(t=>indexed[i].some(v=>v.includes(t)))):[];
 $('result').textContent=terms.length?'検索結果：'+fmt(matches.length)+'件':'検索条件を入力してください。';render();
}
$('search').addEventListener('click',search);$('clear').addEventListener('click',()=>{$('q').value='';search();$('q').focus();});$('q').addEventListener('keydown',e=>{if(e.key==='Enter'){e.preventDefault();search();}});
$('prev').addEventListener('click',()=>{if(page>0){page--;render();}});$('next').addEventListener('click',()=>{if((page+1)*pageSize<matches.length){page++;render();}});
$('refresh').addEventListener('click',()=>{if(parent===window){$('status').textContent='公開されたSharePoint HTMLページから実行してください。';return;}parent.postMessage({type:'ka-html-viewer-refresh'},'*');});
try{
 const manifest=JSON.parse(document.querySelector('.ka-livedata-manifest').textContent)[0];
 if(manifest.webUrl.includes('YOURTENANT')||manifest.listId==='00000000-0000-0000-0000-000000000000'){error('HTML内の接続設定を実際のサイトURL・リストGUIDに変更してください。');return;}
 const entry=(window.__LD_RESULTS__||{})[manifest.spItemUrl];
 if(!entry){error('LiveDataが提供されていません。HTMLを公開後に開いているか、接続設定が正しいか確認してください。');return;}
 if(entry.error){error('取得エラー：'+entry.error+(entry.errorCode?' ('+entry.errorCode+')':''));return;}
 if(entry.format!=='rows')throw new Error('想定外のデータ形式：'+entry.format);
 const data=JSON.parse(entry.content);
 if(!Array.isArray(data.headers)||!Array.isArray(data.rows)||!data.rows.every(r=>Array.isArray(r)&&r.length===data.headers.length))throw new Error('行・列の形式が想定と異なります。');
 headers=data.headers;rows=data.rows;indexed=rows.map(r=>r.map(normalize));
 $('count').textContent=fmt(rows.length);$('cols').textContent=fmt(headers.length);$('fields').textContent='取得列：'+headers.join(' / ');
 $('status').textContent='データを受信しました。全件取得できたか、AccessまたはListsの登録件数と照合してください。';
 if(entry.warning){$('warning').hidden=false;$('warning').textContent='取得時の警告：'+entry.warning;}
 const tr=document.createElement('tr');headers.forEach(h=>tr.appendChild(cell('th',h)));$('head').appendChild(tr);
 ['q','search','clear'].forEach(id=>$(id).disabled=false);
}catch(e){error('処理エラー：'+e.message);}
})();
</script>
</body>
</html>
