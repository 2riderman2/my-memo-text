<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>図書検索システム</title>
<!-- 接続設定：spItemUrl / webUrl / listId を接続テストで成功した値に変更。
 select は次の順番を維持して、実際の内部名に変更するだけでOK。
 図書番号、図書名、著者、出版社、保管課室 の順。 -->
<script type="application/json" class="ka-livedata-manifest">
[
  {
    "kind": "list",
    "spItemUrl": "list:https://YOURTENANT.sharepoint.com/sites/YOURSITE/00000000-0000-0000-0000-000000000000",
    "webUrl": "https://YOURTENANT.sharepoint.com/sites/YOURSITE",
    "listId": "00000000-0000-0000-0000-000000000000",
    "select": ["BookNo", "Title", "Author", "Publisher", "Office"],
    "top": 100000
  }
]
</script>
<style>
*{box-sizing:border-box}body{margin:0;background:#f3f6fa;color:#24364a;font:15px/1.6 "Yu Gothic UI",Meiryo,system-ui,sans-serif}main{max-width:1280px;margin:auto;padding:24px 26px 40px}header{display:flex;align-items:center;justify-content:space-between;gap:18px;flex-wrap:wrap;margin-bottom:18px}h1{margin:0;color:#153c60;font-size:27px;letter-spacing:.03em}h2{font-size:17px;margin:0 0 14px}p{margin:0}.muted{color:#526579;font-size:13px}.panel{background:white;border:1px solid #dce4ec;border-radius:10px;padding:20px;margin-bottom:16px}.stats{display:flex;gap:18px;align-items:center;flex-wrap:wrap}.total{font-size:24px;color:#153c60;font-weight:700;font-variant-numeric:tabular-nums}.source{font-size:12px;padding:3px 9px;background:#e9f0f6;color:#28536f;border-radius:5px;font-weight:600}.demo{background:#fff1d1;color:#73520a}.error{color:#a12525;overflow-wrap:anywhere;white-space:pre-wrap}.warning{color:#805400;background:#fff7e5;border-left:3px solid #c38a24;padding:10px 12px;white-space:pre-wrap;overflow-wrap:anywhere;margin-top:10px}.fields{display:grid;grid-template-columns:2fr 1fr 1fr;gap:16px}label{display:block;font-weight:600;margin-bottom:5px}input{width:100%;min-width:0;padding:11px 12px;border:1px solid #9cabbc;border-radius:6px;background:#fff;color:inherit;font:inherit}input:focus,button:focus-visible{outline:3px solid #8dbce5;outline-offset:2px}.actions{display:flex;gap:9px;flex-wrap:wrap;margin-top:17px;align-items:center}button{font:inherit;font-weight:600;cursor:pointer;border:1px solid #245780;background:#245780;color:#fff;border-radius:6px;padding:9px 20px}button.secondary{background:#fff;color:#245780;border-color:#a2b6c8}button:disabled{opacity:.45;cursor:default}.resultbar{display:flex;justify-content:space-between;align-items:baseline;flex-wrap:wrap;gap:10px;margin-bottom:12px}.resultbar h2{margin:0}.resultcount{font-weight:700;font-variant-numeric:tabular-nums;color:#153c60}.tablewrap{overflow:auto}table{width:100%;border-collapse:collapse;min-width:620px;text-align:left}th,td{padding:10px 12px;border-bottom:1px solid #e2e8ee;vertical-align:top;overflow-wrap:anywhere}th{background:#eaf0f6;color:#254661;font-size:14px}td:first-child{white-space:nowrap}td:nth-child(2){font-weight:600}tbody tr:nth-child(even){background:#f8fafc}tbody tr:hover{background:#edf5fc}th:nth-child(1){width:13%}th:nth-child(2){width:39%}th:nth-child(3),th:nth-child(4),th:nth-child(5){width:16%}.empty{padding:38px 10px;text-align:center;color:#627488;background:#f8fafc;border:1px dashed #d8e2ec;border-radius:6px}.pager{display:flex;justify-content:flex-end;align-items:center;gap:12px;margin-top:14px;flex-wrap:wrap}.pager button{padding:6px 14px}[hidden]{display:none!important}@media(max-width:700px){main{padding:16px 12px 25px}.panel{padding:15px}.fields{grid-template-columns:1fr}h1{font-size:23px}}
</style>
</head>
<body>
<main>
<header><div><h1>図書検索システム</h1><p class="muted">図書台帳から必要な図書を検索できます。</p></div><button type="button" class="secondary" id="refresh" disabled>最新データを取得</button></header>
<section class="panel" aria-label="データ取得状況">
<div class="stats"><span class="source" id="source">接続確認中</span><span class="muted">取得件数 <strong class="total" id="total">—</strong> 件</span><span class="muted" id="stamp"></span></div>
<p class="muted" id="status" role="status">データを確認しています。</p><p class="warning" id="warning" hidden role="alert"></p>
</section>
<section class="panel" aria-label="検索条件">
<h2>検索条件</h2>
<form id="form">
<div class="fields">
<div><label for="title">図書名</label><input type="search" id="title" placeholder="例：相続税 実務" disabled></div>
<div><label for="author">著者</label><input type="search" id="author" placeholder="例：山田" disabled></div>
<div><label for="publisher">出版社</label><input type="search" id="publisher" placeholder="例：中央" disabled></div>
</div>
<div class="actions"><button type="submit" id="search" disabled>検索する</button><button type="button" class="secondary" id="clear" disabled>クリア</button><span class="muted">部分一致・複数の条件は AND 検索（空白区切りも AND）</span></div>
</form>
</section>
<section class="panel" aria-label="検索結果">
<div class="resultbar"><h2>検索結果</h2><span id="resultcount" class="resultcount" role="status" hidden></span></div>
<div id="empty" class="empty">検索条件を入力してください。</div>
<div class="tablewrap" id="tablewrap" hidden><table><thead><tr><th scope="col">図書番号</th><th scope="col">図書名</th><th scope="col">著者</th><th scope="col">出版社</th><th scope="col">保管課室</th></tr></thead><tbody id="body"></tbody></table></div>
<div class="pager" id="pager" hidden><button type="button" class="secondary" id="prev">前へ</button><span class="muted" id="page"></span><button type="button" class="secondary" id="next">次へ</button></div>
</section>
</main>
<script>
(function(){
'use strict';
const $=id=>document.getElementById(id);
const fmt=n=>n.toLocaleString('ja-JP');
const norm=v=>String(v??'').normalize('NFKC').toLowerCase().replace(/[\u30a1-\u30f6]/g,c=>String.fromCharCode(c.charCodeAt(0)-96));
const terms=v=>norm(v).trim().split(/\s+/).filter(Boolean);
const pageSize=100;
let rows=[], keys=[], matches=[], page=0;
const fields=['title','author','publisher'];
const demoRows=[['00001','令和８年版 相続税の実務','山田太郎','中央出版','審理課'],['00002','法人税法逐条解説','鈴木一郎','法務出版','総務課'],['00003','相続税・贈与税事例集','佐藤次郎','中央出版','資料室'],['00004','民法総則','山田太郎','法務出版','図書室'],['00005','相続税申告の手引','田中一郎','税務出版','資料室'],['00006','データ分析の基礎','高橋花子','中央出版','総務課']];
function fail(msg){$('source').textContent='取得エラー';$('status').className='error';$('status').textContent=msg;$('empty').textContent='データを取得できないため検索できません。';}
function warn(msg){$('warning').hidden=false;$('warning').textContent=msg;}
function init(data,isDemo){
 rows=data;keys=rows.map(r=>[norm(r[1]),norm(r[2]),norm(r[3])]);
 $('source').textContent=isDemo?'サンプルデータ':'Lists 接続';$('source').classList.toggle('demo',isDemo);
 $('total').textContent=fmt(rows.length);
 $('stamp').textContent=isDemo?'架空データ':'読込時刻：'+new Date().toLocaleString('ja-JP');
 $('status').textContent=isDemo?'ローカル確認用の架空データです。SharePointのデータではありません。':'取得完了。登録総件数と取得件数を照合してください。';
 if(isDemo)warn('このファイルは接続先が未設定です。HTML冒頭の設定を変更してSharePointに公開してください。');
 [...fields,'search','clear'].forEach(id=>$(id).disabled=false);
}
function render(){
 const body=$('body');body.replaceChildren();
 $('tablewrap').hidden=matches.length===0;$('pager').hidden=matches.length===0;$('empty').hidden=matches.length>0;
 if(!matches.length)return;
 const start=page*pageSize,end=Math.min(start+pageSize,matches.length),frag=document.createDocumentFragment();
 for(let i=start;i<end;i++){const tr=document.createElement('tr');for(const v of rows[matches[i]]){const td=document.createElement('td');td.textContent=String(v??'');tr.appendChild(td);}frag.appendChild(tr);}
 body.appendChild(frag);$('page').textContent=fmt(start+1)+' ～ '+fmt(end)+' / '+fmt(matches.length)+' 件';$('prev').disabled=page===0;$('next').disabled=end>=matches.length;
}
function search(){
 const conditions=fields.map(id=>terms($(id).value));const active=conditions.some(a=>a.length);matches=[];page=0;
 if(active)for(let i=0;i<keys.length;i++){if(conditions.every((list,j)=>list.every(t=>keys[i][j].includes(t))))matches.push(i);}
 $('resultcount').hidden=!active;$('resultcount').textContent='該当 '+fmt(matches.length)+' 件';$('empty').textContent=active?'該当する図書がありません。':'検索条件を入力してください。';render();
}
$('form').addEventListener('submit',e=>{e.preventDefault();if(!$('search').disabled)search();});
$('clear').addEventListener('click',()=>{fields.forEach(id=>$(id).value='');search();$('title').focus();});
$('prev').addEventListener('click',()=>{if(page>0){page--;render();}});
$('next').addEventListener('click',()=>{if((page+1)*pageSize<matches.length){page++;render();}});
$('refresh').addEventListener('click',()=>{if(parent!==window){parent.postMessage({type:'ka-html-viewer-refresh'},'*');$('refresh').disabled=true;$('status').textContent='最新データの取得を要求しました。';}});
try{
 const cfg=JSON.parse(document.querySelector('.ka-livedata-manifest').textContent)[0];
 const localPreview=location.protocol==='file:' && parent===window;
 const placeholder=cfg.webUrl.includes('YOURTENANT')||cfg.listId==='00000000-0000-0000-0000-000000000000';
 if(localPreview&&placeholder){init(demoRows,true);return;}
 if(parent!==window)$('refresh').disabled=false;
 if(placeholder){fail('HTML冒頭の spItemUrl、webUrl、listId を実際の値に変更してください。');return;}
 if(!Array.isArray(cfg.select)||cfg.select.length!==5||new Set(cfg.select).size!==5)throw new Error('select に5つの異なる内部列名を指定してください。');
 const entry=(window.__LD_RESULTS__||{})[cfg.spItemUrl];
 if(!entry){fail('LiveDataがありません。接続設定を確認し、公開されたSharePointのHTMLページから開いてください。');return;}
 if(entry.error){fail('LiveData取得エラー：'+entry.error+(entry.errorCode?' ('+entry.errorCode+')':''));return;}
 if(entry.format!=='rows')throw new Error('想定外のデータ形式：'+entry.format);
 const data=JSON.parse(entry.content);
 if(!Array.isArray(data.headers)||!Array.isArray(data.rows))throw new Error('行・列のデータ形式が想定と異なります。');
 const indexes=cfg.select.map(name=>data.headers.indexOf(name));
 if(indexes.some(i=>i<0))throw new Error('取得できない内部列名：'+cfg.select.filter((_,i)=>indexes[i]<0).join('、')+'\n実際の取得列：'+data.headers.join('、'));
 if(!data.rows.every(r=>Array.isArray(r)&&r.length===data.headers.length))throw new Error('行の列数が一致しません。');
 init(data.rows.map(r=>indexes.map(i=>r[i])),false);
 if(entry.warning||rows.length>=100000)warn((entry.warning?'取得時の警告：'+entry.warning+'\n':'')+'全件を取得できていない可能性があります。登録総件数と照合してください。');
}catch(e){fail('処理エラー：'+e.message);}
})();
</script>
</body>
</html>
