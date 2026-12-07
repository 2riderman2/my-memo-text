<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>図書検索システム</title>
<!-- 設定1：接続先と取得・表示順
 spItemUrl / webUrl / listId を接続テストで成功した値に変更してください。
 select の並び順が検索結果の表示順です。順番の変更は select だけでOK。
 内部名の変更・列の追加時は設定2（column-settings）も合わせて変更してください。 -->
<script type="application/json" class="ka-livedata-manifest">
[
  {
    "kind": "list",
    "spItemUrl": "list:https://YOURTENANT.sharepoint.com/sites/YOURSITE/00000000-0000-0000-0000-000000000000",
    "webUrl": "https://YOURTENANT.sharepoint.com/sites/YOURSITE",
    "listId": "00000000-0000-0000-0000-000000000000",
    "select": [
      "Title",
      "Edition",
      "Author",
      "Publisher",
      "PublishDate",
      "Office",
      "Shelf",
      "BookNo"
    ],
    "top": 100000
  }
]
</script>
<!-- 設定2：内部名と表示名・検索用途・列幅の対応。
 field: 内部名、label: 表示名、role: 検索の役割（title / author / publisher / office）、width: 列幅。
 role は検索対象の4列だけに指定。表示順は設定1の select で決まります。
 内部名を変更するときは select と field の両方を変更してください。 -->
<script type="application/json" id="column-settings">
[
  { "field": "Title",       "label": "図書名",     "role": "title",     "width": "28%" },
  { "field": "Edition",     "label": "年版・号等",                     "width": "10%" },
  { "field": "Author",      "label": "著者",       "role": "author",    "width": "12%" },
  { "field": "Publisher",   "label": "出版社",     "role": "publisher", "width": "12%" },
  { "field": "PublishDate", "label": "出版年月日",                     "width": "12%" },
  { "field": "Office",      "label": "保管課室",   "role": "office",    "width": "10%" },
  { "field": "Shelf",       "label": "保管棚",                         "width": "7%" },
  { "field": "BookNo",      "label": "図書番号",                       "width": "9%" }
]
</script>
<style>
*{box-sizing:border-box}body{margin:0;background:#f3f6fa;color:#24364a;font:15px/1.6 "Yu Gothic UI",Meiryo,system-ui,sans-serif}main{max-width:1440px;margin:auto;padding:24px 26px 40px}header{display:flex;align-items:center;justify-content:space-between;gap:18px;flex-wrap:wrap;margin-bottom:18px}h1{margin:0;color:#153c60;font-size:27px;letter-spacing:.03em}h2{font-size:17px;margin:0 0 14px}p{margin:0}.muted{color:#526579;font-size:13px}.panel{background:white;border:1px solid #dce4ec;border-radius:10px;padding:20px;margin-bottom:16px}.data-info{font-size:13px;color:#526579;margin:0 0 14px;display:flex;gap:12px;flex-wrap:wrap;align-items:center}.data-info .warning{flex-basis:100%}.error{color:#a12525;overflow-wrap:anywhere;white-space:pre-wrap}.warning{color:#805400;background:#fff7e5;border-left:3px solid #c38a24;padding:10px 12px;white-space:pre-wrap;overflow-wrap:anywhere;margin-top:10px}.fields{display:grid;grid-template-columns:2fr 1fr 1fr 1fr;gap:16px}label{display:block;font-weight:600;margin-bottom:5px}input{width:100%;min-width:0;padding:11px 12px;border:1px solid #9cabbc;border-radius:6px;background:#fff;color:inherit;font:inherit}input:focus,button:focus-visible{outline:3px solid #8dbce5;outline-offset:2px}.actions{display:flex;gap:9px;flex-wrap:wrap;margin-top:17px;align-items:center}button{font:inherit;font-weight:600;cursor:pointer;border:1px solid #245780;background:#245780;color:#fff;border-radius:6px;padding:9px 20px}button.secondary{background:#fff;color:#245780;border-color:#a2b6c8}button:disabled{opacity:.45;cursor:default}.resultbar{display:flex;justify-content:space-between;align-items:baseline;flex-wrap:wrap;gap:10px;margin-bottom:12px}.resultbar h2{margin:0}.resultcount{font-weight:700;font-variant-numeric:tabular-nums;color:#153c60}.tablewrap{overflow:auto}table{width:100%;border-collapse:collapse;min-width:1040px;text-align:left}th,td{padding:10px 12px;border-bottom:1px solid #e2e8ee;vertical-align:top;overflow-wrap:anywhere}th{background:#eaf0f6;color:#254661;font-size:14px}td[data-role=title]{font-weight:600}tbody tr:nth-child(even){background:#f8fafc}tbody tr:hover{background:#edf5fc}.office-filter{position:relative;min-width:0}.office-filter summary{list-style:none;cursor:pointer;border:1px solid #9cabbc;border-radius:6px;padding:11px 12px;display:flex;align-items:center;justify-content:space-between;gap:8px;min-height:48px;background:#fff}.office-filter summary::-webkit-details-marker{display:none}.office-filter summary:after{content:'▾';color:#526579;flex:none}.office-filter[open] summary:after{content:'▴'}.office-filter summary:focus-visible{outline:3px solid #8dbce5;outline-offset:2px}.office-filter summary[aria-disabled=true]{opacity:.55;cursor:default}.office-summary-text{overflow:hidden;text-overflow:ellipsis;white-space:nowrap}.office-menu{position:absolute;top:calc(100% + 5px);right:0;width:max(100%,240px);max-width:calc(100vw - 54px);z-index:20;background:#fff;border:1px solid #a2b6c8;border-radius:7px;box-shadow:0 5px 18px #24364a26;padding:8px}.office-options{max-height:260px;overflow:auto;overscroll-behavior:contain}.office-menu label{display:flex;align-items:flex-start;gap:9px;margin:0;padding:8px;font-weight:400;cursor:pointer;overflow-wrap:anywhere}.office-menu label:hover{background:#edf5fc}.office-menu input[type=checkbox]{width:17px;height:17px;flex:none;margin:4px 0 0;accent-color:#245780}.office-all{border-bottom:1px solid #dce4ec;margin-bottom:4px!important;font-weight:600!important}.office-menu-footer{display:flex;justify-content:space-between;align-items:center;padding:8px 5px 2px;border-top:1px solid #dce4ec;gap:6px}.office-menu-footer button{padding:4px 11px}.empty{padding:38px 10px;text-align:center;color:#627488;background:#f8fafc;border:1px dashed #d8e2ec;border-radius:6px}.pager{display:flex;justify-content:flex-end;align-items:center;gap:12px;margin-top:14px;flex-wrap:wrap}.pager button{padding:6px 14px}[hidden]{display:none!important}@media(min-width:701px) and (max-width:1000px){.fields{grid-template-columns:1fr 1fr}}@media(max-width:700px){main{padding:16px 12px 25px}.panel{padding:15px}.fields{grid-template-columns:1fr}h1{font-size:23px}}
</style>
</head>
<body>
<main>
<header><div><h1>図書検索システム</h1><p class="muted">図書台帳から必要な図書を検索できます。</p></div><button type="button" class="secondary" id="refresh" disabled>最新データを取得</button></header>
<div class="data-info"><span id="status" role="status">図書データを読み込んでいます。</span><span id="stamp"></span><p class="warning" id="warning" hidden role="alert"></p></div>
<section class="panel" aria-label="検索条件">
<h2>検索条件</h2>
<div id="searchConditions">
<div class="fields">
<div><label for="title">図書名</label><input type="search" id="title" placeholder="例：相続税 実務" disabled></div>
<div><label for="author">著者</label><input type="search" id="author" placeholder="例：山田" disabled></div>
<div><label for="publisher">出版社</label><input type="search" id="publisher" placeholder="例：中央" disabled></div>
<div><label id="officeLabel">保管課室</label>
<details class="office-filter" id="officeFilter"><summary id="officeSummary" aria-labelledby="officeLabel officeSummaryText" aria-disabled="true"><span class="office-summary-text" id="officeSummaryText">すべて</span></summary>
<div class="office-menu"><label class="office-all"><input type="checkbox" id="officeAll" checked disabled>すべて</label><div class="office-options" id="officeOptions" role="group" aria-label="保管課室の選択"></div><div class="office-menu-footer"><span class="muted" id="officeCount"></span><button type="button" class="secondary" id="officeClose">閉じる</button></div></div></details></div>
</div>
<div class="actions"><button type="button" id="search" disabled>検索する</button><button type="button" class="secondary" id="clear" disabled>クリア</button><span class="muted">部分一致・複数の検索条件は AND（保管課室内は OR）</span></div>
</div>
</section>
<section class="panel" aria-label="検索結果">
<div class="resultbar"><h2>検索結果</h2><span id="resultcount" class="resultcount" role="status" hidden></span></div>
<div id="empty" class="empty">検索条件を入力してください。</div>
<div class="tablewrap" id="tablewrap" hidden><table><thead><tr id="columnHeaders"></tr></thead><tbody id="body"></tbody></table></div>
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
// 列の役割を内部名から解決し、列位置を固定しない。
let columns=[],roleIndex=new Map();
function configureColumns(select){
 if(!Array.isArray(select)||!select.length||select.some(x=>typeof x!=='string'||!x.trim())||new Set(select).size!==select.length)throw new Error('select に重複のない内部列名を指定してください。');
 const definitions=JSON.parse($('column-settings').textContent);
 if(!Array.isArray(definitions)||definitions.some(c=>!c||typeof c.field!=='string'||!c.field.trim()||typeof c.label!=='string'||!c.label.trim()))throw new Error('column-settings の field と label を確認してください。');
 const byField=new Map(definitions.map(c=>[c.field,c]));
 if(byField.size!==definitions.length)throw new Error('column-settings に重複する内部列名があります。');
 const missing=select.filter(name=>!byField.has(name));
 if(missing.length)throw new Error('column-settings に設定がない内部列名：'+missing.join('、'));
 columns=select.map(name=>byField.get(name));
 roleIndex=new Map();
 for(const [index,c] of columns.entries()){
  if(c.role){
   if(![...fields,'office'].includes(c.role))throw new Error('未対応の検索用途：'+c.role);
   if(roleIndex.has(c.role))throw new Error('重複する検索用途：'+c.role);
   roleIndex.set(c.role,index);
  }
 }
 for(const role of [...fields,'office'])if(!roleIndex.has(role))throw new Error('検索に必要な列がありません：'+role);
 const header=$('columnHeaders');header.replaceChildren();
 for(const c of columns){const th=document.createElement('th');th.scope='col';th.textContent=c.label;if(c.width)th.style.width=c.width;header.appendChild(th);}
}
const officeKey=v=>String(v??'').trim();
let offices=[],selectedOffices=new Set(),officeKeys=[],officeChecks=new Map();
function updateOfficeUI(){
 const n=selectedOffices.size,total=offices.length,all=n===total;
 $('officeAll').checked=all;$('officeAll').indeterminate=n>0&&!all;
 for(const [key,check] of officeChecks)check.checked=selectedOffices.has(key);
 $('officeSummaryText').textContent=all?'すべて':n===0?'選択なし':n===1?([...selectedOffices][0]||'（未設定）'):fmt(n)+' 課室を選択';
 $('officeCount').textContent=fmt(n)+' / '+fmt(total)+' 件選択';
}
function selectAllOffices(checked){selectedOffices=new Set(checked?offices:[]);updateOfficeUI();}
function initOffices(){
 officeKeys=rows.map(r=>officeKey(r[roleIndex.get('office')]));
 offices=[...new Set(officeKeys)].sort((a,b)=>!a?(!b?0:1):!b?-1:a.localeCompare(b,'ja',{numeric:true}));
 officeChecks=new Map();const list=$('officeOptions');list.replaceChildren();
 for(const key of offices){
  const label=document.createElement('label'),check=document.createElement('input');check.type='checkbox';
  const name=document.createElement('span');name.textContent=key||'（未設定）';
  check.addEventListener('change',()=>{if(check.checked)selectedOffices.add(key);else selectedOffices.delete(key);updateOfficeUI();});
  label.append(check,name);list.appendChild(label);officeChecks.set(key,check);
 }
 $('officeSummary').setAttribute('aria-disabled','false');$('officeAll').disabled=false;selectAllOffices(true);
}
$('officeAll').addEventListener('change',()=>selectAllOffices($('officeAll').checked));
$('officeSummary').addEventListener('click',e=>{if($('officeSummary').getAttribute('aria-disabled')==='true')e.preventDefault();});
function closeOffice(restoreFocus=false){$('officeFilter').open=false;if(restoreFocus)$('officeSummary').focus();}
$('officeClose').addEventListener('click',()=>closeOffice(true));
document.addEventListener('click',e=>{if(!$('officeFilter').contains(e.target))closeOffice();});
$('officeFilter').addEventListener('keydown',e=>{if(e.key==='Escape'){e.preventDefault();closeOffice(true);}});

function fail(msg){
 $('status').className='error';$('status').textContent=msg;
 $('empty').textContent='図書データを取得できないため検索できません。';
 [...fields,'search','clear'].forEach(id=>$(id).disabled=true);$('officeSummary').setAttribute('aria-disabled','true');$('officeAll').disabled=true;closeOffice();
}
function warn(msg){$('warning').hidden=false;$('warning').textContent=msg;}
function init(data){
 rows=data;keys=rows.map(r=>fields.map(role=>norm(r[roleIndex.get(role)])));initOffices();
 $('status').textContent='検索対象：'+fmt(rows.length)+' 件';
 $('stamp').textContent='読込時刻：'+new Date().toLocaleString('ja-JP');
 [...fields,'search','clear'].forEach(id=>$(id).disabled=false);
}
function render(){
 const body=$('body');body.replaceChildren();
 $('tablewrap').hidden=matches.length===0;$('pager').hidden=matches.length===0;$('empty').hidden=matches.length>0;
 if(!matches.length)return;
 const start=page*pageSize,end=Math.min(start+pageSize,matches.length),frag=document.createDocumentFragment();
 for(let i=start;i<end;i++){const tr=document.createElement('tr');for(const [index,c] of columns.entries()){const v=rows[matches[i]][index];const td=document.createElement('td');td.textContent=String(v??'');if(c.role)td.dataset.role=c.role;tr.appendChild(td);}frag.appendChild(tr);}
 body.appendChild(frag);$('page').textContent=fmt(start+1)+' ～ '+fmt(end)+' / '+fmt(matches.length)+' 件';$('prev').disabled=page===0;$('next').disabled=end>=matches.length;
}
function search(){
 const conditions=fields.map(id=>terms($(id).value));const allOffices=selectedOffices.size===offices.length;const active=conditions.some(a=>a.length)||!allOffices;matches=[];page=0;closeOffice();
 if(active)for(let i=0;i<keys.length;i++){if((allOffices||selectedOffices.has(officeKeys[i]))&&conditions.every((list,j)=>list.every(t=>keys[i][j].includes(t))))matches.push(i);}
 $('resultcount').hidden=!active;$('resultcount').textContent='該当 '+fmt(matches.length)+' 件';$('empty').textContent=active?(selectedOffices.size===0&&offices.length>0?'保管課室を1つ以上選択してください。':'該当する図書がありません。'):'検索条件を入力してください。';render();
}
$('search').addEventListener('click',search);
fields.forEach(id=>$(id).addEventListener('keydown',e=>{if(e.key==='Enter'&&!e.isComposing&&e.keyCode!==229){e.preventDefault();if(!$('search').disabled)search();}}));
$('clear').addEventListener('click',()=>{fields.forEach(id=>$(id).value='');selectAllOffices(true);search();$('title').focus();});
$('prev').addEventListener('click',()=>{if(page>0){page--;render();}});
$('next').addEventListener('click',()=>{if((page+1)*pageSize<matches.length){page++;render();}});
$('refresh').addEventListener('click',()=>{if(parent!==window){parent.postMessage({type:'ka-html-viewer-refresh'},'*');$('refresh').disabled=true;$('status').textContent='最新データを取得しています。';setTimeout(()=>{$('refresh').disabled=false;$('status').textContent='検索対象：'+fmt(rows.length)+' 件（再取得されない場合はページを再読み込みしてください）';},6000);}});
try{
 const cfg=JSON.parse(document.querySelector('.ka-livedata-manifest').textContent)[0];
 const placeholder=cfg.webUrl.includes('YOURTENANT')||cfg.listId==='00000000-0000-0000-0000-000000000000';
 if(parent!==window)$('refresh').disabled=false;
 if(placeholder){fail('HTML冒頭の spItemUrl、webUrl、listId を実際の値に変更してください。');return;}
 configureColumns(cfg.select);
 const entry=(window.__LD_RESULTS__||{})[cfg.spItemUrl];
 if(!entry){fail('図書データを受信できませんでした。公開されたSharePointのHTMLページから開いてください。');return;}
 if(entry.error){fail('LiveData取得エラー：'+entry.error+(entry.errorCode?' ('+entry.errorCode+')':''));return;}
 if(entry.format!=='rows')throw new Error('想定外のデータ形式：'+entry.format);
 const data=JSON.parse(entry.content);
 if(!Array.isArray(data.headers)||!Array.isArray(data.rows))throw new Error('行・列のデータ形式が想定と異なります。');
 const indexes=cfg.select.map(name=>data.headers.indexOf(name));
 if(indexes.some(i=>i<0))throw new Error('取得できない内部列名：'+cfg.select.filter((_,i)=>indexes[i]<0).join('、')+'\n実際の取得列：'+data.headers.join('、'));
 if(!data.rows.every(r=>Array.isArray(r)&&r.length===data.headers.length))throw new Error('行の列数が一致しません。');
 init(data.rows.map(r=>indexes.map(i=>r[i])));
 if(entry.warning||rows.length>=100000)warn((entry.warning?'取得時の警告：'+entry.warning+'\n':'')+'全件を取得できていない可能性があります。登録総件数と照合してください。');
}catch(e){fail('処理エラー：'+e.message);}
})();
</script>
</body>
</html>
