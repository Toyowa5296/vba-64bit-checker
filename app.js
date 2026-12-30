import {sample,analyze} from './checker.js';
const $=id=>document.getElementById(id);
const input=$('code'), results=$('results');
let latest=null;
function el(tag,className,content){const e=document.createElement(tag);if(className)e.className=className;if(content!==undefined)e.textContent=content;return e;}
function updateLines(){const count=input.value.split('\n').length;$('nums').textContent=Array.from({length:count},(_,i)=>i+1).join('\n');$('nums').scrollTop=input.scrollTop;$('lines').textContent=(input.value?count:0)+' 行';}
function empty(title,body){const box=el('div','empty');box.append(el('span','empty-icon','✓'),el('h3','',title),el('p','',body));results.replaceChildren(box);}
function reset(){latest=null;$('summary').textContent='コードが更新されました。チェックしてください';for(const id of ['errors','reviews','count'])$(id).textContent='—';$('filter').hidden=true;empty('解析結果がここに表示されます','コードを入力してチェックしてください。');updateLines();}
async function copy(value,button){try{await navigator.clipboard.writeText(value);button.textContent='コピー済み';setTimeout(()=>button.textContent=button.id==='copyAll'?'修正候補をまとめてコピー':'コピー',1600);}catch{const ta=el('textarea');ta.value=value;ta.style.position='fixed';ta.style.opacity='0';document.body.append(ta);ta.select();try{if(!document.execCommand('copy'))throw Error();button.textContent='コピー済み';}catch{button.textContent='コピーできませんでした';}ta.remove();}}
function run(){
  if(!input.value.trim()){reset();$('summary').textContent='VBAコードを入力してください';input.focus();return;}
  if(input.value.length>500000){reset();$('summary').textContent='コードが長すぎます。50万文字以下に分割してください';return;}
  latest=analyze(input.value);const {results:items,declCount,skipped}=latest;
  $('errors').textContent=items.filter(x=>x.severity==='error').length;$('reviews').textContent=items.filter(x=>x.severity==='review').length;$('count').textContent=declCount;
  $('summary').textContent='64bit対象の宣言 '+declCount+'件'+(skipped?' / 対象外 '+skipped+'件':'')+' ・ '+(items.length?'問題候補 '+items.length+'件':'指摘なし');
  results.replaceChildren();
  if(!items.length){empty(declCount?'登録済みルールで指摘なし':'対象のAPI宣言なし',declCount?'完全な互換性を保証するものではありません。VBEでコンパイルし実環境で確認してください。':'Declare文が含まれていないか、64bit環境では無効な条件分岐内にあります。');}
  for(const item of items){
    const card=el('article','issue'),body=el('div','issue-body'),head=el('div','issue-head');
    head.append(el('span','chip '+(item.severity==='review'?'review':''),item.severity==='review'?'要確認':'要修正'),el('span','line',item.line+' 行目'));
    body.append(head,el('h3','',item.title),el('p','',item.detail));if(item.original)body.append(el('pre','original',item.original));card.append(body);
    if(item.suggestion){const box=el('div','suggestion'),top=el('div','suggestion-title'),btn=el('button','copy','コピー');btn.addEventListener('click',()=>copy(item.suggestion,btn));top.append(el('span','','修正候補（要検証）'),btn);box.append(top,el('pre','',item.suggestion));card.append(box);}
    results.append(card);
  }
  $('filter').hidden=!items.some(x=>x.suggestion);
}
input.addEventListener('input',reset);input.addEventListener('scroll',()=>{$('nums').scrollTop=input.scrollTop;});input.addEventListener('keydown',e=>{if(e.key==='Tab'){e.preventDefault();input.setRangeText('    ',input.selectionStart,input.selectionEnd,'end');reset();}if((e.ctrlKey||e.metaKey)&&e.key==='Enter'){e.preventDefault();run();}});
$('sample').onclick=()=>{input.value=sample;reset();run();};$('clear').onclick=()=>{input.value='';reset();input.focus();};$('run').onclick=run;$('copyAll').onclick=()=>copy(latest.results.filter(x=>x.suggestion).map(x=>x.suggestion).join('\n\n'),$('copyAll'));
updateLines();
