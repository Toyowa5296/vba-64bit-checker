/* All analysis is local. No code is sent over the network. */
export const sample = `Option Explicit

Private Declare Function GetActiveWindow Lib "user32" () As Long

Private Declare PtrSafe Function GetWindowText Lib "user32" Alias "GetWindowTextA" ( _
    ByVal hwnd As Long, ByVal lpString As String, _
    ByVal cch As Long) As Long

Private Declare Function GetTickCount Lib "kernel32" () As Long

#If VBA7 Then
    Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#Else
    Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#End If`;
// API entry points: exact DLL + export name. Pointer positions are zero based.
const catalog = {};
function add(dll,names,returns,params,count){
  names.split(' ').forEach(n=>catalog[dll+':'+n.toLowerCase()]={returns,params,count});
}
add('user32','GetActiveWindow GetForegroundWindow GetDesktopWindow GetCapture',true,[],0);
add('user32','FindWindowA FindWindowW',true,[],2);
add('user32','GetWindowTextA GetWindowTextW',false,[0],3);
add('user32','GetWindowTextLengthA GetWindowTextLengthW IsWindow DestroyWindow',false,[0],1);
add('user32','ShowWindow',false,[0],2);
add('user32','GetWindow',true,[0],2);
add('user32','SetParent',true,[0,1],2);
add('user32','GetParent',true,[0],1);
add('user32','GetDC',true,[0],1);
add('user32','ReleaseDC',false,[0,1],2);
add('user32','GetWindowLongPtrA GetWindowLongPtrW',true,[0],2);
add('user32','SetWindowLongPtrA SetWindowLongPtrW',true,[0,2],3);
add('user32','SendMessageA SendMessageW',true,[0,2,3],4);
add('kernel32','GetCurrentProcess GetCurrentThread',true,[],0);
add('kernel32','GetTickCount GetCurrentProcessId GetCurrentThreadId GetLastError',false,[],0);
add('kernel32','Sleep',false,[],1);
add('kernel32','CloseHandle',false,[0],1);
add('kernel32','LoadLibraryA LoadLibraryW GetModuleHandleA GetModuleHandleW',true,[],1);
add('kernel32','FreeLibrary',false,[0],1);
add('kernel32','GetProcAddress',true,[0],2);
add('kernel32','OpenProcess',true,[],3);
add('kernel32','GlobalAlloc LocalAlloc',true,[1],2);
add('kernel32','GlobalFree LocalFree GlobalLock',true,[0],1);
add('kernel32','GlobalUnlock',false,[0],1);
add('ole32','CoCreateGuid',false,[],1);
const stripComment=s=>{let quoted=false;for(let i=0;i<s.length;i++){if(s[i]==='"'){if(quoted&&s[i+1]==='"'){i++;continue;}quoted=!quoted;}if(!quoted&&s[i]==="'")return s.slice(0,i);}return s;};
const and=(a,b)=>a===false||b===false?false:a===true&&b===true?true:null;
const or=(a,b)=>a===true||b===true?true:a===false&&b===false?false:null;
const not=a=>a===null?null:!a;
// Recognize common predefined constants; unknown expressions are explicitly flagged.
function evalCond(raw){
  const s=raw.trim().replace(/^\(([^()]*)\)$/,'$1').trim();
  if(/[()]/.test(s))return null;
  let m=s.match(/^(.+?)\s+Or\s+(.+)$/i);if(m)return or(evalCond(m[1]),evalCond(m[2]));
  m=s.match(/^(.+?)\s+And\s+(.+)$/i);if(m)return and(evalCond(m[1]),evalCond(m[2]));
  m=s.match(/^Not\s+(.+)$/i);if(m)return not(evalCond(m[1]));
  if(/^(VBA7|Win64|Win32|True|-1|1)$/i.test(s))return true;
  if(/^(Mac|False|0)$/i.test(s))return false;
  return null;
}
function splitArgs(s){
  let out=[],start=0,depth=0,quoted=false;
  for(let i=0;i<s.length;i++){const ch=s[i];if(ch==='"'){if(quoted&&s[i+1]==='"'){i++;continue;}quoted=!quoted;}if(quoted)continue;if(ch==='(')depth++;if(ch===')')depth--;if(ch===','&&depth===0){out.push(s.slice(start,i).trim());start=i+1;}}
  if(s.slice(start).trim())out.push(s.slice(start).trim());return out;
}
export function analyze(input){
  const lines=input.replace(/\r\n?/g,'\n').split('\n'), results=[], stack=[];
  let active=true,declCount=0, skipped=0;
  const issue=(line,severity,title,detail,original='',suggestion='')=>results.push({line,severity,title,detail,original,suggestion});
  for(let i=0;i<lines.length;i++){
    const line=i+1,raw=stripComment(lines[i]).trim();
    if(!raw||/^Rem(?:\s|$)/i.test(raw))continue;
    let m=raw.match(/^#If\s+(.+)\s+Then\s*$/i);
    if(m){const v=evalCond(m[1]);stack.push({parent:active,seen:v});active=and(active,v);continue;}
    m=raw.match(/^#ElseIf\s+(.+)\s+Then\s*$/i);
    if(m&&stack.length){const t=stack.at(-1),v=evalCond(m[1]);active=and(t.parent,and(not(t.seen),v));t.seen=or(t.seen,v);continue;}
    if(/^#Else\s*$/i.test(raw)&&stack.length){const t=stack.at(-1);active=and(t.parent,not(t.seen));t.seen=true;continue;}
    if(/^#End\s*If\s*$/i.test(raw)&&stack.length){active=stack.pop().parent;continue;}
    let logical=raw;
    while(/\s_\s*$/.test(logical)&&i+1<lines.length)logical=logical.replace(/\s_\s*$/,' ') +stripComment(lines[++i]).trim();
    if(!/^(?:(?:Public|Private|Friend|Static)\s+)*Declare\s+/i.test(logical)){
      if(active!==false&&/\bDeclare\s+(?:PtrSafe\s+)?(?:Function|Sub)\b/i.test(logical)&&!logical.includes('"'))issue(line,'review','宣言形式を確認','1行に複数の文がある形式は解析対象外です。',logical);
      continue;
    }
    if(active===false){skipped++;continue;}
    declCount++;
    if(active===null)issue(line,'review','条件コンパイルを確認','独自定数や複雑な条件を評価できないため、この宣言が64bit環境で有効か確認してください。',logical);
    const parsed=logical.match(/^((?:(?:Public|Private|Friend|Static)\s+)*Declare\s+)(PtrSafe\s+)?(Function|Sub)\s+(\w+)\s+Lib\s+"([^"]+)"(?:\s+Alias\s+"([^"]+)")?\s*\((.*)\)\s*(?:As\s+(\w+))?\s*$/i);
    const missing=!/^.*?\bDeclare\s+PtrSafe\b/i.test(logical);
    if(!parsed){issue(line,'review','宣言の構文を確認','この宣言形式は自動解析できません。APIの正式なシグネチャを確認してください。',logical);if(missing)issue(line,active===null?'review':'error','PtrSafe がありません','64bit版OfficeではDeclareにPtrSafeが必要です。',logical);continue;}
    const [,prefix,ptr,kind,name,lib,alias,argString,ret]=parsed;
    const dll=lib.toLowerCase().split(/[\\/]/).at(-1).replace(/\.dll$/,'');
    const apiName=(alias||name).toLowerCase();
    const spec=catalog[dll+':'+apiName];
    let modified=logical, problems=[], reviewReasons=[];
    const args=splitArgs(argString);
    if(missing){problems.push('PtrSafe がありません');modified=modified.replace(/\bDeclare\s+/i,'Declare PtrSafe ');}
    if(!spec){
      reviewReasons.push('このAPIは型定義カタログ未登録です。ポインタ・ハンドル・構造体・DLLのビット数を公式仕様で確認してください。');
    }else if(spec.count!==null&&args.length!==spec.count){
      reviewReasons.push('引数の数が登録済みのAPI仕様と一致しません。宣言全体を確認してください。');
    }else{
      const newArgs=[...args];
      for(const pos of spec.params){
        const p=args[pos]||'';
        if(!p){reviewReasons.push('必要な引数が見つかりません。');continue;}
        // Only automatically suggest obvious ByVal Long -> LongPtr changes.
        if(/\bByVal\b/i.test(p)&&/\bAs\s+Long\s*$/i.test(p)){
          problems.push('引数 '+(pos+1)+'（'+p+'）のポインタ幅を確認');
          newArgs[pos]=p.replace(/\bAs\s+Long\s*$/i,'As LongPtr');
        }else if(!/\bByVal\b/i.test(p)||!/\bAs\s+LongPtr\s*$/i.test(p)){
          reviewReasons.push('引数 '+(pos+1)+' の受け渡し方法・型を確認してください。');
        }
      }
      if(newArgs.some((x,j)=>x!==args[j]))modified=modified.replace(/\((.*)\)(?=\s*(?:As\s+\w+)?\s*$)/,'('+newArgs.join(', ')+')');
      if(spec.returns && /^Function$/i.test(kind)){
        if(/^Long$/i.test(ret||'')){problems.push('戻り値が Long のポインタ / ハンドルです');modified=modified.replace(/\bAs\s+Long\s*$/i,'As LongPtr');}
        else if(!/^LongPtr$/i.test(ret||''))reviewReasons.push('戻り値のポインタ型を確認してください。');
      }else if(spec.returns)reviewReasons.push('戻り値を持つAPIがSubとして宣言されています。');
      else if(/^Function$/i.test(kind)&&/^LongPtr$/i.test(ret||''))reviewReasons.push('登録情報では戻り値はポインタではありません。公式の戻り値型（Longなど）を確認してください。');
      if(/\bAs\s+LongLong\b/i.test(logical))reviewReasons.push('LongLong は32bit版Officeで利用できません。64bit専用の整数型か確認してください。');
      if(dll==='ole32'&&apiName==='cocreateguid')reviewReasons.push('GUID構造体のフィールド定義とByRef引数を別途確認してください。HRESULTの戻り値はLongです。');
    }
    if(/^(get|set)(window|class)long[aw]?$/i.test(apiName)&&dll==='user32')reviewReasons.push('Get/SetWindowLong は取得・設定内容によって LongPtr 版への切替が必要です。インデックスと32bit側の別名を確認してください。');
    if(problems.length)issue(line,active===null?'review':'error',problems[0],problems.join('。')+'。'+(!spec?' 型以外の確認も必要です。':''),logical,modified!==logical?modified:'');
    if(reviewReasons.length)issue(line,'review','API仕様の確認が必要',reviewReasons.join(' '),logical);
  }
  if(stack.length)issue(lines.length,'review','条件コンパイルが閉じていません','#End If が不足している可能性があります。');
  return {results,declCount,skipped,lineCount:input.trim()?lines.length:0};
}
