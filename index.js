import {defaults,parseMessages,importText,sections,renderText,docx,epub,chapterHeading,reconcileHistory,titleInfo,numberingPlan} from './core.js?v=1.0.12';
const KEY='chapter-weaver-profiles-v1';
const offline=false;
const PANEL_CSS="#cw-overlay{position:fixed;inset:0;z-index:100000;display:flex;align-items:center;justify-content:center;background:#192b25aa;padding:12px;box-sizing:border-box;color:#35453b;font-family:system-ui,sans-serif;line-height:1.5}#cw-overlay *{box-sizing:border-box}#cw-overlay .cw-panel{background:#f8f5eb;width:min(850px,100%);max-height:94dvh;overflow:auto;padding:18px;border-radius:14px;box-shadow:0 8px 40px #0005;display:flex;flex-direction:column;gap:12px;text-align:left}#cw-overlay h2,#cw-overlay h4{margin:0;color:#304b3f}#cw-overlay h2{font-size:1.25rem}#cw-overlay h4{font-size:1rem}#cw-overlay small{font-size:.8rem;color:#69786d}#cw-overlay .cw-brand{flex:1}#cw-overlay .cw-row{display:flex;flex-wrap:wrap;align-items:center;gap:8px}#cw-overlay .cw-field{display:flex;flex-direction:column;gap:3px;flex:1;min-width:125px;font-size:.87rem}#cw-overlay input:not([type=checkbox]),#cw-overlay select,#cw-overlay textarea{width:100%;min-width:0;color:#35453b;background:#fffefa;border:1px solid #c6cbbf;border-radius:6px;font:inherit;padding:8px;resize:vertical}#cw-overlay .cw-row>input{flex:1;min-width:100px}#cw-overlay input[type=checkbox]{accent-color:#466a54;width:17px;height:17px}#cw-overlay .cw-check{display:inline-flex;align-items:center;gap:6px;font-size:.87rem;margin:3px 8px 3px 0}#cw-overlay details{padding:9px;border:1px solid #d7d9cf;border-radius:6px}#cw-overlay details>*+*{margin-top:8px}#cw-overlay summary{cursor:pointer;font-weight:600}#cw-overlay .cw-entry{border-bottom:1px solid #dddcd0;padding:8px 0;display:grid;gap:5px}#cw-overlay .cw-notice{font-size:.86rem;color:#48604d;overflow-wrap:anywhere}#cw-overlay .cw-preview{min-height:220px;white-space:pre-wrap}#cw-overlay button:focus-visible{outline:2px solid #466a54}#cw-overlay .cw-directory:empty{display:none}@media(max-width:480px){#cw-overlay{padding:4px}#cw-overlay .cw-panel{padding:12px;max-height:97dvh}#cw-overlay .cw-row{gap:5px}#cw-overlay button{padding:7px 9px;font-size:.86rem}}\n\n:host{all:initial;display:block;position:fixed;inset:0;z-index:2147483647;pointer-events:none}\n#cw-overlay{all:initial;box-sizing:border-box;position:fixed;inset:0;margin:0;width:100%;height:100%;max-width:none;max-height:none;border:0;padding:8px;display:flex;align-items:center;justify-content:center;background:#192b2588;color:#35453b;font:16px/1.5 system-ui,sans-serif;pointer-events:auto;overflow:hidden;overscroll-behavior:contain}\n#cw-overlay:not([open]){display:none}\n#cw-overlay::backdrop{background:transparent}\n#cw-overlay .cw-panel{box-sizing:border-box;max-height:100%;min-height:0;overflow-y:auto;overflow-x:hidden;overscroll-behavior:contain;flex:0 1 850px;width:100%;max-width:850px;-webkit-overflow-scrolling:touch;padding:12px;touch-action:pan-y}\n#cw-overlay .cw-panel>*{flex-shrink:0;min-width:0}\n#cw-overlay .cw-header{position:sticky;top:-12px;z-index:2;background:#f8f5eb;padding:10px 0;border-bottom:1px solid #d7d9cf;flex-wrap:nowrap}\n#cw-overlay .cw-header button{flex:none}\n#cw-overlay input[type=checkbox]{appearance:auto;flex:none;margin:0}\n#cw-overlay textarea{display:block;max-width:100%;font-size:16px}\n#cw-overlay select,#cw-overlay input:not([type=checkbox]){font-size:16px}\n#cw-overlay .cw-panel .cw-preview{height:240px;min-height:120px}\n@media(max-width:480px){#cw-overlay{padding:4px}#cw-overlay .cw-panel{max-height:100%;border-radius:12px}}\n";
const el=(tag,props={},...children)=>{const x=document.createElement(tag);for(const [k,v] of Object.entries(props)){if(k==='class')x.className=v;else if(k.startsWith('on'))x.addEventListener(k.slice(2),v);else if(k==='text')x.textContent=v;else x[k]=v;}x.append(...children);return x;};

// Native SillyTavern update mechanism; never embeds a specific publisher's repository.
const CW_VERSION='1.0.12', CW_AUTO_KEY='chapter-weaver-auto-update-v1';
let updateBusy=false, updateState='尚未检查更新', updateAvailable=false, reloadPending=false;
const updateViews=new Set();
function autoEnabled(){try{return localStorage.getItem(CW_AUTO_KEY)!=='off';}catch{return true;}}
function setAutoEnabled(v){try{localStorage.setItem(CW_AUTO_KEY,v?'on':'off');}catch{}for(const view of updateViews)if(view.auto)view.auto.checked=v;}
function paintUpdate(){for(const view of updateViews){if(!view.node.isConnected){updateViews.delete(view);continue;}view.status.textContent=updateState;view.check.disabled=updateBusy||reloadPending;view.apply.hidden=!updateAvailable&&!reloadPending;view.apply.disabled=updateBusy;view.apply.textContent=reloadPending?'刷新启用新版':'立即更新';}}
function updateMessage(s){updateState=s;paintUpdate();}
async function nativeRequest(endpoint,body){
 const ctx=globalThis.SillyTavern?.getContext?.();
 if(typeof ctx?.getRequestHeaders!=='function')throw Error('当前酒馆未提供更新接口所需的请求头');
 const options={method:body===undefined?'GET':'POST',headers:ctx.getRequestHeaders(),cache:'no-store',credentials:'same-origin'};
 if(body!==undefined)options.body=JSON.stringify(body);
 const res=await fetch('/api/extensions/'+endpoint,options);
 if(!res.ok)throw Error('酒馆接口 '+res.status+'；请在管理扩展中检查网络及安装权限');
 const text=await res.text();let data;
 try{data=JSON.parse(text);}catch{throw Error('酒馆返回格式不兼容，请使用管理扩展更新');}
 if(data?.error||data?.success===false)throw Error('酒馆未完成操作，请检查管理扩展');
 return data;
}
async function ownExtension(){
 const parts=new URL(import.meta.url).pathname.split('/').filter(Boolean);const name=decodeURIComponent(parts.at(-2)||'');
 if(!/^[A-Za-z0-9][A-Za-z0-9_.-]{0,127}$/.test(name)||name==='.'||name==='..')throw Error('无法识别拾章的安装目录');
 const list=await nativeRequest('discover');
 if(!Array.isArray(list))throw Error('无法确认扩展安装范围，请使用管理扩展');
 const matches=list.filter(x=>x?.name==='third-party/'+name||x?.name===name).filter(x=>['local','global','user'].includes(x.type));
 if(matches.length!==1)throw Error('无法唯一确认拾章安装目录或权限，请使用管理扩展');
 return {extensionName:name,global:matches[0].type==='global'};
}
function busyChat(){const draft=document.querySelector('#send_textarea')?.value?.trim();const stop=document.querySelector('#mes_stop');const generating=stop&&getComputedStyle(stop).display!=='none'&&stop.getClientRects().length>0;return !!(draft||generating);}
function refreshUpdated(){if(busyChat()){updateMessage('新版已安装；请先完成生成并保存输入草稿，再刷新。');return;}location.reload();}
function showUpdateNotice(){
 if(document.getElementById('cw-update-notice')||document.getElementById('cw-shell'))return;
 const n=el('div',{id:'cw-update-notice'});n.style.cssText='position:fixed;z-index:100000;top:12px;left:50%;transform:translateX(-50%);width:min(90vw,380px);background:#f8f5eb;color:#304b3f;border:1px solid #b9c5b4;border-radius:12px;padding:12px;box-shadow:0 4px 18px #0004;font:14px/1.5 system-ui;';
 const b=el('button',{type:'button',text:'立即更新',onclick:()=>{n.remove();applyNativeUpdate();}}), later=el('button',{type:'button',text:'稍后',onclick:()=>n.remove()});
 const status=el('div',{text:'拾章 V'+CW_VERSION+' · 发现仓库新提交。'});n.append(status,b,later);document.body.append(n);
}
async function checkNativeUpdate(automatic=false){if(updateBusy||reloadPending)return;updateBusy=true;updateAvailable=false;updateMessage('正在通过酒馆检查仓库…');try{const data=await nativeRequest('version',await ownExtension());if(typeof data?.isUpToDate!=='boolean')throw Error('当前 APK 未返回可识别的更新状态');updateAvailable=!data.isUpToDate;updateMessage(updateAvailable?'发现仓库更新，可直接覆盖安装。':'已是当前安装分支的最新提交。');if(updateAvailable&&automatic)showUpdateNotice();}catch(e){updateMessage('检查失败：'+e.message);}finally{updateBusy=false;paintUpdate();}}
async function applyNativeUpdate(){if(updateBusy)return;if(reloadPending){refreshUpdated();return;}if(!updateAvailable)return;if(busyChat()){updateMessage('请先完成消息生成、保存输入草稿，再更新。');return;}if(!globalThis.confirm('确认更新并自动刷新酒馆？刷新会关闭拾章并清除未导出的预览编辑，请先保存草稿和导出正文。不会主动删除聊天或规则。'))return;updateBusy=true;updateMessage('正在调用酒馆原生更新接口…');try{const target=await ownExtension();const latest=await nativeRequest('version',target);if(typeof latest?.isUpToDate!=='boolean')throw Error('无法确认仓库更新状态');if(!latest.isUpToDate)await nativeRequest('update',target);reloadPending=true;updateAvailable=false;updateMessage('更新完成，请刷新启用新版。');}catch(e){updateMessage('更新失败：'+e.message+'；可稍后重试，不用卸载。');}finally{updateBusy=false;paintUpdate();}if(reloadPending)refreshUpdated();}
function updateWidget(){const status=el('small',{text:updateState}),check=el('button',{type:'button',text:'检查更新',onclick:()=>checkNativeUpdate()}),apply=el('button',{type:'button',text:reloadPending?'刷新启用新版':'立即更新',hidden:!updateAvailable&&!reloadPending,onclick:applyNativeUpdate}),auto=el('input',{type:'checkbox',checked:autoEnabled()});auto.addEventListener('change',()=>setAutoEnabled(auto.checked));const node=el('div',{class:'cw-update'},el('strong',{text:'更新中心 · V'+CW_VERSION}),el('div',{class:'cw-row'},check,apply),status,el('label',{class:'cw-check'},auto,el('span',{text:'启动时自动检查更新'})));check.disabled=updateBusy||reloadPending;apply.disabled=updateBusy;updateViews.add({node,status,check,apply,auto});return node;}

function profiles(){try{return JSON.parse(localStorage.getItem(KEY)||'{}')||{};}catch{return {};}}
function saveProfiles(p){try{localStorage.setItem(KEY,JSON.stringify(p));return true;}catch{return false;}}
function openWeaver(){if(document.querySelector('#cw-shell'))return;const shell=el('div',{id:'cw-shell'}),root=shell.attachShadow({mode:'open'});root.append(el('style',{text:PANEL_CSS+`
 #cw-overlay .cw-list-group{margin:0 0 10px;border-color:#c6d2c2;background:#faf8ef}
 #cw-overlay .cw-list-group>summary{padding:5px 1px;color:#304b3f;min-height:32px;cursor:pointer}
 #cw-overlay .cw-list-group .cw-entry:last-child{border-bottom:0}
 #cw-overlay [hidden]{display:none!important}
 #cw-overlay .cw-export-tools{display:flex;flex-wrap:wrap;gap:8px;align-items:center}
 #cw-overlay .cw-export-tools button{max-width:100%}
 #cw-overlay .cw-export-status{overflow-wrap:anywhere;white-space:pre-wrap}
 `}));const directoryOpen={main:false,extras:false};let settings={...defaults},messages=[],model=null,dirty=false,sourceNote='',loadSerial=0;const controls={},numberNotice=el('div',{class:'cw-notice',role:'status'}),overlay=el('dialog',{id:'cw-overlay',ariaLabel:'拾章小说整理工坊'}),panel=el('div',{class:'cw-panel'}),notice=el('div',{class:'cw-notice',role:'status',text:'请选择聊天来源。'}),directory=el('div',{class:'cw-directory'}),types=el('div',{class:'cw-types'}),preview=el('textarea',{class:'cw-preview',readOnly:true,placeholder:'解析后的小说预览'}),book=el('input',{value:'未命名小说',placeholder:'小说名称'}),format=el('select',{},...['TXT','Markdown','DOCX','EPUB'].map(s=>el('option',{value:s,text:s}))),profileName=el('input',{placeholder:'规则方案名称'}),profileList=el('select',{}),file=el('input',{type:'file',accept:'.jsonl,.json,.txt'}),raw=el('textarea',{placeholder:'也可以粘贴原始消息文本（不需要提前清理）',rows:4});
const close=()=>{if(overlay.open)overlay.close();shell.remove();};overlay.addEventListener('close',()=>shell.remove());overlay.addEventListener('cancel',e=>{e.preventDefault();close();});const msg=s=>notice.textContent=s;const btn=(s,fn)=>el('button',{type:'button',text:s,onclick:fn});const field=(s,input)=>el('label',{class:'cw-field'},el('span',{text:s}),input);const group=(...c)=>el('div',{class:'cw-row'},...c);function refreshProfiles(){profileList.replaceChildren(el('option',{value:'',text:'选择已保存规则'}),...Object.keys(profiles()).map(n=>el('option',{value:n,text:n})));}refreshProfiles();
function select(key,label,options){let x=el('select',{},...options.map(([v,t])=>el('option',{value:v,text:t})));x.value=settings[key];x.addEventListener('change',()=>{settings[key]=x.value;if(key==='openingFormat'||key==='titleMode'){dirty=true;releasePrepared();msg('开场白设置已修改，请重新解析。');}else updatePreview();});controls[key]=x;return field(label,x);}
function check(key,label,reparse=true){let x=el('input',{type:'checkbox',checked:settings[key]});x.addEventListener('change',()=>{settings[key]=x.checked;if(reparse){dirty=true;releasePrepared();msg('规则已修改，请重新解析。');}else updatePreview();});controls[key]=x;return el('label',{class:'cw-check'},x,el('span',{text:label}));}
function textControl(key,label,area=false){let x=el(area?'textarea':'input',{value:settings[key]});x.addEventListener('input',()=>{settings[key]=x.value;dirty=true;releasePrepared();msg('规则已修改，请重新解析。');});controls[key]=x;return field(label,x);}
function sync(){for(const [k,x] of Object.entries(controls)){if(x.type==='checkbox')x.checked=!!settings[k];else x.value=settings[k];}}
function updatePreview(){releasePrepared();if(!model)return;const plan=numberingPlan(model.chapters,settings);numberNotice.textContent=plan.fallback?'原编号存在重复、缺失或倒序；本次导出自动从 1 顺序编号，番外关联同步更新。':'';preview.value=renderText(book.value||'未命名小说',sections(model,settings))+(settings.placement==='separate'&&model.extras.length?'\n\n—— 以下为独立番外文件预览 ——\n\n'+renderText(book.value+' · 番外合集',sections(model,settings,'extras')):'');}
function reorder(arr,i,d){if(i+d<0||i+d>=arr.length)return;[arr[i],arr[i+d]]=[arr[i+d],arr[i]];draw();}
function draw(){
 for(const block of directory.querySelectorAll('details[data-cw-list]')){
   directoryOpen[block.dataset.cwList]=block.open;
 }
 directory.replaceChildren();if(!model)return;const drawList=(arr,title,extra=false)=>{const key=extra?'extras':'main';
 const listBody=el('div',{class:'cw-list-body'});
 const block=el('details',{class:'cw-list-group',open:directoryOpen[key]},
   el('summary',{text:`${title}（${arr.length} ${extra?'篇':'节'}）`}),listBody);
 block.dataset.cwList=key;
 block.addEventListener('toggle',()=>{if(!block.isConnected)return;directoryOpen[key]=block.open;if(block.open)populate();else listBody.replaceChildren();});
 directory.append(block);function populate(){if(listBody.childElementCount)return;arr.forEach((item,i)=>{let input=el('input',{value:item.title,ariaLabel:'编辑标题'});input.addEventListener('input',()=>{item.title=input.value;updatePreview();});let edit=el('textarea',{value:item.body,rows:5});edit.addEventListener('input',()=>{item.body=edit.value;updatePreview();});let details=el('details',{},el('summary',{text:'编辑正文'}),edit);listBody.append(el('div',{class:'cw-entry'},el('small',{text:extra?item.kind:item.opening?'开场白':(item.sourceNum==null?'未识别原编号':`原编号 ${item.sourceNum}`)+' · '+(item.titleSource||'兜底')}),group(input,btn('↑',()=>reorder(arr,i,-1)),btn('↓',()=>reorder(arr,i,1))),details));});}if(block.open)populate();};drawList(model.chapters,'正文章节');drawList(model.extras,'番外',true);types.replaceChildren(...model.types.map(kind=>{let ck=el('input',{type:'checkbox',checked:!settings.excludedTypes.includes(kind)});ck.addEventListener('change',()=>{settings.excludedTypes=ck.checked?settings.excludedTypes.filter(x=>x!==kind):[...settings.excludedTypes,kind];dirty=true;releasePrepared();msg('番外筛选已修改，请重新解析。');});return el('label',{class:'cw-check'},ck,el('span',{text:kind}));}));updatePreview();}
function parse(){if(!messages.length){msg('请先读取聊天、导入文件或粘贴文本。');return;}try{model=parseMessages(messages,settings);
 const cwLongest=model.chapters.reduce((n,c)=>Math.max(n,String(c.body||'').length),0);
 const cwSource=messages.filter(m=>m&&typeof m.mes==='string'&&m.mes.trim()).length;
 const cwFallback=model.counts.cwFallback||0,cwLongSplit=model.counts.cwLongSplit||0;
 model.warnings.push(`标题识别：${model.counts.titleMatches||0} 条匹配 / ${model.counts.titleMissing||0} 条未匹配（含开场白）；分章检查：非空源消息 ${cwSource} 条；无标题兜底 ${cwFallback} 次；长章拆分 ${cwLongSplit} 次；最长正文 ${cwLongest} 字符。`);
 if(cwLongest>12000)model.warnings.push('仍有超长章节（可能是一条完整消息或整份粘贴文本），已保留原文，请检查目录。');
 draw();dirty=false;msg(`${sourceNote?sourceNote+'；':''}解析完成：${model.chapters.length} 节 / 保留 ${model.counts.openings} 条开场白、${model.counts.users} 条 User 消息 / ${model.extras.length} 篇番外 / 移除 ${model.counts.images} 段生图提示词、${model.counts.music} 段音乐配置 / ${model.counts.hiddenRetained} 条隐藏或系统标记的聊天消息已纳入解析。`+(model.warnings.length?' 注意：'+model.warnings.join('；'):''));}catch(e){dirty=true;msg('解析失败：'+e.message);}}
async function loadCurrent(){const serial=++loadSerial;try{
 let c=globalThis.SillyTavern?.getContext?.();if(!c)throw Error('无法连接酒馆聊天接口。');
 const id=c.chatId??c.getCurrentChatId?.(),group=c.groupId,character=c.characters?.[c.characterId];
 const live=Array.isArray(c.chat)?c.chat.filter(m=>typeof m?.mes==='string').map(m=>({...m,extra:{...m.extra}})):[];
 if(!id&&!live.length)throw Error('请先打开一段聊天。');
 msg('正在读取当前聊天的已保存历史…');dirty=true;
 let saved=[],error='';
 try{
  if(!id||(!group&&!character?.avatar)||typeof c.getRequestHeaders!=='function')throw Error('当前 APK 未提供完整历史读取参数');
  const endpoint=group?'/api/chats/group/get':'/api/chats/get';
  const body=group?{id}:{ch_name:character.name,file_name:String(id).replace(/\.jsonl$/i,''),avatar_url:character.avatar};
  const res=await fetch(endpoint,{method:'POST',headers:c.getRequestHeaders(),body:JSON.stringify(body),cache:'no-cache'});
  if(!res.ok)throw Error('历史接口 HTTP '+res.status);const data=await res.json();if(!Array.isArray(data))throw Error('历史接口返回格式不兼容');saved=data;
 }catch(e){error=e.message;}
 if(serial!==loadSerial||!shell.isConnected)return;
 const now=globalThis.SillyTavern?.getContext?.();if((now?.chatId??now?.getCurrentChatId?.())!==id||now?.groupId!==group||now?.characterId!==c.characterId){msg('聊天已切换，请重新读取。');return;}
 const latest=Array.isArray(now.chat)?now.chat:live;
 const result=reconcileHistory(saved,latest);messages=result.messages;
 if(!messages.length)throw Error('没有读取到消息，请导入完整聊天文件。');
 sourceNote=`读取 ${messages.length} 条（已保存 ${saved.filter?.(m=>typeof m?.mes==='string').length??0} / 内存 ${latest.length}）`+(error?'；'+error:'')+(result.warning?'；'+result.warning:'');
 book.value=c.name2||'未命名小说';parse();
 }catch(e){if(serial===loadSerial)msg(e.message);}}
file.addEventListener('change',async()=>{try{let f=file.files[0];if(!f)return;++loadSerial;sourceNote='导入文件';messages=importText(await f.text(),f.name);book.value=f.name.replace(/\.[^.]+$/,'');parse();}catch(e){msg('导入失败：'+e.message);}finally{file.value='';}});book.addEventListener('input',updatePreview);format.addEventListener('change',releasePrepared);
function exportParts(part){if(!model||!model.chapters.length)throw Error('没有可导出的章节。');if(dirty)throw Error('规则已修改：请点击导出区的「重新解析」；重新解析会重置手动编辑。');if(part==='extras'&&!model.extras.length)throw Error('没有可导出的番外。');return {ss:sections(model,settings,part),name:(book.value.trim()||'未命名小说')+(part==='extras'?' · 番外合集':'')};}
function exportNotice(text){msg(text);exportStatus.textContent=text;}
function makeExportFile(part){const {ss,name}=exportParts(part);let ext='txt',blob;switch(format.value){case 'Markdown':ext='md';blob=new Blob([renderText(name,ss,true)],{type:'text/markdown;charset=utf-8'});break;case 'DOCX':ext='docx';blob=docx(name,ss);break;case 'EPUB':ext='epub';blob=epub(name,ss);break;default:blob=new Blob(['\uFEFF'+renderText(name,ss)],{type:'text/plain;charset=utf-8'});}const filename=name.replace(/[\\/:*?"<>|\u0000-\u001f]/g,'_')+'.'+ext;return {blob,filename,ext};}
 let preparedUrl=null,preparedBlob=null,preparedName='';
 function releasePrepared(){if(preparedUrl){const old=preparedUrl;setTimeout(()=>URL.revokeObjectURL(old),120000);}preparedUrl=null;preparedBlob=null;preparedName='';saveLink.hidden=true;saveLink.removeAttribute('href');}
 function download(part){let a;try{
   const {blob,filename,ext}=makeExportFile(part);
   if(!blob.size)throw Error('生成文件为空');
   releasePrepared();preparedBlob=blob;preparedName=filename;preparedUrl=URL.createObjectURL(blob);
   saveLink.href=preparedUrl;saveLink.download=filename;saveLink.textContent='手动保存 '+filename+'（'+(blob.size/1024).toFixed(1)+' KB）';saveLink.hidden=false;
   const tt=!!(globalThis.__TAURITAVERN__||globalThis.__TAURITAVERN_HOST__||globalThis.__TAURI_RUNNING__);
   a=document.createElement('a');a.href=preparedUrl;a.download=filename;
   if(!tt){a.style.display='none';document.body.append(a);}
   a.click();
   exportNotice('已生成 '+ext.toUpperCase()+' 文件（'+blob.size.toLocaleString()+' 字节），已请求下载。若未弹出保存窗口，请点下方手动保存链接，或使用系统分享。');
 }catch(e){exportNotice('导出失败：'+(e?.message||String(e)));}
 finally{if(a)setTimeout(()=>a.remove(),1500);}}
 async function shareExport(part){try{
   const {blob,filename}=makeExportFile(part);
   if(typeof navigator.share!=='function'||typeof navigator.canShare!=='function')throw Error('当前浏览器或 APK 不支持文件分享');
   const mime={txt:'text/plain',md:'text/markdown',docx:'application/vnd.openxmlformats-officedocument.wordprocessingml.document',epub:'application/epub+zip'}[filename.split('.').pop()]||blob.type||'application/octet-stream';const f=new File([blob],filename,{type:mime});
   const payload={files:[f]};
   if(!navigator.canShare(payload))throw Error('当前系统不支持分享这种文件');
   await navigator.share(payload);
   exportNotice('系统分享已返回，请检查文件是否保存。');
 }catch(e){exportNotice(e?.name==='AbortError'?'已取消系统分享。':'分享失败：'+(e?.message||String(e))+'；可尝试复制正文。');}}
 function reparseForExport(){
   if(model&&!globalThis.confirm('重新解析会重置手动修改的章节标题、正文和排序。确定继续？'))return;
   parse();exportStatus.textContent=notice.textContent;
 }
async function copyExport(part){let text;try{const {ss,name}=exportParts(part);text=renderText(name,ss,format.value==='Markdown');}catch(e){exportNotice(e.message);return;}try{if(!navigator.clipboard?.writeText)throw Error('剪贴板接口不可用');await navigator.clipboard.writeText(text);exportNotice('正文已复制到剪贴板（纯文本）。');}catch{copyArea.hidden=false;copyArea.value=text;copyArea.focus();copyArea.select();exportNotice('系统未允许自动复制，请长按下方文本，全选并复制。');}}
const saveLink=el('a',{hidden:true,text:'手动保存文件'});saveLink.style.cssText='display:block;padding:12px;border:1px solid #a6b8a6;border-radius:6px;color:#315746;overflow-wrap:anywhere;text-decoration:underline';overlay.addEventListener('close',releasePrepared);
const exportStatus=el('div',{class:'cw-notice cw-export-status',role:'status','ariaLive':'polite'}),copyArea=el('textarea',{class:'cw-preview',readOnly:true,hidden:true,ariaLabel:'手动复制正文'});

const titleSample=el('textarea',{rows:4,placeholder:'粘贴一条状态栏样本（不会修改聊天）'}),titleResult=el('div',{class:'cw-notice',role:'status',text:'等待测试'});
const titleWorkshop=el('details',{},el('summary',{text:'标题识别工坊'}),select('titleMode','标题识别模式',[['auto','智能识别（推荐）'],['custom','仅自定义规则'],['number','仅编号']]),textControl('titleRules','自定义标题边界（每行：左标记 => 右标记）',true),el('small',{text:'例如：章名【 => 】。按顺序匹配；智能模式先尝试自定义，再尝试内置规则。不会执行正则或脚本。'}),field('状态栏样本',titleSample),btn('测试标题',()=>{const t=titleInfo(titleSample.value,settings);titleResult.textContent=t.title||t.num?`标题：${t.title||'（无）'}；原编号：${t.num??'无'}；来源：${t.source}`:'未匹配，将保留正文并使用备用标题或编号。';}),titleResult);
const rulesExchange=el('textarea',{rows:4,placeholder:'可复制或粘贴规则 JSON（不含聊天内容）'});
const rulesTransfer=el('details',{},el('summary',{text:'规则方案导入 / 导出'}),rulesExchange,group(btn('生成规则 JSON',()=>{rulesExchange.value=JSON.stringify(settings,null,2);rulesExchange.focus();rulesExchange.select();}),btn('应用粘贴规则',()=>{try{const obj=JSON.parse(rulesExchange.value);if(!obj||Array.isArray(obj)||typeof obj!=='object')throw Error('需要规则对象');const next={...defaults};for(const k of Object.keys(defaults)){if(!Object.hasOwn(obj,k))continue;const v=obj[k],d=defaults[k];if(Array.isArray(d)){if(Array.isArray(v)&&v.every(x=>typeof x==='string'))next[k]=v.slice(0,200);}else if(typeof v===typeof d)next[k]=v;}const choices={format:['chapter','cn','arabic','volume','title'],numbering:['source','sequence'],placement:['end','chapter','separate','category'],titleMode:['auto','custom','number'],openingFormat:['prologue','first']};for(const [k,vals] of Object.entries(choices))if(!vals.includes(next[k]))next[k]=defaults[k];settings=next;sync();dirty=true;releasePrepared();msg('规则已导入，请重新解析。');}catch(e){msg('规则导入失败：'+e.message);}})));
let settingsBox=el('details',{},el('summary',{text:'高级解析规则与方案'}),group(check('stripThinking','移除分析区'),check('stripStatus','移除状态栏（无正文标签时）'),check('stripComments','移除 HTML 注释'),check('stripImage','过滤 image###…###'),check('merge','合并连续同名章节'),check('keepSummary','附加摘要'),check('keepTime','保留时间',false)),textControl('bodyTag','正文标签名'),textControl('theaterTag','小剧场标签前缀'),textControl('extraRules','额外移除的成对标签（每行一个，不含尖括号）',true),group(profileName,btn('保存规则',()=>{let n=profileName.value.trim();if(!n)return msg('请输入方案名。');let p=profiles();Object.defineProperty(p,n,{value:{...settings},enumerable:true,configurable:true,writable:true});msg(saveProfiles(p)?'规则已保存（不含聊天内容）。':'无法写入本地设置。');refreshProfiles();})),group(profileList,btn('应用',()=>{let p=profiles();if(!Object.hasOwn(p,profileList.value))return;settings={...defaults,...p[profileList.value]};sync();dirty=true;releasePrepared();msg('规则已应用，请重新解析。');}),btn('删除',()=>{let p=profiles();delete p[profileList.value];saveProfiles(p);refreshProfiles();}),btn('恢复默认',()=>{settings={...defaults};sync();dirty=true;releasePrepared();msg('已恢复默认，请重新解析。');})));
const source=group(...(offline?[]:[btn('读取当前聊天',loadCurrent)]),btn('导入聊天文件',()=>file.click()),btn('解析粘贴文本',()=>{if(!raw.value.trim())return msg('请先粘贴文本。');++loadSerial;sourceNote='粘贴文本';messages=[{mes:raw.value}];parse();}));file.hidden=true;panel.append(el('div',{class:'cw-row cw-header'},el('div',{class:'cw-brand'},el('h2',{text:'拾章 · Chapter Weaver'}),el('small',{text:'V1.0.12 · 小说整理工坊 · 作者：椿lili'})),btn('关闭',close)),updateWidget(),source,file,raw,field('小说名称',book),group(select('format','章节格式',[['chapter','Chapter 1 · 标题'],['cn','第一章 · 标题'],['arabic','第1章 标题'],['volume','卷1 · 《标题》'],['title','仅标题']]),select('numbering','编号来源',[['source','原始章节号'],['sequence','从 1 重新编号']]),select('placement','番外位置',[['end','小说末尾'],['chapter','对应章节末尾'],['separate','单独导出'],['category','按类别排列']])),el('h4',{text:'正文保留设置'}),group(check('includeOpening','保留角色开场白'),check('includeUser','保留 User 消息'),check('stripMusic','过滤音乐播放器代码')),select('openingFormat','开场白位置',[['prologue','序章（不占用章节号）'],['first','第一章（全部章节依次编号）']]),titleWorkshop,settingsBox,rulesTransfer,el('h4',{text:'番外类别（解析后自动识别）'}),types,btn('重新解析（重置预览编辑）',parse),notice,directory,numberNotice,el('h4',{text:'导出预览'}),preview,el('div',{class:'cw-export-tools'},btn('重新解析',reparseForExport)),group(field('文件格式',format),btn('导出小说',()=>download('all')),btn('单独导出番外',()=>download('extras'))),group(btn('复制小说正文',()=>copyExport('all')),btn('复制番外正文',()=>copyExport('extras'))),el('div',{class:'cw-export-tools'},btn('系统分享小说',()=>shareExport('all')),btn('系统分享番外',()=>shareExport('extras'))),exportStatus,saveLink,copyArea,el('small',{text:'纯本地处理；不会修改聊天记录。预览编辑仅在本次窗口内有效。'}),el('small',{text:'作者：椿lili · 免费分享。未经作者许可，请勿二次分发、搬运或商用；欢迎分享官方发布链接。'}));overlay.append(panel);root.append(overlay);document.body.append(shell);try{overlay.showModal();}catch(e){overlay.setAttribute('open','');}loadCurrent();panel.scrollTop=0;}
function mount(){
 const menu=document.querySelector('#extensionsMenu');
 if(menu&&!menu.querySelector('#cw-wand-entry')){
  const item=el('div',{id:'cw-wand-entry',class:'list-group-item flex-container flexGap5 interactable',tabIndex:0,role:'button',title:'打开拾章小说整理工坊'},el('i',{class:'fa-solid fa-book-open'}),el('span',{text:'拾章 · 小说导出'}));
  const open=()=>{openWeaver();};
  item.addEventListener('click',open);item.addEventListener('keydown',e=>{if(e.key==='Enter'||e.key===' '){e.preventDefault();open();}});menu.append(item);
 }
 const host=document.querySelector('#extensions_settings2')||document.querySelector('#extensions_settings');
 if(host&&!document.querySelector('#cw-launch'))host.append(el('div',{id:'cw-launch',class:'cw-launch'},el('strong',{text:'拾章 · Chapter Weaver'}),el('small',{text:'V1.0.12 · 作者：椿lili · 也可从小灯泡菜单打开'}),el('button',{type:'button',text:'打开小说整理工坊',onclick:openWeaver}),updateWidget()));
}
function init(){mount();const observer=new MutationObserver(()=>mount());observer.observe(document.body,{childList:true,subtree:true});if(autoEnabled())setTimeout(()=>{if(autoEnabled())checkNativeUpdate(true);},5000);}
if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',init,{once:true});else init();
