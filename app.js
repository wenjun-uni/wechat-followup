'use strict';
const $=s=>document.getElementById(s), esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const key='local.customer.follow.v1',labels=['微信号','姓名','公司','验证语','备注','手机号','状态','申请时间','通过时间','跟进记录','来源'], keys=['wx','name','org','msg','remark','tel','state','sent','passed','note','source'];
const states=['待添加','已申请','已通过','搜不到','勿打扰'];
const aliases=[['微信号','客户微信','客户微信号','微信','微信id','微信账号','wechat','wechatid','wx','wxid','微信号/手机号','微信号或者手机号','手机号或微信号','微信/手机号','微信或手机号','微信或电话','微信/电话','个人微信','微信联系方式','联系方式'],['姓名','联系人','名字','客户姓名','昵称','联系人姓名','客户名称','称呼','name'],['公司','企业','单位','机构','公司名称','企业名称','company','所在公司','公司名'],['验证语','添加语','添加好友申请','好友申请','个性化验证语','验证信息','招呼语','打招呼语','申请语','开场白'],['备注','备注名','客户备注','微信备注'],['手机号','电话','手机','手机号码','联系电话','电话号码','客户手机号','phone','mobile','电话/手机'],['状态','进度','添加进度','添加状态','申请状态','跟进状态'],['申请时间','添加时间','发送时间'],['通过时间','通过日期'],['跟进记录','跟进备注','记录','沟通记录'],['来源','线索来源','渠道','客户来源','来源链接']];
let records=[],template='您好，想和您沟通一下业务合作，方便加个微信吗？',filter=-1,active=-1,view=[],page=0,limit=40,timer,undo=null;
let sheets=[],sheet=0,cols=[],skip=0,check=null;
const modal=$('dialog'), addBox=$('addContent');
const opt=(value,label,on)=>'<option value="'+value+'" '+(on?'selected':'')+'>'+esc(label)+'</option>';
const button=(a,t,c='',n='')=>'<button data-a="'+a+'" data-n="'+n+'" class="'+c+'">'+esc(t)+'</button>';
const show=(id,msg)=>{$(id).hidden=!msg;$(id).textContent=msg||''};
function tell(msg){clearTimeout(timer);show('toast',msg);timer=setTimeout(()=>show('toast',''),3000)}
function report(msg){if(modal.open)show('dialogError',msg);else if(records.length)tell(msg);else show('importWarn',msg)}
function openBox(title,body){
 if(addBox.parentNode!==$('start'))$('start').append(addBox);
 $('dialogTitle').textContent=title;$('dialogBody').innerHTML=body;show('dialogError','');show('importWarn','');
 if(!modal.open)modal.showModal();modal.scrollTop=0;
}
function closeBox(){if(addBox.parentNode!==$('start'))$('start').append(addBox);modal.close();sheets=[];check=null}
modal.addEventListener('cancel',e=>{e.preventDefault();closeBox()});
function persist(){
 try{localStorage.setItem(key,JSON.stringify({records,template}));$('saveStatus').textContent='已存到本机';show('warning','')}
 catch{$('saveStatus').textContent='未能保存';show('warning','浏览器存储空间不足或已关闭。离开前请导出 Excel 保存本次更改。')}
}
function load(){
 try{const txt=localStorage.getItem(key);if(!txt){$('saveStatus').textContent='本机离线版';return}
 const o=JSON.parse(txt);if(!Array.isArray(o.records)||o.records.some(r=>!states.includes(r.state)||keys.some(k=>typeof r[k]!=='string')))throw Error();
 records=o.records;if(typeof o.template==='string')template=o.template;$('saveStatus').textContent='已从本机恢复'}
 catch{show('warning','无法读取本机缓存。请用普通浏览窗口打开，并及时导出 Excel 备份。')}
}
function now(){const d=new Date(),pad=v=>String(v).padStart(2,'0');return d.getFullYear()+'-'+pad(d.getMonth()+1)+'-'+pad(d.getDate())+' '+[d.getHours(),d.getMinutes(),d.getSeconds()].map(pad).join(':')}
function greeting(r){return r.msg||template.replace(/\{(姓名|公司|来源)\}/g,(_,k)=>r[{'姓名':'name','公司':'org','来源':'source'}[k]]||'')}
function remark(r){return r.remark||[r.org,r.name].filter(Boolean).join(' · ')}
function saveExcel(blank){
 const rows=[labels];if(!blank)for(const r of records)rows.push(keys.map(k=>k==='msg'?greeting(r):k==='remark'?remark(r):r[k]));
 const url=URL.createObjectURL(bookIO.write(rows)),a=document.createElement('a');a.href=url;a.download=blank?'客户导入模板.xlsx':'微信客户跟进_'+now().replace(/[-: ]/g,'')+'.xlsx';document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),30000);
}
function parseText(src){
 const s=src.replace(/^\uFEFF/,'').replace(/\r\n?/g,'\n');
 if(s.length>5000000)throw Error('粘贴内容过长，请分批导入。');
 const first=s.split('\n',1)[0],sep=first.includes('\t')?'\t':first.includes(',')?',':first.includes('，')?'，':first.includes(';')?';':'\t';
 let a=[],r=[],v='',q=false;
 for(let i=0;i<=s.length;i++){
 const c=s[i]??'\n';if(c==='"'&&q&&s[i+1]==='"'){v+='"';i++;continue}
 if(c==='"'&&(q||!v)){q=!q;continue}
 if(!q&&(c===sep||c==='\n')){r.push(v.trim());v='';if(r.length>256||a.length>50000)throw Error('表格太大，请只保留需要的行列。');if(c==='\n'){if(r.some(Boolean))a.push(r);r=[]}}else v+=c
 }
 if(q)throw Error('引号没有配对，请检查文本或改用 Excel 文件。');return a;
}
const headIndex=v=>aliases.findIndex(a=>a.includes(String(v??'').replace(/[\s：:＊*]/g,'').toLowerCase()));
function beginImport(data){
 sheets=data.filter(t=>t.rows.length);if(!sheets.length)throw Error('名单为空，请先粘贴微信号或选择表格。');
 chooseSheet(0);
}
function chooseSheet(i){
 sheet=i;const rows=sheets[i].rows;let header=rows.slice(0,10).findIndex((r,i)=>r.some(v=>[0,5].includes(headIndex(v)))&&(i===0||r.filter(v=>headIndex(v)>=0).length>=2));
 if(header===-1&&rows.length>1&&rows[0].filter(v=>headIndex(v)>=0).length>=2)header=0;
 skip=header+1;autoCols();preview();
}
function autoCols(){
 const rows=sheets[sheet].rows,n=rows.slice(0,100).reduce((m,r)=>Math.max(m,r.length),1);
 const fallback=[0,1,2,3,4,5,6,7,8,9,10],taken=new Set();
 cols=Array.from({length:n},(_,i)=>{let k=skip?headIndex(rows[skip-1]?.[i]):(fallback[i]??-1);if(taken.has(k))return -1;taken.add(k);return k});
 if(!cols.includes(0)&&!cols.includes(5)&&cols[0]===-1)cols[0]=0;
}
const val=x=>String(x??'').normalize('NFKC').trim();
const cleanTel=x=>val(x).replace(/^(?:手机(?:号)?|电话)\s*:\s*/i,'').replace(/[\s()\-]/g,'');
const telLike=x=>/^\+?\d{6,18}$/.test(cleanTel(x));
const normWx=x=>val(x).replace(/^(?:微信号?|we[ -]?chat|wx)\s*:\s*/i,'').trim();
function ids(r){let p=cleanTel(r.tel).replace(/^(?:\+86|0086|86)(?=1\d{10}$)/,'');return [r.wx?'w'+normWx(r.wx).toLowerCase():'',p?'p'+p:''].filter(Boolean)}
function validation(r){
 r.wx=normWx(r.wx);r.tel=cleanTel(r.tel);
 if(r.wx&&telLike(r.wx)){if(r.tel&&cleanTel(r.wx)!==r.tel)return false;r.tel=cleanTel(r.wx);r.wx=''}
 if(!r.wx&&!r.tel)return false;
 return (!r.wx||/^[a-zA-Z][a-zA-Z0-9_-]{2,63}$/.test(r.wx))&&(!r.tel||telLike(r.tel));
}
function dedup(input,map,offset,existing){
 const used=new Set(existing.flatMap(ids)),added=[],invalid=[],dups=[],unrecognized=[];
 const pairs=map.map((k,i)=>[k,i]).filter(p=>p[0]>=0);
 if(!map.includes(0)&&!map.includes(5))return {error:'请指定微信号或手机号所在列。'};
 if(new Set(pairs.map(p=>p[0])).size!==pairs.length)return {error:'同一字段对应了多列，请将多余的列选为“忽略”。'};
 for(let n=offset;n<input.length;n++){
 const row=input[n],r=Object.fromEntries(keys.map(k=>[k,'']));
 for(const [k,i] of pairs)r[keys[k]]=String(row[i]??'').trim();
 if(!validation(r)||Object.values(r).some(x=>x.length>30000)){invalid.push(n+1);continue}
 const list=ids(r);if(list.some(x=>used.has(x))){dups.push(n+1);continue}
 const lookup={'已发送':'已申请','待通过':'已申请','已添加':'已通过','搜索不到':'搜不到','不再联系':'勿打扰','拒绝':'勿打扰','已拒绝':'勿打扰','未添加':'待添加','已是好友':'已通过','已加好友':'已通过'};
 if(!r.state)r.state=r.passed?'已通过':r.sent?'已申请':'待添加';
 if(!states.includes(r.state)){if(Object.hasOwn(lookup,r.state))r.state=lookup[r.state];else{unrecognized.push(n+1);continue}}
 list.forEach(x=>used.add(x));added.push(r);
 }
 return {added,invalid,dups,unrecognized};
}
function preview(){
 const rows=sheets[sheet].rows;
 openBox('核对导入内容','<div class="row"><div class="grow"><small>工作表</small><select id="sheet">'+sheets.map((s,i)=>opt(i,s.name,sheet===i)).join('')+'</select></div><div class="grow"><small>表头位置</small><select id="offset">'+opt(0,'没有表头',skip===0)+rows.slice(0,10).map((_,i)=>opt(i+1,'第 '+(i+1)+' 行',skip===i+1)).join('')+'</select></div></div><p class="sub mt">只导入所选工作表。用下拉框指定字段，左右滑动可查看其他列。</p><div class="preview"><table><thead><tr>'+cols.map((k,i)=>'<th>'+esc(skip?rows[skip-1]?.[i]||'列 '+(i+1):'列 '+(i+1))+'<br><select data-map="'+i+'" aria-label="第 '+(i+1)+' 列">'+opt(-1,'忽略',k<0)+labels.map((s,j)=>opt(j,s,k===j)).join('')+'</select></th>').join('')+'</tr></thead><tbody>'+rows.slice(skip,skip+4).map(r=>'<tr>'+cols.map((_,i)=>'<td>'+esc(r[i])+'</td>').join('')+'</tr>').join('')+'</tbody></table></div><div id="summary"></div><p class="sub mt">微信号或手机号相同时保留首条及原有进度。格式检查无法判断微信号是否真实存在。</p><div class="row between mt">'+button('back','重新选择','ghost')+'<button id="commit" data-a="commit" class="primary">确认导入</button></div>');
 updateCheck();
}
function updateCheck(){
 check=dedup(sheets[sheet].rows,cols,skip,records);
 const w=check.error||(check.added.length+records.length>20000?'名单最多支持 20,000 人，请分开管理。':'');
 $('commit').disabled=!!w||!check.added.length;
 const warning=(arr,m)=>arr.length?'<p class="sub">'+m+' '+arr.length+' 条，数据行 '+arr.slice(0,10).join('、')+(arr.length>10?' 等':'')+'</p>':'';
 $('summary').innerHTML=w?'<p class="warn">'+esc(w)+'</p>':'<h3>可新增 '+check.added.length+' 人，跳过重复 '+check.dups.length+' 条</h3>'+warning(check.invalid,'跳过号码空缺或格式异常')+warning(check.unrecognized,'跳过状态不明');
}
async function fileRead(f){
 if(!f)return;if(f.size>36*1024*1024)throw Error('文件较大，请分批导入。');
 if(/\.xlsx$/i.test(f.name))beginImport(await bookIO.read(f));
 else if(/\.(csv|tsv|txt)$/i.test(f.name)){let a=await f.arrayBuffer(),s;try{s=new TextDecoder('utf-8',{fatal:true}).decode(a)}catch{s=new TextDecoder('gb18030').decode(a)}beginImport([{name:f.name,rows:parseText(s)}])}
 else throw Error('请使用 .xlsx、.csv 或 .txt 格式。旧版 .xls 可以复制粘贴。')
}
function render(){
 const has=records.length>0;$('intro').hidden=has;$('board').hidden=$('clearBtn').hidden=!has;if(!has){$('detail').innerHTML=$('list').innerHTML='';return}
 const q=$('search').value.toLowerCase().trim(),totals=states.map(()=>0);view=[];
 records.forEach((r,i)=>{let s=states.indexOf(r.state);totals[s]++;if((filter<0||filter===s)&&(!q||[r.org,r.wx,r.tel,r.name,r.source,r.remark,r.note].some(x=>x.toLowerCase().includes(q))))view.push(i)});
 $('tabs').innerHTML=['全部',...states].map((s,i)=>'<button data-a="filter" data-n="'+(i-1)+'" class="'+(filter===i-1?'on':'')+'">'+s+' <b>'+(i?totals[i-1]:records.length)+'</b></button>').join('');
 if(!view.includes(active))active=view[0]??-1;
 page=Math.max(0,Math.floor(view.indexOf(active)/limit));
 const block=view.slice(page*limit,(page+1)*limit);
 $('list').innerHTML=block.map(i=>{const r=records[i],name=r.name||r.org||r.wx||r.tel,caption=[r.name?r.org:'',r.name||r.org?r.wx||r.tel:r.source].filter(Boolean).join(' · ');
 return '<button data-a="select" data-n="'+i+'" class="item '+(i===active?'sel':'')+'"><span class="avatar">'+esc(Array.from(name)[0])+'</span><span class="grow"><span class="cut">'+esc(name)+'</span><span class="cut sub">'+esc(caption)+'</span></span><span class="capsule bad'+states.indexOf(r.state)+'">'+r.state+'</span></button>'}).join('')||'<div class="center">没有符合条件的客户</div>';
 $('pager').innerHTML='<small>共 '+view.length+' 人'+(view.length>limit?' · 第 '+(page+1)+' / '+Math.ceil(view.length/limit)+' 页':'')+'</small><div class="row">'+(page?button('page','上一页','sm',-1):'')+((page+1)*limit<view.length?button('page','下一页','sm',1):'')+'</div>';
 let sel=$('list').querySelector('.sel');if(sel){let a=sel.getBoundingClientRect(),b=$('list').getBoundingClientRect();if(a.top<b.top||a.bottom>b.bottom)$('list').scrollTop+=a.top-b.top}
 detail();
}
function detail(){
 const r=records[active],t=$('detail');
 if(!r){t.innerHTML='<div class="center"><h3>当前列表已处理完</h3><p class="sub mt">可以更换筛选条件或继续导入。</p><div class="row mt" style="justify-content:center">'+button('filter','查看全部','',-1)+(undo?button('undo','撤销上次标记','ghost'):'')+'</div></div>';return}
 const locked=r.state==='勿打扰',pending=r.state==='待添加',sent=r.state==='已申请';
 const line=(key,name,v,mono=false)=>!v?'':'<div class="sub">'+name+'</div><div class="row between copyline"><div class="grow msg">'+(mono?'<strong>'+esc(v)+'</strong>':esc(v))+'</div>'+button('copy','复制','sm',key)+'</div>';
 const b=(s,label,cl='')=>button('state',label,cl,s);
 t.innerHTML='<div class="row between"><span class="capsule bad'+states.indexOf(r.state)+'">'+r.state+'</span><div class="row">'+(undo?button('undo','撤销标记','ghost sm'):'')+button('edit','编辑资料','sm')+'</div></div><div class="contact"><h2>'+esc(r.name||r.org||r.wx||r.tel)+'</h2><div class="sub">'+esc([r.name?r.org:'',r.source?'来源 · '+r.source:''].filter(Boolean).join(' / '))+'</div></div>'+
 (locked?'<p class="warn">该客户已标记为勿打扰，请勿继续联系。</p>':
 line('wx','微信号',r.wx,true)+line('tel','手机号',r.tel,true)+(pending?line('msg','好友验证语',greeting(r)):'')+line('remark','微信备注',remark(r)))+
 '<div class="sub">'+(r.sent?'申请时间　'+esc(r.sent)+'<br>':'')+(r.passed?'通过时间　'+esc(r.passed):'')+'</div>'+
 '<label class="label" for="note">跟进记录</label><textarea id="note" rows="2" maxlength="10000" placeholder="记录沟通情况，输入后自动保存">'+esc(r.note)+'</textarea><hr class="rule">'+
 (pending?'<div class="sub">在微信里发送后再标记，系统会自动选中下一位待添加客户。</div><div class="stack mt">'+b(1,'已发送申请 →','primary')+b(2,'已是好友')+b(3,'搜不到')+b(4,'勿打扰','danger')+'</div>':
 sent?'<div class="stack">'+b(2,'已通过','primary')+b(4,'勿打扰','danger')+'</div>':'')+
 '<div class="row between mt">'+button('setstate','更改状态','ghost sm')+button('next','下一位 →','sm')+'</div>';
}
function selectNext(){
 const r=records[active];const idx=view.indexOf(active),seq=view.slice(idx+1).concat(view.slice(0,idx));return seq.find(i=>records[i].state===r.state)??-1;
}
function mark(i,advance=true){
 const r=records[active];if(!r||!states[i]||r.state===states[i])return;
 const next=advance?selectNext():active;
 undo={active,filter,state:r.state,sent:r.sent,passed:r.passed};
 r.state=states[i];if(i===1){r.sent=now();r.passed=''}if(i===2)r.passed=now();
 if(i===0||i===3){r.sent='';r.passed=''}
 if(next>=0)active=next;persist();render();tell('已标记为「'+r.state+'」'+(advance&&next<0?'，当前分组已处理完':''));
}
function resetView(f=-1){active=-1;filter=f;$('search').value='';render()}
function add(){openBox('导入更多客户','');$('dialogBody').append(addBox)}
function edit(){
 const r=records[active];openBox('编辑客户资料','<div class="stack">'+['wx','tel','name','org','remark','source'].map(k=>'<label><span class="label">'+labels[keys.indexOf(k)]+'</span><input id="e'+k+'" maxlength="500" value="'+esc(r[k])+'"></label>').join('')+'</div><label class="label" for="emsg">单独设置验证语，留空时使用默认模板</label><textarea rows="3" id="emsg" maxlength="5000">'+esc(r.msg)+'</textarea><div class="row between mt">'+button('remove','删除此人','danger ghost')+button('saveEdit','保存资料','primary')+'</div>')
}
async function copy(k){
 const r=records[active];if(!r||r.state==='勿打扰')return;
 const text=k==='msg'?greeting(r):k==='remark'?remark(r):r[k];if(!text)return;
 try{await navigator.clipboard.writeText(text)}
 catch{const el=document.createElement('textarea');el.value=text;el.style.cssText='position:fixed;top:0;left:0;opacity:0';document.body.append(el);el.select();let ok=false;try{ok=document.execCommand('copy')}catch{}el.remove();
 if(!ok){openBox('请按 ⌘C 或 Ctrl+C 复制','<textarea readonly id="manual">'+esc(text)+'</textarea>');$('manual').select();return}}
 tell('已复制'+labels[keys.indexOf(k)]);
}
function handle(a,n){
 const idx=Number(n),r=records[active];
 switch(a){
 case 'add':add();break;
 case 'file':$('fileIn').click();break;
 case 'preview':beginImport([{name:'粘贴的名单',rows:parseText($('paste').value)}]);break;
 case 'back':if(records.length)add();else closeBox();break;
 case 'close':closeBox();break;
 case 'commit':{
 updateCheck();if($('commit').disabled)return;
 const count=check.added.length;active=records.length;records.push(...check.added);filter=-1;undo=null;$('search').value='';$('paste').value='';closeBox();persist();render();tell('已新增 '+count+' 位客户');break}
 case 'filter':resetView(idx);break;
 case 'page':active=view[(page+idx)*limit]??active;render();break;
 case 'select':active=idx;render();break;
 case 'copy':copy(n).catch(e=>report(e.message));break;
 case 'next':{const j=view.indexOf(active);active=view[(j+1)%view.length];render();break}
 case 'state':mark(idx);break;
 case 'undo':{if(!undo)return;const u=undo;undo=null;active=u.active;filter=u.filter;$('search').value='';Object.assign(records[active],{state:u.state,sent:u.sent,passed:u.passed});persist();render();tell('已撤销上次标记');break}
 case 'setstate':openBox('更改客户状态','<p class="sub">'+esc(r.name||r.wx||r.tel)+' · 标为待添加或搜不到时会清除原申请和通过时间。</p><div class="stack mt">'+states.map((s,i)=>button('status',s,i===states.indexOf(r.state)?'primary':'',i)).join('')+'</div>');break;
 case 'status':closeBox();mark(idx,false);break;
 case 'prefs':openBox('默认好友验证语','<p class="sub">可在模板中使用 {姓名}、{公司} 或 {来源}。空字段会留空，导入时自带的验证语优先。</p><textarea rows="4" class="mt" id="custom" maxlength="500">'+esc(template)+'</textarea><div class="row mt">'+button('savePrefs','保存模板','primary')+'</div>');break;
 case 'savePrefs':{const s=$('custom').value.trim();if(!s)return report('请输入验证语。');template=s;persist();closeBox();render();break}
 case 'edit':edit();break;
 case 'saveEdit':{
 const draft={...r};for(const k of ['wx','tel','name','org','remark','source','msg'])draft[k]=$('e'+k).value.trim();
 if(!validation(draft))return report('请检查微信号、手机号的格式，至少填一项有效号码。');
 const used=new Set(ids(draft));if(records.some((v,i)=>i!==active&&ids(v).some(x=>used.has(x))))return report('这位客户已在名单中。');
 records[active]=draft;persist();closeBox();render();break}
 case 'export':case 'tpl':saveExcel(a==='tpl');break;
 case 'remove':openBox('删除这条记录？','<p>将移除 '+esc(r.name||r.wx||r.tel)+' 及其跟进记录。删除后无法恢复。</p><div class="row between mt">'+button('close','取消')+button('removeSure','确认删除','danger')+'</div>');break;
 case 'removeSure':records.splice(active,1);undo=null;closeBox();persist();resetView();break;
 case 'clear':openBox('清空本机名单？','<p>这将删除本页保存的全部 '+records.length+' 位客户及其记录，无法撤销。建议先导出 Excel。</p><div class="row between mt">'+button('export','导出 Excel')+button('clearSure','确认清空','danger')+'</div>');break;
 case 'clearSure':records=[];undo=null;closeBox();persist();resetView();break;
 case 'help':openBox('如何跟进客户','<h3>1　导入名单</h3><p class="sub">每行粘贴一个微信号，或导入 .xlsx、.csv、.txt。微信号和手机号至少填一项。请核对表头和预览，异常行请修正后重新导入。</p><h3 class="mt">2　在微信里发送申请</h3><p class="sub">选择联系人，复制微信号，在微信的「添加朋友」中搜索并核对身份。可复制验证语或备注。请尊重对方的联系意愿。</p><h3 class="mt">3　记录进度</h3><p class="sub">发出后点「已发送申请」，对方接受后在「已申请」内标记「已通过」。本页不会连接微信或自动识别结果。输入跟进记录即可保存。</p><h3 class="mt">4　备份数据</h3><p class="sub">本页离线运行。数据保存在当前浏览器内，没有加密，请在自用设备上使用。导出 Excel 包含全部客户和进度，换设备可重新导入。请避免同时在多个窗口修改名单。</p><div class="mt">'+button('tpl','下载 Excel 模板')+'</div>');break;
 }
}
document.addEventListener('click',e=>{const b=e.target.closest('button[data-a]');if(!b||b.disabled)return;try{handle(b.dataset.a,b.dataset.n)}catch(err){report(err.message)}});
$('search').addEventListener('input',()=>{active=-1;render()});
document.addEventListener('input',e=>{if(e.target.id==='note'&&records[active]){records[active].note=e.target.value;persist()}});
document.addEventListener('change',e=>{
 const el=e.target;
 try{if(el.id==='fileIn'){const f=el.files[0];el.value='';fileRead(f).catch(err=>report(err.message))}
 else if(el.id==='sheet')chooseSheet(+el.value);else if(el.id==='offset'){skip=+el.value;autoCols();preview()}
 else if(el.dataset.map!==undefined){cols[+el.dataset.map]=+el.value;updateCheck()}}
 catch(err){report(err.message)}
});
document.addEventListener('dragover',e=>{if(e.dataTransfer.types.includes('Files'))e.preventDefault()});
document.addEventListener('drop',e=>{if(e.dataTransfer.files.length){e.preventDefault();if(modal.open&&!addBox.closest('dialog'))return;fileRead(e.dataTransfer.files[0]).catch(err=>report(err.message))}});
load();render();
