var $=function(id){return document.getElementById(id)};
var esc=function(s){return String(s==null?'':s).replace(/[&<>"']/g,function(c){return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]})};

/* ---------- 存储：IndexedDB，不行再用 localStorage ---------- */
var DB=null,memOnly=false,mem={},PRE='kadaiji:';
function openDb(){return new Promise(function(ok){
  try{var r=indexedDB.open('kadaiji',1);r.onupgradeneeded=function(){r.result.createObjectStore('kv')};
    r.onsuccess=function(){DB=r.result;ok()};r.onerror=r.onblocked=function(){ok()}}catch(e){ok()}
}).then(function(){if(!DB){try{localStorage.setItem(PRE+'t','1');localStorage.removeItem(PRE+'t')}catch(e){memOnly=true}}})}
function get(k){
  if(DB)return new Promise(function(ok,no){var r=DB.transaction('kv').objectStore('kv').get(k);r.onsuccess=function(){ok(r.result)};r.onerror=function(){no(r.error)}});
  if(memOnly)return Promise.resolve(mem[k]);
  var v=localStorage.getItem(PRE+k);return Promise.resolve(v?JSON.parse(v):undefined)}
// 一次写多项，要么全成要么全不成（undefined = 删除）
function put(o){
  if(DB)return new Promise(function(ok,no){var t=DB.transaction('kv','readwrite'),s=t.objectStore('kv');for(var k in o){if(o[k]===undefined)s.delete(k);else s.put(o[k],k)}
    t.oncomplete=function(){ok()};t.onerror=t.onabort=function(){no(t.error||new Error('full'))}});
  if(memOnly){for(var k in o)mem[k]=o[k];return Promise.resolve()}
  try{for(var j in o){if(o[j]===undefined)localStorage.removeItem(PRE+j);else localStorage.setItem(PRE+j,JSON.stringify(o[j]))}return Promise.resolve()}catch(e){return Promise.reject(e)}}
function storeFail(){tip('这个浏览器没存进去，可能是空间满了。先点「备份全部卡带和进度」，再换 Edge 或 Chrome 打开。')}
function tip(t){$('tip').textContent=t;$('tip').hidden=!t}
function say(t){$('msg').textContent=t}
function show(id){['home','check','play'].forEach(function(x){$(x).hidden=x!==id});window.scrollTo(0,0)}
function download(name,blob){var a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=name;document.body.appendChild(a);a.click();a.remove();setTimeout(function(){URL.revokeObjectURL(a.href)},6e4)}
var IOS=/iPhone|iPad|iPod/.test(navigator.userAgent)||(/Mac/.test(navigator.userAgent)&&navigator.maxTouchPoints>1);
// iPhone、iPad 上网页常常存不了文件，优先走系统的分享菜单（可以选「存储到文件」）
function give(name,blob){
  if(IOS&&navigator.canShare&&typeof File==='function'){
    var f=new File([blob],name,{type:blob.type});
    if(navigator.canShare({files:[f]}))return navigator.share({files:[f]}).then(function(){return 'share'},function(e){if(e&&e.name==='AbortError')return 'cancel';download(name,blob);return 'down'});
  }
  download(name,blob);return Promise.resolve('down')}
function copyText(t){
  function old(){var a=document.createElement('textarea');a.value=t;a.style.position='fixed';a.style.opacity='0';document.body.appendChild(a);a.select();a.setSelectionRange(0,t.length);var ok=false;try{ok=document.execCommand('copy')}catch(e){}a.remove();return ok}
  if(navigator.clipboard&&navigator.clipboard.writeText)return navigator.clipboard.writeText(t).then(function(){return true},old);
  return Promise.resolve(old())}

/* ---------- 卡带架 ---------- */
var banks=[];
function newState(){return {st:{},log:{},goal:10,focus:[],filter:'',order:'mix'}}
function home(){
  cur=null;bank=null;show('home');
  $('empty').hidden=banks.length>0;$('backup').hidden=!banks.length;$('bkbox').hidden=true;
  Promise.all(banks.map(function(b){return get('st:'+b.id)})).then(function(ss){
    var now=Date.now();
    $('shelf').innerHTML=banks.map(function(b,i){var s=ss[i]||newState(),n=0,due=0;
      (b.ids||[]).forEach(function(id){var x=s.st[id];if(x){n++;if(x.due<=now)due++}});
      return '<button type="button" class="cart c'+(b.color%6)+'" data-id="'+esc(b.id)+'"><span class="lab"><b>'+esc(b.name)+'</b><small>'+b.ids.length+' 题，学过 '+n+(due?'<br>待复习 '+due:'')+'</small></span></button>'}).join('');
  });
}
$('shelf').onclick=function(e){var b=e.target.closest('.cart');if(b)play(b.getAttribute('data-id'))};
$('add').onclick=function(){$('file').click()};
$('file').onchange=function(){var f=Array.prototype.slice.call(this.files);this.value='';if(f.length)take(f)};
// 空题库先读好放着：iPhone 的分享菜单要在点按钮的当下打开，等不了下载
var TPL={dlx:{url:'templates/question-bank.xlsx',name:'空题库_Excel版.xlsx',type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'},
  dlt:{url:'templates/question-bank.txt',name:'空题库_记事本版.txt',type:'text/plain'}};
function loadTpl(t){return t.blob?Promise.resolve(t.blob):fetch(t.url).then(function(r){if(!r.ok)throw 0;return r.arrayBuffer()}).then(function(b){return t.blob=new Blob([b],{type:t.type})})}
['dlx','dlt'].forEach(function(k){var t=TPL[k];loadTpl(t).catch(function(){});
  $(k).onclick=function(){if(t.blob)return give(t.name,t.blob);
    loadTpl(t).then(function(b){return give(t.name,b)}).catch(function(){say('空题库没下载下来，检查一下网络再点一次。')})}});
$('paste').onclick=function(){$('pastebox').hidden=!$('pastebox').hidden;if(!$('pastebox').hidden)$('ptext').focus()};
$('pgo').onclick=function(){var t=$('ptext').value;if(!t.trim())return say('还没有粘贴内容。');
  var u=new TextEncoder().encode(t);
  if(isBackup(u)){try{restore({u8:u})}catch(e){say(e.message)}return}
  run({name:'粘贴的题目.txt',u8:u},[],'粘贴的题目')};
document.addEventListener('dragover',function(e){e.preventDefault();if(!$('home').hidden)document.body.classList.add('drag')});
document.addEventListener('dragleave',function(e){if(!e.relatedTarget)document.body.classList.remove('drag')});
document.addEventListener('drop',function(e){e.preventDefault();document.body.classList.remove('drag');if($('home').hidden)return;
  var f=Array.prototype.slice.call(e.dataTransfer.files);if(f.length)take(f)});

function readFile(f){return new Promise(function(ok,no){var r=new FileReader();r.onload=function(){ok({name:f.name,u8:new Uint8Array(r.result)})};r.onerror=function(){no(new Error('「'+f.name+'」读不出来。'))};r.readAsArrayBuffer(f)})}
function take(list){
  say('正在读取…');
  Promise.all(list.map(readFile)).then(function(fs){
    var pics=fs.filter(function(f){return MIME[ext(f.name)]}),mains=fs.filter(function(f){return !MIME[ext(f.name)]});
    if(!mains.length)throw new Error('只选到了图片。请把题库文件和图片一起选中。');
    if(mains.length>1)throw new Error('一次插一盘卡带：请只选一个题库文件（图片可以多选）。');
    if(isBackup(mains[0].u8))return restore(mains[0]);
    return run(mains[0],pics,mains[0].name.replace(/\.[^.]+$/,'').replace(/\s*\(\d+\)$/,''));
  }).catch(function(e){say(e.message||'这个文件读不出来。')});
}
function run(main,pics,name){
  say('正在读取…');
  return Promise.resolve().then(function(){return buildBank(main,pics)}).then(function(r){
    if(!r.cards.length)throw new Error(r.warns.length?'没有读到能用的题。'+r.warns.slice(0,3).join(' '):'这份题库还是空的，写上题目和答案、保存之后再导入。');
    say('');confirmBank(r,name);
  }).catch(function(e){say(e.message||'这个文件读不出来。')});
}
function confirmBank(r,name){
  var c=$('check'),same=null;
  c.innerHTML='<h1>读到 '+r.cards.length+' 题</h1><label for="bname">卡带名字</label><input type="text" id="bname" maxlength="40">'+
    (r.warns.length?'<p>有 '+r.warns.length+' 处要留意：</p><ul class="warn">'+r.warns.map(function(w){return '<li>'+esc(w)+'</li>'}).join('')+'</ul>':'')+
    '<h2>先看前几题对不对</h2>'+r.cards.slice(0,3).map(function(x){return '<div class="pv">'+esc(x.q||'（看图题）')+(x.img?' [图]':'')+'\n<span>'+esc(x.a||'（看图）')+(x.aimg&&x.a?' [图]':'')+'</span></div>'}).join('')+
    '<p class="note" id="samemsg"></p><button type="button" class="big" id="upd" hidden>更新这盘，保留进度</button><button type="button" class="big" id="ins">插入卡带</button><button type="button" class="lk" id="cancel">不要了</button>';
  $('bname').value=name.slice(0,40);
  function chk(){var n=$('bname').value.trim();same=banks.filter(function(b){return b.name===n})[0]||null;
    $('upd').hidden=!same;$('ins').textContent=same?'当成新的一盘':'插入卡带';$('ins').className=same?'':'big';$('ins').disabled=!n;
    $('samemsg').textContent=same?'架子上已经有一盘「'+n+'」。更新的话，题目没改过的题会保留进度，这份文件里没有的题会从卡带里拿掉。':''}
  $('bname').oninput=chk;chk();show('check');
  function data(){return {cards:r.cards,imgs:r.imgs}}
  function commit(id,nb,o){o.banks=nb;o['data:'+id]=data();return put(o).then(function(){banks=nb;$('ptext').value='';$('pastebox').hidden=true;play(id)},storeFail)}
  $('ins').onclick=function(){this.disabled=true;var id='b'+Date.now().toString(36),n=$('bname').value.trim(),nm=n,i=2;
    while(banks.some(function(b){return b.name===nm}))nm=n+' '+(i++);
    var o={};o['st:'+id]=newState();
    commit(id,banks.concat([{id:id,name:nm,color:banks.length?(banks[banks.length-1].color+1)%6:0,ids:r.cards.map(function(x){return x.id})}]),o)};
  $('upd').onclick=function(){this.disabled=true;var id=same.id;
    commit(id,banks.map(function(b){return b.id===id?{id:id,name:b.name,color:b.color,ids:r.cards.map(function(x){return x.id})}:b}),{})};
  $('cancel').onclick=home;
}

/* ---------- 备份 ---------- */
$('backup').onclick=function(){
  say('正在打包…');
  Promise.all(banks.map(function(b){return Promise.all([get('data:'+b.id),get('st:'+b.id)]).then(function(x){return {meta:b,data:x[0],st:x[1]}})})).then(function(l){
    var text=JSON.stringify({type:'kadaiji-backup',v:1,banks:l}),name='卡带备份_'+ymd(new Date()).replace(/-/g,'')+'.txt';
    say('');$('bkbox').hidden=false;$('bkmsg').textContent='';
    // 分享和复制都要在点按钮的当下做，所以先打包好再给两个按钮
    $('bkfile').onclick=function(){give(name,new Blob([text],{type:'text/plain'})).then(function(k){$('bkmsg').textContent=k==='cancel'?'':'恢复的时候，点「插入新卡带」选这个备份文件。'+(IOS&&k==='down'?'没看到文件的话，改用「复制成文字」。':'')})};
    $('bkcopy').onclick=function(){copyText(text).then(function(ok){$('bkmsg').textContent=ok?'已复制，粘贴到备忘录里存好。恢复的时候，点「直接粘贴题目」贴进去。':'没能复制，请用「存成文件」。'})};
  }).catch(storeFail)};
function clean(x){ // 备份文件可能被改过，只收认识的字段
  if(!x||!x.meta||!x.data||!Array.isArray(x.data.cards))return null;
  var S=newState(),s=x.st||{},imgs={},k;
  for(k in x.data.imgs||{})if(/^data:image\/(png|jpeg|gif|webp);base64,[A-Za-z0-9+\/=]+$/.test(x.data.imgs[k]))imgs[k]=x.data.imgs[k];
  var cards=x.data.cards.filter(function(c){return c&&c.id&&(c.q||c.img)}).map(function(c){var o={id:String(c.id),q:String(c.q||''),a:String(c.a||''),w:+c.w||2};
    if(c.cat)o.cat=String(c.cat);if(c.note)o.note=String(c.note);if(imgs[c.img])o.img=c.img;if(imgs[c.aimg])o.aimg=c.aimg;return o});
  if(!cards.length)return null;
  for(k in s.st||{}){var v=s.st[k],o={};['r','iv','ef','l','n','g','t','due','rel'].forEach(function(f){if(typeof v[f]==='number')o[f]=v[f]});if(o.due!=null)S.st[k]=o}
  for(k in s.log||{})if(Array.isArray(s.log[k]))S.log[k]=s.log[k].map(String);
  S.goal=+s.goal||10;S.filter=String(s.filter||'');S.order=s.order==='seq'?'seq':'mix';if(Array.isArray(s.focus))S.focus=s.focus.map(String);
  return {meta:{id:String(x.meta.id).replace(/[^a-z0-9]/gi,'')||'b0',name:String(x.meta.name||'卡带').slice(0,40),color:Math.abs(parseInt(x.meta.color,10))||0,ids:cards.map(function(c){return c.id})},data:{cards:cards,imgs:imgs},st:S};
}
function isBackup(u){return /^\ufeff?\s*\{\s*"type":\s*"kadaiji-backup"/.test(new TextDecoder().decode(u.subarray(0,80)))}
function restore(f){
  var o;try{o=JSON.parse(decodeText(f.u8))}catch(e){throw new Error('这个备份文件不完整。')}
  if(!o||o.type!=='kadaiji-backup'||!Array.isArray(o.banks))throw new Error('这不是卡带机的备份文件。');
  var l=o.banks.map(clean).filter(Boolean);if(!l.length)throw new Error('备份里没有卡带。');
  var over=l.filter(function(x){return banks.some(function(b){return b.id===x.meta.id})});say('');
  $('check').innerHTML='<h1>备份里有 '+l.length+' 盘卡带</h1><p>'+l.map(function(x){return esc(x.meta.name)}).join('、')+'</p>'+
    (over.length?'<p class="tip">'+over.map(function(x){return '「'+esc(x.meta.name)+'」'}).join('')+' 架子上已经有了，恢复后题目和进度都会变成备份里的样子。</p>':'')+
    '<button type="button" class="big" id="rgo">恢复</button><button type="button" class="lk" id="cancel">不要了</button>';
  show('check');$('cancel').onclick=home;
  $('rgo').onclick=function(){this.disabled=true;var w={},nb=banks.slice();
    l.forEach(function(x){var i=-1;nb.forEach(function(b,j){if(b.id===x.meta.id)i=j});if(i>=0)nb[i]=x.meta;else nb.push(x.meta);w['data:'+x.meta.id]=x.data;w['st:'+x.meta.id]=x.st});
    w.banks=nb;put(w).then(function(){banks=nb;$('ptext').value='';$('pastebox').hidden=true;home()},storeFail)};
}

/* ---------- 刷题 ---------- */
var MIN=6e4,bank=null,cards=[],IM={},S=newState(),today='',extra=0,cur=null,flipped=false,pend=null,undo=null;
function pad(n){return (n<10?'0':'')+n}
function ymd(t){var d=new Date(t);return d.getFullYear()+'-'+pad(d.getMonth()+1)+'-'+pad(d.getDate())}
function midnight(t,add){var d=new Date(t);d.setHours(0,0,0,0);d.setDate(d.getDate()+add);return d.getTime()}
function save(){var o={};o['st:'+bank.id]=S;put(o).catch(storeFail)}
function play(id){
  var b=banks.filter(function(x){return x.id===id})[0];if(!b)return home();
  Promise.all([get('data:'+id),get('st:'+id)]).then(function(x){
    if(!x[0])throw 0;
    bank=b;cards=x[0].cards;IM=x[0].imgs||{};S=newState();for(var k in x[1]||{})S[k]=x[1][k];
    var cs=cats();if(S.filter&&cs.indexOf(S.filter)<0)S.filter='';
    today=ymd(Date.now());extra=0;undo=null;$('pname').textContent=b.name;$('set').hidden=true;settings();show('play');render();
  }).catch(function(){home();say('这盘卡带读不出来了，可以重新导入一次。')});
}
$('eject').onclick=home;
function cats(){var l=[];cards.forEach(function(c){if(c.cat&&l.indexOf(c.cat)<0)l.push(c.cat)});return l}
function parked(s,now){return s.rel===0&&s.iv===0&&s.g<=1&&now-s.t<7*864e5}
function prio(c){var s=S.st[c.id];if(s&&s.rel===0)return 1;if(S.focus.indexOf(c.cat)>=0||(s&&s.rel===2))return 3;return c.w||2}
function next(s0,g,now,w){
  var s={r:0,iv:0,ef:2.5,l:0,n:0};for(var k in s0||{})s[k]=s0[k];
  var kf=({3:0.8,2:1,1:1.3})[w]||1;kf*=({2:0.8,1:1,0:2.5})[s.rel==null?1:s.rel]||1;
  s.n++;s.g=g;s.t=now;
  if(s.rel===0&&g<=1){s.l++;s.r=0;s.iv=0;s.ef=Math.max(1.3,s.ef-0.15);s.due=midnight(now,7);return s}
  if(g===0){s.l++;s.r=0;s.iv=0;s.ef=Math.max(1.3,s.ef-0.2);s.due=now+10*MIN;return s}
  if(g===1){s.l++;s.r=0;s.iv=0;s.ef=Math.max(1.3,s.ef-0.15);s.due=now+30*MIN;return s}
  if(g===2){s.iv=s.r===0?1:Math.max(1,Math.round(s.iv*1.2));s.ef=Math.max(1.3,s.ef-0.1);s.r++}
  else if(g===3){s.iv=s.r===0?2:s.r===1?4:Math.round(s.iv*s.ef);s.r++}
  else{s.iv=s.r===0?4:s.r===1?7:Math.round(s.iv*s.ef*1.3);s.ef=Math.min(3,s.ef+0.1);s.r++}
  s.iv=Math.max(1,Math.round(s.iv*kf));s.due=midnight(now,s.iv);return s;
}
function hint(s){return s.rel===0&&s.g<=1?'7天后':s.g===0?'10分钟后':s.g===1?'30分钟后':s.iv+'天后'}
function todayLog(){return S.log[today]||(S.log[today]=[])}
function doneSet(){var m={};todayLog().forEach(function(x){m[x]=1});return m}
function size(o){return Object.keys(o).length}
function pool(){return cards.filter(function(c){return !S.filter||c.cat===S.filter})}
function byDue(a,b){return S.st[a.id].due-S.st[b.id].due}
function pick(){
  var now=Date.now(),done=doneSet(),g=+S.goal+extra,live=pool(),i;
  var due=live.filter(function(c){var s=S.st[c.id];return s&&s.due<=now&&!parked(s,now)}).sort(byDue);
  var learn=live.filter(function(c){var s=S.st[c.id];return s&&s.iv===0&&s.due>now&&!parked(s,now)}).sort(byDue);
  for(i=0;i<due.length;i++)if(done[due[i].id])return due[i];
  if(size(done)<g){
    for(i=0;i<due.length;i++)if(!done[due[i].id])return due[i];
    var fresh=live.filter(function(c){return !S.st[c.id]}).map(function(c,i){return [c,S.order==='seq'?i:hash('mix'+c.id)]});
    fresh.sort(function(a,b){return prio(b[0])-prio(a[0])||(a[1]<b[1]?-1:a[1]>b[1]?1:0)});
    if(fresh.length)return fresh[0][0];
  }
  return learn[0]||null;
}
function stats(){
  var now=Date.now(),d=size(doneSet()),g=+S.goal+extra,live=pool(),due=0,seen=0,firm=0;
  live.forEach(function(c){var s=S.st[c.id];if(!s)return;seen++;if(s.iv>=7)firm++;if(s.due<=now&&!parked(s,now))due++});
  $('count').textContent='今天 '+Math.min(d,g)+' / '+g;$('prog').style.width=Math.min(100,d/g*100)+'%';
  $('stat').innerHTML='<span>待复习 '+due+'</span><span>学过 '+seen+' / '+live.length+'</span><span>记牢 '+firm+'</span><button type="button" class="lk" id="openset">设置</button>';
  $('openset').onclick=function(){$('set').hidden=!$('set').hidden};
}
function render(){
  if(ymd(Date.now())!==today){today=ymd(Date.now());extra=0}
  stats();cur=pick();flipped=false;pend=null;var v=$('view');
  var un=undo?'<button type="button" class="lk" id="undo">撤销上一张</button>':'';
  if(!cur){
    var left=pool().some(function(c){return !S.st[c.id]})||pool().some(function(c){var s=S.st[c.id];return s.due<=Date.now()&&!parked(s,Date.now())});
    v.className='card done';
    v.innerHTML='<h2>'+(left?'今天的量刷完啦':'这盘暂时没有要刷的题了')+'</h2><p>'+(left?'明天见。':'到了复习时间，题目会自己回来。')+'</p>'+(left?'<button type="button" class="big" id="more">再来 10 张</button>':'')+un;
    if(left)$('more').onclick=function(){extra+=10;render()};
    if(undo)$('undo').onclick=doUndo;return;
  }
  var c=cur;v.className='card';
  var rels=[2,1,0].map(function(r){return '<button type="button" data-r="'+r+'" class="'+(curRel()===r?'on':'')+'">'+['用不上','一般','很相关'][r]+'</button>'}).join('');
  var gs=[0,1,2,3,4].map(function(g){return '<button type="button" class="g'+g+'" data-g="'+g+'">'+['忘了','略听说','模糊','记得','秒答'][g]+'<small>'+hint(next(withRel(S.st[c.id]),g,Date.now(),prio(c)))+'</small></button>'}).join('');
  v.innerHTML=(c.cat?'<span class="chip">'+esc(c.cat)+'</span>':'')+(c.q?'<p class="q">'+esc(c.q)+'</p>':'')+
    (c.img?'<img class="img" src="'+esc(IM[c.img])+'" alt="题目图片">':'')+
    '<div id="back" hidden><div class="a">'+esc(c.a)+'</div>'+(c.aimg?'<img class="img aimg" src="'+esc(IM[c.aimg])+'" alt="答案图片">':'')+(c.note?'<p class="src">'+esc(c.note)+'</p>':'')+'</div>'+
    '<div class="bot"><button type="button" class="big" id="flip">看答案</button>'+
    '<div class="rel" id="rel" hidden><span>和我现在的目标</span>'+rels+'</div><div class="grades" id="grades" hidden>'+gs+'</div>'+un+'</div>';
  $('flip').onclick=flip;
  $('grades').onclick=function(e){var b=e.target.closest('button');if(b)grade(+b.getAttribute('data-g'))};
  $('rel').onclick=function(e){var b=e.target.closest('button');if(b)setRel(+b.getAttribute('data-r'))};
  if(undo)$('undo').onclick=doUndo;
  Array.prototype.forEach.call(v.querySelectorAll('.img'),function(i){i.onclick=function(){$('zimg').src=i.src;$('zoom').style.display='block'}});
}
function curRel(){if(pend!=null)return pend;var s=cur&&S.st[cur.id];return s&&s.rel!=null?s.rel:null}
function withRel(s){if(pend==null)return s;var o={};for(var k in s||{})o[k]=s[k];o.rel=pend;return o}
function flip(){if(flipped||!cur)return;flipped=true;$('back').hidden=false;$('flip').hidden=true;$('grades').hidden=false;$('rel').hidden=false}
function setRel(r){
  pend=r;Array.prototype.forEach.call($('rel').querySelectorAll('button'),function(b){b.className=+b.getAttribute('data-r')===r?'on':''});
  Array.prototype.forEach.call($('grades').querySelectorAll('button'),function(b){b.querySelector('small').textContent=hint(next(withRel(S.st[cur.id]),+b.getAttribute('data-g'),Date.now(),prio(cur)))});
}
function grade(g){
  var c=cur,now=Date.now();if(ymd(now)!==today){today=ymd(now);extra=0}
  undo={id:c.id,day:today,prev:S.st[c.id]?JSON.parse(JSON.stringify(S.st[c.id])):null};
  S.st[c.id]=next(withRel(S.st[c.id]),g,now,prio(c));todayLog().push(c.id);save();render();
}
function doUndo(){
  if(!undo)return;var u=undo;undo=null;var l=S.log[u.day]||[],i=l.lastIndexOf(u.id);if(i>=0)l.splice(i,1);
  if(u.prev)S.st[u.id]=u.prev;else delete S.st[u.id];save();render();
}
function settings(){
  var cs=cats();
  $('set').innerHTML='<label for="goal">每天刷几张</label><select id="goal">'+[5,10,20,30,50].map(function(n){return '<option>'+n+'</option>'}).join('')+'</select>'+
    '<label for="order">新题顺序</label><select id="order"><option value="mix">打乱</option><option value="seq">按题库里的顺序</option></select>'+
    (cs.length?'<label for="filter">只刷某个分类</label><select id="filter"><option value="">全部</option>'+cs.map(function(c){return '<option>'+esc(c)+'</option>'}).join('')+'</select>'+
      '<h2>重点分类（勾上的先出，复习更勤）</h2><div class="checks" id="focus">'+cs.map(function(c,i){return '<label><input type="checkbox" data-i="'+i+'"'+(S.focus.indexOf(c)>=0?' checked':'')+'>'+esc(c)+'</label>'}).join('')+'</div>':'')+
    '<label for="ren">卡带名字</label><input type="text" id="ren" maxlength="40"><div class="row"><button type="button" id="renok">改名</button><button type="button" id="del">删除这盘卡带</button></div><p class="note" id="setmsg" role="status"></p><button type="button" id="close">收起设置</button>';
  if([5,10,20,30,50].indexOf(+S.goal)<0)S.goal=10;
  $('goal').value=String(S.goal);$('goal').onchange=function(){S.goal=+this.value;save();render()};
  $('order').value=S.order;$('order').onchange=function(){S.order=this.value;save();render()};
  if(cs.length){$('filter').value=S.filter;$('filter').onchange=function(){S.filter=this.value;save();render()};
    $('focus').onchange=function(e){var c=cs[+e.target.getAttribute('data-i')],p=S.focus.indexOf(c);if(e.target.checked&&p<0)S.focus.push(c);if(!e.target.checked&&p>=0)S.focus.splice(p,1);save();render()}}
  $('ren').value=bank.name;
  $('renok').onclick=function(){var n=$('ren').value.trim();if(!n)return;if(banks.some(function(b){return b.name===n&&b.id!==bank.id}))return $('setmsg').textContent='已经有一盘叫这个名字了。';
    bank.name=n;$('pname').textContent=n;put({banks:banks}).then(function(){$('setmsg').textContent='改好了。'},storeFail)};
  var sure=false;$('del').onclick=function(){
    if(!sure){sure=true;this.textContent='确定删除？再点一次';$('setmsg').textContent='题目和进度都会删掉，找不回来。';return}
    var id=bank.id,nb=banks.filter(function(b){return b.id!==id}),o={banks:nb};o['data:'+id]=undefined;o['st:'+id]=undefined;
    put(o).then(function(){banks=nb;home()},storeFail)};
  $('close').onclick=function(){$('set').hidden=true};
}
$('zclose').onclick=function(){$('zoom').style.display='none'};
document.addEventListener('keydown',function(e){
  if($('play').hidden||/INPUT|SELECT|TEXTAREA|BUTTON/.test(e.target.tagName)&&e.key===' '||/INPUT|SELECT|TEXTAREA/.test(e.target.tagName)||e.ctrlKey||e.metaKey||e.altKey)return;
  if(e.key==='Escape')$('zoom').style.display='none';
  else if(e.key===' '&&cur&&!flipped){e.preventDefault();flip()}
  else if(flipped&&cur&&/^[1-5]$/.test(e.key))grade(+e.key-1);
});
openDb().then(function(){return get('banks')}).then(function(b){
  banks=b||[];
  try{if(navigator.storage&&navigator.storage.persist)navigator.storage.persist().catch(function(){})}catch(e){}
  if(memOnly)tip('这个浏览器存不了进度，关掉就没了。请换 Edge、Chrome 或 Safari 打开。');
  else if(/MicroMessenger|QQ\//i.test(navigator.userAgent))tip('在微信、QQ 里打开可能会丢进度，请点右上角「用浏览器打开」。');
  $('ioshint').hidden=!IOS||navigator.standalone===true;
  home();
}).catch(function(){tip('这个浏览器存不了进度，请换 Edge 或 Chrome 打开。');memOnly=true;DB=null;home()});
