// 读题库：xlsx / csv / tsv / txt -> {cards:[{q,a,cat,note,w,img,aimg}], imgs:{key:dataURL}, warns:[]}
var HEAD={
  q:['题目','题面','问题','正面','题干','question','q','front'],
  a:['答案','背面','回答','解答','answer','a','back'],
  cat:['分类','类别','章节','部位','标签','category','tag','deck'],
  note:['补充','备注','解析','说明','来源','口诀','note','notes'],
  w:['重要度','优先级','重要程度','priority'],
  img:['题目图片','题面图片','图片','题图','image'],
  aimg:['答案图片','答案图','解析图片']
};
var SKIP=/^(怎么填|使用说明|说明|示例|例子|readme)$/i;
function trim(s){return String(s==null?'':s).replace(/\r\n?/g,'\n').replace(/^[\s\u3000\ufeff]+|[\s\u3000]+$/g,'')}
function headKey(t){
  t=trim(t).toLowerCase().replace(/[（(【\[].*$/,'').replace(/[\s*＊:：]/g,'');
  for(var k in HEAD)if(HEAD[k].indexOf(t)>=0)return k;
  return null;
}
function weight(t){t=trim(t);if(!t)return 2;if(/^(3|高|重要|很重要)$/.test(t))return 3;if(/^(1|低|不重要)$/.test(t))return 1;if(/^(2|中|一般|普通)$/.test(t))return 2;return null}
function hash(s){var a=0xdeadbeef,b=0x41c6ce57;for(var i=0,c;i<s.length;i++){c=s.charCodeAt(i);a=Math.imul(a^c,2654435761);b=Math.imul(b^c,1597334677)}
  a=Math.imul(a^(a>>>16),2246822507)^Math.imul(b^(b>>>13),3266489909);b=Math.imul(b^(b>>>16),2246822507)^Math.imul(a^(a>>>13),3266489909);
  return (4294967296*(2097151&b)+(a>>>0)).toString(36)}

/* ---------- xlsx ---------- */
function els(n,t){return n?Array.prototype.slice.call(n.getElementsByTagNameNS('*',t)):[]}
function attr(n,local){for(var i=0;i<n.attributes.length;i++)if(n.attributes[i].localName===local)return n.attributes[i].value;return null}
function relAttr(n,local){for(var i=0;i<n.attributes.length;i++){var x=n.attributes[i];if(x.localName===local&&x.prefix)return x.value}return null}
function resolve(base,t){if(t.charAt(0)==='/')return t.slice(1);var p=base.split('/');p.pop();t.split('/').forEach(function(s){if(s==='..')p.pop();else if(s!=='.')p.push(s)});return p.join('/')}
function colNo(r){var n=0;for(var i=0;i<r.length;i++){var c=r.charCodeAt(i);if(c<65||c>90)break;n=n*26+c-64}return n-1}
function readXlsx(u8){
  var z;try{z=fflate.unzipSync(u8)}catch(e){throw new Error('这个 Excel 文件打不开，可能没下载完整，或者设了密码。')}
  var dec=new TextDecoder('utf-8');
  function xml(p){if(!z[p])return null;var d=new DOMParser().parseFromString(dec.decode(z[p]),'application/xml');return els(d,'parsererror').length?null:d}
  function rels(p){var i=p.lastIndexOf('/'),d=xml(p.slice(0,i+1)+'_rels/'+p.slice(i+1)+'.rels'),o={};els(d,'Relationship').forEach(function(r){if(r.getAttribute('TargetMode')!=='External')o[r.getAttribute('Id')]={p:resolve(p,r.getAttribute('Target')),t:r.getAttribute('Type')||''}});return o}
  var wbp='xl/workbook.xml',wb=xml(wbp);
  if(!wb)throw new Error('这个文件里没有找到 Excel 表格。');
  function text(si){return els(si,'t').filter(function(t){return t.parentNode.localName!=='rPh'}).map(function(t){return t.textContent}).join('')
    .replace(/_x([0-9A-Fa-f]{4})_/g,function(m,h){return String.fromCharCode(parseInt(h,16))})}
  var ss=els(xml('xl/sharedStrings.xml'),'si').map(text);
  // 日期和百分比：Excel 存的是数字，要还原成看到的样子
  var sty=xml('xl/styles.xml'),fm={},xf=[];
  els(sty,'numFmt').forEach(function(f){fm[f.getAttribute('numFmtId')]=f.getAttribute('formatCode')||''});
  var cx=els(sty,'cellXfs')[0];if(cx)xf=els(cx,'xf').map(function(x){
    var id=+x.getAttribute('numFmtId'),c=(fm[id]||'').replace(/"[^"]*"|\[[^\]]*\]|\\./g,'');
    if((id>=14&&id<=22)||(id>=27&&id<=36)||(id>=45&&id<=47)||(id>=50&&id<=58)||/[ymdhs]/i.test(c))return 'd';
    if(id===9||id===10||/%/.test(c))return 'p';return ''});
  var d1904=els(wb,'workbookPr').some(function(p){return /^(1|true)$/.test(p.getAttribute('date1904')||'')});
  // 图片放在单元格里：WPS 的 DISPIMG，和 Excel 的「放置在单元格中」
  var wps={},cr=rels('xl/cellimages.xml');
  els(xml('xl/cellimages.xml'),'pic').forEach(function(p){var n=els(p,'cNvPr')[0],b=els(p,'blip')[0],r=b&&cr[relAttr(b,'embed')];if(n&&r)wps[n.getAttribute('name')]=r.p});
  var vmImg=[];(function(){
    var m=xml('xl/metadata.xml'),rv=xml('xl/richData/rdrichvalue.xml'),rl=xml('xl/richData/richValueRel.xml');if(!m||!rv||!rl)return;
    var rr=rels('xl/richData/richValueRel.xml'),list=els(rl,'rel').map(function(r){var x=rr[relAttr(r,'id')];return x&&x.p});
    var rvs=els(rv,'rv').map(function(r){var v=els(r,'v')[0];return v?list[+v.textContent]:null});
    var fut=els(els(m,'futureMetadata').filter(function(f){return f.getAttribute('name')==='XLRICHVALUE'})[0],'rvb').map(function(b){return rvs[+b.getAttribute('i')]});
    els(els(m,'valueMetadata')[0],'rc').forEach(function(rc){vmImg.push(fut[+rc.getAttribute('v')]||null)});
  })();
  var wr=rels(wbp),out=[];
  els(wb,'sheet').forEach(function(s){
    var r=wr[relAttr(s,'id')],sh=r&&xml(r.p);if(!sh)return;
    var name=s.getAttribute('name')||'',rows=[],pics=[],dates=[],last=0;
    els(sh,'row').forEach(function(rw){
      var rn=+(rw.getAttribute('r')||last+1);last=rn;var row={n:rn,c:[]},lc=-1;
      els(rw,'c').forEach(function(c){
        var ref=c.getAttribute('r'),ci=ref?colNo(ref):lc+1;lc=ci;
        var t=c.getAttribute('t'),v=els(c,'v')[0],f=els(c,'f')[0],val=v?v.textContent:'';
        var di=/DISPIMG\(\s*"([^"]+)"/i.exec((f?f.textContent:'')+' '+val);
        if(di){if(wps[di[1]])pics.push({r:rn,c:ci,p:wps[di[1]]});return}
        var vm=+c.getAttribute('vm');if(vm&&vmImg[vm-1]){pics.push({r:rn,c:ci,p:vmImg[vm-1]});return}
        if(t==='s')val=ss[+val]||'';
        else if(t==='inlineStr')val=text(els(c,'is')[0]);
        else if(t==='b')val=val==='1'?'TRUE':'FALSE';
        else if(t==='e')val='';
        else if(t!=='str'&&val!==''){
          var k=xf[+c.getAttribute('s')]||'',num=Number(val);
          if(k==='d'){var dt=new Date(Date.UTC(1899,11,30)+(num+(d1904?1462:0))*864e5);
            val=num<1?dt.getUTCHours()+':'+('0'+dt.getUTCMinutes()).slice(-2):dt.getUTCFullYear()+'-'+(dt.getUTCMonth()+1)+'-'+dt.getUTCDate();dates.push(rn)}
          else if(k==='p')val=parseFloat((num*100).toPrecision(12))+'%';
          else if(isFinite(num))val=String(parseFloat(num.toPrecision(15)));
        }
        row.c[ci]=val;
      });
      rows.push(row);
    });
    // 浮在表格上的图片：看左上角落在哪一格
    var sr=rels(r.p);
    els(sh,'drawing').forEach(function(d){
      var dr=sr[relAttr(d,'id')];if(!dr)return;var dx=xml(dr.p),rr=rels(dr.p);
      ['oneCellAnchor','twoCellAnchor'].forEach(function(k){els(dx,k).forEach(function(a){
        var fr=els(a,'from')[0];if(!fr)return;var rn=+els(fr,'row')[0].textContent+1,cn=+els(fr,'col')[0].textContent;
        els(a,'blip').forEach(function(b){var x=rr[relAttr(b,'embed')];if(x)pics.push({r:rn,c:cn,p:x.p})});
      })});
    });
    out.push({name:name,rows:rows,pics:pics,dates:dates,z:z});
  });
  return out;
}

/* ---------- 文本 ---------- */
function decodeText(u8){
  if(u8[0]===0xff&&u8[1]===0xfe)return new TextDecoder('utf-16le').decode(u8);
  if(u8[0]===0xfe&&u8[1]===0xff)return new TextDecoder('utf-16be').decode(u8);
  try{return new TextDecoder('utf-8',{fatal:true}).decode(u8)}catch(e){return new TextDecoder('gb18030').decode(u8)}
}
function readDelim(t,sep){
  var rows=[],row=[],cell='',q=false,line=1,start=1;
  t=t.replace(/^\ufeff/,'').replace(/\r\n?/g,'\n');
  function endRow(){row.push(cell);rows.push({n:start,c:row});row=[];cell=''}
  for(var i=0;i<t.length;i++){var c=t.charAt(i);
    if(c==='\n')line++;
    if(q){if(c==='"'){if(t.charAt(i+1)==='"'){cell+='"';i++}else q=false}else cell+=c}
    else if(c==='"'&&cell==='')q=true;
    else if(c===sep){row.push(cell);cell=''}
    else if(c==='\n'){endRow();start=line}
    else cell+=c;
  }
  if(cell!==''||row.length)endRow();
  return rows;
}
var LINE=/^\s*(问|题目|题面|问题|Q|答|答案|A|分类|章节|补充|备注|解析|重要度|优先级|题目图片|答案图片)\s*[:：]\s*(.*)$/i;
function readQA(t){
  var recs=[],cur=null,key=null,cat='';
  t.replace(/^\ufeff/,'').replace(/\r\n?/g,'\n').split('\n').forEach(function(l,i){
    if(/^\s*#/.test(l))return;
    var m=LINE.exec(l);
    if(!m){if(cur&&key)cur[key]+='\n'+l;return}
    var k=/^问$/.test(m[1])?'q':/^答$/.test(m[1])?'a':headKey(m[1]);
    if(k==='cat'){cat=trim(m[2]);if(cur&&!trim(cur.q)&&!trim(cur.a))cur.cat=cat;key=null;return}
    if(k==='q'){cur={n:i+1,cat:cat,q:'',a:'',note:'',w:'',img:'',aimg:''};recs.push(cur)}
    if(!cur){cur={n:i+1,cat:cat,q:'',a:'',note:'',w:'',img:'',aimg:''};recs.push(cur)}
    cur[k]=m[2];key=k;
  });
  return recs;
}

/* ---------- 汇总 ---------- */
var MIME={png:'image/png',jpg:'image/jpeg',jpeg:'image/jpeg',gif:'image/gif',webp:'image/webp',bmp:'image/bmp'};
function ext(n){var m=/\.([a-z0-9]+)$/i.exec(n);return m?m[1].toLowerCase():''}
function toDataUrl(u8,mime){return new Promise(function(ok){
  var fr=new FileReader();fr.onerror=function(){ok(null)};
  fr.onload=function(){
    var url=fr.result,im=new Image();
    im.onerror=function(){ok(null)};
    im.onload=function(){
      if(u8.length<3e5&&Math.max(im.width,im.height)<=1600&&mime!=='image/bmp')return ok(url);
      var k=Math.min(1,1400/Math.max(im.width,im.height)),cv=document.createElement('canvas');
      cv.width=Math.max(1,Math.round(im.width*k));cv.height=Math.max(1,Math.round(im.height*k));
      var g=cv.getContext('2d');g.fillStyle='#fff';g.fillRect(0,0,cv.width,cv.height);g.drawImage(im,0,0,cv.width,cv.height);
      ok(cv.toDataURL('image/jpeg',.85));
    };im.src=url;
  };fr.readAsDataURL(new Blob([u8],{type:mime}));
})}
function u8hash(u){var s='',step=Math.max(1,Math.floor(u.length/4000));for(var i=0;i<u.length;i+=step)s+=String.fromCharCode(u[i]);return hash(u.length+s)}

// files: [{name,u8}]，main 是题库文件，其余当图片
function buildBank(main,pics){
  var warns=[],recs=[],e=ext(main.name),u8=main.u8,isZip=u8[0]===0x50&&u8[1]===0x4b;
  if(u8[0]===0xd0&&u8[1]===0xcf)throw new Error('这是旧版 Excel（.xls）或加了密码的文件。用 Excel 或 WPS 打开，另存为 .xlsx 再导入。');
  if(e==='numbers')throw new Error('Numbers 文件读不了。在 Numbers 里选「导出为 Excel」，再导入导出的文件。');
  function fromTable(sheets){
    var found=[];
    sheets.forEach(function(s){
      if(sheets.length>1&&SKIP.test(trim(s.name)))return;
      for(var i=0;i<s.rows.length&&i<15;i++){
        var m={},row=s.rows[i];for(var c=0;c<row.c.length;c++){var k=headKey(row.c[c]);if(k&&m[k]==null)m[k]=c}
        if(m.q!=null&&m.a!=null){found.push({s:s,m:m,i:i+1});return}
      }
    });
    if(!found.length){
      var s=sheets.filter(function(s){return !(sheets.length>1&&SKIP.test(trim(s.name)))&&s.rows.some(function(r){return trim(r.c[0])&&trim(r.c[1])})})[0];
      if(!s)return;
      found=[{s:s,m:{q:0,a:1,cat:2,note:3},i:0}];
      warns.push('没找到「题目」「答案」这样的表头，已经把第 1 列当题目、第 2 列当答案。');
    }
    found.forEach(function(f){
      var s=f.s,m=f.m,by={},tag=found.length>1?'「'+s.name+'」':'',hr=f.i?s.rows[f.i-1].n:0;
      s.rows.slice(f.i).forEach(function(r){
        var o={n:tag+'第 '+r.n+' 行',rn:r.n,pic:{}};for(var k in HEAD)o[k]=m[k]==null?'':r.c[m[k]];
        by[r.n]=o;recs.push(o)});
      (s.pics||[]).forEach(function(p){
        if(p.r<=hr)return;
        var o=by[p.r];if(!o){o=by[p.r]={n:tag+'第 '+p.r+' 行',rn:p.r,pic:{}};for(var k in HEAD)o[k]='';recs.push(o)}
        var slot=p.c===m.img?'img':p.c===m.aimg||p.c===m.a?'aimg':p.c===m.q?'img':(m.aimg!=null&&p.c>=m.aimg)||(m.aimg==null&&p.c>m.a)?'aimg':'img';
        if(o.pic[slot]){warns.push(o.n+'：同一格有几张图，只用了第一张。');return}
        o.pic[slot]={u8:s.z[p.p],ext:ext(p.p)};
      });
      var seen={};(s.dates||[]).forEach(function(n){if(n>hr&&!seen[n]){seen[n]=1;warns.push(tag+'第 '+n+' 行：有内容被 Excel 变成了日期，看看是不是你想写的。')}});
    });
  }
  if(isZip){
    if(e&&e!=='xlsx'&&e!=='xlsm')throw new Error('这个文件不是 Excel 表格。请选 .xlsx、.csv 或 .txt 文件。');
    fromTable(readXlsx(u8));
  }else{
    var t=decodeText(u8);
    if(/\u0000/.test(t))throw new Error('这个文件不是题库。请选 .xlsx、.csv 或 .txt 文件。');
    var first=t.split('\n').filter(function(l){return trim(l)&&!/^\s*#/.test(l)})[0]||'';
    if(LINE.test(first)&&first.indexOf('\t')<0&&e!=='csv')recs=readQA(t).map(function(r){r.pic={};r.n='第 '+r.n+' 行';return r});
    else{var sep=first.indexOf('\t')>=0?'\t':first.indexOf(',')>=0?',':first.indexOf('，')>=0&&e!=='csv'?'，':first.indexOf(';')>=0?';':',';
      fromTable([{name:'',rows:readDelim(t,sep)}])}
  }
  var pmap={},used={};pics.forEach(function(p){pmap[p.name.toLowerCase()]=p});
  var cards=[],imgs={},ids={},chain=Promise.resolve();
  function takeImg(o,slot){
    var src=o.pic[slot],name=trim(o[slot]);
    if(!src&&name){var p=pmap[name.toLowerCase()];
      if(!p){var c=pics.filter(function(x){return x.name.replace(/\.[^.]+$/,'').toLowerCase()===name.toLowerCase()});p=c[0]}
      if(!p){warns.push(o.n+'：没找到图片「'+name+'」。把图片直接贴进表格，或者导入时和题库一起选中。');return Promise.resolve(null)}
      used[p.name]=1;src={u8:p.u8,ext:ext(p.name)}}
    if(!src||!src.u8)return Promise.resolve(null);
    var mime=MIME[src.ext];
    if(!mime){warns.push(o.n+'：图片格式（'+src.ext+'）打不开，换成 png 或 jpg。');return Promise.resolve(null)}
    var key='i'+u8hash(src.u8);
    if(imgs[key])return Promise.resolve(key);
    return toDataUrl(src.u8,mime).then(function(u){if(!u){warns.push(o.n+'：图片打不开，已跳过。');return null}imgs[key]=u;return key});
  }
  recs.forEach(function(o){chain=chain.then(function(){
    var q=trim(o.q),a=trim(o.a),hasImg=o.pic.img||trim(o.img),hasA=o.pic.aimg||trim(o.aimg);
    if(!q&&!a&&!hasImg&&!hasA)return;
    return takeImg(o,'img').then(function(im){return takeImg(o,'aimg').then(function(am){
      if(!q&&!im){warns.push(o.n+'：没有题目，已跳过。');return}
      if(!a&&!am){warns.push(o.n+'：没有答案，已跳过。');return}
      var w=weight(o.w);if(w==null){warns.push(o.n+'：重要度「'+trim(o.w)+'」看不懂，按一般处理。');w=2}
      var id=hash(q+'|'+(im||''));
      if(ids[id]!=null){if(ids[id].some(function(x){return x===a+'|'+am})){warns.push(o.n+'：和前面的题重复，已跳过。');return}ids[id].push(a+'|'+am);id=id+'_'+ids[id].length}
      else ids[id]=[a+'|'+am];
      var c={id:id,q:q,a:a,w:w};if(trim(o.cat))c.cat=trim(o.cat);if(trim(o.note))c.note=trim(o.note);if(im)c.img=im;if(am)c.aimg=am;
      cards.push(c);
    })});
  })});
  return chain.then(function(){
    pics.forEach(function(p){if(!used[p.name])warns.push('图片「'+p.name+'」没有对应的题，没用上。')});
    return {cards:cards,imgs:imgs,warns:warns};
  });
}
