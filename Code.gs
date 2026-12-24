// KTV／包廂 POS API（Google Apps Script）
// 資料庫：Google 試算表「KTV包廂POS-資料庫」
// 部署：部署 → 新增部署作業 → 網頁應用程式；執行身分：我／存取權：任何人
// 密碼以加鹽 SHA-256 雜湊存在「設定」分頁，不存明文；首次以 initPin 設定。
var SPREADSHEET_ID = '1jtDnqta4aZiwxUtnUQlUfIaz9xrqHZrV0FjbbYUsOnk';
var COLLECTIONS = ['rooms','managers','staff','agencies','products','orders','logs'];
var ADMIN_COLLECTIONS = ['managers','agencies','products'];

function doGet(){ return json_({ok:true,service:'ktv-pos',initialized:!!getCfg_('adminHash')}); }
function doPost(e){
  var lock=LockService.getScriptLock(); lock.waitLock(20000);
  try{
    var body=JSON.parse(e.postData.contents||'{}');
    var action=body.action||'';
    ensureInit_(); /* 已初始化跳過建表/種子掃描，登入不再每次掃試算表 */
    if(action==='initPin'){
      if(getCfg_('adminHash')) return json_({ok:false,error:'密碼已設定'});
      if(!body.pin||String(body.pin).length<4) return json_({ok:false,error:'密碼至少4碼'});
      setPin_('admin',String(body.pin)); setPin_('counter',String(body.pin));
      return json_({ok:true});
    }
    if(action==='login') return login_(body);
    var sess=checkSession_(body.token);
    if(action==='logout'){ if(sess) deleteSession_(body.token); return json_({ok:true}); }
    if(!sess) return json_({ok:false,error:'登入已過期，請重新登入',expired:true});
    if(action==='getState') return json_({ok:true,role:sess.role,data:stateFor_(sess.role,!!body.lite)});
    if(action==='getFull'){
      if(sess.role!=='admin') return json_({ok:false,error:'只有管理員可讀完整資料'});
      return json_({ok:true,role:sess.role,data:stateFor_(sess.role,false)});
    }
    /* 看台帳號真唯讀：除 getState/logout 外全部拒絕（save/remove/batch/changePin） */
    if(sess.role==='viewer') return json_({ok:false,error:'看台帳號只能看，不能修改'});
    if(action==='changePin'){
      if(sess.role!=='admin') return json_({ok:false,error:'只有管理員可改密碼'});
      if(!body.pin||String(body.pin).length<4) return json_({ok:false,error:'密碼至少4碼'});
      var which=(body.which==='counter'||body.which==='viewer')?body.which:'admin';
      if(which==='viewer'&&checkPin_('admin',String(body.pin)))
        return json_({ok:false,error:'看台密碼不能與會計密碼相同'});
      if(which==='admin'&&getCfg_('viewerHash')&&checkPin_('viewer',String(body.pin)))
        return json_({ok:false,error:'會計密碼不能與看台密碼相同'});
      setPin_(which,String(body.pin));
      /* 改密碼後舊登入失效（保留目前這台），看台密碼外洩時改完立刻踢掉舊螢幕 */
      var _sh=sheet_('sessions'),_rows=_sh.getDataRange().getValues();
      for(var _i=_rows.length-1;_i>=1;_i--) if(_rows[_i][1]===which&&_rows[_i][0]!==body.token) _sh.deleteRow(_i+1);
      addLog_('admin','修改'+(which==='counter'?'櫃檯':which==='viewer'?'看台':'管理員')+'密碼');
      return json_({ok:true});
    }
    if(action==='save') return save_(sess,body);
    if(action==='remove') return remove_(sess,body);
    if(action==='batch') return batch_(sess,body);
    return json_({ok:false,error:'未知動作'});
  }catch(err){ return json_({ok:false,error:String(err)}); }
  finally{ lock.releaseLock(); }
}
function login_(body){
  var role=body.role==='admin'?'admin':body.role==='viewer'?'viewer':'counter';
  if(role==='viewer'&&!getCfg_('viewerHash'))
    return json_({ok:false,error:'看台密碼尚未設定，請會計先到「改密碼」設定看台密碼',viewerUnset:true});
  var now=Date.now();
  var lockUntil=Number(getCfg_(role+'LockUntil')||0);
  if(lockUntil>now) return json_({ok:false,error:'輸錯太多次，請稍後再試',lockMinutes:Math.ceil((lockUntil-now)/60000)});
  if(!checkPin_(role,String(body.pin||''))){
    var fails=Number(getCfg_(role+'Fails')||0)+1;
    setCfg_(role+'Fails',String(fails));
    if(fails>=5){ setCfg_(role+'LockUntil',String(now+5*60000)); setCfg_(role+'Fails','0'); }
    addLog_(role,'登入失敗');
    return json_({ok:false,error:'密碼錯誤',remain:Math.max(0,5-fails)});
  }
  setCfg_(role+'Fails','0');
  var token=Utilities.getUuid()+Utilities.getUuid();
  var sh=sheet_('sessions');
  var _sr=sh.getDataRange().getValues();
  for(var _si=_sr.length-1;_si>=1;_si--) if(Number(_sr[_si][2])<now) sh.deleteRow(_si+1); /* 清過期 session，避免 sessions 表一直長大拖慢每次驗證 */
  sh.appendRow([token,role,String(now+8*3600000)]);
  addLog_(role,'登入成功');
  return json_({ok:true,token:token,role:role,data:stateFor_(role,role==='admin')}); /* 會計登入第一段只回包廂牆必需，舊單/logs 背景補 */
}
function checkSession_(token){
  if(!token) return null;
  var sh=sheet_('sessions'); var rows=sh.getDataRange().getValues();
  for(var i=1;i<rows.length;i++){
    if(rows[i][0]===token){
      if(Number(rows[i][2])<Date.now()){ sh.deleteRow(i+1); return null; }
      if(Number(rows[i][2])-Date.now()<3600000)sh.getRange(i+1,3).setValue(String(Date.now()+8*3600000)); /* 不每次寫試算表延長 */
      return {role:rows[i][1]};
    }
  }
  return null;
}
function deleteSession_(token){
  var sh=sheet_('sessions'); var rows=sh.getDataRange().getValues();
  for(var i=1;i<rows.length;i++) if(rows[i][0]===token){ sh.deleteRow(i+1); return; }
}
function save_(sess,body){
  if(body._qid&&isProcessed_(body._qid)) return json_({ok:true,duplicate:true});
  var prep=prepareSave_(sess,body.collection,body.item,body.baseV,null);
  if(prep.error) return json_({ok:false,error:prep.error});
  var v=applySave_(sess,body.collection,prep.item,body.log,body._qid,prep.old);
  if(body._qid) markProcessed_(body._qid);
  return json_({ok:true,results:[{collection:body.collection,id:prep.item.id,_v:v}]});
}
function remove_(sess,body){
  if(body._qid&&isProcessed_(body._qid)) return json_({ok:true,duplicate:true});
  var prep=prepareRemove_(sess,body.collection,body.id,body.baseV);
  if(prep.error) return json_({ok:false,error:prep.error});
  deleteItem_(body.collection,body.id);
  if(body._qid) markProcessed_(body._qid);
  return json_({ok:true,results:[{collection:body.collection,id:body.id,_v:null}]});
}
/* 交易批次：先全部驗證，通過才一次寫入；寫入中途失敗回復原狀。
   結帳／消帳／掛單同時寫訂單＋公關＋包廂時，前端把同批操作一起送來。 */
function batch_(sess,body){
  var ops=body.ops;
  if(!Array.isArray(ops)||!ops.length||ops.length>50) return json_({ok:false,error:'資料錯誤'});
  /* 同一筆只留最後一個操作（前端佇列本來就會去重，這裡再擋一次） */
  var seen={},dedup=[];
  for(var i=ops.length-1;i>=0;i--){
    var o=ops[i]||{};
    var key=o.collection+'|'+(o.action==='remove'?o.id:(o.item&&o.item.id));
    if(seen[key]) continue;
    seen[key]=1; dedup.unshift(o);
  }
  ops=dedup;
  var prepared=[],results=[],simOrders=null;
  for(var j=0;j<ops.length;j++){
    var op=ops[j];
    if(op._qid&&isProcessed_(op._qid)){ results.push({collection:op.collection,id:op.action==='remove'?op.id:(op.item&&op.item.id),duplicate:true}); continue; }
    var prep;
    if(op.action==='remove'){
      prep=prepareRemove_(sess,op.collection,op.id,op.baseV);
    }else if(op.action==='save'){
      if(op.collection==='orders'&&simOrders===null) simOrders=readItems_('orders');
      prep=prepareSave_(sess,op.collection,op.item,op.baseV,op.collection==='orders'?simOrders:null);
      if(!prep.error&&op.collection==='orders'){
        var idx=-1;
        for(var k=0;k<simOrders.length;k++) if(simOrders[k].id===prep.item.id) idx=k;
        if(idx>=0) simOrders[idx]=prep.item; else simOrders.push(prep.item);
      }
    }else return json_({ok:false,error:'資料錯誤'});
    if(prep.error) return json_({ok:false,error:prep.error});
    prepared.push({op:op,prep:prep});
  }
  var applied=[];
  try{
    prepared.forEach(function(x){
      if(x.op.action==='remove'){
        deleteItem_(x.op.collection,x.op.id);
        applied.push(x);
        results.push({collection:x.op.collection,id:x.op.id,_v:null});
      }else{
        var v=applySave_(sess,x.op.collection,x.prep.item,x.op.log,x.op._qid,x.prep.old);
        applied.push(x);
        results.push({collection:x.op.collection,id:x.prep.item.id,_v:v});
      }
    });
  }catch(err){
    /* 回復：已寫入的逐筆還原成舊值，新建的刪掉 */
    applied.forEach(function(x){
      var id=x.op.action==='remove'?x.op.id:x.prep.item.id;
      if(x.prep.old) upsert_(x.op.collection,x.prep.old);
      else deleteItem_(x.op.collection,id);
    });
    throw err;
  }
  prepared.forEach(function(x){ if(x.op._qid) markProcessed_(x.op._qid); });
  return json_({ok:true,results:results});
}
function prepareRemove_(sess,col,id,baseV){
  if(sess.role!=='admin') return {error:'只有管理員可刪除'};
  if(COLLECTIONS.indexOf(col)<0||!id) return {error:'資料錯誤'};
  var old=findItem_(col,id);
  if(baseV!=null&&old&&old._v!=null&&Number(baseV)!==Number(old._v))
    return {error:'資料已被其他裝置更新，請重新整理後再操作'};
  return {old:old};
}
function prepareSave_(sess,col,item,baseV,simOrders){
  if(COLLECTIONS.indexOf(col)<0||!item||!item.id) return {error:'資料錯誤'};
  item=JSON.parse(JSON.stringify(item));
  var old=findItem_(col,item.id);
  if(baseV!=null&&old&&old._v!=null&&Number(baseV)!==Number(old._v))
    return {error:'資料已被其他裝置更新，請重新整理後再操作'};
  if(col==='managers'&&sess.role!=='admin'){
    var name=String(item.name||'').trim();
    if(!name) return {error:'幹部姓名不能空白'};
    if(old&&!(old.active===false&&item.active===true&&old.name===name))
      return {error:'只有管理員可修改幹部資料'};
    item=old?Object.assign({},old,{active:true}):{id:item.id,name:name,active:true};
  }else if(ADMIN_COLLECTIONS.indexOf(col)>=0&&sess.role!=='admin'){
    return {error:'只有管理員可修改'};
  }
  if(col==='staff'&&sess.role!=='admin'){
    if(!old) return {error:'只有管理員可新增人員'};
    item={id:old.id,name:old.name,stageName:old.stageName||'',code:old.code||'',phone:old.phone,agencyId:old.agencyId,agent:old.agent,hire:old.hire,note:old.note,active:old.active,demo:old.demo,status:item.status,currentRoomId:item.currentRoomId||''};
  }
  if(col==='orders'&&sess.role!=='admin'){
    if(old&&JSON.stringify(old.cadreBill||null)!==JSON.stringify(item.cadreBill||null))
      return {error:'幹部單只能管理員進後台修改'};
  }
  var err=validateItem_(col,item,old,simOrders);
  if(err) return {error:err};
  return {item:item,old:old};
}
function applySave_(sess,col,item,log,qid,old){
  item._v=(old&&old._v!=null?Number(old._v):0)+1;
  upsert_(col,item);
  if(col==='orders'&&log){
    /* log id 由 _qid 決定，重送同一筆不會多一條紀錄 */
    var lid=qid?('l'+String(qid).replace(/[^A-Za-z0-9_-]/g,'')):('l'+Date.now()+Math.floor(Math.random()*999));
    upsert_('logs',{id:lid,time:new Date().toISOString(),role:sess.role,text:log});
  }
  return item._v;
}
function intAmtOk_(v){ return v==null||v===''||(isFinite(Number(v))&&Number(v)>=0&&Math.floor(Number(v))===Number(v)); }
function validateItem_(col,item,old,simOrders){
  if(col==='products'){
    if(!intAmtOk_(item.price)||!intAmtOk_(item.cost)) return '金額錯誤：菜品價格需為非負整數';
  }
  if(col==='rooms'){
    if(['空包廂','使用中','待結帳','清潔中','維修中'].indexOf(item.status)<0) return '資料錯誤：包廂狀態不正確';
    if(item.num!=null&&(Number(item.num)<101||Number(item.num)>120)) return '資料錯誤：包廂號碼不正確';
  }
  if(col==='staff'){
    if(item.status!=null&&['上班','進包廂','出包廂','外出','回店','下班'].indexOf(item.status)<0) return '資料錯誤：公關狀態不正確';
  }
  if(col==='orders'){
    var st=item.status;
    if(['open','checked','cancelled','settled'].indexOf(st)<0) return '資料錯誤：單據狀態不正確';
    var allowed={
      open:['open','checked','cancelled','settled'],
      checked:['checked'],
      cancelled:['cancelled','open'],
      settled:['settled','open']
    };
    if(old&&allowed[old.status]&&allowed[old.status].indexOf(st)<0)
      return '狀態不允許：此單已'+(old.status==='checked'?'結帳':old.status==='settled'?'消帳':'結束')+'，不能改成目前狀態';
    if(!old&&st!=='open') return '狀態不允許：新單只能是進行中';
    if(item.hold&&st!=='open') return '狀態不允許：只有進行中單可掛單';
    if(item.settlement&&item.settlement.active!==false&&st!=='settled') return '狀態不允許：消帳資料與單據狀態不一致';
    if(!intAmtOk_(item.discount)) return '金額錯誤：折讓需為非負整數';
    var items=item.items||[];
    for(var i=0;i<items.length;i++)
      if(!intAmtOk_(items[i].price)||!intAmtOk_(items[i].qty)) return '金額錯誤：品項價格／數量需為非負整數';
    var segs=item.segments||[];
    for(var j=0;j<segs.length;j++){
      if(!intAmtOk_(segs[j].amount)||!intAmtOk_(segs[j].seg)) return '金額錯誤：公關節數／代支需為非負整數';
      if(segs[j].end&&segs[j].start&&Number(segs[j].end)<Number(segs[j].start)) return '資料錯誤：公關出場時間早於進場時間';
    }
    if(item.payment&&!intAmtOk_(item.payment.received)) return '金額錯誤：實收需為非負整數';
    if(item.settlement&&!intAmtOk_(item.settlement.received)) return '金額錯誤：消帳實收需為非負整數';
    /* 新開單／恢復取消單時，同包廂不能已有另一張進行中單 */
    if(st==='open'&&(!old||old.status==='cancelled')){
      var orders=simOrders||readItems_('orders');
      for(var k=0;k<orders.length;k++){
        var o=orders[k];
        if(o.id!==item.id&&o.status==='open'&&String(o.roomNum)===String(item.roomNum))
          return '重複單：'+item.roomNum+' 已有進行中單，不能再開一張';
      }
    }
  }
  return null;
}
function isProcessed_(qid){
  var rows=sheet_('processed').getDataRange().getValues();
  for(var i=1;i<rows.length;i++) if(String(rows[i][0])===String(qid)) return true;
  return false;
}
function markProcessed_(qid){
  var sh=sheet_('processed');
  sh.appendRow([String(qid),new Date().toISOString()]);
  var n=sh.getLastRow();
  if(n>3001) sh.deleteRows(2,n-3001);
}
/* 看台最小資料（使用者最終定案）：房號、空台/使用中、幹部姓名、開單時間，
   公關姓名/編號/類型/進場時間（所在包廂即此房）。
   不回金額、品項、付款、薪水、電話、經紀、報表、log。 */
function viewerState_(){
  var rooms=readItems_('rooms'),orders=readItems_('orders'),staff=readItems_('staff');
  var staffById={}; staff.forEach(function(x){staffById[x.id]=x;});
  var openByRoom={};
  orders.forEach(function(o){ if(o.status==='open'&&!openByRoom[String(o.roomNum)]) openByRoom[String(o.roomNum)]=o; });
  var out=rooms.slice().sort(function(a,b){return Number(a.num)-Number(b.num)}).map(function(r){
    var o=openByRoom[String(r.num)];
    if(!o) return {num:r.num,status:'空包廂',managerName:'',openedAt:null,staff:[]};
    var list=(o.segments||[]).filter(function(sg){return !sg.end}).map(function(sg){
      var st=sg.staffId?staffById[sg.staffId]:null;
      return {name:(st&&st.stageName&&String(st.stageName).trim())?String(st.stageName).trim():((sg.stageName&&String(sg.stageName).trim())?String(sg.stageName).trim():(sg.name||(st?st.name:''))),code:sg.code||(st?st.code||'':''),type:sg.type||'',start:sg.start||null};
    });
    return {num:r.num,status:'使用中',managerName:o.managerName||'',openedAt:o.openedAt||null,staff:list};
  });
  return {rooms:out};
}
function stateFor_(role,lite){
  if(role==='viewer') return viewerState_();
  var data={};
  if(lite&&role==='admin'){
    /* 第一段：包廂牆必需。訂單只回進行中＋近14天＋掛單，logs 不回；舊單第二段 getFull 補 */
    ['rooms','managers','staff','agencies','products'].forEach(function(c){ data[c]=readItems_(c); });
    var cutoff=Date.now()-14*86400000;
    data.orders=readItems_('orders').filter(function(o){
      if(o.status==='open'||o.hold)return true;
      var t=Number(o.closedAt||o.settledAt||o.openedAt||o.createdAt||0);
      return t>=cutoff;
    });
    data.logs=[];data._lite=true;
    return data;
  }
  COLLECTIONS.forEach(function(c){ data[c]=readItems_(c); });
  if(role!=='admin'){
    data.managers=data.managers.map(function(m){return{id:m.id,name:m.name,active:m.active};});
    data.staff=data.staff.map(function(s){return{id:s.id,name:s.name,stageName:s.stageName||'',code:s.code||'',active:s.active,status:s.status,currentRoomId:s.currentRoomId||''};});
    data.agencies=[];
    data.logs=[];
    data.orders=data.orders.map(function(o){ var c=JSON.parse(JSON.stringify(o)); delete c.edits; delete c.backendNote; return c; });
  }
  return data;
}
function seed_(){
  if(getCfg_('seeded')) return;
  var rooms=[]; for(var n=101;n<=120;n++) rooms.push({id:'r'+n,num:n,status:'空包廂',manual:false});
  rooms.forEach(function(r){upsert_('rooms',r);});
  [{id:'m1',name:'阿明',demo:true,active:true},{id:'m2',name:'阿華',demo:true,active:true}]
    .forEach(function(m){upsert_('managers',m);});
  ['小安','小玲','阿May','小雪','娜娜','小潔'].forEach(function(name,i){
    upsert_('staff',{id:'s'+(i+1),name:name,demo:true,active:true,status:'下班',currentRoomId:''});
  });
  var prods=[['KTV包廂費用',2000,'包廂／費用'],['水',1000,'酒水飲料'],['外買',0,'其他'],['毛豆',200,'小吃餐點'],
    ['去骨雞爪',200,'小吃餐點'],['精緻小點',200,'小吃餐點'],['可樂',50,'酒水飲料'],['小費',1000,'包廂／費用'],
    ['經理檯',2000,'包廂／費用'],['蛋糕',650,'小吃餐點'],['柳橙汁',150,'酒水飲料'],['開瓶費',1000,'包廂／費用'],
    ['香菸',200,'其他'],['香菸',250,'其他'],['蛤蠣湯',200,'小吃餐點'],['豬頭皮',200,'小吃餐點']];
  prods.forEach(function(p,i){upsert_('products',{id:'p'+(i+1),name:p[0],price:p[1],cat:p[2],custom:p[0]==='外買',active:true,cost:''});});
  setCfg_('seeded','1');
}
var _ss=null;function ss_(){ if(!_ss)_ss=SpreadsheetApp.openById(SPREADSHEET_ID); return _ss; }
function sheet_(name){
  var ss=ss_(); var sh=ss.getSheetByName(name);
  if(!sh){ sh=ss.insertSheet(name); sh.appendRow(name==='設定'?['key','value']:name==='sessions'?['token','role','expiry']:name==='processed'?['qid','time']:['id','json']); }
  return sh;
}
function ensureSheets_(){ sheet_('設定'); sheet_('sessions'); sheet_('processed'); COLLECTIONS.forEach(sheet_); }
function ensureInit_(){
  try{
    var props=PropertiesService.getScriptProperties();
    if(props.getProperty('ktvInitV1')==='1')return;
    ensureSheets_(); seed_();
    props.setProperty('ktvInitV1','1');
  }catch(e){ ensureSheets_(); seed_(); }
}
function readItems_(col){
  var rows=sheet_(col).getDataRange().getValues(); var out=[];
  for(var i=1;i<rows.length;i++){ try{ out.push(JSON.parse(rows[i][1])); }catch(e){} }
  return out;
}
function findItem_(col,id){
  var items=readItems_(col);
  for(var i=0;i<items.length;i++) if(items[i].id===id) return items[i];
  return null;
}
function upsert_(col,item){
  var sh=sheet_(col); var rows=sh.getDataRange().getValues();
  for(var i=1;i<rows.length;i++) if(rows[i][0]===item.id){ sh.getRange(i+1,2).setValue(JSON.stringify(item)); return; }
  sh.appendRow([item.id,JSON.stringify(item)]);
}
function deleteItem_(col,id){
  var sh=sheet_(col); var rows=sh.getDataRange().getValues();
  for(var i=1;i<rows.length;i++) if(rows[i][0]===id){ sh.deleteRow(i+1); return; }
}
var _cfgRows=null; /* 設定分頁一次讀、整支請求共用，不再每個值掃一次 */
function cfgRows_(){ if(!_cfgRows)_cfgRows=sheet_('設定').getDataRange().getValues(); return _cfgRows; }
function getCfg_(key){
  var rows=cfgRows_();
  for(var i=1;i<rows.length;i++) if(rows[i][0]===key) return rows[i][1];
  return '';
}
function setCfg_(key,val){
  var sh=sheet_('設定'); var rows=cfgRows_();
  for(var i=1;i<rows.length;i++) if(rows[i][0]===key){ sh.getRange(i+1,2).setValue(val); rows[i][1]=val; return; }
  sh.appendRow([key,val]); rows.push([key,val]);
}
function hash_(salt,pin){
  var bytes=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,salt+':'+pin,Utilities.Charset.UTF_8);
  return bytes.map(function(b){return ('0'+(b&255).toString(16)).slice(-2);}).join('');
}
function setPin_(role,pin){
  var salt=Utilities.getUuid();
  setCfg_(role+'Salt',salt); setCfg_(role+'Hash',hash_(salt,pin));
  setCfg_(role+'Fails','0'); setCfg_(role+'LockUntil','0');
}
function checkPin_(role,pin){
  var salt=getCfg_(role+'Salt'), h=getCfg_(role+'Hash');
  return !!h&&hash_(salt,pin)===h;
}
function addLog_(role,text){
  var item={id:'l'+Date.now()+Math.floor(Math.random()*999999),time:new Date().toISOString(),role:role,text:text};
  sheet_('logs').appendRow([item.id,JSON.stringify(item)]); /* 直接附加，不掃全表找舊 id */
}
function json_(obj){
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
