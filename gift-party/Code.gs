/**
 * ระบบปาร์ตี้ปีใหม่และจับกล่องของขวัญ 3 มิติ — ส่วนหลังบ้าน (Google Apps Script)
 * พัฒนาโดย นางสาวมนัสกานต์ ภูมิศักดิ์ศิริกุล พยาบาลวิชาชีพชำนาญการ โรงพยาบาลบุรีรัมย์
 * วิธีติดตั้ง: เปิด Google Sheet ใหม่ > ส่วนขยาย > Apps Script > วางไฟล์นี้ทั้งหมด
 *   1) เลือกฟังก์ชัน setup แล้วกดเรียกใช้ (อนุญาตสิทธิ์ครั้งแรก)
 *   2) ทำให้ใช้งานได้ > การทำให้ใช้งานได้รายการใหม่ > เว็บแอป > ดำเนินการในฐานะ: ฉัน / ผู้มีสิทธิ์เข้าถึง: ทุกคน
 *   3) คัดลอกลิงก์ที่ลงท้ายด้วย /exec ไปวางในหน้าเว็บ
 */
var SP='ผู้ร่วมงาน',SB='กล่องของขวัญ',SC='ตั้งค่า';
var HP=['รหัส','เวลา','ชื่อ','หน่วยงาน','ตัวละคร','นำกล่องหมายเลข','ได้กล่องหมายเลข','ได้ของขวัญจาก','รหัสเครื่อง (ห้ามแก้)','สถานะ','ลำดับลงทะเบียน'];
var HB=['หมายเลขกล่อง','รหัสเจ้าของ','ชื่อเจ้าของ','หน่วยงาน','ตัวละคร','รายละเอียดของขวัญ','รหัสผู้ได้รับ','ชื่อผู้ได้รับ','ลำดับที่เปิด'];
/* รหัส Google Sheet ที่เก็บข้อมูล (เว้นว่าง = ใช้ชีตที่ผูกกับสคริปต์นี้) */
var SHEET_ID='';
function ss_(){return SHEET_ID?SpreadsheetApp.openById(SHEET_ID):SpreadsheetApp.getActiveSpreadsheet()}
function onOpen(){SpreadsheetApp.getUi().createMenu('🎁 ปาร์ตี้ปีใหม่').addItem('ติดตั้งระบบ / ดู PIN','setup').addSeparator().addItem('เรียกคนต่อไปมาจับ','menuNext').addItem('อ่านข้อมูลใหม่หลังแก้ในชีต','refresh').addToUi()}
function sheet_(n,h){var s=ss_().getSheetByName(n);if(!s){s=ss_().insertSheet(n);s.getRange(1,1,1,h.length).setValues([h]).setFontWeight('bold').setBackground('#ff4d6d').setFontColor('#ffffff');s.setFrozenRows(1)}return s}
function setup(){sheet_(SP,HP).getRange(1,1,1,HP.length).setValues([HP]);sheet_(SB,HB).getRange(1,1,1,HB.length).setValues([HB]);var c=ss_().getSheetByName(SC);
  if(!c){c=ss_().insertSheet(SC);c.getRange(1,1,2,2).setValues([['รายการ','ค่า'],['PIN แอดมิน (แก้ได้)',String(Math.floor(100000+Math.random()*900000))]]);c.getRange(1,1,1,2).setFontWeight('bold').setBackground('#ffc532')}
  refresh();try{SpreadsheetApp.getUi().alert('พร้อมใช้งาน\nPIN แอดมิน: '+pin_())}catch(e){Logger.log('PIN แอดมิน: '+pin_())}}
function pin_(){var c=ss_().getSheetByName(SC);return c?String(c.getRange(2,2).getValue()).trim():''}
function refresh(){lock_(function(){var db=read_();cBump(db);put_(db);PropertiesService.getScriptProperties().setProperty('ctl',JSON.stringify({v:db.v,ctl:db.ctl}))})}
function menuNext(){menu_({a:'call'})}
function menu_(a){var r=write_(function(db){return coreAdmin(db,a)});if(!r.ok)SpreadsheetApp.getUi().alert(r.err)}
function lock_(f){var l=LockService.getScriptLock();l.waitLock(25000);try{return f()}finally{l.releaseLock()}}
function cache_(){return CacheService.getScriptCache()}
function rows_(n,h){var s=sheet_(n,h),r=s.getLastRow();return r<2?[]:s.getRange(2,1,r-1,h.length).getValues()}
function read_(){var db=coreNew(),j=PropertiesService.getScriptProperties().getProperty('ctl');if(j){j=JSON.parse(j);db.ctl=j.ctl;db.v=j.v}
  db.P=rows_(SP,HP).filter(function(r){return r[0]}).map(function(r){return{i:String(r[0]),t:+new Date(r[1])||0,n:cClean(r[2],24),w:cClean(r[3],28),c:(+r[4]||1)-1,tk:String(r[8]),z:r[9]==='พัก'?1:0,r:+r[10]||0}});
  db.B=rows_(SB,HB).filter(function(r){return r[0]}).map(function(r){return{k:+r[0],o:String(r[1]),on:cClean(r[2],24),ow:cClean(r[3],28),oc:(+r[4]||0)-1,d:cClean(r[5],60),by:String(r[6]),t:+r[8]||0}});db.P.forEach(function(p,i){if(!p.r)p.r=i+1});return db}
function load_(){var g=cache_().getAll(['P','B','C']);if(g.P&&g.B&&g.C){var c=JSON.parse(g.C);return{v:c.v,ctl:c.ctl,P:JSON.parse(g.P),B:JSON.parse(g.B)}}return read_()}
function put_(db){var tk={};db.P.forEach(function(p){tk[p.i]=p.tk});cache_().putAll({P:JSON.stringify(db.P),B:JSON.stringify(db.B),C:JSON.stringify({v:db.v,ctl:db.ctl}),pub:JSON.stringify(corePub(db)),v:String(db.v),tk:JSON.stringify(tk)},21600)}
/* รูปฉากมุมถ่ายรูป แบ่งเก็บเป็นช่องในแท็บ รูปมุมถ่ายรูป (อย่าแก้ด้วยมือ) */
var SI='รูปมุมถ่ายรูป',HI=['ข้อมูลรูป (ระบบใช้ อย่าแก้)'];
function putImg_(u){var s=sheet_(SI,HI),r=s.getLastRow(),o=[],k=['img_n'],i;if(r>1)s.getRange(2,1,r-1,1).clearContent();for(i=0;i<u.length;i+=45000)o.push(['x'+u.slice(i,i+45000)]);if(o.length)s.getRange(2,1,o.length,1).setValues(o);for(i=0;i<20;i++)k.push('img_'+i);cache_().removeAll(k)}
function img_(){var c=cache_(),n=c.get('img_n'),i,u='';if(n){for(i=0;i<+n;i++){var q=c.get('img_'+i);if(q===null||q===undefined){u=null;break}u+=q.slice(1)}if(u!==null)return u}var R=rows_(SI,HI).map(function(r){return String(r[0])}).filter(String);for(i=0;i<R.length;i++)c.put('img_'+i,R[i],21600);c.put('img_n',String(R.length),21600);return R.map(function(x){return x.slice(1)}).join('')}
/* ก่อนเริ่มรอบใหม่ เก็บรายชื่อและผลของรอบเดิมไว้ในแท็บ ประวัติรอบก่อน */
var SH='ประวัติรอบก่อน',HH=['รอบที่','เวลาที่ล้าง','ชื่อ','หน่วยงาน','นำกล่องหมายเลข','ได้กล่องหมายเลข','ได้ของขวัญจาก','ของขวัญที่ได้'];
function hist_(db){if(!db.P.length)return;var s=sheet_(SH,HH),n=(db.ctl.rd||{n:1}).n,t=new Date(),R=db.P.map(function(p){var g=cGot(db,p.i);return[n,t,p.n,p.w,cMine(db,p.i)||'',g?g.k:'',g?g.on:'',g?g.d:'']});s.getRange(Math.max(2,s.getLastRow()+1),1,R.length,HH.length).setValues(R)}
function prow_(db,p){var g=cGot(db,p.i);return[p.i,new Date(p.t),p.n,p.w,p.c+1,cMine(db,p.i)||'',g?g.k:'',g?g.on:'',p.tk,p.z?'พัก':'',p.r||'']}
function brow_(db,b){var p=b.by&&cP(db,b.by);return[b.k,b.o,b.on,b.ow,b.oc+1,b.d,b.by,p?p.n:'',b.t||'']}
/* บันทึกเฉพาะแถวที่เปลี่ยน */
function sync_(n,h,a,b){var s=sheet_(n,h),w=h.length,J=JSON.stringify,i;if(a.length>b.length||a.some(function(r,i){return b[i]&&r[0]!==b[i][0]})){if(s.getLastRow()>1)s.getRange(2,1,s.getLastRow()-1,w).clearContent();if(b.length)s.getRange(2,1,b.length,w).setValues(b);return}
  var ch=[];for(i=0;i<b.length;i++)if(!a[i]||J(a[i])!==J(b[i]))ch.push(i);if(!ch.length)return;if(ch.length>4){var f=ch[0],z=ch[ch.length-1];s.getRange(f+2,1,z-f+1,w).setValues(b.slice(f,z+1))}else ch.forEach(function(i){s.getRange(i+2,1,1,w).setValues([b[i]])})}
function write_(f){return lock_(function(){var db=load_(),v=db.v,ap=db.P.map(function(p){return prow_(db,p)}),ab=db.B.map(function(b){return brow_(db,b)});var r=f(db);
  if(r.ok&&(db.v!==v||db.keep)){delete db.keep;sync_(SB,HB,ab,db.B.map(function(b){return brow_(db,b)}));sync_(SP,HP,ap,db.P.map(function(p){return prow_(db,p)}));PropertiesService.getScriptProperties().setProperty('ctl',JSON.stringify({v:db.v,ctl:db.ctl}));SpreadsheetApp.flush();put_(db)}return r})}
function out_(o){return ContentService.createTextOutput(typeof o==='string'?o:JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON)}
function doGet(e){return handle_(e.parameter||{})}
function doPost(e){var a;try{a=JSON.parse(e.postData.contents)}catch(x){return out_(cErr('ข้อมูลไม่ถูกต้อง'))}return handle_(a)}
function handle_(a){try{var c=cache_();
  if(a.a==='poll'){var gk='g_'+String(a.id||'').replace(/\W/g,''),g=c.getAll(['pub','v','tk','hny',gk]);if(!g.pub||!g.v||!g.tk){lock_(function(){put_(read_())});g=c.getAll(['pub','v','tk','hny',gk])}
    var tk=JSON.parse(g.tk),gone=false;if(a.id){if(tk[a.id]!==a.tk)gone=tk[a.id]===undefined?1:2;else if(a.m){var od=c.get('a_'+a.id),to=/^([a-z]\d?):(p\d+)$/.exec(String(a.e||''));if(to&&tk[to[2]]&&(!od||String(JSON.parse(od).s).split('_')[1]!==String(a.s).split('_')[1])){var L=JSON.parse(c.get('g_'+to[2])||'[]');L.push({f:a.id,e:to[1],s:Date.now()});c.put('g_'+to[2],JSON.stringify(L.slice(-12)),90)}c.put('a_'+a.id,JSON.stringify({x:+a.x||0,z:+a.z||0,m:String(a.m).slice(0,8),e:String(a.e||'').slice(0,12),s:String(a.s||'').slice(0,16),w:Math.max(0,Math.min(9999,+a.w||0))}),120)}}
    var acts='',hn=+g.hny||0;if(a.live){var ids=Object.keys(tk).map(function(i){return'a_'+i}),r=ids.length?c.getAll(ids):{};acts=',"A":{'+Object.keys(r).map(function(k){return JSON.stringify(k.slice(2))+':'+r[k]}).join(',')+'}';
      /* นับคำอวยพร สวัสดีปีใหม่ 2027 ของทุกคน (เก็บค่ามากสุดต่อคน จึงไม่ต้องล็อก) */
      var hw=JSON.parse(c.get('hw')||'{}'),ch=0;Object.keys(r).forEach(function(k){var w=+JSON.parse(r[k]).w||0,i=k.slice(2);if(w>(hw[i]||0)){hw[i]=w;ch=1}});if(ch){hn=0;Object.keys(hw).forEach(function(i){hn+=hw[i]});c.put('hw',JSON.stringify(hw),21600);c.put('hny',String(hn),21600)}}
    return out_('{"ok":true,"v":'+g.v+(gone?',"gone":'+gone:'')+(g[gk]&&!gone?',"G":'+g[gk]:'')+(String(a.v)===g.v?'':',"st":'+g.pub)+',"H":'+hn+acts+'}')}
  if(a.a==='img')return out_({ok:true,u:img_()});
  if(a.a==='ping')return out_({ok:true,app:'giftparty'});
  if(a.adm){var ck=String(a.pin||'').trim(),P=c.get('pin');if(!P){P=pin_();if(P)c.put('pin',P,60)}if(!P||ck!==P){Utilities.sleep(1200);return out_({ok:false,err:'PIN ไม่ถูกต้อง',pin:1})}
    if(a.a==='list')return out_(coreAdmin(load_(),a));if(a.a==='login')return out_({ok:true});if(a.a==='bg'){var u=String(a.u||'');if(u&&(u.length>700000||!/^data:image\/(jpeg|png|webp);base64,[A-Za-z0-9+\/=]+$/.test(u)))return out_(cErr('รูปนี้ใช้ไม่ได้ เลือกไฟล์ JPG หรือ PNG'));lock_(function(){putImg_(u)});return out_(write_(function(db){return coreAdmin(db,{a:'bg',on:!!u})}))}
    if(a.a==='resetall')c.removeAll(['hw','hny']);return out_(write_(function(db){if(a.a==='resetall')hist_(db);return coreAdmin(db,a)}))}
  return out_(write_(function(db){return coreUser(db,a)}))}catch(x){return out_(cErr('ระบบกำลังยุ่ง ลองอีกครั้ง ('+x.message+')'))}}

/* ===== กติกากลางของระบบ (ใช้ชุดเดียวกันทั้งโหมดทดลองและ Google Sheet) ===== */
var CHARS=90, MAXP=116;
function coreNew(){return{v:1,ctl:{title:'ICWN ปาร์ตี้ปีใหม่ 2570',reg:true,call:[],chain:true,next:'',skip:[],seq:1,fx:null,say:null,mus:null,yt:null,ytq:[]},P:[],B:[]}}
function cClean(s,n){return String(s==null?'':s).replace(/[\u0000-\u001f<>]/g,' ').replace(/^[\s=+\-@]+/,'').replace(/\s+/g,' ').trim().slice(0,n)}
function cErr(m){return{ok:false,err:m}}
function cP(db,id){for(var i=0;i<db.P.length;i++)if(db.P[i].i===id)return db.P[i];return null}
function cB(db,k){for(var i=0;i<db.B.length;i++)if(db.B[i].k===+k)return db.B[i];return null}
function cGot(db,id){for(var i=0;i<db.B.length;i++)if(db.B[i].by===id)return db.B[i];return null}
function cMine(db,id){for(var i=0;i<db.B.length;i++)if(db.B[i].o===id)return db.B[i].k;return 0}
/* เลขที่ว่างลงเพราะแอดมินนำคนออก ให้คนที่ลงใหม่ได้ก่อน */
function cFree(db,k){var c=db.ctl;c.fr=(c.fr||[]).filter(function(x){return x!==k});c.fr.push(k)}
function cNum(db){var u={},f=[],i,top=90;db.B.forEach(function(b){u[b.k]=1});var fr=(db.ctl.fr||[]).filter(function(k){return!u[k]});if(fr.length){db.ctl.fr=fr.slice(1);return fr[0]}while(true){for(i=1;i<=top;i++)if(!u[i])f.push(i);if(f.length||top>=MAXP)break;top=MAXP}return f.length?f[Math.floor(Math.random()*f.length)]:0}
function cBump(db){var k=db.ctl.pk;if(k){var b=cB(db,k.k);if(!b||b.by||db.ctl.call.indexOf(k.i)<0)db.ctl.pk=null}db.v++;return db}
function cAddBox(db,o,on,ow,oc,d){var k=cNum(db);if(!k)return 0;db.B.push({k:k,o:o,on:on,ow:ow,oc:oc,d:d,by:'',t:0});return k}
function cChar(db,want){var u={},i,f=[];db.P.forEach(function(p){u[p.c]=1});want=parseInt(want,10);if(want>=0&&want<CHARS)return want;for(i=0;i<CHARS;i++)if(!u[i])f.push(i);return f.length?f[Math.floor(Math.random()*f.length)]:Math.floor(Math.random()*CHARS)}
/* ไม่มีมือถือ: แอดมินเพิ่มให้ (adm) หรือออกจากระบบแล้ว (out+รหัสเครื่องเดิม) */
/* แต่ละรอบใช้คิวอาร์ของรอบนั้น คิวอาร์เก่าลงทะเบียนไม่ได้ */
function cOldQR(db,a){var r=db.ctl.rd;return r&&String(a.r||'')!==r.c?{ok:false,old:1,err:'คิวอาร์นี้เป็นของรอบก่อน สแกนคิวอาร์ใหม่ที่จอฉาย'}:null}
function cOff(p){return/^(adm|out)/.test(p.tk||'')}
/* มือถือ 1 เครื่อง ลงได้ 1 คน: หาคนที่เครื่องนี้เคยลงไว้ */
function cDev(db,tk,ex){tk=String(tk||'');if(tk.length<8)return null;for(var i=0;i<db.P.length;i++){var p=db.P[i];if(p.i!==ex&&(p.tk===tk||p.tk==='out'+tk))return p}return null}
function cOne(db,p){var t=cTell(db,p),b=db.B.filter(function(x){return x.o===p.i&&x.by})[0];t.lock=cGot(db,p.i)||b?1:0;return{ok:false,err:'มือถือเครื่องนี้ลงทะเบียนไว้แล้วในชื่อ '+p.n+' มือถือ 1 เครื่องลงได้ 1 คน',dev:t}}
function cDel(db,id){var c=db.ctl;db.B.forEach(function(b){if(b.o===id)cFree(db,b.k)});db.B.forEach(function(b){if(b.by===id){b.by='';b.t=0}});db.B=db.B.filter(function(b){return b.o!==id});db.P=db.P.filter(function(x){return x.i!==id});c.call=c.call.filter(function(x){return x!==id});if(c.next===id)c.next=''}
function cNorm(s){return String(s||'').replace(/[\s.\-_()]/g,'').toLowerCase()}
/* หาคนที่ลงไว้แล้ว: ชื่อเดียวกัน และหน่วยงานเดียวกัน (หรือฝั่งใดฝั่งหนึ่งไม่ได้ใส่) */
function cDup(db,n,w){n=cNorm(cClean(n,24));w=cNorm(cClean(w,28));if(!n)return null;var h=db.P.filter(function(p){var q=cNorm(p.w);return cNorm(p.n)===n&&(!w||!q||w===q)});return h.filter(function(p){return cNorm(p.w)===w})[0]||h[0]||null}
function cTell(db,p){var k=cMine(db,p.i),b=k&&cB(db,k);return{id:p.i,n:p.n,w:p.w,c:p.c,r:p.r||0,mine:k,d:b?b.d:''}}
function cAddP(db,a){var n=cClean(a.n,24),w=cClean(a.w,28);if(!n)return cErr('กรุณาใส่ชื่อ');if(db.P.length>=MAXP)return cErr('ผู้ร่วมงานเต็มแล้ว');
  var c=cChar(db,a.c);
  var id='p'+(db.ctl.seq++),p={i:id,tk:String(a.tk||'').replace(/\W/g,'').slice(0,40),n:n,w:w,c:c,t:Date.now(),r:0};db.ctl.rn=Math.max(db.ctl.rn||0,db.P.reduce(function(m,x){return Math.max(m,x.r||0)},0))+1;p.r=db.ctl.rn;db.P.push(p);var k=0;
  if(a.g)k=cAddBox(db,id,n,w,c,cClean(a.d,60));return{ok:true,id:id,mine:k,c:c,r:p.r,n:n,w:w,d:k?cClean(a.d,60):'',p:p}}
/* กล่องที่คนนี้มีสิทธิ์ได้: ไม่ใช่ของตัวเอง และไม่ทำให้คนสุดท้ายเหลือแต่ของตัวเอง */
function cPool(db,p){var L=db.B.filter(function(b){return!b.by}),w=db.P.filter(function(x){return x.i!==p.i&&!cGot(db,x.i)}),F=L.filter(function(b){return b.o!==p.i});
  if(w.length===1&&L.length===2){var G=F.filter(function(b){var o=L[0]===b?L[1]:L[0];return!(o.o===w[0].i&&o.o!==p.i)});if(G.length)F=G}return F}
/* สุ่มกล่องให้คนที่ถึงตา ระบบเป็นคนเลือก ทุกจอเห็นหมายเลขเดียวกัน แต่ยังไม่บอกว่าเป็นของใคร */
function cDraw(db,p){var c=db.ctl;if(cGot(db,p.i))return cErr('ได้ของขวัญแล้ว');if(c.pause)return cErr('พักเกมอยู่ รอสักครู่นะ');if(c.call.indexOf(p.i)<0)return cErr('ยังไม่ถึงตา รอพิธีกรเรียกชื่อก่อนนะ');
  if(c.pk&&c.pk.i===p.i&&cB(db,c.pk.k)&&!cB(db,c.pk.k).by)return{ok:true,pk:c.pk};var F=cPool(db,p);if(!F.length)return cErr(db.B.some(function(b){return!b.by})?'เหลือแค่กล่องของตัวเอง ให้แอดมินเพิ่มกล่องหรือคืนกล่องของคนอื่นก่อน':'ไม่มีกล่องเหลือแล้ว');
  c.pk={i:p.i,k:F[Math.floor(Math.random()*F.length)].k,s:c.seq++};cBump(db);return{ok:true,pk:c.pk}}
/* เปิดกล่องที่สุ่มได้เท่านั้น ถ้ายังไม่สุ่ม ระบบสุ่มให้ก่อน */
function cOpenPk(db,p){if(cGot(db,p.i))return cPick(db,p,0);var k=db.ctl.pk&&db.ctl.pk.i===p.i?db.ctl.pk.k:0,b=k&&cB(db,k);if(!b||b.by){var F=cPool(db,p);k=F.length?F[Math.floor(Math.random()*F.length)].k:(db.B.filter(function(x){return!x.by})[0]||{}).k}return k?cPick(db,p,k):cErr('ไม่มีกล่องเหลือแล้ว')}
function cPick(db,p,k){var g=cGot(db,p.i);if(g)return{ok:true,box:cOpen(g)};var b=cB(db,k);if(!b)return cErr('ไม่พบกล่องหมายเลขนี้');if(b.by)return cErr('กล่องนี้เพิ่งมีคนเปิดไป เลือกกล่องอื่นได้เลย');
  var left=db.B.filter(function(x){return!x.by});
  if(b.o===p.i)return cErr(left.length>1?'กล่องนี้เป็นของขวัญที่คุณนำมาเอง เลือกกล่องอื่นนะ':'เหลือแค่กล่องของตัวเอง ให้แอดมินเพิ่มกล่องหรือคืนกล่องของคนอื่นก่อน');
  /* กันคนสุดท้ายเหลือแต่กล่องของตัวเอง */
  var wait=db.P.filter(function(x){return x.i!==p.i&&!cGot(db,x.i)});
  if(wait.length===1&&left.length===2){var o=left[0]===b?left[1]:left[0];if(o.o===wait[0].i&&b.o!==p.i&&o.o!==p.i)return cErr('กล่องนี้ต้องเก็บไว้ให้คนสุดท้าย ลองเปิดอีกกล่องนะ')}
  b.by=p.i;b.t=++db.ctl.seq;db.ctl.call=[];db.ctl.next=b.o||'';db.ctl.skip=(db.ctl.skip||[]).filter(function(x){return x!==p.i});if(db.ctl.auto!==false)cNext(db);cBump(db);return{ok:true,box:cOpen(b)}}
function cOpen(b){return{k:b.k,by:b.by,t:b.t,o:b.o,on:b.on,ow:b.ow,oc:b.oc,d:b.d}}
/* ข้อมูลที่ทุกเครื่องเห็น: กล่องที่ยังไม่เปิดจะไม่บอกเจ้าของ */
function corePub(db){return{v:db.v,ctl:db.ctl,P:db.P.map(function(p){var o={i:p.i,n:p.n,w:p.w,c:p.c,r:p.r};if(p.z)o.z=1;if(cOff(p))o.m=1;return o}),B:db.B.map(function(b){return b.by?cOpen(b):{k:b.k}})}}
function coreUser(db,a){var p,b,r;switch(a.a){
  case'reg':if(cOldQR(db,a))return cOldQR(db,a);var dv=cDev(db,a.tk);if(dv){if(cNorm(dv.n)!==cNorm(cClean(a.n,24)))return cOne(db,dv);if(dv.tk!==a.tk){dv.tk=a.tk;cBump(db)}var o=cTell(db,dv);o.ok=true;o.again=1;return o}
    if(!db.ctl.reg)return cErr('ปิดรับลงทะเบียนแล้ว ติดต่อทีมงานได้เลย');if(String(a.tk||'').length<8)return cErr('ข้อมูลไม่ครบ ลองใหม่อีกครั้ง');var du=cDup(db,a.n,a.w);if(du&&!a.force)return{ok:false,err:'ชื่อนี้ลงทะเบียนไว้แล้ว',dup:cTell(db,du)};if(du){var q=2,bn=cClean(a.n,20);while(cDup(db,bn+' '+q,a.w))q++;a.n=bn+' '+q}
    r=cAddP(db,a);if(r.ok){delete r.p;cBump(db)}return r;
  case'find':p=cDup(db,a.n,a.w);return p?{ok:true,dup:cTell(db,p)}:cErr('ไม่พบชื่อนี้ ตรวจตัวสะกดหรือหน่วยงานอีกครั้ง');
  case'rejoin':b=cB(db,a.k);p=b&&cP(db,b.o);if(!p||p.n.replace(/\s/g,'').toLowerCase()!==cClean(a.n,24).replace(/\s/g,'').toLowerCase())return cErr('ชื่อกับหมายเลขกล่องไม่ตรงกัน');
    if(String(a.tk||'').length<8)return cErr('ข้อมูลไม่ครบ');var d1=cDev(db,a.tk,p.i);if(d1)return cOne(db,d1);p.tk=a.tk;cBump(db);r=cTell(db,p);r.ok=true;return r;
  case'claim':if(cOldQR(db,a))return cOldQR(db,a);p=cDup(db,a.n,a.w);if(!p||p.i!==a.id)return cErr('ไม่พบข้อมูลเดิม ลองใหม่อีกครั้ง');if(String(a.tk||'').length<8)return cErr('ข้อมูลไม่ครบ');var d1=cDev(db,a.tk,p.i);if(d1)return cOne(db,d1);p.tk=a.tk;cBump(db);r=cTell(db,p);r.ok=true;return r;
  /* ออกจากระบบ: ชื่อและกล่องยังอยู่ในงาน แอดมินจับแทนได้ / del = ยกเลิกชื่อเดิมเพื่อลงใหม่ */
  case'leave':p=cP(db,a.id);var t0=String(a.tk||'');if(!p||t0.length<8||(p.tk!==t0&&p.tk!=='out'+t0))return cErr('ไม่พบข้อมูลของคุณ');
    if(a.del){if(!db.ctl.reg)return cErr('ปิดรับลงทะเบียนแล้ว ยกเลิกชื่อเดิมไม่ได้');if(cOne(db,p).dev.lock)return cErr('ชื่อนี้แลกของขวัญไปแล้ว ยกเลิกเองไม่ได้ ติดต่อแอดมิน');if(db.ctl.call.indexOf(p.i)>=0)return cErr('ชื่อนี้กำลังถึงตาจับ ติดต่อแอดมิน');cDel(db,p.i)}else{p.tk='out'+t0;p.z=0}cBump(db);return{ok:true};
  case'away':p=cP(db,a.id);if(!p||p.tk!==a.tk)return cErr('ไม่พบข้อมูลของคุณ ลองลงทะเบียนใหม่');if(!!p.z!==!!a.on){p.z=a.on?1:0;cBump(db)}return{ok:true};
  case'pick':p=cP(db,a.id);if(!p||p.tk!==a.tk)return cErr('ไม่พบข้อมูลของคุณ ลองลงทะเบียนใหม่');if(cGot(db,p.i))return cPick(db,p,0);
    if(db.ctl.pause)return cErr('แอดมินพักเกมอยู่ รอสักครู่นะ');if(db.ctl.call.indexOf(p.i)<0)return cErr('ยังไม่ถึงตาคุณ รอพิธีกรเรียกชื่อก่อนนะ');return cOpenPk(db,p);
  case'draw':p=cP(db,a.id);if(!p||p.tk!==a.tk)return cErr('ไม่พบข้อมูลของคุณ ลองลงทะเบียนใหม่');return cDraw(db,p)}
  return cErr('ไม่รู้จักคำสั่ง')}
function cYt(s){s=String(s||'').trim();var m=/^[\w-]{11}$/.exec(s);if(m)return m[0];m=/(?:youtu\.be\/|youtube(?:-nocookie)?\.com\/(?:watch\?(?:[^#\s]*&)?v=|shorts\/|live\/|embed\/))([\w-]{11})(?![\w-])/.exec(s);return m?m[1]:''}
function cWait(db){return db.P.filter(function(p){return!cGot(db,p.i)})}
/* คนต่อไป: เจ้าของของขวัญที่เพิ่งถูกจับ ถ้าจับไปแล้วหรือพักอยู่ สุ่มจากคนที่ยังไม่ได้ วนจนครบ */
function cNext(db){var c=db.ctl,w=cWait(db);c.call=[];if(!w.length||!db.B.some(function(b){return!b.by}))return;
  var p=c.chain!==false&&c.next?w.filter(function(x){return x.i===c.next&&!x.z})[0]:null;
  if(!p){var sk=c.skip||[],f=w.filter(function(x){return sk.indexOf(x.i)<0&&!x.z});if(!f.length){c.skip=[];f=w.filter(function(x){return!x.z});if(!f.length)f=w}p=f[Math.floor(Math.random()*f.length)]}c.call=[p.i]}
function coreAdmin(db,a){var c=db.ctl,p,b,i,r;switch(a.a){
  case'login':return{ok:true};
  case'list':return{ok:true,ver:10,P:db.P.map(function(p){var g=cGot(db,p.i);return{i:p.i,n:p.n,w:p.w,c:p.c,z:p.z?1:0,o:cOff(p)?1:0,r:p.r||0,m:cMine(db,p.i),g:g?g.k:0}}),B:db.B.map(function(b){return{k:b.k,o:b.o,on:b.on,ow:b.ow,d:b.d,by:b.by}})};
  case'reg':c.reg=!!a.on;break;
  case'title':c.title=cClean(a.x,40)||c.title;break;
  case'pause':c.pause=!!a.on;break;
  case'chain':c.chain=!!a.on;break;
  /* จับทีละคน: เจ้าของกล่องที่เพิ่งเปิดได้จับต่อ ถ้าจับไปแล้วหรือไม่มี ให้สุ่ม */
  case'call':if(c.pause)return cErr('พักเกมอยู่ กดเล่นต่อก่อน');if(c.call.length)return cErr('รอคนที่ถูกเรียกจับกล่องก่อน หรือกดข้าม');if(!cWait(db).length)return cErr('ทุกคนได้ของขวัญครบแล้ว');if(!db.B.some(function(b){return!b.by}))return cErr('ไม่มีกล่องเหลือแล้ว');cNext(db);break;
  case'auto':c.auto=!!a.on;break;
  case'callid':p=cP(db,a.id);if(!p)return cErr('ไม่พบรายชื่อ');if(cGot(db,p.i))return cErr('คนนี้ได้ของขวัญแล้ว');if(c.call.length&&c.call[0]!==p.i)return cErr('รอคนที่ถูกเรียกจับกล่องก่อน หรือกดข้าม');c.call=[p.i];break;
  case'uncall':if(c.call.length){c.skip=(c.skip||[]).concat(c.call);c.next='';c.call=[]}break;
  case'pickfor':p=cP(db,a.id);if(!p)return cErr('ไม่พบรายชื่อ');return cOpenPk(db,p);
  case'drawfor':p=cP(db,a.id);if(!p)return cErr('ไม่พบรายชื่อ');return cDraw(db,p);
  case'undo':b=cB(db,a.k);if(!b||!b.by)return cErr('กล่องนี้ยังไม่ได้เปิด');b.by='';b.t=0;break;
  case'addp':p=cDup(db,a.n,a.w);if(p&&!a.force)return{ok:false,err:'ชื่อนี้ลงทะเบียนไว้แล้ว',dup:cTell(db,p)};a.tk='adm'+Math.random().toString(36).slice(2,14);r=cAddP(db,a);if(!r.ok)return r;delete r.p;cBump(db);return r;
  case'outp':p=cP(db,a.id);if(!p)return cErr('ไม่พบรายชื่อ');if(!cOff(p))p.tk='out'+p.tk;p.z=0;break;
  /* นำออกจากงานทันที ทั้งคนและเลขกล่อง แม้จับไปแล้ว: คนที่ได้กล่องของเขาจะกลับไปรอจับใหม่ */
  case'kick':var ks=[],rd=[],wc=c.call[0]||'';(a.ids||[]).slice(0,MAXP).forEach(function(id){var q=cP(db,id);if(!q)return;db.B.forEach(function(b){if(b.o===id){ks.push(b.k);if(b.by)rd.push(b.by)}});cDel(db,id)});if(wc&&!c.call.length&&!c.pause&&c.auto!==false)cNext(db);cBump(db);
    return{ok:true,ks:ks,again:rd.map(function(i){var q=cP(db,i);return q?q.n:''}).filter(String)};
  case'delp':p=cP(db,a.id);if(!p)return cErr('ไม่พบรายชื่อ');if(db.B.some(function(b){return b.o===a.id&&b.by}))return cErr('ของขวัญของคนนี้มีคนเปิดไปแล้ว ลบไม่ได้');
    cDel(db,a.id);break;
  case'addbox':if(!cClean(a.n,24))return cErr('ใส่ชื่อผู้ให้ของขวัญ');i=cAddBox(db,'',cClean(a.n,24),cClean(a.w,28),-1,cClean(a.d,60));if(!i)return cErr('กล่องเต็มแล้ว');cBump(db);return{ok:true,mine:i};
  case'delbox':b=cB(db,a.k);if(!b||b.by)return cErr('ลบกล่องนี้ไม่ได้');cFree(db,b.k);db.B=db.B.filter(function(x){return x!==b});break;
  case'fx':c.fx={s:c.seq++,x:String(a.x).slice(0,12)};break;
  /* รูปฉากมุมถ่ายรูป: เก็บเฉพาะหมายเลขรุ่น ตัวรูปอยู่คนละที่ */
  case'bg':c.bg=a.on?{s:c.seq++}:null;break;
  case'cam':c.cam={s:c.seq++,x:String(a.x).slice(0,12)};break;
  /* หลอดแก้วคำอวยพร: เป้าหมายต่อรอบ และจุดเริ่มนับ */
  case'goal':c.wg=Math.max(3,Math.min(999,+a.x||40));c.wb=Math.max(0,+a.b||0);break;
  case'say':c.say={s:c.seq++,x:cClean(a.x,90)};break;
  case'ytadd':var yi=cYt(a.x);if(!yi)return cErr('ลิงก์ YouTube ไม่ถูกต้อง');c.ytq=c.ytq||[];if(!c.ytq.some(function(q){return q.id===yi})){if(c.ytq.length>=25)return cErr('คิวเพลงเต็มแล้ว ลบบางเพลงก่อน');c.ytq.push({id:yi,n:cClean(a.n,50)||'เพลง YouTube '+(c.ytq.length+1)})}if(a.play)c.yt={s:c.seq++,x:'play:'+yi,t:Date.now()};break;
  case'ytplay':if(!cYt(a.id))return cErr('ไม่พบเพลง');c.yt={s:c.seq++,x:'play:'+cYt(a.id),t:Date.now()};break;
  case'ytcmd':c.yt={s:c.seq++,x:a.x==='next'?'next':'stop'};break;
  case'ytdel':c.ytq=(c.ytq||[]).filter(function(q){return q.id!==a.id});break;
  case'ytname':(c.ytq||[]).forEach(function(q){if(q.id===a.id)q.n=cClean(a.n,50)||q.n});break;
  case'mus':c.mus={s:c.seq++,x:String(a.x).slice(0,8)};break;
  case'seed':var N=['ฟ้า','มายด์','ปุ้ย','แบงค์','แก้ม','บาส','เฟิร์น','วิน','พลอย','นัท','มิ้นท์','ภูมิ','ไอซ์','เจมส์','แพรว','บีม','ตะวัน','ใบบัว','ข้าวฟ่าง','ต้นข้าว','น้ำหวาน','กานต์','โอ๊ต','แนน','จูน','ฝน','หนิง','ตาล','กิ๊ฟ','อ้อม','เมย์','นุ่น','ปอ','แอน','เจี๊ยบ','ส้ม','หญิง','ก้อย','ต่าย','แพท'],U=['ICU','ER','OR','NICU','อายุรกรรม','ศัลยกรรม','กุมารเวช','สูติกรรม','ออร์โธฯ','หอพิเศษ'],D=['ผ้าห่มนุ่ม','แก้วเก็บความเย็น','ตุ๊กตา','ชุดกาแฟ','ร่มพับ','กระเป๋าผ้า','หมอนรองคอ','ขนมกล่องโต','เทียนหอม','โคมไฟ'];
    var n0=db.P.length;for(i=0;i<(+a.n||80)&&db.P.length<MAXP;i++){var q=n0+i;cAddP(db,{n:a.demo?(q<40?'น้อง':q<80?'พี่':'ป้า')+N[q%40]:'(ทดสอบ) '+N[q%40]+(q>=40?' '+(1+q/40|0):''),w:U[q%10],g:1,d:D[q*7%10],tk:'seed'+Math.random().toString(36).slice(2),c:-1})}break;
  case'unseed':var T={};db.P.forEach(function(p){if(p.tk.indexOf('seed')===0)T[p.i]=1});db.B.forEach(function(b){if(T[b.by]){b.by='';b.t=0}});db.B=db.B.filter(function(b){return!T[b.o]});db.P=db.P.filter(function(p){return!T[p.i]});c.call=c.call.filter(function(x){return!T[x]});break;
  case'resetpick':db.B.forEach(function(b){b.by='';b.t=0});c.call=[];c.next='';c.skip=[];break;
  case'resetall':var ti=c.title,sq=c.seq,v=db.v;var z=coreNew();z.ctl.title=ti;z.ctl.chain=c.chain!==false;z.ctl.auto=c.auto!==false;z.ctl.ytq=c.ytq||[];z.ctl.wg=c.wg||40;z.ctl.bg=c.bg||null;z.ctl.seq=sq+1;var od=c.rd||{n:1,c:''},cd;do{cd=Math.random().toString(36).slice(2,8)}while(cd.length<6||cd===od.c);z.ctl.rd={n:od.n+1,c:cd};z.v=v+1;db.ctl=z.ctl;db.P=[];db.B=[];db.v=z.v;return{ok:true,rd:z.ctl.rd};
  default:return cErr('ไม่รู้จักคำสั่ง')}
  cBump(db);return{ok:true}}
