// CHW/CHP Reporting – Google Apps Script backend. Xogta waxay ku kaydsan tahay Google Sheet ku jira Drive-ka akoonkaaga.
const H={Users:['username','name','phone','role','area','salt','hash','active'],Members:['id','name','phone','area','st'],
Reports:['id','date','week','by','area','job','houses','ref','why','plan','status','c','owner','photo'],Challenges:['t','who','deadline','st','id','by','date','owner'],Audit:['who','action','date']};
const AREAS=['Ubax','Waaberi','Horseed','Amaano','Oktoober','Luuliyo'];
let _s;
const SESS=21600; // session = 6 saacadood (ugu badnaan ee CacheService)
const WR={saveReport:1,review:1,saveChallenge:1,saveMember:1,addUser:1,resetPw:1,toggleUser:1};
function doGet(){return HtmlService.createHtmlOutputFromFile('Index').setTitle('CHW/CHP Warbixin')
 .addMetaTag('viewport','width=device-width, initial-scale=1, viewport-fit=cover').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)}
function hx(pw,salt){return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,salt+':'+pw).map(b=>(b<0?b+256:b).toString(16).padStart(2,'0')).join('')}
// ===== DATABASE (Google Sheet ka hayadda) =====
// Dooro MID ka mid ah (ama dhammaantood waa banaan yihiin = waxaa la abuuraa Drive-ka akoonka la deployed-gareeyey):
const DB_ID='';       // ID-ga Google Sheet ka hore ee hayadda (ka dhex qaado URL-ka: /d/XXXX/edit). Haddii la geliyo, waa la isticmaalayaa.
const FOLDER_ID='';   // ID-ga folder-ka Drive-ka hayadda ee Sheet-ka cusub loo dhigayo (ikhtiyaari)
const SHARE_WITH='';  // Email-yada hayadda ee Editor loo yeelayo, lagu kala saaray koma (ikhtiyaari)
function ss(){if(_s)return _s;const P=PropertiesService.getScriptProperties(),id=DB_ID||P.getProperty('DBID');
 if(id){_s=SpreadsheetApp.openById(id)}
 else{const s=SpreadsheetApp.create('CHW-CHP Database');_s=s;P.setProperty('DBID',s.getId());
  if(FOLDER_ID){const f=DriveApp.getFileById(s.getId());DriveApp.getFolderById(FOLDER_ID).addFile(f);DriveApp.getRootFolder().removeFile(f)}
  const em=SHARE_WITH.split(',').map(x=>x.trim()).filter(Boolean);if(em.length)s.addEditors(em)}
 const k='INIT2_'+_s.getId();if(!P.getProperty(k)){init(_s);P.setProperty(k,'1')}
 return _s}
function init(s){const f=s.getSheets();
 Object.keys(H).forEach(n=>{let sh=s.getSheetByName(n);
  if(!sh)sh=(n==='Users'&&f.length===1&&f[0].getLastRow()===0)?f[0].setName(n):s.insertSheet(n);
  if(sh.getLastRow()===0)sh.getRange(1,1,1,H[n].length).setValues([H[n]])});
 fixCh(s);fixRep(s);
 if(s.getSheetByName('Users').getLastRow()<2){const salt=Utilities.getUuid();put('Users',{username:'admin',name:'Maamulaha Nidaamka',phone:'',role:'admin',area:'Dhammaan',salt:salt,hash:hx('Admin@123',salt),active:'1'})}}
// Hal mar ku orod (Run > setup) si database-ka loo abuuro; URL-ka ayaa Logs ka muuqanaya.
function setup(){const s=ss();Logger.log(s.getUrl());return s.getUrl()}
function fixCh(s){const sh=s.getSheetByName('Challenges'),h=H.Challenges;
 if(sh.getRange(1,1,1,h.length).getValues()[0].join()===h.join())return;
 sh.getRange(1,1,1,h.length).setValues([h]);const n=sh.getLastRow()-1;
 if(n>0){const ids=[];for(let i=0;i<n;i++)ids.push(['C-'+String(i+1).padStart(3,'0')]);sh.getRange(2,5,n,1).setNumberFormat('@').setValues(ids)}}
// Ku dar column-ka 'photo' Reports-ka hore ee jira (haddii uusan jirin)
function fixRep(s){const sh=s.getSheetByName('Reports'),h=H.Reports,c=h.indexOf('photo')+1;
 if(sh.getRange(1,c).getValue()!=='photo')sh.getRange(1,c).setValue('photo')}
// ===== SAWIRADA (PNG) – waxay ku kaydsan yihiin folder gaar ah oo Drive-ka ah =====
function photoFolder(){const P=PropertiesService.getScriptProperties(),id=P.getProperty('PHOTOFOLDER');
 if(id){try{return DriveApp.getFolderById(id)}catch(e){}}
 const f=DriveApp.createFolder('CHW-CHP Photos');
 if(FOLDER_ID){try{DriveApp.getFolderById(FOLDER_ID).addFolder(f);DriveApp.getRootFolder().removeFolder(f)}catch(e){}}
 P.setProperty('PHOTOFOLDER',f.getId());return f}
function savePhoto(id,data){const pre='data:image/png;base64,',d=String(data||'');
 if(d.indexOf(pre)!==0)throw new Error('Sawirku waa inuu ahaadaa PNG.');
 const b=Utilities.base64Decode(d.slice(pre.length));
 if(b.length>6*1024*1024)throw new Error('Sawirku aad buu u weyn yahay (ugu badnaan 6MB).');
 if(!(b[0]===-119&&b[1]===80&&b[2]===78&&b[3]===71))throw new Error('Faylku PNG sax ah ma aha.');
 return photoFolder().createFile(Utilities.newBlob(b,'image/png',id+'.png')).getId()}
function rows(n){const v=ss().getSheetByName(n).getDataRange().getValues(),h=v.shift();return v.map(r=>{const o={};h.forEach((k,i)=>o[k]=String(r[i]));return o})}
function put(n,o,key){const s=ss().getSheetByName(n),h=H[n],line=h.map(k=>String(o[k]==null?'':o[k])),lr=s.getLastRow();let r=0;
 if(key&&lr>1){const v=s.getRange(2,h.indexOf(key)+1,lr-1,1).getValues();for(let i=0;i<v.length;i++)if(String(v[i][0])===String(o[key])){r=i+2;break}}
 r=r||s.getLastRow()+1;s.getRange(r,1,1,h.length).setNumberFormat('@').setValues([line])}
function lastRows(n,k){const sh=ss().getSheetByName(n),lr=sh.getLastRow(),h=H[n];if(lr<2)return[];const st=Math.max(2,lr-k+1),v=sh.getRange(st,1,lr-st+1,h.length).getValues();
 return v.reverse().map(r=>{const o={};h.forEach((c,i)=>o[c]=String(r[i]));return o})}
function aud(me,t){put('Audit',{who:me.name,action:t,date:new Date().toISOString().slice(0,16).replace('T',' ')})}
function api(tok,a,p){try{
 if(a==='login')return login(p||{});
 const c=CacheService.getScriptCache(),raw=c.get('s_'+tok);if(!raw)return{ok:false,error:'EXPIRED'};
 c.put('s_'+tok,raw,SESS);const me=JSON.parse(raw);
 if(!WR[a])return act(me,a,p||{});
 const L=LockService.getScriptLock();L.waitLock(20000);
 try{const r=act(me,a,p||{});if(r&&r.ok)r.fresh=act(me,'load',{});return r}finally{L.releaseLock()}
}catch(e){return{ok:false,error:String(e.message||e)}}}
function login(p){const c=CacheService.getScriptCache(),u=String(p.u||'').trim().toLowerCase().slice(0,30),pw=String(p.p||''),fk='f_'+u;
 if(!u||!pw)return{ok:false,error:'Gali username (ama telefoon) iyo password.'};
 const f=+c.get(fk)||0;if(f>=10)return{ok:false,error:'Isku-day badan. Sug 5 daqiiqo ama la xiriir Admin.'};
 const us=rows('Users'),dg=v=>String(v||'').replace(/\D/g,''),ud=dg(u);
 let x=us.find(r=>r.username===u);
 if(!x&&ud.length>=7){const m=us.filter(r=>dg(r.phone).length>=7&&dg(r.phone).slice(-9)===ud.slice(-9));if(m.length===1)x=m[0]}
 if(!x||(hx(pw,x.salt)!==x.hash&&hx(pw.trim(),x.salt)!==x.hash)){c.put(fk,String(f+1),300);return{ok:false,error:'Username/telefoon ama password waa khalad.'}}
 if(x.active!=='1')return{ok:false,error:'Akoonkan waa la joojiyey. La xiriir Admin.'};
 c.remove(fk);const t=Utilities.getUuid(),me={username:x.username,name:x.name,role:x.role,area:x.area};
 c.put('s_'+t,JSON.stringify(me),SESS);const fresh=act(me,'load',{});aud(me,'Galay nidaamka');return{ok:true,token:t,user:me,fresh:fresh}}
function act(me,a,p){const R=me.role,fail=e=>({ok:false,error:e}),int=x=>x!==''&&x!=null&&Number.isInteger(+x)&&+x>=0,ph=x=>/^\+?\d{7,15}$/.test(String(x||'').replace(/\s/g,''));
 if(a==='load'){const rs=rows('Reports').filter(r=>R!=='staff'||r.owner===me.username).map(r=>Object.assign(r,{week:+r.week,houses:+r.houses,ref:+r.ref,own:1,photo:r.photo?1:0}));
  const o={ok:true,MEM:rows('Members'),R:rs,CH:rows('Challenges').map(c=>({id:c.id,t:c.t,who:c.who,deadline:c.deadline,st:c.st,by:c.by,date:c.date,owner:c.owner}))};
  if(R==='admin'){o.USERS=rows('Users').map(u=>({username:u.username,name:u.name,phone:u.phone,role:u.role,area:u.area,active:u.active==='1'}));
   o.LOG=lastRows('Audit',100).map(l=>[l.who,l.action,l.date])}
  return o}
 if(a==='saveReport'){const adm=R==='admin';
  if(R!=='staff'&&!adm)return fail('Staff ama Admin keliya ayaa warbixin gudbin kara.');
  const all=rows('Reports'),old=p.id&&all.find(r=>r.id===p.id);
  if(adm&&!old)return fail('Admin wuxuu wax ka beddeli karaa warbixin jirta oo keliya.');
  if(old&&!adm&&(old.owner!==me.username||old.status==='Approved'))return fail('Warbixintan lama beddeli karo.');
  let st=adm?old.status:(p.status==='Submitted'?'Submitted':'Draft');
  if(old&&!adm&&['Submitted','Reviewed'].includes(old.status))st='Submitted';
  if(st!=='Draft'){if(!p.date||!p.by||!p.job||AREAS.indexOf(p.area)<0)return fail('Fields-ka khasabka ah waa maqan yihiin.');
   if(!int(p.week)||+p.week<1||+p.week>53||!int(p.houses)||!int(p.ref))return fail('Tirooyinku waa inay noqdaan lambar sax ah oo aan tabanayn.');
   if(+p.ref>0&&!String(p.why||'').trim())return fail('Qor sababta loo gudbiyey dadka.');if(!String(p.plan||'').trim())return fail('Qor qorshaha toddobaadka xiga.');
   if(!String(p.photoData||'')&&!(old&&old.photo))return fail('Sawir PNG ah waa shardi (soo geli sawirka caddaynta).')}
  const owner=old?old.owner:me.username;
  if(p.date&&p.by){const yr=String(p.date).slice(0,4),wk=String(+p.week);
   const d=all.find(r=>(!old||r.id!==old.id)&&r.owner===owner&&r.by===p.by&&(r.date===p.date||(+p.week>0&&r.week===wk&&String(r.date).slice(0,4)===yr)));
   if(d)return fail('Xogtan horey ayaa loo diray ('+d.id+'): taariikh/asbuuc isku mid ah oo isla qofkan ah. Ma gelin kartid mar labaad. Haddii ay khalad ku jiro, fur '+d.id+' oo "Wax ka beddel" riix.')}
  const id=old?old.id:'R-'+(101+all.length);
  const hasNew=!!String(p.photoData||'');let photo=old?old.photo:'';if(hasNew)photo=savePhoto(id,p.photoData);
  put('Reports',{id:id,date:p.date,week:p.week,by:p.by,area:p.area,job:p.job,houses:p.houses,ref:p.ref,why:p.why,plan:p.plan,status:st,c:adm?old.c:'',owner:owner,photo:photo},'id');
  if(hasNew&&old&&old.photo){try{DriveApp.getFileById(old.photo).setTrashed(true)}catch(e){}}
  aud(me,adm?'Admin wax ka beddelay '+id:(st==='Draft'?'Kaydiyey Draft ':(old?'Dib u gudbiyey ':'Gudbiyey '))+id);return{ok:true,id:id}}
 if(a==='review'){if(R!=='sup'&&R!=='admin')return fail('Supervisor ama Admin keliya ayaa dib u eegi kara.');
  const r=rows('Reports').find(x=>x.id===p.id),okS=R==='admin'?['Submitted','Reviewed']:['Submitted'];
  if(!r||okS.indexOf(r.status)<0)return fail('Warbixintan lama dib-u-eegi karo.');
  if(p.status==='Returned'&&!String(p.c||'').trim())return fail('Sabab ayaa loo baahan yahay.');
  if(p.status==='Returned'){r.status='Returned';r.c=String(p.c).trim()}else{r.status=R==='admin'?'Approved':'Reviewed';r.c=''}
  put('Reports',r,'id');aud(me,(r.status==='Approved'?'Admin ansixiyey (official) ':r.status==='Reviewed'?'Supervisor dib u eegay ':'Soo celiyey ')+r.id);return{ok:true}}
 if(a==='saveChallenge'){const t=String(p.t||'').trim(),who=String(p.who||'').trim(),stv=['Furan','La socdo','Dib u dhacay','La xaliyey'].indexOf(p.st)<0?'Furan':p.st;
  if(!t||!who)return fail('Qor caqabadda iyo mas\u2019uulka.');
  const all=rows('Challenges'),old=p.id&&all.find(c=>c.id===p.id);
  if(p.id&&!old)return fail('Caqabaddan lama helin.');
  if(old&&R==='staff'&&old.owner!==me.username)return fail('Caqabaddan lama beddeli karo.');
  if(all.some(c=>(!old||c.id!==old.id)&&c.t.trim().toLowerCase()===t.toLowerCase()&&c.st!=='La xaliyey'))return fail('Caqabaddan horey ayaa loo qoray.');
  const id=old?old.id:'C-'+String(all.length+1).padStart(3,'0');
  put('Challenges',{t:t,who:who,deadline:String(p.deadline||'').trim(),st:stv,id:id,by:old?old.by:me.name,date:old?old.date:new Date().toISOString().slice(0,10),owner:old?old.owner:me.username},'id');
  aud(me,(old?'Wax ka beddelay caqabad ':'Ku daray caqabad ')+id);return{ok:true}}
 if(a==='photo'){const r=rows('Reports').find(x=>x.id===p.id);if(!r||!r.photo)return fail('Sawir ma jiro.');
  if(R==='staff'&&r.owner!==me.username)return fail('Ogolaansho ma lihid.');
  return{ok:true,data:'data:image/png;base64,'+Utilities.base64Encode(DriveApp.getFileById(r.photo).getBlob().getBytes())}}
 if(R==='staff')return fail('Ogolaansho ma lihid.');
 if(a==='saveMember'){if(R==='sup'&&false)return fail('');
  if(!String(p.name||'').trim()||!ph(p.phone)||AREAS.indexOf(p.area)<0)return fail('Magaca, telefoonka sax ah iyo xaafadda waa khasab.');
  const id=p.id||'CHP-'+String(rows('Members').length+1).padStart(3,'0');
  put('Members',{id:id,name:p.name.trim(),phone:p.phone.trim(),area:p.area,st:p.st==='Joogsaday'?'Joogsaday':'Firfircoon'},'id');aud(me,(p.id?'Wax ka beddelay ':'Ku daray xubin ')+id);return{ok:true}}
 if(R!=='admin')return fail('Admin keliya.');
 const us=rows('Users');
 if(a==='addUser'){const un=String(p.username||'').trim().toLowerCase();
  if(!String(p.name||'').trim()||!ph(p.phone)||!/^[a-z0-9._]{3,20}$/.test(un)||['staff','sup','admin'].indexOf(p.role)<0)return fail('Xogta user-ka way khaldan tahay.');
  if(String(p.pw||'').length<6)return fail('Password-ku waa inuu ahaadaa ugu yaraan 6 xaraf.');
  if(us.some(u=>u.username===un))return fail('Username-kan horey ayaa loo isticmaalay.');
  const salt=Utilities.getUuid();put('Users',{username:un,name:p.name.trim(),phone:p.phone.trim(),role:p.role,area:p.area,salt:salt,hash:hx(p.pw,salt),active:'1'},'username');aud(me,'Abuuray user '+un);return{ok:true}}
 const u=us.find(x=>x.username===p.username);if(!u)return fail('User lama helin.');
 if(a==='resetPw'){if(String(p.pw||'').length<6)return fail('Password-ku waa inuu ahaadaa ugu yaraan 6 xaraf.');
  u.salt=Utilities.getUuid();u.hash=hx(p.pw,u.salt);put('Users',u,'username');aud(me,'Beddelay password '+u.username);return{ok:true}}
 if(a==='toggleUser'){if(u.username===me.username)return fail('Naftaada ma joojin kartid.');
  u.active=u.active==='1'?'0':'1';put('Users',u,'username');aud(me,(u.active==='1'?'Furay ':'Joojiyey ')+u.username);return{ok:true}}
 return fail('Ficil aan la aqoonin.')}
