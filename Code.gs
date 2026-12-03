/** ABPS / E-KYC mobile web app V3.1 (login fixed)
 * Self-registration: verified email OTP once, then email + password login.
 * User can edit ONLY reason fields; status fields are read-only from All Mix.
 * Deploy: Execute as ME. Keep the spreadsheet private.
 */
const CFG = {
  DATA_SHEET: 'All Mix', ACCESS_SHEET: 'UserAccess', LOG_SHEET: 'ActivityLog', INDEX_SHEET: 'GPIndex',
  PAGE_SIZE: 40, OTP_TTL: 300, SESSION_TTL: 21600, MAX_USERS_PER_GP: 2,
  USER_EDITABLE_COLS: [12,13,14],
  EKYC_REASONS: ['मयत','कायम स्थलांतर','तात्पुरते स्थलांतर','दोन जॉबकार्ड धारक','बँक KYC','डोळे स्कॅन होत नाहीत','अद्याप बाकी','इतर कारण'],
  ABPS_REASONS: ['मयत','कायम स्थलांतर','तात्पुरते स्थलांतर','दोन जॉब कार्ड धारक','आधार अपडेट नाही','बँक KYC','अद्याप बाकी','इतर कारण']
};
const ACCESS_HEADERS = ['Email','GramPanchayat','Role','Active','Mobile (optional)','RegisteredAt','EmailVerifiedAt','PasswordSalt','PasswordHash'];
const LOG_HEADERS = ['Timestamp','Email','Role','GramPanchayat','Job Card No.','Changed fields','Old values','New values','Worker name','Row'];
const SHERA_SHEET = 'ShereCategories';
const INDEX_HEADERS = ['GramPanchayat','StartRow','EndRow','RowCount'];
function doGet(){return HtmlService.createHtmlOutputFromFile('Index').setTitle('ABPS / E-KYC — ग्रामपंचायत अपडेट').addMetaTag('viewport','width=device-width, initial-scale=1').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);}
/** Script Property INSTALL_URL (GitHub Pages ची install-पृष्ठाची लिंक). थेट Apps Script लिंक उघडल्यास अॅपमध्ये "इंस्टॉल करा" सूचना दाखवण्यासाठी. */
function getPublicConfig(){return {installUrl:String(props_().getProperty('INSTALL_URL')||'').trim()};}
function ss_(){return SpreadsheetApp.getActiveSpreadsheet();}
function props_(){return PropertiesService.getScriptProperties();}
function cache_(){return CacheService.getScriptCache();}
function adminEmails_(){return (props_().getProperty('ADMIN_EMAILS')||'').split(',').map(x=>x.trim().toLowerCase()).filter(Boolean);}
function norm_(s){return String(s||'').normalize('NFKC').trim().replace(/\.(xlsx|xls|csv)$/i,'').replace(/[.\s_-]+$/g,'').replace(/\s+/g,' ').toUpperCase();}
function randomToken_(){return Utilities.base64EncodeWebSafe(Utilities.getUuid()+Utilities.getUuid()+Utilities.getUuid()).replace(/=+$/,'');}
function salt_(){return randomToken_().slice(0,32);}
function hashPassword_(password,salt){let v=salt+'|'+String(password);for(let i=0;i<1200;i++)v=Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,v+'|'+salt));return v;}
function emailKey_(email){return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,email)).replace(/=+$/,'').slice(0,32);}
const TZ = 'Asia/Kolkata';
const EMAIL_RE = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
function nowText_(){return Utilities.formatDate(new Date(),TZ,'yyyy-MM-dd HH:mm:ss');}
function normEmail_(e){return String(e||'').trim().toLowerCase();}
// Sheets treats strings starting with = + - as formulas. Always write login data as plain TEXT.
function putText_(sh,row,col,rows){const r=sh.getRange(row,col,rows.length,rows[0].length);r.setNumberFormat('@');r.setValues(rows);}
function genOtp_(){const b=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,Utilities.getUuid()+'|'+Utilities.getUuid()+'|'+Date.now());const n=(((b[0]&255)<<24)|((b[1]&255)<<16)|((b[2]&255)<<8)|(b[3]&255))>>>0;return String(100000+(n%900000));}
function ensureSheet_(ss,name,headers){let sh=ss.getSheetByName(name);if(!sh)sh=ss.insertSheet(name);if(sh.getLastRow()===0){sh.getRange(1,1,1,headers.length).setValues([headers]);return sh;}let old=sh.getRange(1,1,1,Math.max(sh.getLastColumn(),headers.length)).getDisplayValues()[0];headers.forEach((h,i)=>{if(!old[i])sh.getRange(1,i+1).setValue(h);});return sh;}
function ownerOnly_(){const act=String(Session.getActiveUser().getEmail()||'').toLowerCase(),own=String(Session.getEffectiveUser().getEmail()||'').toLowerCase();if(!act||act!==own)throw new Error('हे फंक्शन फक्त Apps Script editor मधून मालकानेच चालवावे.');}
function setup(){
 ownerOnly_();
 const ss=ss_(),data=ss.getSheetByName(CFG.DATA_SHEET);if(!data)throw new Error('All Mix शीट सापडली नाही.');
 [CFG.ACCESS_SHEET,CFG.LOG_SHEET,CFG.INDEX_SHEET].forEach((n,i)=>{const h=[ACCESS_HEADERS,LOG_HEADERS,INDEX_HEADERS][i],sh=ensureSheet_(ss,n,h);sh.setFrozenRows(1);sh.getRange(1,1,1,h.length).setFontWeight('bold');});
 const acc=ss.getSheetByName(CFG.ACCESS_SHEET);acc.getRange(1,1,acc.getMaxRows(),ACCESS_HEADERS.length).setNumberFormat('@');
 ensureSheraSheet_();
 rebuildGpIndex_();
 return 'Setup पूर्ण. Script Properties मध्ये ADMIN_EMAILS आणि ADMIN_PIN सेट करा. GPIndex व ShereCategories तयार झाले.';
}
function rebuildGpIndex_(){
 const sh=ss_().getSheetByName(CFG.DATA_SHEET),last=sh.getLastRow(),idx=ss_().getSheetByName(CFG.INDEX_SHEET);if(!idx)throw new Error('setup प्रथम Run करा.');
 idx.clearContents();idx.getRange(1,1,1,INDEX_HEADERS.length).setValues([INDEX_HEADERS]);
 if(last<2)return;
 const gps=sh.getRange(2,1,last-1,1).getDisplayValues(),map=new Map();
 gps.forEach((a,i)=>{const raw=String(a[0]||'').trim();if(!raw)return;const k=norm_(raw);if(!map.has(k))map.set(k,{gp:raw,start:i+2,end:i+2,count:0});const x=map.get(k);x.end=i+2;x.count++;});
 const rows=[...map.values()].sort((a,b)=>a.gp.localeCompare(b.gp)).map(x=>[x.gp,x.start,x.end,x.count]);
 if(rows.length)idx.getRange(2,1,rows.length,4).setValues(rows);
}
function getGpBounds_(gp){const sh=ss_().getSheetByName(CFG.INDEX_SHEET);if(!sh)throw new Error('setup प्रथम Run करा.');if(sh.getLastRow()<2){rebuildGpIndex_();if(sh.getLastRow()<2)return null;}const vals=sh.getRange(2,1,sh.getLastRow()-1,4).getValues(),key=norm_(gp);for(const r of vals)if(norm_(r[0])===key)return {gp:r[0],start:Number(r[1]),end:Number(r[2]),count:Number(r[3])};return null;}
function userForEmail_(email){const sh=ss_().getSheetByName(CFG.ACCESS_SHEET);if(!sh)return null;const last=sh.getLastRow();if(last<2)return null;const vals=sh.getRange(2,1,last-1,9).getValues();for(let i=0;i<vals.length;i++)if(String(vals[i][0]||'').trim().toLowerCase()===email)return {row:i+2,email,gp:String(vals[i][1]||'').trim(),role:String(vals[i][2]||'USER').toUpperCase(),active:String(vals[i][3]||'YES').toUpperCase()==='YES',salt:String(vals[i][7]||''),hash:String(vals[i][8]||'')};return null;}
function session_(token){token=String(token||'');if(token.length<30)throw new Error('Session संपली आहे. पुन्हा Login करा.');const raw=cache_().get('abps_s_'+token);if(!raw)throw new Error('Session संपली आहे. पुन्हा Login करा.');const s=JSON.parse(raw);if(!s.email||!s.verified)throw new Error('प्रवेश अमान्य आहे.');return s;}
function makeSession_(email){const token=randomToken_();cache_().put('abps_s_'+token,JSON.stringify({email,verified:true}),CFG.SESSION_TTL);return token;}
function auth_(token){const s=session_(token),admin=adminEmails_().includes(s.email);if(admin)return {email:s.email,admin:true,gp:'*'};const u=userForEmail_(s.email);if(!u||!u.active)throw new Error('या ई-मेलचा प्रवेश बंद आहे.');return {email:s.email,admin:false,gp:u.gp};}
function requestOtp(email){
 email=normEmail_(email);
 if(!EMAIL_RE.test(email))throw new Error('योग्य ई-मेल पत्ता टाका.');
 const key=emailKey_(email),th='abps_otpth_'+key;
 if(cache_().get(th))throw new Error('OTP नुकताच पाठवला आहे. 60 सेकंदांनी पुन्हा प्रयत्न करा.');
 const u=userForEmail_(email);if(u&&!u.active)throw new Error('या ई-मेलचा प्रवेश बंद आहे. Admin शी संपर्क साधा.');
 if(MailApp.getRemainingDailyQuota()<1)throw new Error('आजची ई-मेल पाठवण्याची मर्यादा संपली आहे. उद्या प्रयत्न करा किंवा Admin शी संपर्क साधा.');
 const otp=genOtp_(),salt=randomToken_(),digest=Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,email+'|'+otp+'|'+salt));
 try{MailApp.sendEmail({to:email,subject:'ABPS / E-KYC ई-मेल पडताळणी OTP',body:'तुमचा OTP: '+otp+'\nहा OTP 5 मिनिटांसाठी वैध आहे. कोणाशीही शेअर करू नका.'});}
 catch(e){throw new Error('OTP ई-मेल पाठवता आला नाही. Admin ने Apps Script मध्ये ई-मेल परवानगी (Authorize) तपासावी.');}
 cache_().put('abps_otp_'+key,JSON.stringify({digest,salt,attempts:0}),CFG.OTP_TTL);cache_().put(th,'1',60);
 return {ok:true,message:'6 अंकी OTP ई-मेलवर पाठवला आहे. Inbox / Spam तपासा.'};
}
function verifyOtp(email,otp){
 email=normEmail_(email);otp=String(otp||'').replace(/\s+/g,'');
 if(!/^\d{6}$/.test(otp))throw new Error('6 अंकी OTP टाका.');
 const key=emailKey_(email),ck='abps_otp_'+key,raw=cache_().get(ck);
 if(!raw)throw new Error('OTP कालबाह्य झाला आहे. नवीन OTP मागवा.');
 const rec=JSON.parse(raw);rec.attempts=(rec.attempts||0)+1;
 const digest=Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,email+'|'+otp+'|'+rec.salt));
 if(digest!==rec.digest){if(rec.attempts>=5){cache_().remove(ck);throw new Error('OTP चुकीचा आहे. प्रयत्न संपले, नवीन OTP मागवा.');}cache_().put(ck,JSON.stringify(rec),CFG.OTP_TTL);throw new Error('OTP चुकीचा आहे. ('+(5-rec.attempts)+' प्रयत्न बाकी)');}
 cache_().remove(ck);
 const u=userForEmail_(email);if(u&&!u.active)throw new Error('या ई-मेलचा प्रवेश बंद आहे.');
 const admin=adminEmails_().includes(email),token=makeSession_(email);
 return {ok:true,token,email,admin,registered:!!u||admin,gp:u?u.gp:(admin?'*':''),message:'ई-मेल पडताळणी यशस्वी.'};
}
function publicRegistrationInfo(token){const s=session_(token);if(adminEmails_().includes(s.email))return {gramPanchayats:[]};if(userForEmail_(s.email))throw new Error('या ई-मेलची नोंदणी आधीच आहे. पासवर्ड Login वापरा.');const idx=ss_().getSheetByName(CFG.INDEX_SHEET);if(!idx||idx.getLastRow()<2)rebuildGpIndex_();const sh=ss_().getSheetByName(CFG.INDEX_SHEET),gps=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,1).getDisplayValues().flat():[];return {gramPanchayats:gps.sort()};}
function completeRegistration(token,gp,mobile,password){
 const s=session_(token);if(adminEmails_().includes(s.email))return {ok:true,admin:true};
 gp=String(gp||'').trim();mobile=String(mobile||'').trim();password=String(password||'');
 if(password.length<8)throw new Error('पासवर्ड किमान 8 अक्षरांचा असावा.');
 if(mobile&&!/^[+0-9()\- ]{8,18}$/.test(mobile))throw new Error('मोबाईल क्रमांक योग्य स्वरूपात टाका.');
 const lock=LockService.getScriptLock();lock.waitLock(20000);
 try{
  if(userForEmail_(s.email))throw new Error('या ई-मेलची नोंदणी आधीच झाली आहे.');
  const bounds=getGpBounds_(gp);if(!bounds)throw new Error('ग्रामपंचायत यादीत सापडली नाही.');
  const access=ss_().getSheetByName(CFG.ACCESS_SHEET),last=access.getLastRow(),vals=last>1?access.getRange(2,1,last-1,9).getValues():[];
  let count=0;for(const r of vals)if(norm_(r[1])===norm_(bounds.gp)&&String(r[3]||'YES').toUpperCase()==='YES')count++;
  if(count>=CFG.MAX_USERS_PER_GP)throw new Error('या ग्रामपंचायतीचे दोन्ही User स्लॉट भरले आहेत. Admin शी संपर्क साधा.');
  const salt=salt_(),t=nowText_();
  putText_(access,last+1,1,[[s.email,bounds.gp,'USER','YES',mobile,t,t,salt,hashPassword_(password,salt)]]);
  return {ok:true,gp:bounds.gp,message:'नोंदणी यशस्वी! आता पुढील वेळी ई-मेल व पासवर्डने Login करा.'};
 }finally{lock.releaseLock();}
}
function loginWithPassword(email,password){
 email=normEmail_(email);password=String(password||'');
 if(!EMAIL_RE.test(email))throw new Error('योग्य ई-मेल पत्ता टाका.');
 if(!password)throw new Error('पासवर्ड टाका.');
 if(adminEmails_().includes(email))throw new Error('Admin ने ई-मेल OTP द्वारे प्रवेश करावा.');
 const key='abps_pwfail_'+emailKey_(email),fails=Number(cache_().get(key)||0);
 if(fails>=8)throw new Error('अनेक चुकीचे प्रयत्न झाले. 15 मिनिटांनी पुन्हा प्रयत्न करा किंवा OTP ने पासवर्ड बदला.');
 const u=userForEmail_(email);
 if(!u||!u.active)throw new Error('नोंदणी केलेला सक्रिय User सापडला नाही. नवीन नोंदणीसाठी OTP वापरा.');
 if(!u.salt||!u.hash||/^#/.test(u.salt)||/^#/.test(u.hash))throw new Error('या खात्याचा पासवर्ड तयार नाही / खराब झाला आहे. "नवीन नोंदणी / पासवर्ड विसरलात?" वापरून OTP ने नवीन पासवर्ड बनवा.');
 if(hashPassword_(password,u.salt)!==u.hash){cache_().put(key,String(fails+1),900);throw new Error('ई-मेल किंवा पासवर्ड चुकीचा आहे.');}
 cache_().remove(key);
 return {ok:true,token:makeSession_(email),email,gp:u.gp,admin:false};
}
function resetPassword(token,newPassword){
 const s=session_(token);
 if(adminEmails_().includes(s.email))throw new Error('Admin खात्यासाठी पासवर्ड नाही; ई-मेल OTP वापरा.');
 newPassword=String(newPassword||'');if(newPassword.length<8)throw new Error('पासवर्ड किमान 8 अक्षरांचा असावा.');
 const u=userForEmail_(s.email);if(!u||!u.active)throw new Error('सक्रिय User नोंद सापडली नाही.');
 const salt=salt_(),sh=ss_().getSheetByName(CFG.ACCESS_SHEET);
 putText_(sh,u.row,8,[[salt,hashPassword_(newPassword,salt)]]);
 cache_().remove('abps_pwfail_'+emailKey_(s.email));
 return {ok:true,token:makeSession_(s.email),message:'नवीन पासवर्ड सेट झाला. आता पासवर्डने Login करू शकता.'};
}
function logout(token){if(token)cache_().remove('abps_s_'+String(token));return {ok:true};}
function bootstrap(token){const u=auth_(token);return {email:u.email,admin:u.admin,gp:u.gp,pageSize:CFG.PAGE_SIZE};}
function searchWorkers(token,q,page){
 const u=auth_(token);q=String(q||'').trim().toLowerCase();
 const empty={items:[],total:0,page:1,pages:0,jobs:{}};
 if(q.length<2)return empty;
 const sh=ss_().getSheetByName(CFG.DATA_SHEET);let start=2,end=sh.getLastRow();
 if(!u.admin){const b=getGpBounds_(u.gp);if(!b)return empty;start=b.start;end=b.end;}
 if(end<start)return empty;
 const vals=sh.getRange(start,1,end-start+1,14).getDisplayValues(),out=[];
 for(let i=0;i<vals.length;i++){const r=vals[i];if(!r[0]||(!u.admin&&norm_(r[0])!==norm_(u.gp)))continue;
  if([r[2],r[3],r[4]].some(x=>String(x).toLowerCase().includes(q)))out.push({row:start+i,gp:r[0],job:r[2],applicant:r[3],name:r[4],state:workState_(r[9],r[10]),abps:r[9],ekyc:r[10],ekycReason:r[12],abpsReason:r[13],other:r[11]});}
 const p=Math.max(1,Number(page)||1),offset=(p-1)*CFG.PAGE_SIZE,items=out.slice(offset,offset+CFG.PAGE_SIZE),jobs={},jset=new Set(items.map(x=>x.job));
 items.forEach(x=>{x.jk=norm_(x.gp)+'|'+x.job;});
 const need=new Set(items.map(x=>x.jk));
 for(let i=0;i<vals.length;i++){const r=vals[i];if(!jset.has(r[2]))continue;const k=norm_(r[0])+'|'+r[2];if(!need.has(k))continue;const j=jobs[k]||(jobs[k]={total:0,done:0,partial:0,none:0});j.total++;j[workState_(r[9],r[10])]++;}
 return {items,total:out.length,page:p,pages:Math.ceil(out.length/CFG.PAGE_SIZE),jobs};
}
function isYes_(v){return /^\s*(yes|y|done|completed|true|होय|पूर्ण)\s*$/i.test(String(v||''));}
function workState_(abps,ekyc){const a=isYes_(abps),k=isYes_(ekyc);return a&&k?'done':(a||k?'partial':'none');}
function jobInfo_(sh,gp,job){
 job=String(job||'').trim();if(!job)return null;
 const b=getGpBounds_(gp);if(!b||b.end<b.start)return null;
 const v=sh.getRange(b.start,1,b.end-b.start+1,11).getDisplayValues(),key=norm_(gp),out={total:0,done:0,partial:0,none:0,workers:[]};
 for(let i=0;i<v.length;i++){const r=v[i];if(String(r[2]).trim()!==job||norm_(r[0])!==key)continue;const st=workState_(r[9],r[10]);out.total++;out[st]++;out.workers.push({row:b.start+i,name:r[4],state:st,abps:r[9],ekyc:r[10]});}
 return out;
}
function reasonOpts_(sh,rowNum){
 const out={12:null,13:null,14:null},DVC=SpreadsheetApp.DataValidationCriteria;
 [12,13,14].forEach(c=>{try{
  const dv=sh.getRange(rowNum,c).getDataValidation();if(!dv)return;
  const t=dv.getCriteriaType(),a=dv.getCriteriaValues();let list=null;
  if(t===DVC.VALUE_IN_LIST)list=(a[0]||[]).map(x=>String(x).trim()).filter(Boolean);
  else if(t===DVC.VALUE_IN_RANGE&&a[0]&&a[0].getDisplayValues)list=[].concat.apply([],a[0].getDisplayValues()).map(x=>String(x).trim()).filter(Boolean);
  if(list&&list.length)out[c]=list;
 }catch(e){}});
 return out;
}
function withOpts_(sh,rowNum,w){const o=reasonOpts_(sh,rowNum);w.opts13=o[13];w.opts14=o[14];try{w.jobInfo=jobInfo_(sh,w.gp,w.job);}catch(e){w.jobInfo=null;}return w;}
function workerObj_(rowNum,r){return {row:rowNum,gp:r[0],job:r[2],applicant:r[3],name:r[4],gender:r[5],aadhaarName:r[6],seeded:r[7],auth:r[8],abps:r[9],ekyc:r[10],other:r[11],ekycReason:r[12],abpsReason:r[13],state:workState_(r[9],r[10])};}
function getWorker(token,rowNum){
 const u=auth_(token),sh=ss_().getSheetByName(CFG.DATA_SHEET);rowNum=Number(rowNum);
 if(!Number.isInteger(rowNum)||rowNum<2||rowNum>sh.getLastRow())throw new Error('नोंद क्रमांक अवैध आहे.');
 const r=sh.getRange(rowNum,1,1,14).getDisplayValues()[0];
 if(!u.admin&&norm_(r[0])!==norm_(u.gp))throw new Error('या ग्रामपंचायतीची नोंद पाहण्याची परवानगी नाही.');
 return withOpts_(sh,rowNum,Object.assign(workerObj_(rowNum,r),{editable:u.admin}));
}
function updateWorker(token,rowNum,changes){
 const u=auth_(token),sh=ss_().getSheetByName(CFG.DATA_SHEET);rowNum=Number(rowNum);
 if(!Number.isInteger(rowNum)||rowNum<2||rowNum>sh.getLastRow())throw new Error('नोंद क्रमांक अवैध आहे. पुन्हा शोधा.');
 const lock=LockService.getScriptLock();lock.waitLock(20000);
 try{
  const old=sh.getRange(rowNum,1,1,14).getDisplayValues()[0];
  if(!u.admin&&norm_(old[0])!==norm_(u.gp))throw new Error('या ग्रामपंचायतीची नोंद बदलण्याची परवानगी नाही.');
  const lists=reasonOpts_(sh,rowNum),allowed=u.admin?[12,13,14]:CFG.USER_EDITABLE_COLS,labels={12:'इतर कारण / नोंद',13:'E-KYC बाकी कारण',14:'ABPS बाकी कारण'},changed=[],before=[],after=[],written=[];
  Object.keys(changes||{}).forEach(k=>{
   const c=Number(k);if(!allowed.includes(c)||!labels[c])return;
   const v=String(changes[k]==null?'':changes[k]).trim();
   if(v===String(old[c-1]).trim())return;
   if(v.length>250)throw new Error('कारण 250 अक्षरांपेक्षा मोठे नसावे.');
   if(v!==''){const L=lists[c]||(c===13?CFG.EKYC_REASONS:c===14?CFG.ABPS_REASONS:null);if(L&&!L.includes(v))throw new Error(labels[c]+': "'+v+'" हे मूल्य All Mix मधील dropdown यादीत नाही. स्वीकार्य: '+L.join(', '));}
   changed.push(labels[c]);before.push(old[c-1]);after.push(v);written.push([c,v]);
  });
  if(!changed.length)return {ok:true,changed:0,message:'काहीही बदल केलेला नाही — Sheet मधील माहिती आधीप्रमाणेच आहे.',time:nowText_(),worker:withOpts_(sh,rowNum,workerObj_(rowNum,old))};
  written.forEach(w=>{const cell=sh.getRange(rowNum,w[0]);try{cell.setNumberFormat('@');cell.setValue(w[1]);}catch(e){throw new Error('All Mix मधील '+labels[w[0]]+' सेलमध्ये +w[1]+ लिहिता आले नाही (सेलवर dropdown/संरक्षण नियम आहे). '+(lists[w[0]]?'स्वीकार्य: '+lists[w[0]].join(', '):String(e.message||e)));}});
  SpreadsheetApp.flush();
  const fresh=sh.getRange(rowNum,1,1,14).getDisplayValues()[0];
  written.forEach(w=>{if(String(fresh[w[0]-1]).trim()!==w[1])throw new Error('जतन झाले नाही: All Mix मधील '+labels[w[0]]+' ही सेल बदलता आली नाही (सेल संरक्षित किंवा सूत्रयुक्त असू शकते). Admin ला कळवा.');});
  ensureSheet_(ss_(),CFG.LOG_SHEET,LOG_HEADERS).appendRow([new Date(),u.email,u.admin?'ADMIN':'USER',old[0],old[2],changed.join(', '),before.join(' | '),after.join(' | '),old[4],rowNum]);
  let shera=null;if(written.some(w=>w[0]===12)){try{shera=sheraUpdate_([old[0]],false);}catch(e){shera={ok:false,reason:String(e.message||e)};}}
  return {ok:true,changed:changed.length,message:'✅ जतन झाले — All Mix शीटमध्ये (ओळ '+rowNum+') बदल नोंदवला गेला.',time:nowText_(),shera,worker:withOpts_(sh,rowNum,workerObj_(rowNum,fresh))};
 }finally{lock.releaseLock();}
}
function adminSetUserActive(token,email,active){
 const s=session_(token);if(!adminEmails_().includes(s.email))throw new Error('फक्त Admin हा बदल करू शकतो.');
 const sh=ss_().getSheetByName(CFG.ACCESS_SHEET),vals=sh.getDataRange().getValues(),target=normEmail_(email);
 for(let i=1;i<vals.length;i++)if(String(vals[i][0]).trim().toLowerCase()===target){sh.getRange(i+1,4).setValue(active?'YES':'NO');return 'User स्थिती बदलली.';}
 throw new Error('ई-मेल सापडला नाही.');
}

/** तपासणी: Apps Script editor मधून एकदा Run करा. 'Diagnosis' नावाची नवीन शीट तयार होते (कामगारांची नावे त्यात येत नाहीत). */
function diagnoseSummary(){
 ownerOnly_();
 const ss=ss_(),out=[['विभाग','तपशील','निकाल']],add=(a,b,c)=>out.push([String(a),String(b==null?'':b),String(c==null?'':c)]);
 const reserved=[CFG.DATA_SHEET,CFG.ACCESS_SHEET,CFG.LOG_SHEET,CFG.INDEX_SHEET,SHERA_SHEET,'Diagnosis'];
 add('Spreadsheet','नाव (ही Script ज्या फाईलला जोडली आहे)',ss.getName());
 add('Spreadsheet','लिंक',ss.getUrl());
 const names=ss.getSheets().map(s=>s.getName());
 add('शीट्स','सर्व शीट नावे',names.join(' | '));
 const all=ss.getSheetByName(CFG.DATA_SHEET);
 if(!all){add('All Mix','समस्या','All Mix शीट सापडली नाही — Script चुकीच्या Spreadsheet ला जोडलेली आहे.');}
 const gpExact=new Map(),gpNorm=new Map();
 if(all){
  const last=all.getLastRow();add('All Mix','एकूण ओळी (डेटा)',Math.max(0,last-1));
  add('All Mix','पहिली ओळ (Headers A–N)',all.getRange(1,1,1,14).getDisplayValues()[0].join(' | '));
  if(last>1){
   const v=all.getRange(2,1,last-1,14).getDisplayValues();
   const cols={8:'H',9:'I',10:'J',11:'K',13:'M',14:'N'};
   Object.keys(cols).forEach(c=>{const m=new Map();v.forEach(r=>{const x=String(r[c-1]);m.set(x,(m.get(x)||0)+1);});const top=[...m.entries()].sort((a,b)=>b[1]-a[1]).slice(0,8).map(e=>'"'+e[0]+'"='+e[1]).join(' ; ');add('All Mix','स्तंभ '+cols[c]+' ('+(all.getRange(1,Number(c)).getDisplayValue())+') — मूल्ये व संख्या',top);});
   let xl=0,sp=0,dot=0;v.forEach(r=>{const g=String(r[0]);if(!g)return;gpExact.set(g,(gpExact.get(g)||0)+1);const n=norm_(g);gpNorm.set(n,(gpNorm.get(n)||0)+1);if(/\.(xlsx|xls|csv)$/i.test(g.trim()))xl++;if(g!==g.trim())sp++;if(/\.$/.test(g.trim()))dot++;});
   add('All Mix','वेगवेगळ्या ग्रामपंचायत नावे (जशी आहेत तशी)',gpExact.size);
   add('All Mix','सारखी (normalize केल्यावर) नावे',gpNorm.size);
   add('All Mix','नावाच्या शेवटी .xlsx/.xls/.csv असलेल्या ओळी',xl);
   add('All Mix','नावाच्या आधी/नंतर रिकामी जागा असलेल्या ओळी',sp);
   add('All Mix','नावाच्या शेवटी "." असलेल्या ओळी',dot);
   add('All Mix','पहिली 5 ग्रामपंचायत नावे (A स्तंभ)',[...gpExact.keys()].slice(0,5).map(x=>'"'+x+'"').join(' ; '));
  }
 }
 const others=ss.getSheets().filter(s=>!reserved.includes(s.getName()));
 add('Summary शीट्स','तपासलेल्या इतर शीट्सची संख्या',others.length);
 others.slice(0,6).forEach(sh=>{
  const n=sh.getName(),R=Math.min(sh.getLastRow(),60),C=Math.min(sh.getLastColumn(),30);
  add(n,'आकार (ओळी × स्तंभ)',sh.getLastRow()+' × '+sh.getLastColumn());
  if(R<1||C<1)return;
  const rng=sh.getRange(1,1,R,C),f=rng.getFormulas(),d=rng.getDisplayValues(),vals=rng.getValues();
  let nf=0,err=0,zero=0,nonzero=0;const refs=new Set(),samples=[];
  for(let i=0;i<R;i++)for(let j=0;j<C;j++){
   const cf=f[i][j],dv=d[i][j];
   if(cf){nf++;(cf.match(/'[^']+'!|[A-Za-z0-9_]+!/g)||[]).forEach(x=>refs.add(x.replace(/!$/,'').replace(/^'|'$/g,'')));if(samples.length<8)samples.push(sh.getRange(i+1,j+1).getA1Notation()+': '+cf.slice(0,160));if(/IMPORTRANGE/i.test(cf))refs.add('IMPORTRANGE(बाहेरील फाईल)');}
   if(/^#(REF|NAME|N\/A|VALUE|DIV|ERROR)/i.test(dv))err++;
   if(typeof vals[i][j]==='number'){if(vals[i][j]===0)zero++;else nonzero++;}
  }
  add(n,'सूत्रे (पहिल्या 60 ओळी/30 स्तंभात)',nf);
  add(n,'सूत्रांनी संदर्भ दिलेली शीट्स',[...refs].join(' | ')||'(काहीही नाही)');
  [...refs].forEach(x=>{if(!/IMPORTRANGE/.test(x)&&!names.includes(x))add(n,'⚠ संदर्भित शीट अस्तित्वात नाही',x);});
  add(n,'त्रुटी (#REF!, #NAME? इ.) असलेल्या सेल',err);
  add(n,'संख्यात्मक सेल: शून्य / शून्येतर',zero+' / '+nonzero);
  samples.forEach((s,i)=>add(n,'सूत्र नमुना '+(i+1),s));
  add(n,'पहिल्या 4 ओळी (दिसणारी मूल्ये)',d.slice(0,4).map(r=>r.slice(0,8).join(' ¦ ')).join('  //  '));
  // ग्रामपंचायत नावे जुळतात का?
  const labels=[];for(let i=0;i<R;i++){const s=String(d[i][0]).trim();if(s&&isNaN(Number(s)))labels.push(s);}
  let ex=0,nm=0;labels.forEach(s=>{if(gpExact.has(s))ex++;else if(gpNorm.has(norm_(s)))nm++;});
  add(n,'पहिल्या स्तंभातील नावे: All Mix शी जसेच्या तसे जुळणारी / फक्त normalize केल्यावर जुळणारी / एकूण',ex+' / '+nm+' / '+labels.length);
 });
 const sh=ensureSheet_(ss,'Diagnosis',out[0]);sh.clearContents();sh.getRange(1,1,out.length,3).setNumberFormat('@').setValues(out);sh.setFrozenRows(1);sh.getRange(1,1,1,3).setFontWeight('bold');
 return 'Diagnosis शीट तयार झाली ('+(out.length-1)+' ओळी).';
}

function colLetter_(n){let s='';n=Number(n);while(n>0){const m=(n-1)%26;s=String.fromCharCode(65+m)+s;n=Math.floor((n-1)/26);}return s;}
function writeDiag_(out){const ss=ss_(),sh=ensureSheet_(ss,'Diagnosis',out[0]);sh.clearContents();sh.getRange(1,1,out.length,3).setNumberFormat('@').setValues(out);sh.setFrozenRows(1);sh.getRange(1,1,1,3).setFontWeight('bold');}
/** सातारा तालुका summary शीटची सूत्रे दुरुस्त करते. Apps Script editor मधून एकदा Run करा.
 *  1) जुनी "*_<पंचायत>.xlsx" शोध-पद्धत बदलून All Mix मधील सध्याच्या नावाशी (A स्तंभ) जुळवते.
 *  2) एकूण (ओळ 2) मधील जुने टाईप केलेले आकडे SUM सूत्रात बदलते.
 *  3) बदलापूर्वी शीटची Backup_ प्रत तयार करते. निकाल 'Diagnosis' शीटमध्ये लिहितो. */
function fixSummaryFormulas(){
 ownerOnly_();
 const ss=ss_(),all=ss.getSheetByName(CFG.DATA_SHEET);if(!all)throw new Error('All Mix शीट सापडली नाही.');
 const reserved=[CFG.DATA_SHEET,CFG.ACCESS_SHEET,CFG.LOG_SHEET,CFG.INDEX_SHEET,SHERA_SHEET,'Diagnosis','GPRegistrationCodes'];
 let sh=null;ss.getSheets().forEach(s=>{const n=s.getName();if(!sh&&!reserved.includes(n)&&!/^Backup_/.test(n)&&/ABPS|सातारा/.test(n))sh=s;});
 if(!sh)throw new Error('Summary शीट (सातारा तालुका … स्टेटस) सापडली नाही.');
 const lastRow=sh.getLastRow(),lastCol=sh.getLastColumn(),rng=sh.getRange(1,1,lastRow,lastCol),F=rng.getFormulas(),D=rng.getDisplayValues(),V=rng.getValues();
 let gc=1;outer:for(let r=0;r<Math.min(3,lastRow);r++)for(let c=0;c<lastCol;c++)if(/पंचायत/.test(String(D[r][c]))){gc=c;break outer;}
 const dataRows=[];for(let i=2;i<lastRow;i++)if(String(D[i][gc]).trim()&&F[i][gc+1])dataRows.push(i);
 if(!dataRows.length)throw new Error('पंचायतनिहाय सूत्रांच्या ओळी सापडल्या नाहीत.');
 const lastData=dataRows[dataRows.length-1]+1;
 const names=new Set(all.getRange(2,1,Math.max(1,all.getLastRow()-1),1).getValues().map(x=>String(x[0]).trim().toUpperCase()));
 let exact=0,dotless=0;const unmatched=[];
 dataRows.forEach(i=>{const b=String(D[i][gc]).trim().toUpperCase();if(names.has(b))exact++;if(names.has(b.replace(/\./g,'').trim()))dotless++;});
 const mode=dotless>exact?'dotless':'exact';
 dataRows.forEach(i=>{const b=String(D[i][gc]).trim().toUpperCase(),k=mode==='dotless'?b.replace(/\./g,'').trim():b;if(!names.has(k))unmatched.push(String(D[i][gc]).trim());});
 // backup
 const bk=sh.copyTo(ss);bk.setName('Backup_'+Utilities.formatDate(new Date(),TZ,'MMdd_HHmm'));
 // 1) सूत्रे
 const re1=/"\*_"&SUBSTITUTE\((\$?[A-Z]{1,3}\$?\d+),"\.",""\)&"\.xlsx"/g,re2=/"\*_"&(\$?[A-Z]{1,3}\$?\d+)&"\.xlsx"/g,mk=ref=>mode==='dotless'?'SUBSTITUTE('+ref+',".","")':ref;
 const changes=[];let still=0,maxRef=0;
 for(let i=0;i<lastRow;i++)for(let c=0;c<lastCol;c++){const f=F[i][c];if(!f)continue;
  (f.match(/'All Mix'!\$[A-Z]+\$\d+:\$[A-Z]+\$(\d+)/g)||[]).forEach(x=>{const n=Number(x.match(/(\d+)$/)[1]);if(n>maxRef)maxRef=n;});
  const nf=f.replace(re1,(m,ref)=>mk(ref)).replace(re2,(m,ref)=>mk(ref));
  if(nf!==f)changes.push({r:i,c,f:nf});else if(/\.xlsx/i.test(f))still++;}
 // 2) एकूण ओळ (ओळ 2): जुने टाईप केलेले आकडे -> SUM
 const totals=[];
 for(let c=gc+1;c<lastCol;c++){if(!F[1][c]&&typeof V[1][c]==='number'&&V[1][c]!==0&&F[2][c]){const L=colLetter_(c+1);totals.push(L+'2: '+V[1][c]+' → =SUM('+L+'3:'+L+lastData+')');changes.push({r:1,c,f:'=SUM('+L+'3:'+L+lastData+')'});}}
 // लिहा (सलग ओळींचे गट करून)
 changes.sort((a,b)=>a.c-b.c||a.r-b.r);
 for(let k=0;k<changes.length;){let e=k;while(e+1<changes.length&&changes[e+1].c===changes[k].c&&changes[e+1].r===changes[e].r+1)e++;
  sh.getRange(changes[k].r+1,changes[k].c+1,e-k+1,1).setFormulas(changes.slice(k,e+1).map(x=>[x.f]));k=e+1;}
 SpreadsheetApp.flush();
 // निकाल तपासणी
 const D2=sh.getRange(1,1,lastRow,lastCol).getDisplayValues();let nz=0,zero=0;
 for(let i=2;i<lastData;i++)for(let c=gc+1;c<lastCol;c++){const x=Number(D2[i][c]);if(D2[i][c]!==''&&!isNaN(x)){if(x===0)zero++;else nz++;}}
 const out=[['विभाग','तपशील','निकाल']],add=(a,b,c)=>out.push([String(a),String(b==null?'':b),String(c==null?'':c)]);
 add('निकाल','Summary शीट',sh.getName());add('निकाल','Backup शीट (जुनी प्रत)',bk.getName());
 add('निकाल','जुळवणी पद्धत',mode==='dotless'?'पंचायत नावातील "." काढून':'पंचायत नाव जसेच्या तसे');
 add('निकाल','बदललेली सूत्रे',changes.length-totals.length);add('निकाल','एकूण-ओळीतील बदल',totals.join(' ; ')||'(नाही)');
 add('निकाल','अजूनही ".xlsx" शब्द असलेली सूत्रे (हाताने तपासा)',still);
 add('निकाल','पंचायत ओळी: All Mix शी जुळल्या / एकूण',(dataRows.length-unmatched.length)+' / '+dataRows.length);
 add('निकाल','All Mix शी न जुळलेली पंचायत नावे',unmatched.slice(0,40).join(' ; ')||'(सर्व जुळल्या)');
 add('निकाल','सूत्रांतील अंतिम ओळ / All Mix ची अंतिम ओळ',maxRef+' / '+all.getLastRow()+(maxRef&&maxRef<all.getLastRow()?'  ⚠ सूत्रांची श्रेणी वाढवा':''));
 add('निकाल','आता पंचायत ओळींतील शून्येतर / शून्य सेल',nz+' / '+zero);
 for(let r=0;r<2;r++)add('ओळ '+(r+1)+' (दिसणारी मूल्ये)','A–'+colLetter_(Math.min(lastCol,30)),D2[r].slice(0,30).join(' ¦ '));
 const r3=dataRows[0];
 for(let c=0;c<lastCol;c++){const f=sh.getRange(r3+1,c+1).getFormula();if(f)add('पहिल्या पंचायतचे सूत्र',colLetter_(c+1)+(r3+1)+' ('+D2[Math.min(1,lastRow-1)][c]+')',f.slice(0,260));}
 writeDiag_(out);
 return 'पूर्ण: '+(changes.length)+' सेल दुरुस्त. Diagnosis शीट पहा. शून्येतर सेल: '+nz;
}

/* ================= शेरा (इतर कारणांचा सारांश) ================= */
const SHERA_DEFAULTS=[
 ['मयत','मयत,मृत्यू,निधन,वारले,स्वर्गवास'],
 ['नोकरी','नोकरी,नौकरी,जॉब,कामावर,कंपनी,पगार,कामाला लागला,कारखान'],
 ['शिक्षण','शिक्षण,शाळा,कॉलेज,विद्यार्थी,शिकत,अभ्यास,college,school'],
 ['विवाह','लग्न,विवाह,सासरी,सासर'],
 ['आजारपण','आजारी,आजार,दवाखान,हॉस्पिटल,अंथरुण,अपंग,दिव्यांग,अपघात'],
 ['वृद्ध','वृद्ध,म्हातार,ज्येष्ठ,वय जास्त'],
 ['मोबाईल','मोबाईल,मोबाइल,otp,ओटीपी,नंबर बंद'],
 ['बँक','बँक,बैंक,खाते,पासबुक'],
 ['आधार','आधार,aadhaar,aadhar,नाव चूक'],
 ['दुबार','दोन जॉब,डुप्लिकेट,दुबार,दुहेरी,दोन कार्ड'],
 ['ठसे','ठसे,अंगठा,बोट,फिंगर,बायोमेट्रिक,डोळे,आयरिस'],
 ['अनिच्छा','इच्छा नाही,नको,काम करत नाही,काम करीत नाही,तयार नाही,नकार'],
 ['स्थलांतर','स्थलांतर,मुंबई,पुणे,बाहेरगाव,बाहेर गावी,परगाव,परदेश,गावात नाही,गावाला गेले,कामानिमित्त,सुरत,बेळगाव']
];
const SHERA_AUTO_RE=/^[^,\d]+ \d+(, [^,\d]+ \d+)*$/;
function ensureSheraSheet_(){const ss=ss_();let sh=ss.getSheetByName(SHERA_SHEET);if(!sh)sh=ss.insertSheet(SHERA_SHEET);
 if(sh.getLastRow()<2){sh.getRange(1,1,1,2).setValues([['शेऱ्यातील लघुरूप','ओळखायचे शब्द (स्वल्पविरामाने, वर ते खाली प्राधान्य)']]);sh.getRange(2,1,SHERA_DEFAULTS.length,2).setNumberFormat('@').setValues(SHERA_DEFAULTS);sh.setFrozenRows(1);sh.getRange(1,1,1,2).setFontWeight('bold');}
 return sh;}
function shereCats_(){const sh=ss_().getSheetByName(SHERA_SHEET);if(!sh||sh.getLastRow()<2)return SHERA_DEFAULTS;const v=sh.getRange(2,1,sh.getLastRow()-1,2).getDisplayValues().filter(r=>String(r[0]).trim()&&String(r[1]).trim());return v.length?v:SHERA_DEFAULTS;}
function prepCats_(cats){return cats.map(c=>({label:String(c[0]).trim(),words:String(c[1]).split(/[,،;]/).map(w=>w.trim().toLowerCase()).filter(Boolean)}));}
function classifyOther_(text,pc){const t=String(text||'').toLowerCase().replace(/\s+/g,' ').trim();if(!t)return '';for(const c of pc)for(const w of c.words)if(t.includes(w))return c.label;return 'इतर';}
function sheraText_(cats){const e=Object.keys(cats||{}).map(k=>[k,cats[k]]);e.sort((a,b)=>((a[0]==='इतर')-(b[0]==='इतर'))||(b[1]-a[1])||a[0].localeCompare(b[0]));return e.map(x=>x[0]+' '+x[1]).join(', ');}
function gpKeys_(name){const a=norm_(name),b=norm_(String(name).replace(/\./g,''));return a===b?[a]:[a,b];}
function summarySheet_(){const ss=ss_(),reserved=[CFG.DATA_SHEET,CFG.ACCESS_SHEET,CFG.LOG_SHEET,CFG.INDEX_SHEET,SHERA_SHEET,'Diagnosis','GPRegistrationCodes'];let f=null;ss.getSheets().forEach(s=>{const n=s.getName();if(!f&&!reserved.includes(n)&&!/^Backup_/.test(n)&&/ABPS|सातारा/.test(n))f=s;});return f;}
function sheraLayout_(sh,create){
 const lastRow=sh.getLastRow(),lastCol=sh.getLastColumn(),D=sh.getRange(1,1,Math.min(lastRow,3),lastCol).getDisplayValues();
 let gpCol=-1,hdrRow=-1;
 for(let r=0;r<D.length&&gpCol<0;r++)for(let c=0;c<lastCol;c++)if(/^\s*पंचायत\s*$/.test(D[r][c])){gpCol=c;hdrRow=r;break;}
 for(let r=0;r<D.length&&gpCol<0;r++)for(let c=0;c<lastCol;c++)if(/पंचायत/.test(D[r][c])){gpCol=c;hdrRow=r;break;}
 if(gpCol<0){gpCol=1;hdrRow=0;}
 let sc=-1;for(let r=0;r<D.length&&sc<0;r++)for(let c=0;c<lastCol;c++)if(/शे[रऱ]ा|remark/i.test(D[r][c])){sc=c;break;}
 let created=false;if(sc<0){if(!create)return null;sc=lastCol;sh.getRange(hdrRow+1,sc+1).setValue('शेरा');created=true;}
 return {gpCol,hdrRow,shCol:sc,created};
}
function writeRuns_(sh,col,changes){changes.sort((a,b)=>a.r-b.r);for(let k=0;k<changes.length;){let e=k;while(e+1<changes.length&&changes[e+1].r===changes[e].r+1)e++;sh.getRange(changes[k].r,col,e-k+1,1).setValues(changes.slice(k,e+1).map(x=>[x.v]));k=e+1;}}
/** gps: पंचायत नावांची यादी (फक्त त्या) किंवा null (सर्व). force=true: हाताने लिहिलेला शेराही बदलतो. */
function sheraUpdate_(gps,force){
 const ss=ss_(),sum=summarySheet_();if(!sum)return {ok:false,reason:'Summary शीट सापडली नाही.'};
 const all=ss.getSheetByName(CFG.DATA_SHEET),lay=sheraLayout_(sum,true),lastRow=sum.getLastRow(),pc=prepCats_(shereCats_());
 let s=2,e=all.getLastRow(),want=null;
 if(gps&&gps.length){want=new Set();gps.forEach(g=>gpKeys_(g).forEach(k=>want.add(k)));if(gps.length===1){const b=getGpBounds_(gps[0]);if(b){s=b.start;e=b.end;}}}
 const counts=new Map();
 if(e>=s){const A=all.getRange(s,1,e-s+1,1).getDisplayValues(),L=all.getRange(s,12,e-s+1,1).getDisplayValues();
  for(let i=0;i<A.length;i++){const k=norm_(A[i][0]);if(!k||(want&&!want.has(k)))continue;if(!counts.has(k))counts.set(k,{});const l=String(L[i][0]).trim();if(!l)continue;const c=classifyOther_(l,pc),o=counts.get(k);o[c]=(o[c]||0)+1;}}
 const B=sum.getRange(1,lay.gpCol+1,lastRow,1).getDisplayValues(),E=sum.getRange(1,lay.shCol+1,lastRow,1).getDisplayValues(),changes=[],manual=[];let lastText=null;
 for(let i=lay.hdrRow+1;i<lastRow;i++){const b=String(B[i][0]).trim();if(!b)continue;const keys=gpKeys_(b);if(want&&!keys.some(k=>want.has(k)))continue;
  let c=null;for(const k of keys)if(counts.has(k)){c=counts.get(k);break;}
  const text=c?sheraText_(c):'',cur=String(E[i][0]).trim();lastText=text;
  if(text===cur)continue;
  if(!force&&cur&&!SHERA_AUTO_RE.test(cur)){manual.push(b);continue;}
  changes.push({r:i+1,v:text});}
 writeRuns_(sum,lay.shCol+1,changes);SpreadsheetApp.flush();
 return {ok:true,written:changes.length,manual,text:lastText,created:lay.created,sheet:sum.getName()};
}
function rebuildAllShera(){ownerOnly_();const r=sheraUpdate_(null,false);return r.ok?('शेरा तयार: '+r.written+' पंचायत. हाताने लिहिलेला शेरा असलेल्या (बदलला नाही): '+(r.manual.length?r.manual.join(', '):'काहीही नाही')):r.reason;}
function rebuildAllSheraForce(){ownerOnly_();const r=sheraUpdate_(null,true);return r.ok?('शेरा तयार (सर्व अधिलिखित): '+r.written+' पंचायत.'):r.reason;}

/* ================= Admin panel (लोगोवर 7 वेळा क्लिक → PIN) ================= */
function adminPinLogin(pin){
 pin=String(pin||'').trim();const real=String(props_().getProperty('ADMIN_PIN')||'').trim();
 if(!real)throw new Error('ADMIN_PIN सेट केलेला नाही. Apps Script > Project Settings > Script Properties मध्ये ADMIN_PIN जोडा.');
 const fk='abps_pinfail',fails=Number(cache_().get(fk)||0);
 if(fails>=5)throw new Error('अनेक चुकीचे प्रयत्न झाले. 15 मिनिटांनी पुन्हा प्रयत्न करा.');
 if(!pin||pin!==real){cache_().put(fk,String(fails+1),900);throw new Error('PIN / पासवर्ड चुकीचा आहे.');}
 cache_().remove(fk);const token=randomToken_();cache_().put('abps_ap_'+token,'1',1800);return {ok:true,token};
}
function apAuth_(t){t=String(t||'');if(t.length<30||!cache_().get('abps_ap_'+t))throw new Error('Admin session संपली आहे. लोगोवर 7 वेळा क्लिक करून पुन्हा प्रवेश करा.');}
function adminOverview(t){
 apAuth_(t);const ss=ss_();
 const ua=ss.getSheetByName(CFG.ACCESS_SHEET),ul=ua?ua.getLastRow():0,uv=ul>1?ua.getRange(2,1,ul-1,7).getDisplayValues():[];
 const lg=ss.getSheetByName(CFG.LOG_SHEET),ll=lg?lg.getLastRow():0,first=Math.max(2,ll-19999),lv=ll>1?lg.getRange(first,1,ll-first+1,4).getDisplayValues():[];
 const byUser={},byGp={};lv.forEach(r=>{const e=String(r[1]).trim().toLowerCase(),g=norm_(r[3]);const a=byUser[e]||(byUser[e]={n:0,last:''});a.n++;a.last=r[0];byGp[g]=(byGp[g]||0)+1;});
 const all=ss.getSheetByName(CFG.DATA_SHEET),n=Math.max(0,all.getLastRow()-1),pc=prepCats_(shereCats_()),g=new Map();
 if(n>0){const A=all.getRange(2,1,n,1).getDisplayValues(),J=all.getRange(2,10,n,5).getDisplayValues();let lastRaw=null,lastKey='';
  for(let i=0;i<n;i++){const raw=A[i][0];if(!raw)continue;let k;if(raw===lastRaw)k=lastKey;else{k=norm_(raw);lastRaw=raw;lastKey=k;}if(!k)continue;
   let o=g.get(k);if(!o){o={gp:String(raw).trim(),total:0,done:0,partial:0,none:0,filled:0,cats:{}};g.set(k,o);}
   o.total++;o[workState_(J[i][0],J[i][1])]++;const l=String(J[i][2]).trim(),m=String(J[i][3]).trim(),nn=String(J[i][4]).trim();
   if(l||(m&&!/^पूर्ण/.test(m))||(nn&&!/^पूर्ण/.test(nn)))o.filled++;
   if(l){const c=classifyOther_(l,pc);o.cats[c]=(o.cats[c]||0)+1;}}}
 const usersByGp={};
 const users=uv.map(r=>{const e=String(r[0]).trim().toLowerCase(),k=norm_(r[1]),st=byUser[e]||{n:0,last:''},act=String(r[3]||'YES').toUpperCase()==='YES';(usersByGp[k]||(usersByGp[k]=[])).push(e);return {email:e,gp:String(r[1]).trim(),role:r[2],active:act,mobile:r[4],registered:r[5],updates:st.n,last:st.last};});
 const gps=[...g.values()].sort((a,b)=>a.gp.localeCompare(b.gp)).map(o=>{const k=norm_(o.gp);return {gp:o.gp,users:(usersByGp[k]||[]),total:o.total,done:o.done,partial:o.partial,none:o.none,filled:o.filled,updates:byGp[k]||0,shera:sheraText_(o.cats)};});
 const gpWithUsers=gps.filter(x=>x.users.length).length;
 return {totals:{users:users.length,active:users.filter(x=>x.active).length,gpWithUsers,gpTotal:gps.length,updates:lv.length},users,gps};
}
function adminUserData(t,email){
 apAuth_(t);email=normEmail_(email);const ss=ss_(),u=userForEmail_(email),lg=ss.getSheetByName(CFG.LOG_SHEET),ll=lg?lg.getLastRow():0,rows=[];
 if(ll>1){const first=Math.max(2,ll-19999),v=lg.getRange(first,1,ll-first+1,10).getDisplayValues();for(let i=v.length-1;i>=0&&rows.length<3000;i--){const r=v[i];if(String(r[1]).trim().toLowerCase()!==email)continue;rows.push({time:r[0],gp:r[3],job:r[4],name:r[8]||'',fields:r[5],old:r[6],nw:r[7]});}}
 return {email,gp:u?u.gp:'',active:u?u.active:false,rows};
}
function adminGpData(t,gp){
 apAuth_(t);const ss=ss_(),all=ss.getSheetByName(CFG.DATA_SHEET),b=getGpBounds_(gp);if(!b)throw new Error('पंचायत सापडली नाही.');
 const v=all.getRange(b.start,1,b.end-b.start+1,14).getDisplayValues(),key=norm_(b.gp),pc=prepCats_(shereCats_()),rows=[],cats={};let total=0,done=0,partial=0,none=0;
 v.forEach((r,i)=>{if(norm_(r[0])!==key)return;total++;const st=workState_(r[9],r[10]);if(st==='done')done++;else if(st==='partial')partial++;else none++;
  const l=String(r[11]).trim(),m=String(r[12]).trim(),nn=String(r[13]).trim(),mm=m&&!/^पूर्ण/.test(m)?m:'',nm=nn&&!/^पूर्ण/.test(nn)?nn:'';
  if(!(l||mm||nm))return;const c=l?classifyOther_(l,pc):'';if(c)cats[c]=(cats[c]||0)+1;
  rows.push({row:b.start+i,job:r[2],name:r[4],state:st,ekycReason:mm,abpsReason:nm,other:l,cat:c});});
 const ua=ss.getSheetByName(CFG.ACCESS_SHEET),ul=ua?ua.getLastRow():0,users=[];
 if(ul>1)ua.getRange(2,1,ul-1,4).getDisplayValues().forEach(r=>{if(norm_(r[1])===key)users.push(String(r[0]).trim().toLowerCase());});
 return {gp:b.gp,total,done,partial,none,shera:sheraText_(cats),users,rows};
}
function adminRebuildShera(t,force){apAuth_(t);const r=sheraUpdate_(null,!!force);if(!r.ok)throw new Error(r.reason);return {written:r.written,manual:r.manual};}
function adminExportPdf(t,title,headers,rows){
 apAuth_(t);headers=headers||[];rows=(rows||[]).slice(0,5000);
 const e=s=>String(s==null?'':s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
 const html='<html><head><meta charset="utf-8"><style>body{font-family:"Noto Sans Devanagari","Mukta","Arial Unicode MS",Arial,sans-serif;font-size:10px}h2{font-size:14px;margin:0 0 4px}p{margin:0 0 8px;color:#555}table{border-collapse:collapse;width:100%}th,td{border:1px solid #555;padding:3px 4px;vertical-align:top}th{background:#dfe9f5}</style></head><body><h2>'+e(title)+'</h2><p>तयार केले: '+nowText_()+'</p><table><tr>'+headers.map(x=>'<th>'+e(x)+'</th>').join('')+'</tr>'+rows.map(r=>'<tr>'+r.map(c=>'<td>'+e(c)+'</td>').join('')+'</tr>').join('')+'</table></body></html>';
 const blob=HtmlService.createHtmlOutput(html).getAs('application/pdf');
 return {b64:Utilities.base64Encode(blob.getBytes()),name:'ABPS_'+Utilities.formatDate(new Date(),TZ,'yyyyMMdd_HHmm')+'.pdf'};
}
