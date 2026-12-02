// 에테르 사가 백엔드 (랭킹 + 접속 기록 + 관리자 통계)
// 관리자 키는 코드에 쓰지 말고, 프로젝트 설정 > 스크립트 속성에 ADMIN_KEY 로 저장하세요.
function ss_(){const P=PropertiesService.getScriptProperties();let id=P.getProperty('SSID');let s=null;if(id){try{s=SpreadsheetApp.openById(id)}catch(e){s=null}}
 if(!s){s=SpreadsheetApp.create('에테르 사가 데이터');P.setProperty('SSID',s.getId());const r=s.getSheets()[0];r.setName('rank');r.appendRow(['uid','nick','lv','cp','cls','tw','j2','kills','title','ts']);s.insertSheet('events').appendRow(['ts','uid','type','lv','cls','cp','dur','plat'])}return s}
function out_(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON)}
function clean_(v,n){return String(v==null?'':v).replace(/[<>\n\r\t]/g,'').slice(0,n)}
function num_(v,mx){v=Number(v);return isFinite(v)?Math.max(0,Math.min(mx,Math.round(v))):0}
function doPost(e){try{const d=JSON.parse(e.postData.contents||'{}');const uid=clean_(d.uid,24);if(!/^[a-z0-9]{8,24}$/.test(uid))return out_({ok:0});const s=ss_();
 if(d.a==='rank'){const sh=s.getSheetByName('rank'),rows=sh.getDataRange().getValues();const row=[uid,clean_(d.n,10)||'모험가',num_(d.lv,999),num_(d.cp,1e9),clean_(d.c,3),num_(d.tw,9999),d.j2?1:0,num_(d.k,1e9),clean_(d.ti,16),Date.now()];
  for(let i=1;i<rows.length;i++)if(rows[i][0]===uid){sh.getRange(i+1,1,1,row.length).setValues([row]);return out_({ok:1})}sh.appendRow(row);return out_({ok:1})}
 if(d.a==='ev'){const sh=s.getSheetByName('events');sh.appendRow([Date.now(),uid,clean_(d.t,12),num_(d.lv,999),clean_(d.c,3),num_(d.cp,1e9),num_(d.dur,86400),clean_(d.p,10)]);return out_({ok:1})}
 return out_({ok:0})}catch(err){return out_({ok:0})}}
function doGet(e){const a=(e.parameter||{}).a;const s=ss_();
 if(a==='top'){const by=(e.parameter.by==='tw')?5:3;const rows=s.getSheetByName('rank').getDataRange().getValues().slice(1);rows.sort((x,y)=>y[by]-x[by]||y[2]-x[2]);return out_({ok:1,list:rows.slice(0,50).map(r=>({u:String(r[0]).slice(-4),n:r[1],lv:r[2],cp:r[3],c:r[4],tw:r[5],j2:r[6],k:r[7],ti:r[8]}))})}
 if(a==='stats'){const key=PropertiesService.getScriptProperties().getProperty('ADMIN_KEY');if(!key||e.parameter.k!==key)return out_({ok:0,err:'key'});
  const ev=s.getSheetByName('events').getDataRange().getValues().slice(1),rk=s.getSheetByName('rank').getDataRange().getValues().slice(1);
  const tz='Asia/Seoul',day=t=>Utilities.formatDate(new Date(t),tz,'yyyy-MM-dd'),now=Date.now(),days=[];for(let i=13;i>=0;i--)days.push(day(now-i*864e5));
  const first={},dau={},nu={},sess={},plays={},plat={},hour=new Array(24).fill(0);let durSum=0,durN=0;
  for(const r of ev){const t=r[0],u=r[1],ty=r[2],d=day(t);if(!(u in first)||t<first[u])first[u]=t;(dau[d]=dau[d]||{})[u]=1;if(ty==='start')plays[d]=(plays[d]||0)+1;if(ty==='sess'&&r[6]>0){durSum+=r[6];durN++}if(ty==='visit'){plat[r[7]||'?']=(plat[r[7]||'?']||0)+1;hour[Number(Utilities.formatDate(new Date(t),tz,'H'))]++}}
  for(const u in first){const d=day(first[u]);nu[d]=(nu[d]||0)+1}
  const cls={},lvb={};for(const r of rk){cls[r[4]]=(cls[r[4]]||0)+1;const b=Math.floor(r[2]/10)*10;lvb[b]=(lvb[b]||0)+1}
  const today=days[13],act7={};for(const r of ev)if(now-r[0]<7*864e5)act7[r[1]]=1;
  return out_({ok:1,total:Object.keys(first).length,ranked:rk.length,today:Object.keys(dau[today]||{}).length,wau:Object.keys(act7).length,avgMin:durN?Math.round(durSum/durN/6)/10:0,events:ev.length,
   days:days.map(d=>({d:d.slice(5),dau:Object.keys(dau[d]||{}).length,nu:nu[d]||0,plays:plays[d]||0})),cls,lvb,plat,hour,
   top:rk.slice().sort((x,y)=>y[3]-x[3]).slice(0,10).map(r=>({n:r[1],lv:r[2],cp:r[3],c:r[4],tw:r[5],seen:day(r[9])}))})}
 return out_({ok:1,msg:'ether-saga api'})}
