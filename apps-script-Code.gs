/** Nano marketing moliya — ma'lumotlar bazasi (Google Sheets).
 *  Sayt shu skriptga so'rov yuboradi. Parolsiz hech narsa o'qilmaydi va yozilmaydi. */
const TABS = {projects: ['id','nomi','mijoz','yo\'nalish','oylik','valyuta','boshlangan','yangilangan','json'],
              gexp: ['id','nomi','summa','valyuta','har oy','oy','yangilangan','json'],
              leads: ['id','ism','telefon','manba','bosqich','yaratilgan','yangilangan','json'],
              settings: ['kalit','qiymat']};

function sheet_(name){
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(name);
  if(!sh){ sh = ss.insertSheet(name); sh.appendRow(TABS[name]); sh.setFrozenRows(1); sh.getRange(1,1,1,TABS[name].length).setFontWeight('bold'); }
  return sh;
}
function hash_(s){ return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'nano:'+s, Utilities.Charset.UTF_8)); }
function out_(o){ return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function readAll_(name){
  const sh = sheet_(name), v = sh.getDataRange().getValues(); const col = TABS[name].indexOf('json');
  const res = [];
  for(let i=1;i<v.length;i++){ if(!v[i][0]) continue; try{ const d = JSON.parse(v[i][col]); d.id = String(v[i][0]); res.push(d);}catch(e){} }
  return res;
}
function upsert_(name, id, d){
  const sh = sheet_(name), v = sh.getDataRange().getValues(); const now = new Date();
  const body = Object.assign({}, d); delete body.id;
  const row = name==='projects'
    ? [id, d.name||'', d.client||'', d.type||'', Number(d.fee)||0, d.cur||'', d.start||'', now, JSON.stringify(body)]
    : name==='leads'
    ? [id, d.name||'', d.phone||'', d.source||'', d.stage||'', d.created||'', now, JSON.stringify(body)]
    : [id, d.name||'', Number(d.amt)||0, d.cur||'', d.rec?'ha':'', (d.date||'').slice(0,7), now, JSON.stringify(body)];
  for(let i=1;i<v.length;i++) if(String(v[i][0])===id){ sh.getRange(i+1,1,1,row.length).setValues([row]); return; }
  sh.appendRow(row);
}
function remove_(name, id){
  const sh = sheet_(name), v = sh.getDataRange().getValues();
  for(let i=v.length-1;i>=1;i--) if(String(v[i][0])===id) sh.deleteRow(i+1);
}
function getSetting_(k){ const v = sheet_('settings').getDataRange().getValues(); for(let i=1;i<v.length;i++) if(v[i][0]===k) return v[i][1]; return ''; }
function setSetting_(k,val){ const sh = sheet_('settings'), v = sh.getDataRange().getValues(); for(let i=1;i<v.length;i++) if(v[i][0]===k){ sh.getRange(i+1,2).setValue(val); return;} sh.appendRow([k,val]); }

function doGet(){ return out_({ok:true, app:'nano-moliya'}); }

function doPost(e){
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try{
    const q = JSON.parse(e.postData.contents || '{}');
    const props = PropertiesService.getScriptProperties();
    const stored = props.getProperty('PASS');
    if(!stored){ // birinchi marta: parol o'rnatiladi
      if(q.action!=='setup' || !q.pass || String(q.pass).length<6) return out_({ok:false, err:'setup'});
      props.setProperty('PASS', hash_(q.pass)); return out_({ok:true});
    }
    if(q.action==='newLead'){ // sayt / bot / reklama formasidan yangi lead (parolsiz, alohida kalit bilan)
      const key = props.getProperty('LEAD_KEY');
      if(!key || q.key!==key) return out_({ok:false, err:'key'});
      const id = 'L'+Date.now().toString(36)+Math.floor(Math.random()*1e4);
      const now = Utilities.formatDate(new Date(), 'Asia/Tashkent', "yyyy-MM-dd'T'HH:mm");
      const d = {name:String(q.name||'').slice(0,120), phone:String(q.phone||'').slice(0,40), tg:String(q.tg||'').slice(0,60), source:String(q.source||'Sayt').slice(0,60), note:String(q.note||'').slice(0,1000), stage:'new', created:now, history:[{s:'new',at:now}], comments:[]};
      upsert_('leads', id, d); return out_({ok:true, id:id});
    }
    if(hash_(q.pass||'') !== stored){ Utilities.sleep(800); return out_({ok:false, err:'auth'}); }
    switch(q.action){
      case 'load': return out_({ok:true, projects: readAll_('projects'), gexp: readAll_('gexp'), rate: Number(getSetting_('rate'))||0, leads: readAll_('leads'), leadKey: props.getProperty('LEAD_KEY')||''});
      case 'saveProject': upsert_('projects', String(q.id), q.data||{}); return out_({ok:true});
      case 'deleteProject': remove_('projects', String(q.id)); return out_({ok:true});
      case 'saveGexp': upsert_('gexp', String(q.id), q.data||{}); return out_({ok:true});
      case 'deleteGexp': remove_('gexp', String(q.id)); return out_({ok:true});
      case 'saveLead': upsert_('leads', String(q.id), q.data||{}); return out_({ok:true});
      case 'deleteLead': remove_('leads', String(q.id)); return out_({ok:true});
      case 'makeLeadKey': props.setProperty('LEAD_KEY', Utilities.getUuid().replace(/-/g,'').slice(0,20)); return out_({ok:true, leadKey: props.getProperty('LEAD_KEY')});
      case 'setRate': setSetting_('rate', Number(q.rate)||0); return out_({ok:true});
      case 'changePass': if(!q.newPass || String(q.newPass).length<6) return out_({ok:false, err:'short'}); props.setProperty('PASS', hash_(q.newPass)); return out_({ok:true});
      case 'check': return out_({ok:true});
    }
    return out_({ok:false, err:'action'});
  } catch(err){ return out_({ok:false, err:String(err)}); }
  finally{ lock.releaseLock(); }
}
