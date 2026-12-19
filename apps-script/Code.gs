// UBRTAXI • Installer depuis le compte du chauffeur. Ne jamais publier le tableur.
const OWNER = 'syllambaye492@gmail.com';
const TZ = 'Europe/Paris';
const HEAD = ['Référence','Reçue le','Départ prévu','Client','Téléphone','E-mail','Départ','Destination','Détails','Chauffeur','Agenda','Client informé','Statut'];

function installer() {
  if (Session.getEffectiveUser().getEmail().toLowerCase() !== OWNER) throw Error('Utiliser le compte de Mbaye.');
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('SHEET')) {
    const ss = SpreadsheetApp.create('UBRTAXI – Demandes privées');
    ss.setSpreadsheetTimeZone(TZ);
    const sh = ss.getSheets()[0];
    sh.setName('Demandes').appendRow(HEAD);
    sh.setFrozenRows(1);
    sh.getRange('A1:M1').setBackground('#ffc524').setFontWeight('bold');
    sh.setColumnWidths(1,13,165);
    sh.setColumnWidth(9,340);
    p.setProperty('SHEET',ss.getId());
    p.setProperty('MODE','TEST');
  }
  CalendarApp.getDefaultCalendar();
  MailApp.getRemainingDailyQuota();
  if (!ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='traiter'))
    ScriptApp.newTrigger('traiter').timeBased().everyMinutes(1).create();
  console.log(SpreadsheetApp.openById(p.getProperty('SHEET')).getUrl());
}

function feuille_(){
  return SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET')).getSheetByName('Demandes');
}
function json_(obj){
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function champ_(x,n){
  if(typeof x!=='string'||x.length>n) throw Error('Champ invalide');
  return x.replace(/[\x00-\x1f]/g,' ').trim();
}
function cellule_(x){
  return typeof x==='string' && /^[=+@-]/.test(x) ? "'"+x : x;
}
function lire_(x){
  const when=champ_(x.when,16);
  const t=Utilities.parseDate(when,TZ,'yyyy-MM-dd HH:mm');
  if(Utilities.formatDate(t,TZ,'yyyy-MM-dd HH:mm')!==when || t<=new Date()) throw Error('Date invalide');
  const name=champ_(x.name,120), phone=champ_(x.phone,30), email=champ_(x.email,200);
  const from=champ_(x.from,500), to=champ_(x.to,500), details=champ_(x.details,5000);
  if(!name||!from||!to||!details||!/^[-+0-9 ().]{6,30}$/.test(phone)||phone.replace(/\D/g,'').length<6 ||
    (email&&!/^[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}$/i.test(email))) throw Error('Coordonnées invalides');
  const key=JSON.stringify([when,phone.replace(/\D/g,''),from.toLowerCase(),to.toLowerCase()]);
  const id='UBR-'+Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,key,Utilities.Charset.UTF_8)).slice(0,20);
  return [id,new Date(),t,name,phone,email,from,to,details,'À faire','À faire',email?'À faire':'Sans adresse','À confirmer'];
}
function doPost(e){
  const lock=LockService.getScriptLock();
  try{
    if(!e.postData||e.postData.length>18000) return json_({success:false});
    const x=JSON.parse(e.postData.contents);
    const mode=PropertiesService.getScriptProperties().getProperty('MODE');
    if(!['TEST','ACTIF'].includes(mode)||x.trap|| (mode==='TEST' && (x.name!=='TEST UBRTAXI'||x.email!==OWNER))) return json_({success:false});
    const row=lire_(x);
    lock.waitLock(10000);
    const sh=feuille_(), n=sh.getLastRow();
    if(n>1 && sh.getRange(2,1,n-1,1).createTextFinder(row[0]).matchEntireCell(true).matchCase(true).findNext())
      return json_({success:true,duplicate:true});
    const cache=CacheService.getScriptCache(), count=Number(cache.get('volume')||0);
    if(count>=12) return json_({success:false});
    cache.put('volume',String(count+1),60);
    if(mode==='TEST') row[12]='TEST';
    sh.appendRow(row.map(cellule_));
    SpreadsheetApp.flush();
    return json_({success:true,duplicate:false});
  }catch(err){return json_({success:false});}
  finally{if(lock.hasLock())lock.releaseLock();}
}

// Ne pas renvoyer automatiquement un message dont la livraison est incertaine.
function traiter(){
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(1000))return;
  try{
    const sh=feuille_(), rows=sh.getDataRange().getValues();
    let left=3;
    for(let i=1;i<rows.length && left;i++){
      const r=rows[i];
      if(!['TEST','À confirmer'].includes(r[12])||!r.slice(9,12).includes('À faire'))continue;
      left--;
      const [id,,date,name,phone,email,from,to,details]=r;
      const test=r[12]==='TEST', prefix=test?'TEST – aucune course – ':'';
      const when=Utilities.formatDate(date,TZ,'dd/MM/yyyy à HH:mm');
      function run(col,action){
        if(r[col-1]!=='À faire')return;
        const cell=sh.getRange(i+1,col);
        cell.setValue('En cours');
        SpreadsheetApp.flush();
        try{action();cell.setValue('OK');}catch(err){cell.setValue('À vérifier');}
      }
      run(10,()=>MailApp.sendEmail(OWNER,prefix+'UBRTAXI – Demande du '+when,id+'\n'+details));
      run(11,()=>{
        const cal=CalendarApp.getDefaultCalendar(), end=new Date(date.getTime()+3600000);
        if(!cal.getEvents(date,end).some(ev=>ev.getDescription().includes(id))){
          cal.createEvent(prefix+'UBRTAXI – À confirmer',date,end)
             .setVisibility(CalendarApp.Visibility.PRIVATE)
             .setDescription(id+'\nDurée provisoire de 1 h\n'+details);
        }
      });
      run(12,()=>MailApp.sendEmail(test?OWNER:email,prefix+'UBRTAXI – Demande reçue',
        'Bonjour,\n\nVotre demande du '+when+' (heure de Paris) est enregistrée. Le chauffeur doit encore confirmer la course et son prix.\n\nRéférence '+id+'\nUBRTAXI\nSi vous n’avez pas fait cette demande, ignorez ce message.'));
    }
    SpreadsheetApp.flush();
  }finally{lock.releaseLock();}
}
