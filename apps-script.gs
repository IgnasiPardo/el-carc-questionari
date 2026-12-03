// El Carç — servei de desament (Google Apps Script).
// Instal·lar dins del full privat: Extensions > Apps Script.
// Executar configura() una vegada, i desplegar com a aplicació web.
// No incloure mai els codis individuals o l'identificador del full al repositori públic.
const WEB_URL = 'https://ignasipardo.github.io/el-carc-questionari/';
const AXIS_COUNTS = [3,4,4,8,3,3,4,3,3,1,4,2];
const PROPERTIES = () => PropertiesService.getScriptProperties();
const REPORT_AXES = [["Patrimoni edificat i masia",["Conservació estructural de la masia: cobertes, bigues i manteniment.","Rehabilitació i conservació de la torre, la capella i altres elements patrimonials.","Disponibilitat de la masia per als propietaris, reserves i calendari compartit."]],["Urbanisme, legalització i usos",["Estat, requeriments i possibilitats reals del Pla especial d’usos.","Situació urbanística de la nau i usos que pot acollir.","Regularització dels usos residencials i dels espais auxiliars.","Cobertura administrativa dels esdeveniments i altres activitats actuals."]],["Esdeveniments i lloguer d’espais",["Model d’esdeveniments: volum, tipologia, preus i posicionament.","Nous ingressos recurrents mitjançant el lloguer d’espais de la nau.","Proposta de valor i millores necessàries per atreure esdeveniments de més valor.","Impacte dels esdeveniments sobre les instal·lacions, l’entorn i el veïnat."]],["Vinya, agricultura i reg",["Petició actual d’arrencada de vinyes i conseqüències d’autoritzar-la.","Titularitat i situació dels drets i autoritzacions de plantació i replantació.","Futur de les vinyes actuals: envelliment, sequera i possibles renovacions.","Viabilitat econòmica de l’explotació vitícola: rendiments, costos i inversions.","Possibilitats de reg agrícola i relació amb la comunitat de regants.","Conservació dels garrofers i altres conreus de secà.","Estat de les oliveres, manteniment i situació de la collita d’oli.","Possibles productes agraris propis, especialment vi i oli, com a línia futura a explorar."]],["Ramaderia, pastures i carn",["Continuïtat de l’activitat ramadera i relleu del pastor actual.","Viabilitat del model ramader, producció de carn i alternatives de gestió.","Funció de les pastures en el manteniment del paisatge i la prevenció d’incendis."]],["Gestió forestal, camins i accessos",["Inventari i pla de gestió forestal amb diagnosi tècnica sobre el terreny.","Prevenció d’incendis, gestió de biomassa i intervencions forestals.","Estat, manteniment i funcionalitat dels camins i accessos."]],["Aigua, pous i sanejament",["Inventari físic dels pous, dipòsits, conduccions i xarxes d’aigua.","Cabals, qualitat i garantia de subministrament d’aigua de la masia.","Situació administrativa dels pous i relació amb l’ACA.","Sanejament, lavabos, desguassos i alternatives de connexió a la xarxa pública."]],["Ordenació territorial i fotovoltaica",["Delimitació i protecció del nucli patrimonial i paisatgístic de la finca.","Continuïtat territorial, parcel·les enclavades i situació de Terramar/Autòdrom.","Conseqüències territorials, patrimonials i econòmiques del projecte fotovoltaic sobre El Carç."]],["Economia i inversions",["Coneixement dels ingressos, costos i resultats reals de totes les activitats.","Pressupost anual, tresoreria, aportacions dels propietaris i control de desviacions.","Necessitats d’inversió a llarg termini i model de finançament del sosteniment patrimonial."]],["Relacions institucionals i aliances",["Relacions amb administracions, entitats agràries i forestals, aliances i oportunitats d’ajuts."]],["Contractes i ocupacions",["Condicions de l’explotació agrària amb Josep Pasqual: contractes, liquidacions, ajuts i obligacions.","Condicions de l’activitat pastoral: drets d’ús, contraprestacions i responsabilitats.","Situació dels masovers, residents i altres ocupacions: drets, serveis i contraprestacions.","Acords amb aeromodelisme i altres usos o cessions a tercers."]],["Cartografia i documentació",["Cartografia digital integrada: cadastre, registre, SIGPAC, pous, camins, usos i riscos.","Sistema documental compartit, informació patrimonial i traçabilitat de les actuacions."]]];
const RESPONSE_COLUMNS = 123;
const EMAIL_COLUMN = 121, ADMIN_STATUS_COLUMN = 122, COPY_STATUS_COLUMN = 123;

function configura() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss || !ss.getSheetByName('Respostes') || !ss.getSheetByName('Accessos') || ss.getSheetByName('Respostes').getLastColumn()!==RESPONSE_COLUMNS) {
    throw new Error('Executa configura des del projecte Apps Script vinculat al full de respostes d’El Carç.');
  }
  const p = PROPERTIES();
  if (p.getProperty('SHEET_ID') && p.getProperty('SHEET_ID') !== ss.getId()) throw new Error('El projecte ja està vinculat a un altre full.');
  const config=ss.getSheetByName('Configuració');
  if(!config)throw new Error('Falta el full Configuració.');
  const adminEmail=email_(String(config.getRange('B2').getValue()||Session.getEffectiveUser().getEmail()||'').trim(),false);
  config.getRange('B2').setValue(adminEmail);
  p.setProperty('ADMIN_EMAIL',adminEmail);
  p.setProperty('SHEET_ID', ss.getId());
  MailApp.getRemainingDailyQuota(); // demana autorització de correu abans de desplegar.
  const rows = [];
  for (let i=1;i<=3;i++) {
    const key='SOCI_'+i;
    let token=p.getProperty(key);
    if (!token) {
      token=Utilities.getUuid().replace(/-/g,'')+Utilities.getUuid().replace(/-/g,'');
      p.setProperty(key,token);
    }
    rows.push(['Soci '+i,WEB_URL+'#codi='+token,'Preparat']);
  }
  ss.getSheetByName('Accessos').getRange(2,1,3,3).setValues(rows);
  SpreadsheetApp.flush();
}

function doGet() {
  return page_('Servei de recepció del qüestionari d’El Carç.');
}

function cleanText_(value, limit) {
  if(typeof value !== 'string' || value.length > limit) throw new Error('Text no vàlid');
  return /^\s*[=+\-@]/.test(value) ? "'" + value : value;
}

function email_(value, optional) {
  if(typeof value!=='string')throw new Error('Adreça no vàlida');
  value=value.trim();
  if(optional && !value)return '';
  if(value.length>254 || !/^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]+$/.test(value) || /^[=+\-@]/.test(value))throw new Error('Adreça no vàlida');
  return value;
}

function score_(value, max) {
  if(value === '?') return 'NS';
  if(!Number.isInteger(value) || value<1 || value>max) throw new Error('Valor no vàlid');
  return value;
}

function verifyPayload_(data) {
  if(!data || data.version !== '7.1' || typeof data.submissionId !== 'string' ||
      !/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(data.submissionId)) throw new Error('Enviament no vàlid');
  if(typeof data.participant !== 'string' || !data.participant.trim()) throw new Error('Falta el nom');
  if(!Array.isArray(data.answers) || data.answers.length!==AXIS_COUNTS.length) throw new Error('Eixos incomplets');
  const values=[];
  const observations=[];
  data.answers.forEach((a,i)=>{
    if(!a || !Array.isArray(a.attention) || a.attention.length!==AXIS_COUNTS[i]) throw new Error('Qüestions incompletes');
    values.push(score_(a.crit,3),score_(a.cap,3));
    if(!a.observations || typeof a.observations !== 'object') throw new Error('Observacions incompletes');
    ['crit','cap','missing','attention'].forEach(key=>observations.push(cleanText_(a.observations[key],4000)));
    a.attention.forEach(v=>{if(v!==1 && v!==2) throw new Error('Tipus d’atenció no vàlid');values.push(v)});
  });
  if(values.length!==66 || observations.length!==48) throw new Error('Valoracions incompletes');
  return {version:data.version,id:data.submissionId,participant:cleanText_(data.participant.trim(),200),values,observations,notes:cleanText_(data.notes||'',10000),copyEmail:email_(data.copyEmail,true)};
}

function report_(payload, received) {
  const crit=['','Assumibles','Significatives','Crítiques'],cap=['','Limitades','Parcials','Favorables'],att=['','Seguiment','Atenció preferent'];
  const label=(v,scale)=>v==='?'?'No disposo de prou informació (NS)':scale[v];
  const lines=['EL CARÇ · Consulta individual als propietaris','Participant: '+payload.participant.trim(),'Data de recepció: '+Utilities.formatDate(received,'Europe/Madrid','dd/MM/yyyy HH:mm'),'Versió: '+payload.version,'ID de l’enviament: '+payload.submissionId,''];
  REPORT_AXES.forEach(([name,items],i)=>{
    const a=payload.answers[i],o=a.observations;
    lines.push((i+1)+'. '+name,'1. Criticitat: '+label(a.crit,crit));
    if(o.crit.trim())lines.push('Observacions sobre criticitat: '+o.crit);
    lines.push('2. Capacitat d’avançar: '+label(a.cap,cap));
    if(o.cap.trim())lines.push('Observacions sobre capacitat d’avançar: '+o.cap);
    lines.push('3. Tipus d’atenció de cada qüestió');
    items.forEach((q,j)=>lines.push('  '+(j+1)+'. '+q+' — '+att[a.attention[j]]));
    if(o.missing.trim())lines.push('Trobes a faltar algun aspecte? '+o.missing);
    if(o.attention.trim())lines.push('Observacions: '+o.attention);
    lines.push('');
  });
  lines.push('Observacions generals: '+(payload.notes||'Sense observacions.'));
  return lines.join('\n');
}

function sendReport_(recipient, report) {
  const msg={to:recipient,subject:'El Carç · Còpia de les respostes del qüestionari',name:'El Carç · Direcció estratègica',body:report};
  if(report.length>45000) {
    msg.body='Adjunta trobaràs la còpia completa de les respostes del qüestionari d’El Carç.';
    msg.attachments=[Utilities.newBlob(report,'text/plain','El-Carc-respostes.txt')];
  }
  MailApp.sendEmail(msg);
}

function deliver_(sheet,row,column,recipient,report) {
  if(!recipient)return 'No sol·licitat';
  let status='Error';
  try {
    sheet.getRange(row,column).setValue('En curs');
    SpreadsheetApp.flush();
    sendReport_(recipient,report);
    status='Enviat';
  }catch(err){}
  try {sheet.getRange(row,column).setValue(status);SpreadsheetApp.flush()}catch(err){}
  return status;
}

function doPost(e) {
  let lock;
  try {
    const p=PROPERTIES(), token=e && e.parameter && e.parameter.codi;
    if(typeof token!=='string' || !/^[0-9a-f]{64}$/i.test(token)) throw new Error('Accés no vàlid');
    let soci='';
    for(let i=1;i<=3;i++) if(token===p.getProperty('SOCI_'+i)) soci='Soci '+i;
    if(!soci) throw new Error('Accés no vàlid');
    const raw=e.parameter.payload;
    if(typeof raw!=='string' || raw.length>1000000) throw new Error('Enviament no vàlid');
    const payload=JSON.parse(raw);
    const data=verifyPayload_(payload);
    const adminEmail=email_(p.getProperty('ADMIN_EMAIL')||'',false);
    const sheetId=p.getProperty('SHEET_ID');if(!sheetId)throw new Error('Servei no configurat');
    lock=LockService.getScriptLock();lock.waitLock(15000);
    const sheet=SpreadsheetApp.openById(sheetId).getSheetByName('Respostes');
    if(!sheet || sheet.getLastColumn()!==RESPONSE_COLUMNS || sheet.getRange(1,1).getValue()!=='ID enviament') throw new Error('Estructura del full incorrecta');
    const last=sheet.getLastRow();
    const previous=last>1?sheet.getRange(2,1,last-1,5).getValues():[];
    const match=previous.find(row=>row[0]===data.id);
    if(match) {
      if(match[4]!==soci) throw new Error('Identificador no vàlid');
      const status=sheet.getRange(previous.indexOf(match)+2,COPY_STATUS_COLUMN).getValue();
      return page_('Han quedat desades les teves respostes.'+(status==='Error'||status==='En curs'||status==='Pendent'?' No s’ha pogut confirmar l’enviament de la teva còpia per correu.':''));
    }
    const received=new Date();
    const row=[data.id,received,data.participant,data.version,soci,...data.values,...data.observations,data.notes,data.copyEmail,'Pendent',data.copyEmail?'Pendent':'No sol·licitat'];
    const dest=last+1;
    sheet.getRange(dest,1,1,row.length).setValues([row]);
    SpreadsheetApp.flush();
    if(sheet.getRange(dest,1).getValue()!==data.id)throw new Error('No s’ha confirmat el desament');
    let copyStatus=data.copyEmail?'Pendent':'No sol·licitat';
    try {
      const report=report_(payload,received);
      const adminStatus=deliver_(sheet,dest,ADMIN_STATUS_COLUMN,adminEmail,report);
      if(data.copyEmail) {
        if(data.copyEmail.toLowerCase()===adminEmail.toLowerCase()) {copyStatus=adminStatus;sheet.getRange(dest,COPY_STATUS_COLUMN).setValue(copyStatus);}
        else copyStatus=deliver_(sheet,dest,COPY_STATUS_COLUMN,data.copyEmail,report);
      }
    } catch(mailErr) {}
    return page_('Han quedat desades les teves respostes.'+(data.copyEmail&&copyStatus!=='Enviat'?' No s’ha pogut confirmar l’enviament de la teva còpia per correu.':''));
  } catch(err) {
    return page_('No s’han pogut confirmar les respostes. Torna al qüestionari i prova-ho de nou.');
  } finally {
    if(lock && lock.hasLock())lock.releaseLock();
  }
}

function page_(message) {
  return HtmlService.createHtmlOutput('<!doctype html><html lang="ca"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"><title>El Carç</title><style>body{margin:0;background:#f0f1eb;color:#242d26;font:16px/1.5 system-ui,sans-serif;display:grid;place-items:center;min-height:100vh}main{box-sizing:border-box;width:min(90%,560px);padding:36px 24px;background:#faf9f5;border:1px solid #d9dfd5;border-radius:14px;text-align:center}h1{font:normal clamp(22px,5vw,30px)/1.35 Georgia,serif;margin:0}</style></head><body><main><h1>'+message+'</h1></main></body></html>').setTitle('El Carç').addMetaTag('viewport','width=device-width, initial-scale=1');
}
