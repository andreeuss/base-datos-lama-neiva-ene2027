// L.A.M.A. Neiva V4.1 — receptor de fichas. Sin credenciales ni IDs privados en GitHub.
const CAMPOS = [
  "LAMA Nombre del Capítulo",
  "Nombres del Miembro",
  "Apellidos del Miembro",
  "Número Celular",
  "Correo Electrónico",
  "Fecha de Ingreso",
  "Dirección Residencia",
  "Cuidad Residencia",
  "Estatus de Miembro",
  "Tipo de Miembro",
  "¿Tiene el miembro un segundo chaleco?",
  "Fecha de Nacimiento",
  "Nombres Pareja",
  "Apellidos Pareja",
  "Número Celular Pareja",
  "Contacto emergancia",
  "Parentezco",
  "Celular Contato Emergancia",
  "Marca Moto 1",
  "Referencia Moto 1",
  "Modelo Moto 1",
  "Placa Moto 1",
  "Marca Moto 2",
  "Referencia Moto 2",
  "Modelo Moto 2",
  "Placa Moto 2",
  "Alertas / Alergias a tener en Cuenta",
  "RH"
];
const REGLAS = {
  "Nombres del Miembro": {
    "type": "text"
  },
  "Apellidos del Miembro": {
    "type": "text"
  },
  "Número Celular": {
    "type": "tel"
  },
  "Correo Electrónico": {
    "type": "email"
  },
  "Fecha de Nacimiento": {
    "type": "dateText"
  },
  "Cuidad Residencia": {
    "type": "text"
  },
  "Dirección Residencia": {
    "type": "text"
  },
  "Estatus de Miembro": {
    "type": "select",
    "options": [
      "Full Color Member",
      "Prospect",
      "Probate"
    ]
  },
  "Tipo de Miembro": {
    "type": "select",
    "options": [
      "Miembro Activo Motociclista",
      "Presidente",
      "Vice Presidente",
      "Tesorero",
      "Gerente De Negocios",
      "Secretario",
      "Oficial De Turismo De Motor",
      "Esposa Con Chaleco",
      "Esposa Sin Chaleco",
      "Asociado",
      "Desactivado",
      "Permiso de Ausencia",
      "Jubilado"
    ]
  },
  "Fecha de Ingreso": {
    "type": "dateText"
  },
  "¿Tiene el miembro un segundo chaleco?": {
    "type": "select",
    "options": [
      "Si",
      "No"
    ]
  },
  "Contacto emergancia": {
    "type": "text"
  },
  "Parentezco": {
    "type": "select",
    "options": [
      "Esposo/a",
      "Pareja",
      "Hijo/a",
      "Padre / Madre",
      "Hermano/a",
      "Amigo/a",
      "Otro"
    ]
  },
  "Celular Contato Emergancia": {
    "type": "tel"
  },
  "Nombres Pareja": {
    "type": "text"
  },
  "Apellidos Pareja": {
    "type": "text"
  },
  "Número Celular Pareja": {
    "type": "tel"
  },
  "Marca Moto 1": {
    "type": "text"
  },
  "Referencia Moto 1": {
    "type": "text"
  },
  "Modelo Moto 1": {
    "type": "year"
  },
  "Placa Moto 1": {
    "type": "plate"
  },
  "Marca Moto 2": {
    "type": "text"
  },
  "Referencia Moto 2": {
    "type": "text"
  },
  "Modelo Moto 2": {
    "type": "year"
  },
  "Placa Moto 2": {
    "type": "plate"
  },
  "RH": {
    "type": "select",
    "options": [
      "O +",
      "O -",
      "A +",
      "A -",
      "B +",
      "B -",
      "AB +",
      "AB -",
      "No lo sé"
    ]
  },
  "Alertas / Alergias a tener en Cuenta": {
    "type": "textarea"
  }
};
const ENCABEZADOS = ['ID de registro','Marca temporal',...CAMPOS,'Autorización datos personales','Autorización datos de salud','Registra pareja','Registra moto 1','Registra moto 2','Fecha de Nacimiento Pareja','Estatus de Pareja','Precisión de fecha de ingreso'];

const ZONA='America/Bogota';
const PAREJA=['Nombres Pareja','Apellidos Pareja','Número Celular Pareja'];
const MOTO1=['Marca Moto 1','Referencia Moto 1','Modelo Moto 1','Placa Moto 1'];
const MOTO2=['Marca Moto 2','Referencia Moto 2','Modelo Moto 2','Placa Moto 2'];
const SALUD=['Alertas / Alergias a tener en Cuenta','RH'];

// Ejecutar SOLO desde el editor del proyecto vinculado a la hoja oficial.
// Las funciones con sufijo _ no se exponen a google.script.run.
function configurar_(){
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  if(!ss)throw new Error('Abre Extensiones > Apps Script desde el Directorio privado 2027.');
  ['Pruebas','Actualizaciones 2027'].forEach(n=>comprobarHoja_(ss.getSheetByName(n)));
  const p=PropertiesService.getScriptProperties();
  if(p.getProperty('SPREADSHEET_ID')&&p.getProperty('SPREADSHEET_ID')!==ss.getId())throw new Error('Ya existe una configuración diferente.');
  if(!p.getProperty('SPREADSHEET_ID'))p.setProperties({SPREADSHEET_ID:ss.getId(),MODO:'PRUEBAS',CODIGO:codigoNuevo_()});
  console.log('Modo: '+p.getProperty('MODO')+'. Código de acceso: '+p.getProperty('CODIGO'));
}
function codigoNuevo_(){return Utilities.getUuid().replace(/-/g,'').slice(0,20).toUpperCase();}
function activarProduccion_(){
  const p=PropertiesService.getScriptProperties();
  if(!p.getProperty('SPREADSHEET_ID'))throw new Error('Ejecuta configurar_ primero.');
  p.setProperty('MODO','PRODUCCION');
  p.deleteProperty('CODIGO');
  console.log('Producción activada. Acceso por enlace, sin código.');
}
function volverAPruebas_(){
  const p=PropertiesService.getScriptProperties();
  if(!p.getProperty('SPREADSHEET_ID'))throw new Error('Ejecuta configurar_ primero.');
  p.setProperties({MODO:'PRUEBAS',CODIGO:codigoNuevo_()});
  console.log('Pruebas activadas. Nuevo código de acceso: '+p.getProperty('CODIGO'));
}
function doGet(){return ContentService.createTextOutput('LAMA Neiva V4.1.1 — servicio de recepción.').setMimeType(ContentService.MimeType.TEXT);}
function doPost(e){
  let result;
  try{
    const raw=e&&e.parameter&&e.parameter.payload;
    if(typeof raw!=='string'||raw.length>20000)throw new Error('Solicitud inválida.');
    result=registrar_(JSON.parse(raw));
  }catch(err){result={ok:false,message:'No se pudo procesar la solicitud.'};}
  return comprobante_(result);
}
function comprobarHoja_(sheet){
  if(!sheet||sheet.getMaxColumns()<ENCABEZADOS.length)throw new Error('Hoja no disponible.');
  const row=sheet.getRange(1,1,1,ENCABEZADOS.length).getDisplayValues()[0];
  if(row[0]!=='ID de registro'||new Set(row).size!==ENCABEZADOS.length||ENCABEZADOS.some(k=>!row.includes(k)))throw new Error('Los encabezados no coinciden.');
  return row;
}
function fechaISO_(v){
  const m=/^(\d{2})\/(\d{2})\/(\d{4})$/.exec(v);
  if(!m)return '';
  const day=Number(m[1]),month=Number(m[2]),year=Number(m[3]),d=new Date(Date.UTC(year,month-1,day));
  if(year<1900||d.getUTCFullYear()!==year||d.getUTCMonth()!==month-1||d.getUTCDate()!==day)return '';
  const iso=m[3]+'-'+m[2]+'-'+m[1];
  return iso<=Utilities.formatDate(new Date(),ZONA,'yyyy-MM-dd')?iso:'';
}
function validar_(p,modo){
  if(!p||typeof p.id!=='string'||!/^[a-f0-9-]{32,36}$/i.test(p.id)||p.consent!==true||!p.data||typeof p.data!=='object'||Array.isArray(p.data))return {error:'Ficha o autorización inválida.'};
  const nueva=p.environment==='PRODUCCION_V41';
  const precision=nueva?p.data['Precisión de fecha de ingreso']:'Sin confirmar (V4.0)';
  if(nueva&&!['Exacta','Aproximada','Desconocida'].includes(precision))return {error:'Selecciona cómo recuerdas la fecha de ingreso.'};
  const c=p.choices;
  if(!c||typeof c.partner!=='boolean'||typeof c.moto1!=='boolean'||typeof c.health!=='boolean'||(c.moto1&&typeof c.moto2!=='boolean')||(!c.moto1&&c.moto2!==null&&c.moto2!==false)||p.healthConsent!==c.health)return {error:'Responde las preguntas Sí o No y revisa la autorización de salud.'};
  const ocultos=new Set([...(c.partner?[]:PAREJA),...(c.moto1?[]:MOTO1),...(c.moto1&&c.moto2?[]:MOTO2),...(c.health?[]:SALUD)]);
  const out={'LAMA Nombre del Capítulo':'Neiva'};
  for(const k of CAMPOS.slice(1)){
    if(ocultos.has(k)||(k==='Fecha de Ingreso'&&precision==='Desconocida')){out[k]='';continue;}
    const rule=REGLAS[k],raw=p.data[k];
    if(typeof raw!=='string')return {error:'Falta completar: '+k};
    const v=raw.trim(),max=rule.type==='textarea'?500:120;
    if(!v||v.length>max)return {error:'Completa correctamente: '+k};
    if(rule.type==='tel'&&!/^3\d{9}$/.test(v))return {error:'Celular inválido: '+k};
    if(rule.type==='email'&&!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(v))return {error:'Correo electrónico inválido.'};
    if(rule.type==='dateText'&&!fechaISO_(v))return {error:'Fecha inválida: '+k};
    if(rule.type==='year'&&(!/^\d{4}$/.test(v)||+v<1900||+v>Number(Utilities.formatDate(new Date(),ZONA,'yyyy'))+1))return {error:'Año inválido: '+k};
    if(rule.type==='plate'&&!/^[A-Z0-9]{5,8}$/.test(v))return {error:'Placa inválida: '+k};
    if(rule.type==='select'&&!rule.options.includes(v))return {error:'Selecciona una opción válida: '+k};
    out[k]=v;
  }
  if(out['Fecha de Ingreso']&&fechaISO_(out['Fecha de Ingreso'])<fechaISO_(out['Fecha de Nacimiento']))return {error:'La fecha de ingreso no puede ser anterior al nacimiento.'};
  if(modo==='PRUEBAS'&&!/^PRUEBA\b/i.test(out['Nombres del Miembro']))return {error:'Ambiente de pruebas: usa nombres ficticios que comiencen por PRUEBA.'};
  if(modo==='PRODUCCION'&&/^PRUEBA\b/i.test(out['Nombres del Miembro']))return {error:'No se admiten fichas de prueba en producción.'};
  const fechaPareja=nueva&&c.partner?p.data['Fecha de Nacimiento Pareja']:'';
  const estatusPareja=nueva&&c.partner?p.data['Estatus de Pareja']:'';
  if(nueva&&c.partner&&(typeof fechaPareja!=='string'||!fechaISO_(fechaPareja)||!['Pareja Con Chaleco','Pareja Sin Chaleco'].includes(estatusPareja)))return {error:'Completa la fecha de nacimiento y el estatus de tu pareja.'};
  return {data:out,choices:c,extras:[fechaPareja,estatusPareja,precision]};
}
function celdaSegura_(v){const s=String(v);return /^[\s]*[=+\-@]/.test(s)?"'"+s:s;}
function registrar_(p){
  const props=PropertiesService.getScriptProperties(),modo=props.getProperty('MODO'),id=props.getProperty('SPREADSHEET_ID'),codigo=props.getProperty('CODIGO');
  if(!id||!['PRUEBAS','PRODUCCION'].includes(modo))return {ok:false,message:'Servicio pendiente de configuración.'};
  if(!p||(p.environment!==modo&&!(modo==='PRODUCCION'&&p.environment==='PRODUCCION_V41')))return {ok:false,message:'El ambiente de recepción no coincide. Abre el enlace oficial actualizado.'};
  if(modo==='PRUEBAS'&&(!codigo||typeof p.invite!=='string'||p.invite.trim()!==codigo))return {ok:false,message:'Código de acceso de pruebas incorrecto.'};
  if(modo==='PRODUCCION'&&p.website!=='')return {ok:false,message:'Solicitud no válida.'};
  const v=validar_(p,modo);
  if(v.error)return {ok:false,message:v.error};
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(15000))return {ok:false,message:'Servicio ocupado. Intenta de nuevo con la misma ficha.'};
  try{
    const sheet=SpreadsheetApp.openById(id).getSheetByName(modo==='PRUEBAS'?'Pruebas':'Actualizaciones 2027');
    const orden=comprobarHoja_(sheet);
    const last=sheet.getLastRow(),reg=p.id.toLowerCase();
    if(last>1&&sheet.getRange(2,1,last-1,1).createTextFinder(reg).matchEntireCell(true).matchCase(true).findNext())return {ok:true,receipt:reg,mode:modo};
    if(modo==='PRODUCCION'){
      const cache=CacheService.getScriptCache(),key='rate:'+Math.floor(Date.now()/60000);
      const count=Number(cache.get(key)||0);
      if(count>=30)return {ok:false,message:'Hay muchos envíos en este momento. Intenta nuevamente en un minuto.'};
      cache.put(key,String(count+1),120);
    }
    const yn=x=>x?'Sí':'No';
    const valores=[reg,Utilities.formatDate(new Date(),ZONA,'yyyy-MM-dd HH:mm:ss'),...CAMPOS.map(k=>celdaSegura_(v.data[k])), 'Sí',yn(v.choices.health),yn(v.choices.partner),yn(v.choices.moto1),v.choices.moto1?yn(v.choices.moto2):'No aplica',...v.extras.map(celdaSegura_)];
    const porCampo=new Map(ENCABEZADOS.map((k,i)=>[k,valores[i]]));
    const row=orden.map(k=>porCampo.get(k));
    if(last>=sheet.getMaxRows())sheet.insertRowsAfter(sheet.getMaxRows(),100);
    sheet.getRange(last+1,1,1,row.length).setNumberFormat('@').setValues([row]);
    SpreadsheetApp.flush();
    return {ok:true,receipt:reg,mode:modo};
  }catch(err){return {ok:false,message:'No se pudo confirmar el registro. Intenta de nuevo con la misma ficha.'};}
  finally{lock.releaseLock();}
}
function escapeHTML_(s){return String(s||'').replace(/[&<>"']/g,ch=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[ch]));}
function comprobante_(r){
  const ok=r.ok===true, heading=ok?'¡Ficha recibida!':'No se confirmó el registro',body=ok?'Comprobante: '+escapeHTML_(r.receipt)+'<br>Ambiente: '+escapeHTML_(r.mode):escapeHTML_(r.message);
  return HtmlService.createHtmlOutput('<!doctype html><html lang="es"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Recepción LAMA Neiva</title></head><body style="font:20px/1.5 system-ui;background:#f5f3ed;color:#191919;padding:20px"><main style="max-width:560px;margin:auto;background:white;padding:24px;border:2px solid #d9a600;border-radius:18px"><h1>'+heading+'</h1><p style="overflow-wrap:anywhere">'+body+'</p><p>'+(ok?'Puedes cerrar esta pestaña.':'Regresa al formulario para corregir o reintentar sin perder tus datos.')+'</p></main></body></html>');
}
