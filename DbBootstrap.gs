/** Drive/Sheets provisioning. The five business sheets are repaired without discarding rows. */
const APP_SCHEMA = {
  Activos: ['IdA','TipoActivo','NumeroAlarma','Nombre','NombreExterno','AnoInstalacion','Comuna','Latitud','Longitud','Direccion','NombreResponsable','CelularResponsable','EstadoActual','Activo'],
  Programaciones: ['IdP','IdA','Prioridad','TipoActivo','Nombre','NombreExterno','FechaAsignacion','Anio','AnoInstalacion','Descripcion','EstadoVisita','ObservacionVisita','FechaCierre','IdUltimaVisita','Observacion','TotalVisitas','FechaUltimaVisita','URL_Carpeta_Drive','URL_Informe_PDF','Anulado'],
  Visitas: ['IdV','IdP','IdA','Nombre','ActividadesRealizadas','RequiereElementos','DetalleElementos','Coordinador','Tecnico1','Tecnico2','EstadoFinal','FechaVisita','Adjuntos_URLs','ActualizadoEn','Eliminado'],
  Catalogos: ['Coordinadores','Tecnicos','EstadosFinales','ListaElementos'],
  Auditoria: ['Timestamp','Usuario','Entidad','IdP','Accion','Detalle']
};
const DEFAULT_STATES = ['En Servicio','Fuera de Servicio','Requiere Elementos','En Seguimiento','Pendiente'];
const APP_ROOT_NAME = 'Mantenimiento_Alarmas_Camaras';
const APP_EVIDENCE_NAME = 'Evidencias_Por_IdP';
const APP_DB_NAME = 'BD_Mantenimiento_Comunitario';

function getOrCreateDb_() {
  const props = PropertiesService.getScriptProperties();
  let ss = null, id = props.getProperty('DB_ID');
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { props.deleteProperty('DB_ID'); } }
  if (!ss) {
    try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) { ss = null; }
    if (!ss) {
      const files = DriveApp.getFilesByName(APP_DB_NAME);
      while (files.hasNext()) { const f = files.next(); if (f.getMimeType() === MimeType.GOOGLE_SHEETS) { ss = SpreadsheetApp.openById(f.getId()); break; } }
    }
    if (!ss) ss = SpreadsheetApp.create(APP_DB_NAME);
    props.setProperty('DB_ID', ss.getId());
  }
  ensureSheets_(ss);
  ensureDriveFolders_();
  return ss;
}
function ensureSheets_(ss) {
  Object.keys(APP_SCHEMA).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    const headers = APP_SCHEMA[name], width = Math.max(sh.getLastColumn(), headers.length);
    const first = sh.getRange(1,1,1,Math.max(width,1)).getValues()[0];
    const hasData = sh.getLastRow() > 0 && first.some(v => String(v).trim() !== '');
    const matches = headers.every((h,i) => String(first[i] || '').trim() === h);
    if (hasData && !matches && sh.getLastRow() > 1) {
      // A deleted/overwritten header is restored above the intact existing records.
      sh.insertRowBefore(1);
      sh.getRange(1,1,1,headers.length).setValues([headers]);
    } else {
      sh.getRange(1,1,1,headers.length).setValues([headers]);
    }
    sh.setFrozenRows(1);
  });
}
function ensureDriveFolders_() {
  const props = PropertiesService.getScriptProperties();
  let root = getFolderCached_('ROOT_FOLDER_ID', APP_ROOT_NAME);
  let ev = getFolderCached_('EV_FOLDER_ID', APP_EVIDENCE_NAME, root);
  props.setProperty('ROOT_FOLDER_ID', root.getId()); props.setProperty('EV_FOLDER_ID', ev.getId());
  return {root:root, evidence:ev};
}
function getFolderCached_(key, name, parent) {
  const props = PropertiesService.getScriptProperties(), id = props.getProperty(key);
  if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) { props.deleteProperty(key); } }
  const iter = parent ? parent.getFoldersByName(name) : DriveApp.getFoldersByName(name);
  const folder = iter.hasNext() ? iter.next() : (parent ? parent.createFolder(name) : DriveApp.createFolder(name));
  props.setProperty(key, folder.getId()); return folder;
}
function getEvidenceRoot_() { getOrCreateDb_(); return DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('EV_FOLDER_ID')); }
function sheet_(name) { return getOrCreateDb_().getSheetByName(name); }
function headers_(sh) { return APP_SCHEMA[sh.getName()]; }
function records_(name) {
  const sh = sheet_(name), h = headers_(sh), last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2,1,last-1,h.length).getValues().map((row,i) => {
    const o = {_row:i+2}; h.forEach((key,j) => o[key] = serializeCell_(row[j])); return o;
  });
}
function serializeCell_(v) { return v instanceof Date ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd') : v; }
function rowObject_(sh, row) { const o={}; headers_(sh).forEach((k,i)=>o[k]=serializeCell_(row[i])); return o; }
function writeRecord_(sh, rowNumber, data) {
  const h=headers_(sh), old=rowNumber ? sh.getRange(rowNumber,1,1,h.length).getValues()[0] : new Array(h.length).fill('');
  h.forEach((key,i)=>{ if (Object.prototype.hasOwnProperty.call(data,key)) old[i]=data[key]; });
  if (rowNumber) sh.getRange(rowNumber,1,1,h.length).setValues([old]); else sh.appendRow(old);
  return rowNumber || sh.getLastRow();
}
function locateRecord_(name, key, value) { return records_(name).find(r=>String(r[key])===String(value)) || null; }
function lockRun_(fn) { const lock=LockService.getScriptLock(); lock.waitLock(15000); try { return fn(); } finally { lock.releaseLock(); } }
function audit_(entity,id,action,detail) {
  const user = (()=>{try{return Session.getActiveUser().getEmail() || 'Usuario';}catch(e){return 'Usuario';}})();
  sheet_('Auditoria').appendRow([new Date(),user,entity,id,action,String(detail||'')]);
}
function uniqueFolderForProgram_(idp, ida, name) {
  const root=getEvidenceRoot_(), folderName=`IdP_${safeName_(idp)}_IdA_${safeName_(ida)}_${safeName_(name)}`;
  const it=root.getFoldersByName(folderName); return it.hasNext()?it.next():root.createFolder(folderName);
}
function safeName_(v) { return String(v||'').replace(/[\\/:*?"<>|#%{}~&]/g,'_').slice(0,90) || 'sin_nombre'; }
function getDbId_() { getOrCreateDb_(); return PropertiesService.getScriptProperties().getProperty('DB_ID'); }
