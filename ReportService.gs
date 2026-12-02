/** CRUD, synchronization, audit, and recycle-bin logic. All writes are serialized with ScriptLock. */
function getAppData_() {
  getOrCreateDb_();
  const assets=records_('Activos').filter(x=>String(x.Activo).toUpperCase()==='SI');
  const programs=records_('Programaciones').filter(x=>String(x.Anulado).toUpperCase()!=='SI');
  const visits=records_('Visitas').filter(x=>String(x.Eliminado).toUpperCase()!=='SI');
  const catRows=records_('Catalogos');
  const catalogs={Coordinadores:[],Tecnicos:[],EstadosFinales:[],ListaElementos:[]};
  catRows.forEach(row=>Object.keys(catalogs).forEach(k=>{const v=String(row[k]||'').trim();if(v&&!catalogs[k].includes(v))catalogs[k].push(v);}));
  if (!catalogs.EstadosFinales.length) catalogs.EstadosFinales=DEFAULT_STATES.slice();
  return {assets:assets,programs:programs,visits:visits,catalogs:catalogs,trashCount:records_('Programaciones').filter(x=>String(x.Anulado).toUpperCase()==='SI').length+records_('Visitas').filter(x=>String(x.Eliminado).toUpperCase()==='SI').length+records_('Activos').filter(x=>String(x.Activo).toUpperCase()!=='SI').length,dbId:getDbId_()};
}
function saveAsset_(d) { return lockRun_(()=>{
  const sh=sheet_('Activos'), id=String(d.IdA||'').trim()||('A-'+Utilities.getUuid().slice(0,8).toUpperCase());
  const existing=locateRecord_('Activos','IdA',id); const row={...d,IdA:id,Activo:'SI',EstadoActual:d.EstadoActual||'Sin reporte'};
  writeRecord_(sh,existing&&existing._row,row); audit_('Equipo',id,existing?'Editar':'Crear',row.Nombre); return {ok:true,id:id};
}); }
function trashAsset_(id) { return lockRun_(()=>{const a=locateRecord_('Activos','IdA',id);if(!a)throw Error('No se encontró el equipo.');writeRecord_(sheet_('Activos'),a._row,{Activo:'NO'});audit_('Equipo',id,'Papelera','');return {ok:true};});}
function saveProgramming_(d) { return lockRun_(()=>{
  const a=locateRecord_('Activos','IdA',d.IdA);if(!a||String(a.Activo).toUpperCase()!=='SI')throw Error('Selecciona un equipo activo.');
  const sh=sheet_('Programaciones'),id=String(d.IdP||'').trim()||('P-'+Utilities.getUuid().slice(0,8).toUpperCase()),old=locateRecord_('Programaciones','IdP',id);
  const p={...d,IdP:id,IdA:a.IdA,TipoActivo:a.TipoActivo,Nombre:a.Nombre,NombreExterno:a.NombreExterno,Anio:new Date().getFullYear(),AnoInstalacion:a.AnoInstalacion,FechaAsignacion:d.FechaAsignacion||today_(),EstadoVisita:old?old.EstadoVisita:'Sin reporte',TotalVisitas:old?old.TotalVisitas:0,Anulado:'NO'};
  const folder=uniqueFolderForProgram_(id,a.IdA,a.Nombre);p.URL_Carpeta_Drive=folder.getUrl();
  writeRecord_(sh,old&&old._row,p); audit_('Programación',id,old?'Editar':'Crear',p.Descripcion); syncProgram_(id); return {ok:true,id:id};
}); }
function trashProgramming_(id) { return lockRun_(()=>{const p=locateRecord_('Programaciones','IdP',id);if(!p)throw Error('No se encontró la programación.');writeRecord_(sheet_('Programaciones'),p._row,{Anulado:'SI'});audit_('Programación',id,'Papelera','');return {ok:true};});}
function saveVisit_(d) { return lockRun_(()=>{
  const p=locateRecord_('Programaciones','IdP',d.IdP);if(!p||String(p.Anulado).toUpperCase()==='SI')throw Error('La programación no está activa.');
  if(!String(d.ActividadesRealizadas||'').trim())throw Error('Actividades realizadas es obligatorio.');
  const sh=sheet_('Visitas'), existing=d.IdV?locateRecord_('Visitas','IdV',d.IdV):null;
  const active=records_('Visitas').filter(v=>String(v.IdP)===String(d.IdP));
  const number=active.reduce((n,v)=>Math.max(n,parseInt(String(v.IdV).split('-').pop(),10)||0),0)+1;
  const id=existing?existing.IdV:`V-${d.IdP}-${String(number).padStart(2,'0')}`;
  const priorUrls=existing?String(existing.Adjuntos_URLs||'').split('\n').filter(Boolean):[];
  const uploaded=uploadEvidence_(d.IdP,p.IdA,p.Nombre,d.files||[]);
  const urls=[...new Set(priorUrls.concat(uploaded))];
  const row={IdV:id,IdP:d.IdP,IdA:p.IdA,Nombre:p.Nombre,ActividadesRealizadas:String(d.ActividadesRealizadas).trim(),RequiereElementos:d.RequiereElementos==='SI'?'SI':'NO',DetalleElementos:d.RequiereElementos==='SI'?String(d.DetalleElementos||''):'',Coordinador:String(d.Coordinador||''),Tecnico1:String(d.Tecnico1||''),Tecnico2:String(d.Tecnico2||''),EstadoFinal:d.EstadoFinal||DEFAULT_STATES[0],FechaVisita:d.FechaVisita||today_(),Adjuntos_URLs:urls.join('\n'),ActualizadoEn:new Date(),Eliminado:'NO'};
  writeRecord_(sh,existing&&existing._row,row);audit_('Visita',id,existing?'Editar':'Crear',row.EstadoFinal);syncProgram_(d.IdP);return {ok:true,id:id};
}); }
function trashVisit_(id) { return lockRun_(()=>{const v=locateRecord_('Visitas','IdV',id);if(!v)throw Error('No se encontró la visita.');writeRecord_(sheet_('Visitas'),v._row,{Eliminado:'SI'});syncProgram_(v.IdP);audit_('Visita',id,'Papelera','');return {ok:true};});}
function syncProgram_(idp) {
  const p=locateRecord_('Programaciones','IdP',idp);if(!p)return;
  const active=records_('Visitas').filter(v=>String(v.IdP)===String(idp)&&String(v.Eliminado).toUpperCase()!=='SI').sort((a,b)=>String(a.FechaVisita||'').localeCompare(String(b.FechaVisita||''))||String(a.ActualizadoEn||'').localeCompare(String(b.ActualizadoEn||'')));
  if(!active.length)writeRecord_(sheet_('Programaciones'),p._row,{EstadoVisita:'Sin reporte',TotalVisitas:0,FechaCierre:'',IdUltimaVisita:'',ObservacionVisita:'',FechaUltimaVisita:''});
  else {const last=active[active.length-1],done=last.EstadoFinal==='En Servicio';writeRecord_(sheet_('Programaciones'),p._row,{EstadoVisita:done?'Ejecutado':'En Proceso',TotalVisitas:active.length,FechaCierre:done?(last.FechaVisita||today_()):'',IdUltimaVisita:last.IdV,ObservacionVisita:last.ActividadesRealizadas,FechaUltimaVisita:last.FechaVisita||''});}
  const a=locateRecord_('Activos','IdA',p.IdA);if(a)writeRecord_(sheet_('Activos'),a._row,{EstadoActual:active.length?active[active.length-1].EstadoFinal:'Sin reporte'});
}
function getReport_(id) { const p=locateRecord_('Programaciones','IdP',id);if(!p)throw Error('No se encontró la programación.');const visits=records_('Visitas').filter(v=>String(v.IdP)===String(id)&&String(v.Eliminado).toUpperCase()!=='SI').sort((a,b)=>String(a.FechaVisita||'').localeCompare(String(b.FechaVisita||'')));return {program:p,visits:visits,folderUrl:p.URL_Carpeta_Drive||getProgrammingFolderUrl_(id)}; }
function getTrash_() { return {programs:records_('Programaciones').filter(x=>x.Anulado==='SI'),visits:records_('Visitas').filter(x=>x.Eliminado==='SI'),assets:records_('Activos').filter(x=>x.Activo!=='SI')}; }
function restoreTrash_(type,id) { return lockRun_(()=>{
  if(type==='program'){const x=locateRecord_('Programaciones','IdP',id);if(!x)throw Error('No encontrado');writeRecord_(sheet_('Programaciones'),x._row,{Anulado:'NO'});syncProgram_(id);}
  else if(type==='visit'){const x=locateRecord_('Visitas','IdV',id);if(!x)throw Error('No encontrado');writeRecord_(sheet_('Visitas'),x._row,{Eliminado:'NO'});syncProgram_(x.IdP);}
  else {const x=locateRecord_('Activos','IdA',id);if(!x)throw Error('No encontrado');writeRecord_(sheet_('Activos'),x._row,{Activo:'SI'});}
  audit_('Papelera',id,'Restaurar',type);return {ok:true};
}); }
function purgeTrash_(type,id) { return lockRun_(()=>{purgeOne_(type,id);return {ok:true};}); }
function emptyTrash_() { return lockRun_(()=>{const t=getTrash_();t.visits.forEach(x=>purgeOne_('visit',x.IdV));t.programs.forEach(x=>purgeOne_('program',x.IdP));t.assets.forEach(x=>purgeOne_('asset',x.IdA));return {ok:true};}); }
function purgeOne_(type,id) {
  const table=type==='program'?'Programaciones':type==='visit'?'Visitas':'Activos',key=type==='program'?'IdP':type==='visit'?'IdV':'IdA',x=locateRecord_(table,key,id);if(!x)return;
  if(type==='visit') trashDriveUrls_(x.Adjuntos_URLs);
  if(type==='program') {records_('Visitas').filter(v=>String(v.IdP)===String(id)).forEach(v=>trashDriveUrls_(v.Adjuntos_URLs));trashProgramFolder_(id);}
  sheet_(table).deleteRow(x._row);audit_(table,id,'Borrado definitivo','');
}
function today_(){return Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyy-MM-dd');}
