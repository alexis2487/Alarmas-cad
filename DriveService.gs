/** Managed file recycle bin. Files remain recoverable in Drive until explicitly purged. */
const FILE_TRASH_FOLDER = 'Papelera_Archivos';
const FILE_TRASH_TAG = 'APP_FILE_TRASH:';
function fileTrashFolder_() { const root=getEvidenceRoot_(), it=root.getFoldersByName(FILE_TRASH_FOLDER); return it.hasNext()?it.next():root.createFolder(FILE_TRASH_FOLDER); }
function fileIdFromUrl_(url) { const m=String(url||'').match(/[-\w]{25,}/); return m?m[0]:''; }
function moveFileToAppTrash_(url, meta) {
  const id=fileIdFromUrl_(url); if(!id)return null;
  const file=DriveApp.getFileById(id); if(file.isTrashed())return null;
  const trash=fileTrashFolder_(), parents=file.getParents(), parentId=parents.hasNext()?parents.next().getId():'';
  const payload={...meta,fileId:id,url:file.getUrl(),name:file.getName(),parentId:parentId,description:file.getDescription()||'',trashedAt:new Date().toISOString()};
  file.setDescription(FILE_TRASH_TAG+JSON.stringify(payload));
  file.addFolder(trash); if(parentId)try{file.removeFolder(DriveApp.getFolderById(parentId));}catch(e){}
  return payload;
}
function fileTrashItems_() {
  const out=[], folder=fileTrashFolder_(), files=folder.getFiles();
  while(files.hasNext()){const f=files.next();try{const d=f.getDescription()||'';if(d.indexOf(FILE_TRASH_TAG)===0)out.push(JSON.parse(d.slice(FILE_TRASH_TAG.length)));}catch(e){}}
  return out;
}
function restoreManagedFile_(id) {
  const trash=fileTrashFolder_(), file=DriveApp.getFileById(id), d=file.getDescription()||'';
  if(d.indexOf(FILE_TRASH_TAG)!==0)throw Error('El archivo no está en la papelera de la aplicación.');
  const meta=JSON.parse(d.slice(FILE_TRASH_TAG.length));
  if(meta.parentId){const folder=DriveApp.getFolderById(meta.parentId);file.addFolder(folder);try{file.removeFolder(trash);}catch(e){}}
  file.setDescription(meta.description||'');
  return meta;
}
function permanentlyDeleteManagedFile_(id) { try{DriveApp.getFileById(id).setTrashed(true);}catch(e){} }
function getFileTrash_() { return fileTrashItems_(); }
function restoreFile_(id) { return lockRun_(()=>{const meta=restoreManagedFile_(id);restoreFileReference_(meta);audit_('Archivo',id,'Restaurar',meta.name);return {ok:true};}); }
function purgeFile_(id) { return lockRun_(()=>{const items=fileTrashItems_(),meta=items.find(x=>x.fileId===id);if(!meta)throw Error('Archivo no encontrado en la papelera.');permanentlyDeleteManagedFile_(id);audit_('Archivo',id,'Borrado definitivo',meta.name);return {ok:true};}); }
function restoreFileReference_(meta) {
  if(meta.kind==='pdf'){const p=locateRecord_('Programaciones','IdP',meta.IdP);if(p)writeRecord_(sheet_('Programaciones'),p._row,{URL_Informe_PDF:meta.url});}
  if(meta.kind==='evidence'){const v=locateRecord_('Visitas','IdV',meta.IdV);if(v){const urls=String(v.Adjuntos_URLs||'').split('\n').filter(Boolean);if(!urls.includes(meta.url))urls.push(meta.url);writeRecord_(sheet_('Visitas'),v._row,{Adjuntos_URLs:urls.join('\n')});}}
}
function trashReportFile_(idp) { return lockRun_(()=>{const p=locateRecord_('Programaciones','IdP',idp);if(!p||!p.URL_Informe_PDF)throw Error('No hay un informe PDF generado para esta programación.');moveFileToAppTrash_(p.URL_Informe_PDF,{kind:'pdf',IdP:idp});writeRecord_(sheet_('Programaciones'),p._row,{URL_Informe_PDF:''});audit_('Informe',idp,'Papelera','PDF');return {ok:true};}); }
function trashEvidence_(idv,url) { return lockRun_(()=>{const v=locateRecord_('Visitas','IdV',idv);if(!v)throw Error('No se encontró la visita.');const urls=String(v.Adjuntos_URLs||'').split('\n').filter(Boolean);if(!urls.includes(url))throw Error('El archivo no pertenece a esta visita.');moveFileToAppTrash_(url,{kind:'evidence',IdV:idv,IdP:v.IdP});writeRecord_(sheet_('Visitas'),v._row,{Adjuntos_URLs:urls.filter(x=>x!==url).join('\n')});audit_('Evidencia',idv,'Papelera',url);return {ok:true};}); }
function uploadEvidence_(idp,ida,name,files) {
  if(!files||!files.length)return [];
  const folder=uniqueFolderForProgram_(idp,ida,name), urls=[];
  files.forEach(item=>{const raw=String(item.data||'').replace(/^data:[^,]*;base64,/,'');if(!raw)return;const bytes=Utilities.base64Decode(raw),mime=String(item.mimeType||'application/octet-stream');const blob=Utilities.newBlob(bytes,mime,safeName_(item.name||'evidencia'));const file=folder.createFile(blob);try{file.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);}catch(e){}urls.push(file.getUrl());});
  return urls;
}
function getProgrammingFolderUrl_(idp) {const p=locateRecord_('Programaciones','IdP',idp);return p&&p.URL_Carpeta_Drive||'';}
function trashDriveUrls_(text,meta) {String(text||'').split(/\n/).filter(Boolean).forEach(url=>{try{moveFileToAppTrash_(url,meta||{kind:'orphan'});}catch(e){}});}
function trashProgramFolder_(idp) { /* Keep the folder; managed file trash preserves individual restoration. */ }
function generatePdf_(idp) {
  const bundle=getReport_(idp), template=HtmlService.createTemplateFromFile('PdfTemplate'); template.data=bundle;
  const html=template.evaluate().getContent();
  const pdf=Utilities.newBlob(html,'text/html','informe.html').getAs(MimeType.PDF).setName(`Informe_${safeName_(idp)}.pdf`);
  const p=bundle.program, folder=uniqueFolderForProgram_(p.IdP,p.IdA,p.Nombre), files=folder.getFilesByName(pdf.getName());
  while(files.hasNext()){const old=files.next();try{moveFileToAppTrash_(old.getUrl(),{kind:'pdf',IdP:idp});}catch(e){old.setTrashed(true);}}
  const file=folder.createFile(pdf);try{file.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);}catch(e){}
  lockRun_(()=>{const current=locateRecord_('Programaciones','IdP',idp);if(current)writeRecord_(sheet_('Programaciones'),current._row,{URL_Informe_PDF:file.getUrl()});audit_('Informe',idp,'Generar PDF',file.getUrl());});
  return {url:file.getUrl(),previewUrl:`https://drive.google.com/file/d/${file.getId()}/preview`,fileId:file.getId(),name:pdf.getName(),pdfBase64:Utilities.base64Encode(pdf.getBytes())};
}
