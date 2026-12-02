/** Per-program evidence, Drive cleanup, and consolidated PDF generation. */
function uploadEvidence_(idp,ida,name,files) {
  if(!files||!files.length)return [];
  const folder=uniqueFolderForProgram_(idp,ida,name), urls=[];
  files.forEach(item=>{
    const raw=String(item.data||'').replace(/^data:[^,]*;base64,/,'');if(!raw)return;
    const bytes=Utilities.base64Decode(raw), mime=String(item.mimeType||'application/octet-stream');
    const blob=Utilities.newBlob(bytes,mime,safeName_(item.name||'evidencia'));
    const file=folder.createFile(blob);try{file.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);}catch(e){}
    urls.push(file.getUrl());
  });
  return urls;
}
function getProgrammingFolderUrl_(idp) {const p=locateRecord_('Programaciones','IdP',idp);return p&&p.URL_Carpeta_Drive||'';}
function trashDriveUrls_(text) {String(text||'').split(/\n/).filter(Boolean).forEach(url=>{const m=String(url).match(/[-\w]{25,}/);if(m)try{DriveApp.getFileById(m[0]).setTrashed(true);}catch(e){}});}
function trashProgramFolder_(idp) {
  try {const root=getEvidenceRoot_(), folders=root.getFolders();while(folders.hasNext()){const f=folders.next();if(f.getName().indexOf('IdP_'+safeName_(idp)+'_')===0)f.setTrashed(true);}}catch(e){}
}
function generatePdf_(idp) {
  const bundle=getReport_(idp), template=HtmlService.createTemplateFromFile('PdfTemplate');
  template.data=bundle;
  const html=template.evaluate().getContent();
  const pdf=Utilities.newBlob(html,'text/html','informe.html').getAs(MimeType.PDF).setName(`Informe_${safeName_(idp)}.pdf`);
  const p=bundle.program, folder=uniqueFolderForProgram_(p.IdP,p.IdA,p.Nombre), files=folder.getFilesByName(pdf.getName());
  while(files.hasNext())files.next().setTrashed(true);
  const file=folder.createFile(pdf);try{file.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);}catch(e){}
  lockRun_(()=>{const current=locateRecord_('Programaciones','IdP',idp);if(current)writeRecord_(sheet_('Programaciones'),current._row,{URL_Informe_PDF:file.getUrl()});audit_('Informe',idp,'Generar PDF',file.getUrl());});
  return {url:file.getUrl(),name:pdf.getName(),pdfBase64:Utilities.base64Encode(pdf.getBytes())};
}
