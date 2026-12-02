/** Web app entry point and google.script.run API. */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Mantenimiento Comunitario')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
function apiGetAppData() { return getAppData_(); }
function apiSaveAsset(data) { return saveAsset_(data); }
function apiTrashAsset(id) { return trashAsset_(id); }
function apiSaveProgramming(data) { return saveProgramming_(data); }
function apiTrashProgramming(id) { return trashProgramming_(id); }
function apiSaveVisit(data) { return saveVisit_(data); }
function apiTrashVisit(id) { return trashVisit_(id); }
function apiGetReport(id) { return getReport_(id); }
function apiGeneratePdf(id) { return generatePdf_(id); }
function apiGetTrash() { return getTrash_(); }
function apiRestoreTrash(type, id) { return restoreTrash_(type, id); }
function apiPurgeTrash(type, id) { return purgeTrash_(type, id); }
function apiEmptyTrash() { return emptyTrash_(); }
function apiGetDriveFolder(id) { return getProgrammingFolderUrl_(id); }
// Small, explicit API surface; internal helpers use trailing underscores.
function include(filename) { return HtmlService.createHtmlOutputFromFile(filename).getContent(); }
