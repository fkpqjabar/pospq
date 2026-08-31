/**
 * Service Upload Berkas ke Google Drive
 */
function saveFileToDrive(fileObj, folderName) {
  if (!fileObj || !fileObj.base64) return '';
  try {
    const folders = DriveApp.getFoldersByName(folderName);
    let folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);
    
    const bytes = Utilities.base64Decode(fileObj.base64);
    const blob = Utilities.newBlob(bytes, fileObj.mimeType, `${Date.now()}_${fileObj.fileName}`);
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return file.getUrl();
  } catch (e) {
    return `ERROR_UPLOAD: ${e.message}`;
  }
}

function getOrCreateFolder(folderName) {
  const rootFolder = DriveApp.getRootFolder();
  const parentFolderSearch = rootFolder.getFoldersByName('POSPQ_JABAR_BERKAS');
  let parentFolder;

  if (parentFolderSearch.hasNext()) {
    parentFolder = parentFolderSearch.next();
  } else {
    parentFolder = rootFolder.createFolder('POSPQ_JABAR_BERKAS');
  }

  const subFolderSearch = parentFolder.getFoldersByName(folderName);
  if (subFolderSearch.hasNext()) {
    return subFolderSearch.next();
  }
  return parentFolder.createFolder(folderName);
}