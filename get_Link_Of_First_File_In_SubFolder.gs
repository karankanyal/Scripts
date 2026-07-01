function getFirstImageFromSubfolders() {

  const PARENT_FOLDER_ID = "Parenet_Folder_ID";

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const parentFolder = DriveApp.getFolderById(PARENT_FOLDER_ID);

  const lastRow = sheet.getLastRow();

  for (let i = 2; i <= lastRow; i++) {

    const itemName = sheet.getRange(i, 2).getValue().toString().trim();

    if (!itemName) continue;

    let folderIterator = parentFolder.getFoldersByName(itemName);

    if (!folderIterator.hasNext()) {
      sheet.getRange(i, 8).setValue("Folder Not Found");
      continue;
    }

    let folder = folderIterator.next();

    let files = folder.getFiles();

    let imageFound = false;

    while (files.hasNext()) {
      let file = files.next();

      const mime = file.getMimeType();

      if (mime.startsWith("image/")) {
        sheet.getRange(i, 8).setValue(
          "https://drive.google.com/uc?export=view&id=" + file.getId()
        );
        imageFound = true;
        break; // First image only
      }
    }

    if (!imageFound) {
      sheet.getRange(i, 8).setValue("No Image Found");
    }
  }
}