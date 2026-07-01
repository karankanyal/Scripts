function copyFoldersByName() {

  const SHEET_NAME = "sheet1";
  const COLUMN = 2;

  const SOURCE_PARENT_ID = "parent_Folder_Id";
  const DESTINATION_PARENT_ID = "child_Folder_Id_where_Folder_Needs_to_Be_Pasted";

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  const folderNames = sheet.getRange(2, COLUMN, sheet.getLastRow() - 1, 1)
                           .getValues()
                           .flat()
                           .filter(String);

  const sourceParent = DriveApp.getFolderById(SOURCE_PARENT_ID);
  const destinationParent = DriveApp.getFolderById(DESTINATION_PARENT_ID);

  folderNames.forEach(name => {

    const folders = sourceParent.getFoldersByName(name);

    if (!folders.hasNext()) {
      Logger.log("❌ Not Found: " + name);
      return;
    }

    const sourceFolder = folders.next();

    if (destinationParent.getFoldersByName(name).hasNext()) {
      Logger.log("⚠ Already Exists: " + name);
      return;
    }

    const newFolder = destinationParent.createFolder(name);
    copyFolder(sourceFolder, newFolder);

    Logger.log("✅ Copied: " + name);
  });
}


function copyFolder(source, destination) {

  // Copy files
  const files = source.getFiles();
  while (files.hasNext()) {
    const file = files.next();
    file.makeCopy(file.getName(), destination);
  }

  // Copy subfolders recursively
  const subfolders = source.getFolders();
  while (subfolders.hasNext()) {
    const sub = subfolders.next();
    const newSub = destination.createFolder(sub.getName());
    copyFolder(sub, newSub);
  }
}