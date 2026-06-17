const PARENT_FOLDER_ID = '12YK0uS6-GHnbCyi14jXYV5JJw_RZVViD'; 
const SHEET_NAME = 'Database';

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('GLS Kananga Smart File System')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(['Collection Date', 'Name of Depositor', 'Time Deposited', 'Name of Bank', 'Total Collection', 'File Name', 'Category', 'Mode', 'Drive Link', 'File Type']);
  }
  return sheet;
}

function getExistingFolders() {
  try {
    const parentFolder = DriveApp.getFolderById(PARENT_FOLDER_ID);
    const subFolders = parentFolder.getFolders();
    const folderList = [];
    while (subFolders.hasNext()) {
      folderList.push(subFolders.next().getName());
    }
    return { success: true, folders: folderList.sort() };
  } catch(e) {
    return { success: false, error: e.toString() };
  }
}

function createFolderExplicitly(folderName) {
  try {
    const parentFolder = DriveApp.getFolderById(PARENT_FOLDER_ID);
    const subFolders = parentFolder.getFoldersByName(folderName);
    if (subFolders.hasNext()) {
      return { success: true, folderId: subFolders.next().getId(), name: folderName };
    }
    const newFolder = parentFolder.createFolder(folderName);
    try {
      newFolder.setSharing(DriveApp.Access.ANYONE, DriveApp.Permission.VIEW);
    } catch(e) {
      console.warn("Folder sharing bypassed: " + e.toString());
    }
    return { success: true, folderId: newFolder.getId(), name: folderName };
  } catch(e) {
    return { success: false, error: e.toString() };
  }
}

function uploadFile(base64Data, fileName, folderName, description, collectionDate, targetFolderId) {
  try {
    let targetFolder;
    if (targetFolderId) {
      targetFolder = DriveApp.getFolderById(targetFolderId);
    } else {
      const parentFolder = DriveApp.getFolderById(PARENT_FOLDER_ID);
      const subFolders = parentFolder.getFoldersByName(folderName);
      if (subFolders.hasNext()) {
        targetFolder = subFolders.next();
      } else {
        targetFolder = parentFolder.createFolder(folderName);
        targetFolder.setSharing(DriveApp.Access.ANYONE, DriveApp.Permission.VIEW);
      }
    }
    
    const splitData = base64Data.split(',');
    const contentType = splitData[0].match(/data:(.*?);/)[1];
    const rawBytes = Utilities.base64Decode(splitData[1]);
    
    const blob = Utilities.newBlob(rawBytes, contentType, fileName);
    const file = targetFolder.createFile(blob);
    
    try {
      file.setSharing(DriveApp.Access.ANYONE, DriveApp.Permission.VIEW);
    } catch(e) {
      console.warn("File sharing bypassed: " + e.toString());
    }
    
    const fileId = file.getId();
    const fileUrl = `https://drive.google.com/thumbnail?sz=w1000&id=${fileId}`;
    const fileType = determineFileType(fileName, contentType);
    
    saveToSheet(collectionDate, fileName, folderName, description, 'Upload', fileUrl, fileType);
    return { success: true, url: fileUrl };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

function saveLink(fileName, category, description, driveLink, collectionDate) {
  try {
    let cleanLink = driveLink;
    let fileId = '';
    if (driveLink.includes('/file/d/')) {
      fileId = driveLink.split('/file/d/')[1].split('/')[0];
    } else if (driveLink.includes('?id=')) {
      fileId = driveLink.split('id=')[1].split('&')[0];
    }
    if (fileId) {
      cleanLink = `https://drive.google.com/thumbnail?sz=w1000&id=${fileId}`;
    }
    const fileType = determineFileType(fileName, '');
    saveToSheet(collectionDate, fileName, category, description, 'Link', cleanLink, fileType);
    return { success: true };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

function determineFileType(fileName, contentType) {
  const ext = fileName.split('.').pop().toLowerCase();
  if (['jpg', 'jpeg', 'png', 'gif', 'webp', 'bmp'].includes(ext) || (contentType && contentType.includes('image'))) {
    return 'Image';
  }
  if (ext === 'pdf' || (contentType && contentType.includes('pdf'))) {
    return 'PDF';
  }
  if (['doc', 'docx'].includes(ext)) return 'Document (Word)';
  if (['xls', 'xlsx', 'csv'].includes(ext)) return 'Document (Excel)';
  return 'Document';
}

function saveToSheet(collectionDate, name, category, desc, mode, link, type) {
  const sheet = getSheet();
  let depositor = '';
  let timeDeposited = '';
  let bankName = '';
  let totalCollection = '';
  
  if (desc) {
    const extract = (field) => {
      const regex = new RegExp(field + ':\\s*\\[(.*?)\\]');
      const match = desc.match(regex);
      return match ? match[1].trim() : '';
    };
    depositor = extract('NAME OF DEPOSITOR');
    timeDeposited = extract('TIME DEPOSITED');
    bankName = extract('NAME OF BANK');
    totalCollection = extract('AMOUNT');
  }

  sheet.appendRow([
    collectionDate,   
    depositor,        
    timeDeposited,    
    bankName,         
    totalCollection,  
    name,             
    category,         
    mode,             
    link,             
    type              
  ]);
}

function getSystemData() {
  try {
    const sheet = getSheet();
    const rows = sheet.getDataRange().getValues();
    rows.shift(); 
    
    const files = rows.map((row, index) => {
      let formattedDate = '';
      if (row[0]) {
        try {
          formattedDate = Utilities.formatDate(new Date(row[0]), Session.getScriptTimeZone(), "yyyy-MM-dd");
        } catch(e) {
          formattedDate = row[0].toString();
        }
      }
      
      const simulatedDesc = `NAME OF DEPOSITOR:[${row[1] || ''}] | TIME DEPOSITED:[${row[2] || ''}] | NAME OF BANK:[${row[3] || ''}] | DATE OF COLLECTION:[${formattedDate}] | AMOUNT:[${row[4] || ''}]`;
      
      return {
        rowId: index + 2,
        date: formattedDate,
        name: row[5] || 'No Name',
        category: row[6] || 'Uncategorized',
        description: simulatedDesc,
        mode: row[7] || 'Link',
        link: row[8] || '#',
        type: row[9] || 'Document'
      };
    }).reverse();

    const stats = { total: files.length };
    return { success: true, files: files, stats: stats };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

function deleteRecord(rowId) {
  try {
    const sheet = getSheet();
    sheet.deleteRow(rowId);
    return { success: true };
  } catch(e) {
    return { success: false, error: e.toString() };
  }
}
