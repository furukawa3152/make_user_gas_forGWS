function createSharedDrivesFoldersAndPermissions() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const driveSheet = ss.getSheetByName('drive');
  const groupMasterSheet = ss.getSheetByName('グループマスタ');

  const groupMap = getGroupMapFromSheet_(groupMasterSheet);
  const data = driveSheet.getDataRange().getValues();

  let currentDriveId = null;
  let currentDriveName = null;

  // 5行目から処理
  for (let i = 4; i < data.length; i++) {
    const row = data[i];

    const driveName = row[0];   // A列：第1階層＝共有ドライブ名
    const folderName = row[1];  // B列：第2階層＝子フォルダ名

    const manager = row[3];     // D列：管理者
    const contentMgr = row[4];  // E列：コンテンツ管理者
    const contributor = row[5]; // F列：投稿者
    const viewer = row[6];      // G列：閲覧者

    // A列に共有ドライブ名があれば共有ドライブ作成
    if (driveName) {
      try {
        const drive = createSharedDrive_(driveName);
        currentDriveId = drive.id;
        currentDriveName = drive.name;

        Logger.log('共有ドライブ作成: ' + currentDriveName);

        // 共有ドライブ本体に権限付与
        addPermissionsByGroupNames_(currentDriveId, manager, groupMap, 'organizer');
        addPermissionsByGroupNames_(currentDriveId, contentMgr, groupMap, 'fileOrganizer');
        addPermissionsByGroupNames_(currentDriveId, contributor, groupMap, 'writer');
        addPermissionsByGroupNames_(currentDriveId, viewer, groupMap, 'reader');

      } catch (e) {
        Logger.log('共有ドライブ作成失敗: ' + driveName + ' / ' + e.message);
        currentDriveId = null;
        currentDriveName = null;
        continue;
      }
    }

    // B列に子フォルダ名があれば、直近の共有ドライブ内に作成
    if (folderName && currentDriveId) {
      try {
        const folder = createFolderInSharedDrive_(folderName, currentDriveId);

        Logger.log('子フォルダ作成: ' + currentDriveName + ' / ' + folderName);

        // 子フォルダに個別権限付与
        // フォルダでは organizer ではなく fileOrganizer に寄せる
        addPermissionsByGroupNames_(folder.id, manager, groupMap, 'fileOrganizer');
        addPermissionsByGroupNames_(folder.id, contentMgr, groupMap, 'fileOrganizer');
        addPermissionsByGroupNames_(folder.id, contributor, groupMap, 'writer');
        addPermissionsByGroupNames_(folder.id, viewer, groupMap, 'reader');

      } catch (e) {
        Logger.log('子フォルダ作成失敗: ' + folderName + ' / ' + e.message);
      }
    }
  }
}

function getGroupMapFromSheet_(sheet) {
  const values = sheet.getDataRange().getValues();
  const map = {};

  for (let i = 1; i < values.length; i++) {
    const groupName = values[i][0];
    const groupEmail = values[i][1];

    if (groupName && groupEmail) {
      map[String(groupName).trim()] = String(groupEmail).trim();
    }
  }

  return map;
}

function createSharedDrive_(driveName) {
  const requestId = Utilities.getUuid();

  return Drive.Drives.create(
    { name: driveName },
    requestId
  );
}

function createFolderInSharedDrive_(folderName, driveId) {
  const metadata = {
    name: folderName,
    mimeType: 'application/vnd.google-apps.folder',
    parents: [driveId]
  };

  return Drive.Files.create(metadata, null, {
    supportsAllDrives: true
  });
}

function addPermissionsByGroupNames_(fileOrDriveId, groupNamesText, groupMap, role) {
  if (!groupNamesText) return;

  const groupNames = String(groupNamesText).split(',');

  groupNames.forEach(function(name) {
    const groupName = name.trim();
    if (!groupName) return;

    const email = groupMap[groupName] || groupName;

    if (email.indexOf('@') === -1) {
      Logger.log('グループメール不明のためスキップ: ' + groupName);
      return;
    }

    addGroupPermission_(fileOrDriveId, email, role);
  });
}

function addGroupPermission_(fileOrDriveId, groupEmail, role) {
  const permission = {
    type: 'group',
    role: role,
    emailAddress: groupEmail
  };

  try {
    Drive.Permissions.create(permission, fileOrDriveId, {
      supportsAllDrives: true,
      sendNotificationEmail: false
    });

    Logger.log('権限付与: ' + groupEmail + ' / ' + role);

  } catch (e) {
    Logger.log('権限付与失敗: ' + groupEmail + ' / ' + role + ' / ' + e.message);
  }
}