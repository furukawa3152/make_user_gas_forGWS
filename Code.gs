/**
 * 「グループマスタ」シートからグループ情報を読み込み、オブジェクト形式で返す
 */
function getGroupMap() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const masterSheet = ss.getSheetByName("グループマスタ");
  if (!masterSheet) {
    throw new Error("「グループマスタ」シートが見つかりません。シート名を確認してください。");
  }

  const values = masterSheet.getDataRange().getValues();
  const map = {};

  // 1行目はヘッダー（グループ名, メールアドレス）と想定し、2行目から処理
  for (let i = 1; i < values.length; i++) {
    const groupName = values[i][0]; // A列：グループ名
    const groupEmail = values[i][1]; // B列：メールアドレス
    if (groupName && groupEmail) {
      map[groupName] = groupEmail;
    }
  }
  return map;
}

// 実行関数
function runMakeUserProcess() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  // 現在のシート（シート1）または指定のシート名を取得
  const sheet = ss.getSheetByName("makeuser_gas_sheet") || ss.getSheetByName("シート1");
  const data = sheet.getDataRange().getValues();
  const headers = data[0];

  // シートから最新のグループ情報を取得
  const dynamicGroupMap = getGroupMap();

  for (let i = 1; i < data.length; i++) {
    const row = Object.fromEntries(headers.map((h, j) => [h, data[i][j]]));
    // 関数に引数として groupMap を渡す
    createUserFromRow(row, dynamicGroupMap);
  }
}

function addUserToGroups(email, row, groupMap) {
  for (const col in groupMap) {
    if (String(row[col]).toUpperCase() === "TRUE") {
      try {
        AdminDirectory.Members.insert(
          { email: email, role: "MEMBER" },
          groupMap[col],
        );
        Logger.log("Added to group: " + groupMap[col]);
      } catch (e) {
        Logger.log("Group add error: " + e.message);
      }
    }
  }
}

function createUserFromRow(row, groupMap) {
  const email = row["新メールアドレス (Email)"];

  // ■ ユーザー作成
  AdminDirectory.Users.insert({
    primaryEmail: email,
    name: { familyName: row["姓"], givenName: row["名"] },
    password: row["初期パスワード"],
    orgUnitPath: row["所属OUパス (Org Unit)"],
    changePasswordAtNextLogin: row["次回ログイン時PW変更"] === "Yes",
    externalIds: [{ type: "organization", value: row["社員ID"] }],
    organizations: [
      {
        department: row["部署名 (Department)"],
        title: row["役職 (Job Title)"],
        primary: true,
      },
    ],
  });

  // ■ 管理権限対応
  const adminRoleMap = { "ユーザー管理者": "75682060300141129" };
  const roleValue = row["管理権限"];
  if (roleValue === "特権管理者") {
    Logger.log("⚠ 特権管理者は手動付与が必要: " + email);
  } else {
    const roleId = adminRoleMap[roleValue];
    if (roleId) {
      assignAdminRole(email, roleId);
    }
  }

  // 引数で受け取った groupMap を使用
  addUserToGroups(email, row, groupMap);
  Logger.log("Processed: " + email);
}

// 管理者ロール付与（元のまま）
function assignAdminRole(email, roleId) {
  try {
    Utilities.sleep(3000);
    const user = AdminDirectory.Users.get(email);
    AdminDirectory.RoleAssignments.insert(
      { assignedTo: user.id, roleId: roleId, scopeType: "CUSTOMER" },
      "my_customer",
    );
    Logger.log("Admin role assigned");
  } catch (e) {
    Logger.log("Role assign error: " + e.message);
  }
}
