BT.Backup = {
  create: function (spreadsheet, operation) {
    var properties = BT.Util.getScriptProperties();
    var folderId = properties.getProperty(BT.Config.backupsFolderIdProperty);
    if (!folderId) throw new Error("BACKUP_FOLDER_NOT_CONFIGURED");
    var folder = DriveApp.getFolderById(folderId);
    var stamp = Utilities.formatDate(new Date(), "Etc/UTC", "yyyyMMdd-HHmmss");
    var name = "Backup — " + spreadsheet.getName() + " — " + operation + " — " + stamp;
    var backup;
    try {
      backup = DriveApp.getFileById(spreadsheet.getId()).makeCopy(name, folder);
    } catch {
      throw new Error("BACKUP_CREATE_FAILED");
    }
    if (!backup || !backup.getId()) throw new Error("BACKUP_CREATE_FAILED");
    var retentionSkipped = false;
    try {
      BT.Backup.trim(folder);
    } catch {
      retentionSkipped = true;
    }
    return { id: backup.getId(), name: backup.getName(), retentionSkipped: retentionSkipped };
  },

  trim: function (folder) {
    var files = [];
    var iterator = folder.getFiles();
    while (iterator.hasNext()) {
      var file = iterator.next();
      if (/^Backup — .+ — (Import|Repair|Privacy|AI Refresh|History) — \d{8}-\d{6}$/.test(file.getName())) files.push(file);
    }
    files.sort(function (left, right) { return right.getDateCreated().getTime() - left.getDateCreated().getTime(); });
    files.slice(BT.Config.backupRetention).forEach(function (file) { file.setTrashed(true); });
  }
};
