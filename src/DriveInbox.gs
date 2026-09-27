BT.DriveInbox = {
  folder: function (propertyName) {
    var id = BT.Util.getScriptProperties().getProperty(propertyName);
    if (!id) throw new Error("SETUP_REQUIRED");
    return DriveApp.getFolderById(id);
  },

  // One Inbox file by Drive ID, read as list() reads it. A trashed file is unavailable.
  read: function (fileId) {
    var file = DriveApp.getFileById(fileId);
    if (file.isTrashed && file.isTrashed()) throw new Error("SOURCE_FILE_UNAVAILABLE");
    var blob = file.getBlob();
    return { id: file.getId(), name: file.getName(), safeName: BT.Util.sanitizeFileName(file.getName()),
      hash: BT.Util.hashBytes(blob.getBytes()), text: blob.getDataAsString("UTF-8"), file: file };
  },

  list: function () {
    var folder = BT.DriveInbox.folder(BT.Config.inboxFolderIdProperty);
    var iterator = folder.getFiles();
    var files = [];
    while (iterator.hasNext()) {
      var file = iterator.next();
      if (/\.csv$/i.test(file.getName())) {
        var blob = file.getBlob();
        files.push({
          id: file.getId(),
          name: file.getName(),
          safeName: BT.Util.sanitizeFileName(file.getName()),
          hash: BT.Util.hashBytes(blob.getBytes()),
          text: blob.getDataAsString("UTF-8"),
          file: file
        });
      }
    }
    return BT.DriveInbox.sorted(files);
  },

  // The deterministic Inbox order every plan uses: content hash, then Drive file ID.
  sorted: function (files) {
    return files.sort(function (left, right) {
      return left.hash === right.hash ? String(left.id).localeCompare(String(right.id)) : left.hash.localeCompare(right.hash);
    });
  },

  moveProcessed: function (file) {
    file.moveTo(BT.DriveInbox.folder(BT.Config.processedFolderIdProperty));
  },

  moveRejected: function (file) {
    file.moveTo(BT.DriveInbox.folder(BT.Config.rejectedFolderIdProperty));
  }
};
