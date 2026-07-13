// ════════════════════════════════════════════════════════════
//
//  PART 4: HELPER FUNCTIONS
//
// ════════════════════════════════════════════════════════════


// Generate next Asset ID (LT001, DT002, PR003 etc.)
function generateNextAssetId(assetsSheet, prefix) {
  var data = assetsSheet.getDataRange().getValues();
  var maxNum = 0;

  for (var i = 1; i < data.length; i++) {
    var existingId = data[i][0];
    if (existingId && existingId.toString().indexOf(prefix) === 0) {
      var num = parseInt(existingId.toString().replace(prefix, ""), 10);
      if (!isNaN(num) && num > maxNum) maxNum = num;
    }
  }

  var nextNum = maxNum + 1;
  return prefix + padNumber(nextNum);
}

// Check if serial already exists in Assets
function isDuplicateSerial(assetsSheet, serial) {
  var data = assetsSheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][2].toString().trim().toUpperCase() === serial) return true;
  }
  return false;
}

// Find row number of an Asset ID in Assets tab (1-based)
function findAssetRow(assetsSheet, assetId) {
  var data = assetsSheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][0].toString().trim().toUpperCase() === assetId) {
      return i + 1;
    }
  }
  return null;
}

// Pad number to 3 digits: 1→001, 10→010, 100→100
function padNumber(num) {
  if (num < 10) return "00" + num;
  if (num < 100) return "0" + num;
  return "" + num;
}
