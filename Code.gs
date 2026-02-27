// ==========================================
// 백엔드: Code.gs (범용 데이터 추출 시스템)
// ==========================================

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle("📊 범용 데이터 추출 시스템 Pro")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getSheetsFromUrl(url) {
  try {
    var ss = SpreadsheetApp.openByUrl(url);
    var sheets = ss.getSheets();
    var names = sheets.map(function(s) { return s.getName(); });
    return { success: true, names: names };
  } catch(e) {
    return { success: false, error: "해당 URL에 접근할 수 없거나 권한이 없습니다." };
  }
}

function getHeadersFromSheet(url, sheetName) {
  try {
    var ss = SpreadsheetApp.openByUrl(url);
    var sheet = ss.getSheetByName(sheetName);
    var lastCol = sheet.getLastColumn();
    if (lastCol === 0) return { success: true, headers: [] };
    
    var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    var headerData = [];
    for (var i = 0; i < headers.length; i++) {
      var letter = columnToLetter(i + 1);
      var title = headers[i] ? headers[i] : "(제목 없음)";
      headerData.push({ title: title, letter: letter });
    }
    return { success: true, headers: headerData };
  } catch(e) {
    return { success: false, error: e.toString() };
  }
}

function columnToLetter(column) {
  var temp, letter = '';
  while (column > 0) {
    temp = (column - 1) % 26;
    letter = String.fromCharCode(temp + 65) + letter;
    column = (column - temp - 1) / 26;
  }
  return letter;
}

function createQuerySheetRemote(url, sourceSheet, selectedCols, conditions, sortConfig) {
  try {
    var ss = SpreadsheetApp.openByUrl(url);
    var timeStamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "HHmmss");
    var newSheetName = "Result_" + sourceSheet + "_" + timeStamp;
    var newSheet = ss.insertSheet(newSheetName);
    var range = "'" + sourceSheet + "'!A:Z"; 
    
    var selectClause = "SELECT " + (selectedCols.length > 0 ? selectedCols.join(", ") : "*");
    
    var whereClause = "";
    if (conditions.length > 0) {
      for (var i = 0; i < conditions.length; i++) {
        var cond = conditions[i];
        var value = cond.val;
        if (isNaN(value)) {
          if (!value.startsWith("'") && !value.endsWith("'")) value = "'" + value + "'";
        }
        var logicStr = (i === 0) ? "" : (" " + cond.logic + " ");
        whereClause += logicStr + cond.col + " " + cond.op + " " + value;
      }
    }
    
    var orderClause = "";
    if (sortConfig && sortConfig.col) {
      orderClause = " ORDER BY " + sortConfig.col + " " + sortConfig.order;
    }
    
    var queryText = selectClause;
    if (whereClause) queryText += " WHERE " + whereClause;
    queryText += orderClause;
    
    var formula = '=QUERY(' + range + ', "' + queryText + '", 1)';
    newSheet.getRange("A1").setFormula(formula);
    
    return {
      success: true,
      url: ss.getUrl() + "#gid=" + newSheet.getSheetId(),
      sheetName: newSheetName,
      formula: formula
    };
  } catch(e) {
    return { success: false, error: e.toString() };
  }
}

// 캐시를 활용해 열의 고유값(목록)을 초고속으로 가져오는 함수
function getUniqueColumnValues(url, sheetName, colLetter) {
  try {
    var ss = SpreadsheetApp.openByUrl(url);
    var ssId = ss.getId();
    
    var cacheKey = "CACHE_" + ssId.substring(0, 15) + "_" + sheetName.substring(0, 10) + "_" + colLetter;
    var cache = CacheService.getScriptCache();
    var cachedData = cache.get(cacheKey);
    
    if (cachedData) {
      return { success: true, values: JSON.parse(cachedData), cached: true };
    }
    
    var sheet = ss.getSheetByName(sheetName);
    var colIndex = letterToColumn(colLetter);
    var lastRow = sheet.getLastRow();
    
    if (lastRow < 2) return { success: true, values: [] };
    
    var data = sheet.getRange(2, colIndex, lastRow - 1, 1).getValues();
    var uniqueValues = [];
    var valueSet = {};
    
    for (var i = 0; i < data.length; i++) {
      var val = data[i][0];
      if (val !== "" && val !== null && !valueSet[val]) {
        valueSet[val] = true;
        uniqueValues.push(val);
      }
    }
    
    uniqueValues = uniqueValues.slice(0, 1000); // 최대 1000개 제한
    cache.put(cacheKey, JSON.stringify(uniqueValues), 21600); // 6시간 캐시 유지
    
    return { success: true, values: uniqueValues, cached: false };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

function letterToColumn(letter) {
  var column = 0;
  for (var i = 0; i < letter.length; i++) {
    column += (letter.charCodeAt(i) - 64) * Math.pow(26, letter.length - i - 1);
  }
  return column;
}
