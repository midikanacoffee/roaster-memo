function doGet() {
  const template = HtmlService.createTemplateFromFile('index');
  // Pass configuration object to the HTML template
  template.appConfig = getAppConfig();
  
  return template.evaluate()
      .setTitle('RoastMemo')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename)
      .getContent();
}

function saveRoast(data) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  
  // Header check
  if (sheet.getLastRow() === 0) {
    const headers = [
      "Date", "Bean Name", "Origin", "Process", "Roast Level", 
      "Total Time", "Green Weight (g)", "Roasted Weight (g)", 
      "Flavor Notes", "Rating", "Memo", "Temperature Log", "Yield (%)",
      "Weather Temp (°C)", "Weather",
      "1C Start", "1C End", "2C Start", "2C End", "Target End"
    ];
    sheet.appendRow(headers);
  }
  
  const row = [
    new Date(),
    data.beanName,
    data.origin,
    data.process,
    data.roastLevel,
    data.totalTime,
    data.greenWeight,
    data.roastedWeight,
    data.flavorNotes,
    data.rating,
    data.memo,
    JSON.stringify(data.tempLog), // Store temperature data as JSON string
    data.yieldPct || '', // Yield %
    data.weatherTemp || '', // Weather Temperature
    data.weather || '', // Weather condition
    // Milestones
    (data.milestones && data.milestones.crack1Start) || '',
    (data.milestones && data.milestones.crack1End)   || '',
    (data.milestones && data.milestones.crack2Start) || '',
    (data.milestones && data.milestones.crack2End)   || '',
    (data.milestones && data.milestones.targetEnd)   || ''
  ];
  
  sheet.appendRow(row);
  return "Success";
}

function getRoasts() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  
  if (lastRow < 2 || lastCol < 1) return [];
  
  // Get all data excluding header, safely using lastCol
  const data = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  
  // Map to object
  return data.map(row => {
    let parsedTemp = [];
    try {
      if (row[11]) parsedTemp = JSON.parse(row[11]);
    } catch(e) {
      console.error("JSON parse error on tempLog", e);
    }
    // Safely convert any Date objects to strings for GAS to client transfer
    // Sometimes 'Total Time' (row[5]) gets formatted as a Date in the spreadsheet
    const safeRow = row.map(val => {
      if (Object.prototype.toString.call(val) === '[object Date]') {
        // If Google Sheets parsed e.g. "17:10" as a Time (Epoch 1899-12-30)
        // using toISOString() converts JST to UTC, changing the visible numbers.
        // We use Utilities.formatDate to extract the exact hour/minute intended in local time.
        if (val.getFullYear() === 1899) {
          return Utilities.formatDate(val, Session.getScriptTimeZone(), "HH:mm");
        }
        return val.toISOString();
      }
      return val;
    });
    
    return {
      date: safeRow[0],
      beanName: safeRow[1] || '',
      origin: safeRow[2] || '',
      process: safeRow[3] || '',
      roastLevel: safeRow[4] || '',
      totalTime: safeRow[5] || '',
      greenWeight: safeRow[6] || '',
      roastedWeight: safeRow[7] || '',
      flavorNotes: safeRow[8] || '',
      rating: safeRow[9] || 0,
      memo: safeRow[10] || '',
      tempLog: parsedTemp,
      yieldPctStr: (safeRow[12] !== undefined && safeRow[12] !== '') ? safeRow[12] : '',
      weatherTemp: safeRow[13] || '',
      weather: safeRow[14] || '',
      milestones: {
        crack1Start: safeRow[15] || '',
        crack1End:   safeRow[16] || '',
        crack2Start: safeRow[17] || '',
        crack2End:   safeRow[18] || '',
        targetEnd:   safeRow[19] || ''
      }
    };
  }).reverse(); // Newest first
}

// デバッグ用: GAS エディタで実行してログを確認する
function debugRoasts() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheets()[0];
  console.log('シート名:', sheet.getName());
  console.log('最終行:', sheet.getLastRow());
  console.log('最終列:', sheet.getLastColumn());
  if (sheet.getLastRow() >= 2) {
    const sample = sheet.getRange(2, 1, 1, sheet.getLastColumn()).getValues();
    console.log('2行目サンプル:', JSON.stringify(sample));
  }
}

// --- 履歴からのデータ更新 ---
function updateRoastRecord(updateData) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return { status: 'error', message: 'データがありません' };
    
    // A列 (Date) を取得
    const dates = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    let targetRow = -1;
    let greenWeight = 0;
    
    // Date文字列で一致する行を探す
    for (let i = 0; i < dates.length; i++) {
      let cellDateStr = dates[i][0];
      if (Object.prototype.toString.call(cellDateStr) === '[object Date]') {
        cellDateStr = cellDateStr.toISOString();
      }
      
      if (cellDateStr === updateData.date) {
        targetRow = i + 2; // +2 for 1-based index and header row
        
        // G列 (Green Weight) を取得して歩留まり計算に使う
        greenWeight = sheet.getRange(targetRow, 7).getValue();
        break;
      }
    }
    
    if (targetRow === -1) {
      return { status: 'error', message: '対象の記録が見つかりません' };
    }
    
    // 更新内容の適用
    // H列: 焙煎後重量 (Roasted Weight) - Col 8
    sheet.getRange(targetRow, 8).setValue(updateData.roastedWeight);
    
    // K列: メモ (Memo) - Col 11
    sheet.getRange(targetRow, 11).setValue(updateData.memo);
    
    // J列: 評価 (Rating) - Col 10
    if (updateData.rating !== undefined) {
      sheet.getRange(targetRow, 10).setValue(updateData.rating);
    }
    
    // M列: 歩留まり (Yield) - Col 13
    if (updateData.roastedWeight && greenWeight > 0) {
      const yieldPct = ((updateData.roastedWeight / greenWeight) * 100).toFixed(1);
      sheet.getRange(targetRow, 13).setValue(yieldPct);
    } else if (updateData.roastedWeight === '') {
      sheet.getRange(targetRow, 13).setValue('');
    }
    
    return { status: 'success' };
  } catch (e) {
    Logger.log(e);
    return { status: 'error', message: e.toString() };
  }
}
