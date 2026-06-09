function copyOnlyNewDataSimple() {
  var BUFFER_ID = '1rE77yNQyQYDJuMESimqqNNJMweK9tRHnX2S572pV4m4';
  var MAIN_ID = '1xZ-gfzCiIkKHyeo24UUZ-jixAIdIN36IFmuwgnZv80E';
  
  var BUFFER_SHEET = 'Sheet1_zel_bul';
  var MAIN_SHEET = 'Лиды 03/26 выгрузка';
  
  var buffer = SpreadsheetApp.openById(BUFFER_ID);
  var main = SpreadsheetApp.openById(MAIN_ID);
  
  var bufferSheet = buffer.getSheetByName(BUFFER_SHEET);
  var mainSheet = main.getSheetByName(MAIN_SHEET);
  
  if (!bufferSheet || !mainSheet) {
    console.log('❌ Листы не найдены');
    return;
  }
  
  console.log('✅ Начинаем обработку');
  
  var scriptProperties = PropertiesService.getScriptProperties();
  var lastProcessedKey = 'lastProcessed_' + BUFFER_ID;
  
  var lastProcessedRow = parseInt(scriptProperties.getProperty(lastProcessedKey)) || 0;
  var bufferData = bufferSheet.getDataRange().getValues();
  var totalRows = bufferData.length;
  
  console.log('📊 Запомнено: ' + lastProcessedRow + ', всего: ' + totalRows);
  
  if (totalRows <= lastProcessedRow) {
    console.log('✅ Нет новых строк');
    return;
  }
  
  // Берем только новые строки
  var newRows = bufferData.slice(lastProcessedRow);
  console.log('🔍 Новых строк: ' + newRows.length);
  
  // Фильтруем непустые
  var validNewRows = [];
  for (var i = 0; i < newRows.length; i++) {
    var row = newRows[i];
    var hasData = row[1] || row[2] || row[3] || row[4]; // B, C, D, E
    if (hasData) {
      validNewRows.push(row);
      console.log('Строка ' + (lastProcessedRow + i + 1) + ': ' + 
                 row[1] + ' | ' + row[2] + ' | ' + row[3]);
    }
  }
  
  if (validNewRows.length === 0) {
    console.log('📭 Все новые строки пустые');
    scriptProperties.setProperty(lastProcessedKey, totalRows.toString());
    return;
  }
  
  // Находим первую пустую строку в основной таблице
  var lastRow = mainSheet.getLastRow();
  var emptyRow = -1;
  
  for (var row = 5; row <= lastRow + 10; row++) {
    var isEmpty = true;
    for (var col = 2; col <= 5; col++) {
      var val = mainSheet.getRange(row, col).getValue();
      if (val && val.toString().trim()) {
        isEmpty = false;
        break;
      }
    }
    if (isEmpty) {
      emptyRow = row;
      break;
    }
  }
  
  if (emptyRow === -1) emptyRow = Math.max(lastRow + 1, 5);
  
  // Вставляем данные
  if (validNewRows.length > 0) {
    var numCols = validNewRows[0].length;
    mainSheet.getRange(emptyRow, 2, validNewRows.length, numCols)
             .setValues(validNewRows);
    
    // Обновляем счетчик
    scriptProperties.setProperty(lastProcessedKey, totalRows.toString());
    
    console.log('✅ Вставлено ' + validNewRows.length + ' строк в строку ' + emptyRow);
    console.log('✅ Обработано: ' + totalRows + ' из ' + bufferData.length);
  }
}

function runWithRetry() {
  try {
    copyOnlyNewDataSimple();
  } catch (error) {
    // Если ошибка - пробуем еще раз через минуту
    if (error.toString().includes("server error")) {
      Utilities.sleep(60000);
      copyOnlyNewDataSimple();
    }
  }
}
