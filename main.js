(function (global) {
    'use strict';

    // Генерируем уникальный GUID для плагина
    const PLUGIN_GUID = 'asc.{' + Math.random().toString(36).substring(2, 15) + 
                        Math.random().toString(36).substring(2, 15) + '}';

    // Инициализация плагина
    global.Asc.plugin.init = function () {
        // Регистрируем команду для кнопки
        this.registerCommand({
            id: 'run-macro-command',
            name: 'Run Format Macro',
            context: 'spreadsheet',
            icon: 'icon.png', // Добавьте свою иконку
            hint: 'Run table formatting macro'
        });
    };

    // Обработчик команд
    global.Asc.plugin.onExecuteCommand = function (command) {
        if (command === 'run-macro-command') {
            // Выполняем код макроса
            try {
                var oWorksheet = Api.GetActiveSheet();
                var oRange = oWorksheet.GetSelection();
                
                // Ваш код макроса здесь
                oWorksheet.InsertRow(oRange.GetLastRow() + 1, 1);
                var totalRow = oRange.GetLastRow() + 1;
                
                for (var col = oRange.GetFirstColumn(); col <= oRange.GetLastColumn(); col++) {
                    var cellValue = oWorksheet.GetCells(oRange.GetFirstRow(), col).GetValue();
                    
                    if (!isNaN(parseFloat(cellValue)) && cellValue !== "") {
                        var rangeForSum = oWorksheet.GetRange(oRange.GetFirstRow(), col, oRange.GetLastRow(), col);
                        oWorksheet.GetRange(totalRow, col).SetValue("=SUM(" + rangeForSum.GetAddress() + ")");
                        oWorksheet.GetRange(totalRow, col).SetBold(true);
                        oWorksheet.GetRange(totalRow, col).SetFillColor(Api.CreateColorFromRGB(226, 239, 218));
                    }
                }
                
                oWorksheet.GetRange(totalRow, oRange.GetFirstColumn()).SetValue("Итого:");
                oWorksheet.GetRange(totalRow, oRange.GetFirstColumn()).SetBold(true);
                
                Api.Alert("Макрос успешно выполнен!");
            } catch (error) {
                Api.Alert("Ошибка: " + error.message);
            }
        }
    };

    // Обязательная функция для получения информации о плагине
    global.Asc.plugin.info = function () {
        return {
            guid: PLUGIN_GUID
        };
    };

})(window);