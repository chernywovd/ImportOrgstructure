using ClosedXML.Excel;
using System.Data;
using System.Linq;

namespace ImportOrgstructure;

public class ConnectingExcel
{
    public int ColumnCount { get; private set; }
    public int RowCount { get; private set; }
    public List<List<string>> ExelData { get; private set; } = new List<List<string>>();
    
    public void ConnectExcel()
    {
        try
        {
            Console.WriteLine($"Открываем файл: {Config.ExcelFilePath}");
            Console.WriteLine($"Ищем лист: {Config.SheetName}");

            // Проверка существования файла
            if (!File.Exists(Config.ExcelFilePath))
            {
                Console.WriteLine($"Файл не найден: {Config.ExcelFilePath}");
                return;
            }

            // Подключение к Excel файлу через ClosedXML
            using (var workbook = new XLWorkbook(Config.ExcelFilePath))
            {
                // Получаем лист по имени из конфига
                var worksheet = workbook.Worksheets.FirstOrDefault(ws => ws.Name == Config.SheetName);

                if (worksheet == null)
                {
                    Console.WriteLine($"Лист '{Config.SheetName}' не найден в файле");

                    // Покажем доступные листы
                    Console.WriteLine("Доступные листы:");
                    foreach (var sheet in workbook.Worksheets)
                    {
                        Console.WriteLine($"  - {sheet.Name}");
                    }
                    return;
                }

                Console.WriteLine($"Успешно подключились к листу: {worksheet.Name}");

                // Получаем используемый диапазон данных
                var dataRange = worksheet.RangeUsed();
                if (dataRange == null)
                {
                    Console.WriteLine("Лист пустой");
                    return;
                }
                
                // Console.WriteLine($"Размер данных: {dataRange.RowCount() + 1} строк, {dataRange.ColumnCount() + 1} колонок");
                // ColumnCount = dataRange.ColumnCount();
                // RowCount =  dataRange.RowCount();
                ColumnCount = 100; // берём с запасом, т.к. библиотека некорректно находит диапахон значений
                RowCount =  1000; // берём с запасом, т.к. библиотека некорректно находит диапахон значений
                
                
                // Читаем все данные в память
                for (int row = 1; row <= RowCount+1; row++)
                {
                    var rowData = new List<string>();
                    for (int col = 1; col <= ColumnCount+1; col++)
                    {
                        var cellValue = worksheet.Cell(row, col).Value.ToString();
                        rowData.Add(cellValue.Trim()); // .Trim() убирает пробелы по сторонам в ячейках, если такие имеются
                    }
                    ExelData.Add(rowData);
                }
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Ошибка при работе с Excel файлом: {ex.Message}");
            Console.WriteLine($"Подробности: {ex}");
        }
    }
}