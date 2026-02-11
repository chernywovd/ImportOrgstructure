using ClosedXML.Excel;
using ImportOrgstructure.Helpers;
using ImportOrgstructure.JsonPrototypes;


namespace ImportOrgstructure;

public record CellCoordinates(int? Column, int? Row); // record для координат столбца и строки

public class ProcessExcelData
{
    public CellCoordinates SearchCellCoordinatesByValue(string value, List<List<string>> data)
        // Метод поиска индекса(координат) ячейки по значени. CellCoordinates объявляет, что метод возвращает record-кортеж (int? Col, int? Row) с двумя nullable int
    {
        // data.Count - обходим все строки (вертикаль)
        for (int row = 0; row < data.Count; row++)
        {
            // data[row].Count - обходим все ячейки в текущей строке (горизонталь)
            for (int col = 0; col < data[row].Count; col++) 
            {
                var cellValue = data[row][col]; // получаем значение ячейки
            
                if (cellValue.ToLower() == value.ToLower())
                {
                    return new CellCoordinates(Column: col, Row: row); // возвращаем координаты (столбец, строка)
                }
            }
        }
        return new CellCoordinates(Column: null, Row: null);
    }
    
    public bool CheckRequiredHeaderCells((CellCoordinates coordinates, string name)[] requiredHeaderCells)
        // Метод проверки на существование важных ячеек в файле
    {
        // Если у любой ячейки из списка не найдена координата стобца или строки, то выводим список не найденных ячеек
        if (requiredHeaderCells.Any(cell => !cell.coordinates.Row.HasValue || !cell.coordinates.Column.HasValue))
        {
            var missingCells = requiredHeaderCells
                .Where(cell => !cell.coordinates.Row.HasValue || !cell.coordinates.Column.HasValue)
                .Select(cell => cell.name);
        
            Console.WriteLine($"Не найдены ячейки: {string.Join(", ", missingCells)}");
            return false;
        }
        return true;
    }
    
    public List<List<string>> GetSortedDepartmentList(List<List<string>> excelData, CellCoordinates coordinatesHeaderDepartmentNumber)
        // Метод формирования списка департаментов по индексу
    {
        var departmentNumbersList = new List<string>(); // список индексов подразделений
        // Проходим по столбцу "Индекс подразделения" и вытасиваем номера подразделений
        foreach (var row in excelData.Skip(coordinatesHeaderDepartmentNumber.Row.Value+1))
        {
            string indexDepartment = row[coordinatesHeaderDepartmentNumber.Column.Value];
            if (!string.IsNullOrWhiteSpace(indexDepartment)) // если не пустое, то забираем в список индексов подразделений
            {
                // Console.WriteLine(indexDepartment);
                departmentNumbersList.Add(indexDepartment);
            }
        }
        
        // Удаляем точки в конце строки и десятичные .0/,0 если такие есть
        departmentNumbersList = departmentNumbersList
            .Select(v => v.Trim().TrimEnd('.'))          // Убираем пробелы и точки в конце
            .Select(v => v.EndsWith(".0") ? v[..^2] : v) // Убираем ".0"
            .Select(v => v.EndsWith(",0") ? v[..^2] : v) // Убираем ",0"
            .ToList();
        Console.WriteLine();
        
        
        // Получаем уникальные первые цифры в правильном порядке
        var firstDigitsList = departmentNumbersList
            .Select(x => x.Split('.')[0])
            .Where(part => int.TryParse(part, out _)) // Проверяем, что это число
            .Distinct()
            .OrderBy(x => int.Parse(x))
            .ToList();
        Console.WriteLine();
        
        // Группируем элементы отсортированного списока по первой цифре и удаляем дубикаты, если такие есть
        var groupedSortedDepartmentNumbersList = new List<List<string>>();
        
        foreach (var digit in firstDigitsList)
        {
            var group = departmentNumbersList
                .Where(x => x.Split('.')[0] == digit)
                .ToList();
            
            var sortedGroup = new HashSet<string>(group)
                .OrderBy(x => int.Parse(x.Split('.')[0]))
                .ThenBy(x => x.Split('.').Length > 1 ? int.Parse(x.Split('.')[1]) : 0)
                .ThenBy(x => x.Split('.').Length > 2 ? int.Parse(x.Split('.')[2]) : 0)
                .ToList();
        
            groupedSortedDepartmentNumbersList.Add(sortedGroup);
        }
        
        // Вывод для проверки
        Console.WriteLine("Отсортированные департаменты по номерам:");
        for (int i = 0; i < groupedSortedDepartmentNumbersList.Count; i++)
        {
            Console.WriteLine($"[{string.Join(", ", groupedSortedDepartmentNumbersList[i])}]");
        }
        return groupedSortedDepartmentNumbersList; // возвращаем список списков депортаментов по первому номеру
    }




    public List<Dictionary<string, string>> CreateParentChildList(List<List<string>> sortedDepartmentList)
        // Метод формирования списка словарей "Родитель-Потомок"
    {
        var parentChildList = new List<Dictionary<string, string>>();
        string? parent;
        
        foreach (var departmentNumberList in sortedDepartmentList) // Заходим в список списков и проходим по каждому списку отдельно
        {
            foreach (var departmentNumber in departmentNumberList)
            {
                // Корневому департаменту присваиваем родителя null. Потомку присваиваем правильного родителя, но проверяем, есть ли этот родитель в общем спике, если нет, то вовзращаем пустой список и выходим из метода
                if (departmentNumber.Count(c => c == '.') == 0) {parent = null;} //если нет точки, значит это корневой элемент
                else
                {
                    parent = departmentNumber.Substring(0, departmentNumber.LastIndexOf('.'));
                    if (!departmentNumberList.Contains(parent))
                    {
                        Console.WriteLine($"Не нашли родителя у департамента {departmentNumber}");
                        return new List<Dictionary<string, string>>();
                    }
                }
                
                var parentChildDictionary = new Dictionary<string, string>
                {
                    { "Parent", parent },
                    { "Child", $"{departmentNumber}" }
                };
                parentChildList.Add(parentChildDictionary);
            }
        }
        return parentChildList;
    }
    
    
    
    
    
    
    
    public List<List<string>> FormationOrgstructureData(
        List<Dictionary<string, string>> parentChildList,
        List<List<string>> excelData,
        int? indexColumnDepartmentNumberFromOneTable,
        int? indexColumnDepartmentNumberFromAnotherTable
        )
        // Метод формирования новой матрицы по номерам департаментов из списка parentChildList
    {
        int columnIndexDepartmentNumberFromOneTable = indexColumnDepartmentNumberFromOneTable ?? throw new ArgumentNullException(nameof(indexColumnDepartmentNumberFromOneTable)); // проверка, что координата столбца не null
        int columnIndexDepartmentNumberFromAnotherTable = indexColumnDepartmentNumberFromAnotherTable ?? throw new ArgumentNullException(nameof(indexColumnDepartmentNumberFromAnotherTable)); // проверка, что координата столбца не null
        
        var orgstructureData = new List<List<string>>();
        foreach (var parentChildDictionary in parentChildList)
        {
            string child = parentChildDictionary.GetValueOrDefault("Child");
            foreach (var rowExcel in excelData)
            {
                if (child == rowExcel[columnIndexDepartmentNumberFromOneTable].CleanStringDepartmentNumber())
                {
                    // Создаем КОПИЮ строки с очищенным значением индекса департамента
                    var modifiedRow = new List<string>(rowExcel); // Копируем всю строку
                    modifiedRow[columnIndexDepartmentNumberFromOneTable] = modifiedRow[columnIndexDepartmentNumberFromOneTable].CleanStringDepartmentNumber(); // по индексу строки экселя удаляем лишние точки и нули в конце индекса подразделения в одной таблице
                    modifiedRow[columnIndexDepartmentNumberFromAnotherTable] = modifiedRow[columnIndexDepartmentNumberFromAnotherTable].CleanStringDepartmentNumber(); // по индексу строки экселя удаляем лишние точки и нули в конце индекса подразделения во второй таблице
                    
                    orgstructureData.Add(modifiedRow);
                }
            }
        }
        return orgstructureData;
    }
    
    
    
    public List<Department> GetListJsonsCreateDepartment(List<List<string>> departmentData,
            List<Dictionary<string, string>> parentChildList,
            int? indexDepartmentNumber,
            int? indexDepartmentName,
            int? indexDepartmentShortName,
            bool managerPositionParam,
            int companyId)
        // Метод генерации списка, который хранит json-ы создания депертаментов
    {
        // проверяем, что параметры не null
        int columnIndexDepartmentNumber = indexDepartmentNumber?? throw new ArgumentNullException(nameof(indexDepartmentNumber));
        int columnIndexDepartmentName = indexDepartmentName?? throw new ArgumentNullException(nameof(indexDepartmentName));
        int columnIndexDepartmentShortName = indexDepartmentShortName?? throw new ArgumentNullException(nameof(indexDepartmentShortName));
        
        var jsonsCreatingDepartmentList = new List<Department>(); // список json-ов для создания департаментов
        foreach (var rowDepermentData in departmentData)
        {
            string externalCode = rowDepermentData[columnIndexDepartmentNumber];
            string name = rowDepermentData[columnIndexDepartmentName];
            string shortName = rowDepermentData[columnIndexDepartmentShortName];
            DepartmentManagerPosition? managerPosition = managerPositionParam 
                ? new DepartmentManagerPosition
                {
                    id = 0,
                    externalCode = "Внешний код руководителя"
                }
                : null;
            DepartmentParent? parent = ParentSearch.GetParent(childCode: externalCode, parentChildList: parentChildList);
            
            // Создаём json
            var departmentObject = new Department
            {
                updateIfExists = true,
                externalCode = externalCode,
                name = name,
                shortName = shortName,
                managerPosition = managerPosition,
                parent = parent,
                company = new DepartmentCompany
                {
                    id = companyId
                }
            };
            jsonsCreatingDepartmentList.Add(departmentObject);
        }
        return jsonsCreatingDepartmentList;
    }
    
    
    
    
    
    public List<Position> GetListJsonsCreatePosition(List<List<string>> orgstructureData,
            int? indexJobTitle,
            int? indexJobTitleGenitiveCase,
            int? indexExternalCode,
            int? indexDepartmentExternalCode)
        // Метод генерации списка, который хранит json-ы создания позиций
    {
        // проверяем, что параметры не null
        int columnIndexJobTitle= indexJobTitle?? throw new ArgumentNullException(nameof(indexJobTitle));
        int columnIndexJobTitleGenitiveCase = indexJobTitleGenitiveCase?? throw new ArgumentNullException(nameof(indexJobTitleGenitiveCase));
        int columnIndexExternalCode = indexExternalCode?? throw new ArgumentNullException(nameof(indexExternalCode));
        int columnIndexDepartmentExternalCode = indexDepartmentExternalCode?? throw new ArgumentNullException(nameof(indexDepartmentExternalCode));
        
        var jsonsCreatingPositionList = new List<Position>(); // список json-ов для создания позиций
        foreach (var rowOrgstructureData in orgstructureData)
        {
            string name = rowOrgstructureData[columnIndexJobTitle];
            string nameGenetive = rowOrgstructureData[columnIndexJobTitleGenitiveCase];
            string externalCode = rowOrgstructureData[columnIndexExternalCode];
            PositionDepartment department = new PositionDepartment
            {
                id = 0,
                externalCode = rowOrgstructureData[columnIndexDepartmentExternalCode]
            };
            
            // Создаём json
            var positionObject = new Position
            {
                updateIfExists = true,
                name = name,
                nameGenetive = nameGenetive,
                legalName = null,
                legalNameGenetive = null,
                shortName = name,
                externalCode = externalCode,
                department = department,
                managerPosition = null,
                expert = null,
                template = null
            };
            jsonsCreatingPositionList.Add(positionObject);
        }
        return jsonsCreatingPositionList;
    }
    
    
    
    
    
    
    public Dictionary<string, List<Expert>> GetListJsonsInvitationOfExpert(List<List<string>> orgstructureData,
            int? indexExternalCode,
            int? indexName,
            int? indexLastName,
            int? indexSurname,
            int? indexEmail,
            int? indexPhone,
            int? indexStatus
            )
        // Метод генерации двух списков, первый хранит json-ы приглашения эксперта на позицию, второй - словари с руководителями
    {
        // проверяем, что параметры не null
        int columnIndexExternalCode = indexExternalCode?? throw new ArgumentNullException(nameof(indexExternalCode));
        int columnIndexName = indexName?? throw new ArgumentNullException(nameof(indexName));
        int columnIndexLastName = indexLastName?? throw new ArgumentNullException(nameof(indexLastName));
        int columnIndexSurname = indexSurname?? throw new ArgumentNullException(nameof(indexSurname));
        int columnIndexEmail = indexEmail?? throw new ArgumentNullException(nameof(indexEmail));
        int columnIndexPhone = indexPhone?? throw new ArgumentNullException(nameof(indexPhone));
        int columnIndexStatus = indexStatus?? throw new ArgumentNullException(nameof(indexStatus));
        
        var jsonsInvitationOfExpertList = new List<Expert>(); // список json-ов для приглашения эксперта на позицию
        var jsonsManagersList = new List<Expert>(); // список json-ов с руководителями
        foreach (var rowOrgstructureData in orgstructureData)
        {
            string? externalCode = rowOrgstructureData[columnIndexExternalCode].NullIfEmpty();
            string? firstName = rowOrgstructureData[columnIndexName].NullIfEmpty();
            string? lastName = rowOrgstructureData[columnIndexLastName].NullIfEmpty();
            string? middleName = rowOrgstructureData[columnIndexSurname].NullIfEmpty();
            string? email = rowOrgstructureData[columnIndexEmail].NullIfEmpty();
            string? phoneNumber = rowOrgstructureData[columnIndexPhone].NullIfEmpty();
            string? status = rowOrgstructureData[columnIndexStatus].NullIfEmpty();
            
            ExpertInvitation invitation = new ExpertInvitation
            {
                firstName = firstName,
                lastName = lastName,
                middleName = middleName,
                email = email,
                phoneNumber = phoneNumber,
                
            };
            
            // Создаём json
            var positionObject = new Expert
            {
                id = 0,
                externalCode = externalCode,
                invitation = invitation
            };
            jsonsInvitationOfExpertList.Add(positionObject);
            
            // Проверяем, является ли руководителем
            if (status == "Руководитель")
            {
                jsonsManagersList.Add(positionObject);
            }
        }
        return new Dictionary<string, List<Expert>>
        {
            ["Файлы для приглашения экспертов"] = jsonsInvitationOfExpertList,
            ["Список руководителей"] = jsonsManagersList
        };
    }
    
    
    
    
    
    
    public List<Department> GetListJsonsUpdateManagersInDepartments(List<Expert> jsonsManagersList,
            List<Position> jsonsCreatingPositionList,
            List<Department> jsonsCreatingDepartmentList
            )
        // Метод получения списка json-ов для изменения департаметов (проставляем руководителей)
    {
        // Шаг 1: Создаем lookup-таблицы (O(1) поиск)
        var positionDict = jsonsCreatingPositionList
            .ToDictionary(p => p.externalCode, p => p.department.externalCode);
    
        var departmentDict = jsonsCreatingDepartmentList
            .ToDictionary(d => d.externalCode);
    
        // Шаг 2: Обрабатываем только нужные департаменты
        var updatedDepartments = new Dictionary<string, Department>();
    
        foreach (var manager in jsonsManagersList)
        {
            if (positionDict.TryGetValue(manager.externalCode, out var deptCode) &&
                departmentDict.TryGetValue(deptCode, out var originalDept))
            {
                // Создаем или получаем уже обновленный департамент
                if (!updatedDepartments.TryGetValue(deptCode, out var updatedDept))
                {
                    updatedDept = new Department
                    {
                        updateIfExists = originalDept.updateIfExists,
                        externalCode = originalDept.externalCode,
                        name = originalDept.name,
                        shortName = originalDept.shortName,
                        managerPosition = new DepartmentManagerPosition(),
                        parent = originalDept.parent,
                        company = originalDept.company
                    };
                    updatedDepartments[deptCode] = updatedDept;
                }
            
                // Устанавливаем руководителя
                updatedDept.managerPosition = new DepartmentManagerPosition
                {
                    id = 0,
                    externalCode = manager.externalCode
                };
            }
        }
        return updatedDepartments.Values.ToList();
        
        // var updateJsonsCreatingDepartmentList = new List<Department>();
        // foreach (var jsonManager in jsonsManagersList)
        // {
        //     var externalCodeManager = jsonManager.externalCode;
        //     foreach (var jsonCreatingPosition in jsonsCreatingPositionList)
        //     {
        //         if (jsonCreatingPosition.externalCode == externalCodeManager)
        //         {
        //             var departmentExternalCode = jsonCreatingPosition.department.externalCode;
        //             foreach (var jsonCreatingDepartment in jsonsCreatingDepartmentList)
        //             {
        //                 if (jsonCreatingDepartment.externalCode == departmentExternalCode)
        //                 {
        //                     DepartmentManagerPosition managerPosition = new DepartmentManagerPosition
        //                     {
        //                         id = 0,
        //                         externalCode = externalCodeManager
        //                     };
        //                     jsonCreatingDepartment.managerPosition = managerPosition;
        //                     updateJsonsCreatingDepartmentList.Add(jsonCreatingDepartment);
        //                 }
        //             }
        //         }
        //     }
        // }
        // return updateJsonsCreatingDepartmentList;
    }
}