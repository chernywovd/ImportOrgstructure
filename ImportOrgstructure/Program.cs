using System.Linq;
using ImportOrgstructure;
using System.Text.Json;
using System.Net.Http;
using System.Threading.Tasks;
using System.Text.Json;
using ImportOrgstructure.JsonPrototypes;
using System.Text.Encodings.Web;
using ImportOrgstructure.HttpRequestOperation;
using System.Text;

internal class Program
{
    public static async Task Main(string[] args)
    {
        var httpClient = Config.HttpClient;
        // Получаем токен для подключения к апи
        var connection = new SettingConnection();
        var jsonWithToken = await connection.GetTokenAsync();
        string token = jsonWithToken.AccessToken;
        if (token == null)
        {
            throw new Exception("Не удалось получить токен из ответа сервера");
        }
        
        
        
        
        // Подключение к Excel файлу
        var excelConnector = new ConnectingExcel();
        excelConnector.ConnectExcel();
        var excelData = excelConnector.ExelData;
        
        Console.WriteLine();
        Console.WriteLine();
        Console.WriteLine();

        // Console.WriteLine("[");
        // for (int i = 0; i < excelData.Count; i++)
        // {
        //     var row = string.Join("\", \"", excelData[i]);
        //     Console.WriteLine($"  [\"{row}\"]{(i < excelData.Count - 1 ? "," : "")}");
        // }
        // Console.WriteLine("]");
        
        Console.WriteLine();

        var processData = new ProcessExcelData();
        // Находим координаты важных ячеек. проходим по всем данны из файла(excelConnector.ExelData) и находим координаты ячейки по названию
        var coordinatesHeaderDepartmentNumber = processData.SearchCellCoordinatesByValue(value: "Индекс подразделения", data: excelData);
        var coordinatesHeaderDepartmentName = processData.SearchCellCoordinatesByValue(value: "Название департамента", data: excelData);
        var coordinatesHeaderDepartmentShortName = processData.SearchCellCoordinatesByValue(value: "Краткое название департамента", data: excelData);
        
        var coordinatesHeaderEmployeeDepartmentNumber = processData.SearchCellCoordinatesByValue(value: "Индекс подразделения сотрудника/руководителя", data: excelData);
        var coordinatesHeaderLastName = processData.SearchCellCoordinatesByValue(value: "Фамилия", data: excelData);
        var coordinatesHeaderName = processData.SearchCellCoordinatesByValue(value: "Имя", data: excelData);
        var coordinatesHeaderSurname = processData.SearchCellCoordinatesByValue(value: "Отчество", data: excelData);
        var coordinatesHeaderJobTitle = processData.SearchCellCoordinatesByValue(value: "Должность", data: excelData);
        var coordinatesHeaderJobTitleGenitiveCase = processData.SearchCellCoordinatesByValue(value: "Должность в родительном падеже", data: excelData);
        var coordinatesHeaderStatus = processData.SearchCellCoordinatesByValue(value: "Статус", data: excelData);
        var coordinatesHeaderPhone = processData.SearchCellCoordinatesByValue(value: "Номер мобильного телефона", data: excelData);
        var coordinatesHeaderExternalCode = processData.SearchCellCoordinatesByValue(value: "Внешний код сотрудника/руководителя", data: excelData);
        var coordinatesHeaderEmail = processData.SearchCellCoordinatesByValue(value: "E-mail", data: excelData);
        
        // Проверка на существование важных ячеек в файле
        var requiredHeaderCells = new[]
        {
            (coordinates: coordinatesHeaderDepartmentNumber, name: "Индекс подразделения"),
            (coordinates: coordinatesHeaderDepartmentName, name: "Название департамента"),
            (coordinates: coordinatesHeaderDepartmentShortName, name: "Краткое название департамента"),
            
            (coordinates: coordinatesHeaderEmployeeDepartmentNumber, name: "Индекс подразделения сотрудника/руководителя"),
            (coordinates: coordinatesHeaderLastName, name: "Фамилия"),
            (coordinates: coordinatesHeaderName, name: "Имя"),
            (coordinates: coordinatesHeaderSurname, name: "Отчество"),
            (coordinates: coordinatesHeaderJobTitle, name: "Должность"),
            (coordinates: coordinatesHeaderJobTitleGenitiveCase, name: "Должность в родительном падеже"),
            (coordinates: coordinatesHeaderStatus, name: "Статус"),
            (coordinates: coordinatesHeaderPhone, name: "Номер мобильного телефона"),
            (coordinates: coordinatesHeaderExternalCode, name: "Внешний код сотрудника/руководителя"),
            (coordinates: coordinatesHeaderEmail, name: "E-mail")
        };
        bool checkRequiredHeaderCells = processData.CheckRequiredHeaderCells(requiredHeaderCells: requiredHeaderCells);
        if (!checkRequiredHeaderCells)
        {
            return; 
        }
        
        // Работа с координатами
        foreach (var headerCell in requiredHeaderCells)
        {
            Console.WriteLine($"Координаты ячейки '{headerCell.name}': {headerCell.coordinates.Column + 1}, {headerCell.coordinates.Row + 1}");
        }
        Console.WriteLine();

        // Сортируем департаменты. В sortedDepartmentList присваиваем список списков отсортированных индексов департаментов [ [1, 1.1, 1.2], [2, 2.1, 2.1.1, 2.1.2], [3, 3.1, 3.1.1, 3.1.1.1, 3.1.1.2, 3.1.2, 3.1.2.1, 3.1.2.2] ]
        var sortedDepartmentList = processData.GetSortedDepartmentList(excelData: excelData, coordinatesHeaderDepartmentNumber: coordinatesHeaderDepartmentNumber);
        if (sortedDepartmentList == null || !sortedDepartmentList.Any())
        {
            return;
        }
        Console.WriteLine();
        
        // Формируем список родителей и потомков
        var parentChildList = processData.CreateParentChildList(sortedDepartmentList: sortedDepartmentList);
        if (!parentChildList.Any())
        {
            Console.WriteLine("Не формируется список родителей и потомков");
            return;
        }
        
        Console.WriteLine("Список потомков и их родителей:");
        Console.WriteLine(
            JsonSerializer.Serialize(
                parentChildList, 
                new JsonSerializerOptions { WriteIndented = true }
            )
        );
        Console.WriteLine();
        Console.WriteLine();
        
        
        // Создаём матрицу данных о депертаменте, с которой будем брать значения для заполнения json-а при создании департамента
        var departmentData = processData.FormationOrgstructureData(parentChildList: parentChildList, 
            excelData: excelData, 
            indexColumnDepartmentNumberFromOneTable: coordinatesHeaderDepartmentNumber.Column,
            indexColumnDepartmentNumberFromAnotherTable: coordinatesHeaderEmployeeDepartmentNumber.Column);
        // Console.WriteLine("Матрица данных о депертаменте");
        // Console.WriteLine("[");
        // for (int j = 0; j < departmentData.Count; j++)
        // {
        //     var row = string.Join("\", \"", departmentData[j]);
        //     Console.WriteLine($"  [\"{row}\"]{(j < departmentData.Count - 1 ? "," : "")}");
        // }
        // Console.WriteLine("]");
        Console.WriteLine();
        Console.WriteLine();
        Console.WriteLine();

        // Для сериализации
        var options = new JsonSerializerOptions{WriteIndented = true, PropertyNamingPolicy = null, Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping};
        
        
        // Получаем список json-ов создания департаментов
        var jsonsCreatingDepartmentList = processData.GetListJsonsCreateDepartment(departmentData: departmentData,
            parentChildList: parentChildList,
            indexDepartmentNumber: coordinatesHeaderDepartmentNumber.Column,
            indexDepartmentName: coordinatesHeaderDepartmentName.Column,
            indexDepartmentShortName: coordinatesHeaderDepartmentShortName.Column,
            managerPositionParam: false,
            companyId: Config.ClientCompany
        );
        
        Console.WriteLine("Создаём департаменты:");
        int createdCount = 0;
        int errorCount = 0;
        foreach (var departmentObject in jsonsCreatingDepartmentList)
        {
            try
            {
                // 1. Подготовка запроса на создание департамента (ещё не отправка)
                var requestCreateDepartment = new HttpRequestMessage(HttpMethod.Put, Config.UrlCreateDepartment);
                // 2. Настройка заголовков
                requestCreateDepartment.Headers.Add("X-CULTURE", "ru"); // просим отрпавить ответ на русском языке
                requestCreateDepartment.Headers.Authorization = new System.Net.Http.Headers.AuthenticationHeaderValue("Bearer", token);
                // 3. Подготавливаем JSON
                string json = JsonSerializer.Serialize(departmentObject, options);
                requestCreateDepartment.Content = new StringContent(json, Encoding.UTF8, "application/json");
                // 4. Логируем что отправляем
                Console.WriteLine($"\n({createdCount + 1}) Отправляем департамент:");
                Console.WriteLine(json);
                // 5. Отправляем запрос
                var response = await httpClient.SendAsync(requestCreateDepartment);
                await Task.Delay(50);
                // 6. Проверяем ответ
                if (response.IsSuccessStatusCode)
                {
                    createdCount++;
                    string responseBody = await response.Content.ReadAsStringAsync();
                    Console.WriteLine($"Департамент создан. Ответ: {responseBody}");
                }
                else
                {
                    errorCount++;
                    string errorBody = await response.Content.ReadAsStringAsync();
                    Console.WriteLine($"Ошибка: {(int)response.StatusCode} {response.StatusCode}");
                    Console.WriteLine($"Детали: {errorBody}");
                }
            }
            catch (Exception ex)
            {
                errorCount++;
                Console.WriteLine($"❌ Исключение при создании департамента: {ex.Message}");
            }
        }
        Console.WriteLine($"\n=== Итог по созданию департаментов ===");
        // Console.WriteLine($"Успешно создано: {createdCount}");
        // Console.WriteLine($"С ошибками: {errorCount}");
        Console.WriteLine($"Всего обработано: {jsonsCreatingDepartmentList.Count}");
        Console.WriteLine();
        Console.WriteLine();
        
        
        
       
        
        
        // Создаём матрицу непосредственно оргструктуры, с которой будем брать значения для заполнения json-а при заведении сотредников
        var orgstructureData = processData.FormationOrgstructureData(parentChildList: parentChildList, 
            excelData: excelData, 
            indexColumnDepartmentNumberFromOneTable: coordinatesHeaderEmployeeDepartmentNumber.Column,
            indexColumnDepartmentNumberFromAnotherTable: coordinatesHeaderDepartmentNumber.Column);
        
        // Console.WriteLine("Матрица данных оргструктуры");
        // Console.WriteLine("[");
        // for (int j = 0; j < orgstructureData.Count; j++)
        // {
        //     var row = string.Join("\", \"", orgstructureData[j]);
        //     Console.WriteLine($"  [\"{row}\"]{(j < orgstructureData.Count - 1 ? "," : "")}");
        // }
        // Console.WriteLine("]");
        Console.WriteLine();
        Console.WriteLine();
        
        
        // Получаем список json-ов создания позиций
        var jsonsCreatingPositionList = processData.GetListJsonsCreatePosition(orgstructureData: orgstructureData,
            indexJobTitle: coordinatesHeaderJobTitle.Column,
            indexJobTitleGenitiveCase: coordinatesHeaderJobTitleGenitiveCase.Column,
            indexExternalCode: coordinatesHeaderExternalCode.Column,
            indexDepartmentExternalCode: coordinatesHeaderEmployeeDepartmentNumber.Column);
        Console.WriteLine("Создаём позиции:");
        createdCount = 0;
        errorCount = 0;
        foreach (var positionObject in jsonsCreatingPositionList)
        {
            try
            {
                // 1. Подготовка запроса (ещё не отправка)
                var requestCreatePositionList = new HttpRequestMessage(HttpMethod.Put, Config.UrlCreatePosition);
                // 2. Настройка заголовков
                requestCreatePositionList.Headers.Add("X-CULTURE", "ru"); // просим отрпавить ответ на русском языке
                requestCreatePositionList.Headers.Authorization = new System.Net.Http.Headers.AuthenticationHeaderValue("Bearer", token);
                // 3. Подготавливаем JSON
                string json = JsonSerializer.Serialize(positionObject, options);
                requestCreatePositionList.Content = new StringContent(json, Encoding.UTF8, "application/json");
                // 4. Логируем что отправляем
                Console.WriteLine($"\n({createdCount + 1}) Отправляем позицию:");
                Console.WriteLine(json);
                // 5. Отправляем запрос
                var response = await httpClient.SendAsync(requestCreatePositionList);
                await Task.Delay(50);
                // 6. Проверяем ответ
                if (response.IsSuccessStatusCode)
                {
                    createdCount++;
                    string responseBody = await response.Content.ReadAsStringAsync();
                    Console.WriteLine($"Позиция создана. Ответ: {responseBody}");
                }
                else
                {
                    errorCount++;
                    string errorBody = await response.Content.ReadAsStringAsync();
                    Console.WriteLine($"Ошибка: {(int)response.StatusCode} {response.StatusCode}");
                    Console.WriteLine($"Детали: {errorBody}");
                }
            }
            catch (Exception ex)
            {
                errorCount++;
                Console.WriteLine($"❌ Исключение при создании позиции: {ex.Message}");
            }
        }
        Console.WriteLine($"\n=== Итог по созданию позиций ===");
        // Console.WriteLine($"Успешно создано: {createdCount}");
        // Console.WriteLine($"С ошибками: {errorCount}");
        Console.WriteLine($"Всего обработано: {jsonsCreatingPositionList.Count}");
        Console.WriteLine();
        Console.WriteLine();
        

        // Получаем список json-ов приглашения экспертов на позицию и список руководителей
        var dictionaryInvitationsAndManagers  = processData.GetListJsonsInvitationOfExpert(orgstructureData: orgstructureData,
            indexExternalCode: coordinatesHeaderExternalCode.Column,
            indexName: coordinatesHeaderName.Column,
            indexLastName: coordinatesHeaderLastName.Column,
            indexSurname: coordinatesHeaderSurname.Column,
            indexEmail: coordinatesHeaderEmail.Column,
            indexPhone: coordinatesHeaderPhone.Column,
            indexStatus: coordinatesHeaderStatus.Column);
        var jsonsInvitationOfExpertList = dictionaryInvitationsAndManagers["Файлы для приглашения экспертов"];
        var jsonsManagersList = dictionaryInvitationsAndManagers["Список руководителей"];
        
        Console.WriteLine("Приглашаем экспертов на позицию:");
        createdCount = 0;
        errorCount = 0;
        foreach (var expertObject in jsonsInvitationOfExpertList)
        {
            try
            {
                // 1. Подготовка запроса (ещё не отправка)
                var requestInvitationOfExpertList = new HttpRequestMessage(HttpMethod.Put, Config.UrlInvitationOfExpert);
                // 2. Настройка заголовков
                requestInvitationOfExpertList.Headers.Add("X-CULTURE", "ru"); // просим отрпавить ответ на русском языке
                requestInvitationOfExpertList.Headers.Authorization = new System.Net.Http.Headers.AuthenticationHeaderValue("Bearer", token);
                // 3. Подготавливаем JSON
                string json = JsonSerializer.Serialize(expertObject, options);
                requestInvitationOfExpertList.Content = new StringContent(json, Encoding.UTF8, "application/json");
                // 4. Логируем что отправляем
                Console.WriteLine($"\n({createdCount + 1}) Приглашаем эксперта:");
                Console.WriteLine(json);
                // 5. Отправляем запрос
                var response = await httpClient.SendAsync(requestInvitationOfExpertList);
                await Task.Delay(50);
                // 6. Проверяем ответ
                if (response.IsSuccessStatusCode)
                {
                    createdCount++;
                    string responseBody = await response.Content.ReadAsStringAsync();
                    Console.WriteLine($"Эксперт приглашен на позицию. Ответ: {responseBody}");
                }
                else
                {
                    errorCount++;
                    string errorBody = await response.Content.ReadAsStringAsync();
                    Console.WriteLine($"Ошибка: {(int)response.StatusCode} {response.StatusCode}");
                    Console.WriteLine($"Детали: {errorBody}");
                }
            }
            catch (Exception ex)
            {
                errorCount++;
                Console.WriteLine($"❌ Исключение при приглашении эксперта: {ex.Message}");
            }
        }
        Console.WriteLine($"\n=== Итог по приглашениям экспертов ===");
        // Console.WriteLine($"Успешно приглашено: {createdCount}");
        // Console.WriteLine($"С ошибками: {errorCount}");
        Console.WriteLine($"Всего обработано: {jsonsCreatingPositionList.Count}");
        Console.WriteLine();
        Console.WriteLine();
        
        
        // Console.WriteLine("Список json-ов с руководителями:");
        // foreach (var managers in jsonsManagersList)
        // {
        //     string json = JsonSerializer.Serialize(managers, options);
        //     Console.WriteLine(json);
        // }
        // Console.WriteLine(jsonsManagersList.Count);
        // Console.WriteLine();
        
        
        // Получаем список json-ов для изменения департаметов (проставляем руководителей)
        var updateJsonsCreatingDepartmentList = processData.GetListJsonsUpdateManagersInDepartments(
            jsonsManagersList: jsonsManagersList,
            jsonsCreatingPositionList: jsonsCreatingPositionList,
            jsonsCreatingDepartmentList: jsonsCreatingDepartmentList);
        Console.WriteLine("Изменяем департаменты (проставлением руководителей):");
        createdCount = 0;
        errorCount = 0;
        foreach (var updateDepartmentObject in updateJsonsCreatingDepartmentList)
        {
            try
            {
                // 1. Подготовка запроса (ещё не отправка)
                var requestUpdateOfExpertList = new HttpRequestMessage(HttpMethod.Put, Config.UrlCreateDepartment);
                // 2. Настройка заголовков
                requestUpdateOfExpertList.Headers.Add("X-CULTURE", "ru"); // просим отрпавить ответ на русском языке
                requestUpdateOfExpertList.Headers.Authorization = new System.Net.Http.Headers.AuthenticationHeaderValue("Bearer", token);
                // 3. Подготавливаем JSON
                string json = JsonSerializer.Serialize(updateDepartmentObject, options);
                requestUpdateOfExpertList.Content = new StringContent(json, Encoding.UTF8, "application/json");
                // 4. Логируем что отправляем
                Console.WriteLine($"\n({createdCount + 1}) Изменяем департамент:");
                Console.WriteLine(json);
                // 5. Отправляем запрос
                var response = await httpClient.SendAsync(requestUpdateOfExpertList);
                await Task.Delay(50);
                // 6. Проверяем ответ
                if (response.IsSuccessStatusCode)
                {
                    createdCount++;
                    string responseBody = await response.Content.ReadAsStringAsync();
                    Console.WriteLine($"Департамент изменён. Ответ: {responseBody}");
                }
                else
                {
                    errorCount++;
                    string errorBody = await response.Content.ReadAsStringAsync();
                    Console.WriteLine($"Ошибка: {(int)response.StatusCode} {response.StatusCode}");
                    Console.WriteLine($"Детали: {errorBody}");
                }
            }
            catch (Exception ex)
            {
                errorCount++;
                Console.WriteLine($"❌ Исключение при изменении департамента: {ex.Message}");
            }
        }
        Console.WriteLine($"\n=== Итог по изменениям департаментов ===");
        // Console.WriteLine($"Успешно изменено: {createdCount}");
        // Console.WriteLine($"С ошибками: {errorCount}");
        // Console.WriteLine($"Всего обработано: {jsonsCreatingPositionList.Count}");
        Console.WriteLine();
        Console.WriteLine();
        
        
        

    }
}
