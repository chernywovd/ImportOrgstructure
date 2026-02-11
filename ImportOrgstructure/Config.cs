namespace ImportOrgstructure;
using System.Collections.Generic;
using Microsoft.Extensions.Configuration;


public class Config
{
    public static readonly HttpClient HttpClient = new HttpClient();
    
    private static readonly IConfigurationRoot Configuration;
    
    static Config()
    {
        // 1. Находим папку проекта
        var projectRoot = GetProjectRootDirectory();
        
        // 2. Проверяем существование файлов
        var appSettingsPath = Path.Combine(projectRoot, "appsettings.json");
        var devSettingsPath = Path.Combine(projectRoot, "appsettings.Development.json");
        
        // 3. Строим конфигурацию
        Configuration = new ConfigurationBuilder()
            .SetBasePath(projectRoot)
            .AddJsonFile("appsettings.json", optional: false)  // Обязательный
            .AddJsonFile("appsettings.Development.json", optional: true) // Опциональный
            .Build();
    }
    
    private static string GetProjectRootDirectory()
    {
        var currentDir = Directory.GetCurrentDirectory();
        
        // Если запускаем из bin/Debug/net8.0/
        if (currentDir.Contains("\\bin\\Debug\\") || currentDir.Contains("/bin/Debug/"))
        {
            return Path.GetFullPath(Path.Combine(currentDir, "..", "..", ".."));
        }
        
        return currentDir;
    }
    
    // Helper method для получения значений
    private static T GetValue<T>(string key, T defaultValue = default)
    {
        try
        {
            var value = Configuration[key];
            if (string.IsNullOrEmpty(value))
            {
                Console.WriteLine($"⚠️ Key '{key}' not found, using default: {defaultValue}");
                return defaultValue;
            }
            
            return (T)Convert.ChangeType(value, typeof(T));
        }
        catch (Exception ex)
        {
            Console.WriteLine($"❌ Error getting '{key}': {ex.Message}");
            return defaultValue;
        }
    }
    
    // URL для подключения (Prod и Test)
    // public static readonly string UrlForConn = "https://sts.in.top/connect/token";
    public static string UrlForConn => GetValue<string>("Connection:UrlForConn");
    
    
    
    // Заголовок
    public static readonly Dictionary<string, string> Headers = new Dictionary<string, string>
    {
        { "Content-Type", "application/x-www-form-urlencoded" }
    };

    // Клиентские данные компании
    public static string ClientId => GetValue<string>("Connection:ClientId");
    public static string ClientSecret => GetValue<string>("Connection:ClientSecret");
    public static int ClientCompany => GetValue<int>("Connection:ClientCompany");
    
    // API URLs (Prod и Test)
    // public static readonly string UrlCreateDepartment = "https://api.in.top/api/es/v1/ClientOrgstructure/department/create";
    // public static readonly string UrlCreatePosition = "https://api.in.top/api/es/v1/ClientOrgstructure/position/create";
    // public static readonly string UrlInvitationOfExpert = "https://api.in.top/api/es/v1/ClientOrgstructure/position/update/expert";
    
    public static string UrlCreateDepartment => GetValue<string>("ApiEndpoints:CreateDepartment");
    public static string UrlCreatePosition => GetValue<string>("ApiEndpoints:CreatePosition");
    public static string UrlInvitationOfExpert => GetValue<string>("ApiEndpoints:InvitationOfExpert");

    // Путь к файлу Excel
    public static string ExcelFilePath => GetValue<string>("Excel:FilePath");
    public static string SheetName => GetValue<string>("Excel:SheetName", "Корзина");

}
