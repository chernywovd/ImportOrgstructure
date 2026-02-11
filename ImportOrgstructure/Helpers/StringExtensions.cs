namespace ImportOrgstructure.Helpers;

public static class StringExtensions
{
    public static string CleanStringDepartmentNumber(this string value)
        // Метод, котоный удаляет лишние пробелы, точки и нули в конце строки
    {
        if (string.IsNullOrEmpty(value)) 
            return value;
            
        // Убираем пробелы и точки в конце
        value = value.Trim().TrimEnd('.');
            
        // Убираем ".0" или ",0" в конце
        if (value.EndsWith(".0")) 
            value = value[..^2];
        if (value.EndsWith(",0")) 
            value = value[..^2];
            
        return value;
    }
    
    
    
    public static string? NullIfEmpty(this string value)
    // Метод проверки пустых значений. Если значение равно "", то возвращаем null
    {
        return string.IsNullOrEmpty(value) ? null : value;
    }
    
    
}