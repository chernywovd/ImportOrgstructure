namespace ImportOrgstructure.Helpers;
using ImportOrgstructure.JsonPrototypes;


public static class ParentSearch
{
    public static DepartmentParent? GetParent(string childCode, List<Dictionary<string, string>> parentChildList)
    {
        // Метод, находящий внешний код родителя для создания департамента
        
        // Ищем словарь, где Child равен переданному коду
        var parentChildPair = parentChildList
            .FirstOrDefault(dict => 
                dict.ContainsKey("Child") && 
                dict["Child"] == childCode);
    
        // Если не нашли - возвращаем null
        if (parentChildPair == null)
            return null;
    
        // Проверяем, есть ли ключ "Parent" и не пустое ли значение
        if (parentChildPair.ContainsKey("Parent"))
        {
            string parentValue = parentChildPair["Parent"];
            DepartmentParent parent = new DepartmentParent()
            {
                id = 0,
                externalCode = parentValue
            };
            return string.IsNullOrEmpty(parentValue) ? null : parent;
        }
    
        return null;
    }
}