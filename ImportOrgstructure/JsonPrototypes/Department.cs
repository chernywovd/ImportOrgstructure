namespace ImportOrgstructure.JsonPrototypes;

// Классы для вложенных объектов
public class DepartmentManagerPosition
{
    public int id { get; set; }
    public string externalCode { get; set; } = string.Empty;
}

public class DepartmentParent
{
    public int id { get; set; }
    public string externalCode { get; set; } = string.Empty;
}

public class DepartmentCompany
{
    public int id { get; set; }
}

public class Department
{
    public bool updateIfExists { get; set; }
    public string externalCode { get; set; }
    public string name { get; set; }
    public string shortName { get; set; }
    public DepartmentManagerPosition? managerPosition { get; set; } = new();
    public DepartmentParent? parent { get; set; } = new();
    public DepartmentCompany company { get; set; } = new();
}