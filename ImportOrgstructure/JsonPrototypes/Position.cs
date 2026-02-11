namespace ImportOrgstructure.JsonPrototypes;


// Классы для вложенных объектов
public class PositionDepartment
{
    public int id { get; set; }
    public string externalCode { get; set; } = string.Empty;
}

public class PositionManagerPosition
{
    public int id { get; set; }
    public string externalCode { get; set; } = string.Empty;
}

public class PositionExpert
{
    public int id { get; set; }
}

public class PositionTemplate
{
    public int id { get; set; }
    public string code { get; set; } = string.Empty;
    
}


public class Position
{
    public bool updateIfExists { get; set; }
    public string name { get; set; }
    public string nameGenetive { get; set; }
    public string? legalName { get; set; }
    public string? legalNameGenetive { get; set; }
    public string shortName { get; set; }
    public string externalCode { get; set; }
    public PositionDepartment department { get; set; } = new();
    public PositionManagerPosition? managerPosition { get; set; } = new();
    public PositionExpert? expert { get; set; } = new();
    public PositionTemplate? template { get; set; } = new();
    
}