namespace ImportOrgstructure.JsonPrototypes;


// Классы для вложенных объектов
public class ExpertInvitation
{
    public string? firstName { get; set; } = string.Empty;
    public string? lastName { get; set; } = string.Empty;
    public string? middleName { get; set; } = string.Empty;
    public string? email { get; set; } = string.Empty;
    public string? phoneNumber { get; set; } = string.Empty;
    
}


public class Expert
{
    public int id { get; set; }
    public string? externalCode { get; set; }
    public ExpertInvitation invitation { get; set; }
}