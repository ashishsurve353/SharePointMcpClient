namespace SharePointMcp.Application.Configuration;

public class VectorDbOptions
{
    public string ConnectionString { get; set; } = "http://localhost:6334";
    public string ApiKey { get; set; } = string.Empty;
    public string CollectionName { get; set; } = "sharepoint_docs";
}