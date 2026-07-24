namespace SharePointMcp.Contracts.Dtos;

public record DocumentMetadataDto(
    string Id,
    string Name,
    string Author,
    string ModifiedBy,
    DateTimeOffset CreatedDate,
    DateTimeOffset ModifiedDate,
    long Size,
    string Version,
    string ContentType,
    IDictionary<string, string> Tags
);