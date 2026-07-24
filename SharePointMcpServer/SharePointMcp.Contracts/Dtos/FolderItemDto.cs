namespace SharePointMcp.Contracts.Dtos;

public record FolderItemDto(
    string Id,
    string Name,
    bool IsFolder,
    long Size,
    DateTimeOffset LastModified,
    string WebUrl
);