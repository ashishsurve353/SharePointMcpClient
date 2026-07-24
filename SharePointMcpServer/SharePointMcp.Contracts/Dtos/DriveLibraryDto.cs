namespace SharePointMcp.Contracts.Dtos;

public record DriveLibraryDto(
    string Id,
    string Name,
    string Description,
    string WebUrl,
    string DriveType
);