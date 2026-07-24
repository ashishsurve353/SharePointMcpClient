namespace SharePointMcp.Contracts.Dtos;

public record SiteInfoDto(
    string Id,
    string DisplayName,
    string Description,
    string WebUrl
);