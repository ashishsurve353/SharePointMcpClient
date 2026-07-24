// DocumentDto.cs
namespace SharePointMcp.Contracts.Dtos;

public record DocumentDto(
    string Id,
    string Name,
    string Url,
    string Library,
    DateTimeOffset Modified
);