// DocumentContentDto.cs
namespace SharePointMcp.Contracts.Dtos;

public record DocumentContentDto(
    string FileId,
    string Name,
    string MimeType,
    string ContentText,
    long SizeBytes,
    DateTimeOffset LastModified
);