using Microsoft.Graph;
using Microsoft.Graph.Models;
using Microsoft.Graph.Models.ODataErrors;
using Microsoft.Extensions.Logging;
using SharePointMcp.Application.Interfaces;
using SharePointMcp.Contracts.Dtos;
using SharePointMcp.Domain.Common;
using SharePointMcp.Graph.Authentication;

namespace SharePointMcp.Graph.Services;

public class GraphSharePointClient : ISharePointService
{
    private readonly GraphServiceClient _graphClient;
    private readonly IDocumentProcessorService _documentProcessor;
    private readonly ILogger<GraphSharePointClient> _logger;

    public GraphSharePointClient(
        GraphAuthProvider authProvider,
        IDocumentProcessorService documentProcessor,
        ILogger<GraphSharePointClient> logger)
    {
        _documentProcessor = documentProcessor;
        _logger = logger;
        _graphClient = new GraphServiceClient(authProvider.GetCredential(), new[] { "https://graph.microsoft.com/.default" });
    }

    public async Task<Result<IEnumerable<DocumentDto>>> SearchDocumentsAsync(string query, CancellationToken ct = default)
    {
        try
        {
            var requestBody = new Microsoft.Graph.Search.Query.QueryPostRequestBody
            {
                Requests = new List<SearchRequest>
                {
                    new SearchRequest
                    {
                        EntityTypes = new List<EntityType?> { EntityType.DriveItem },
                        Query = new SearchQuery { QueryString = query }
                    }
                }
            };

            var searchResponse = await _graphClient.Search.Query.PostAsync(requestBody, cancellationToken: ct);
            var results = new List<DocumentDto>();

            var container = searchResponse?.Value?.FirstOrDefault()?.HitsContainers?.FirstOrDefault();
            if (container?.Hits != null)
            {
                foreach (var hit in container.Hits)
                {
                    if (hit.Resource is DriveItem driveItem)
                    {
                        results.Add(new DocumentDto(
                            driveItem.Id ?? string.Empty,
                            driveItem.Name ?? "Unknown",
                            driveItem.WebUrl ?? string.Empty,
                            driveItem.ParentReference?.DriveId ?? "Unknown",
                            driveItem.LastModifiedDateTime ?? DateTimeOffset.UtcNow
                        ));
                    }
                }
            }

            return Result<IEnumerable<DocumentDto>>.Success(results);
        }
        catch (ODataError ex)
        {
            _logger.LogError(ex, "Graph API search error: {Message}", ex.Error?.Message);
            return Result<IEnumerable<DocumentDto>>.Failure(new Error("Graph.SearchError", ex.Error?.Message ?? "Graph search failed."));
        }
    }

    public async Task<Result<DocumentContentDto>> ReadDocumentAsync(string driveId, string fileId, CancellationToken ct = default)
    {
        try
        {
            var item = await _graphClient.Drives[driveId].Items[fileId].GetAsync(cancellationToken: ct);
            if (item == null)
                return Result<DocumentContentDto>.Failure(new Error("Graph.NotFound", "Document item not found."));

            using var contentStream = await _graphClient.Drives[driveId].Items[fileId].Content.GetAsync(cancellationToken: ct);
            if (contentStream == null)
                return Result<DocumentContentDto>.Failure(new Error("Graph.ContentNull", "Document content empty."));

            var mimeType = item.File?.MimeType ?? "application/octet-stream";
            var text = await _documentProcessor.ExtractTextAsync(contentStream, mimeType, ct);

            return Result<DocumentContentDto>.Success(new DocumentContentDto(
                item.Id!,
                item.Name!,
                mimeType,
                text,
                item.Size ?? 0,
                item.LastModifiedDateTime ?? DateTimeOffset.UtcNow
            ));
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Error reading document {FileId} in drive {DriveId}", fileId, driveId);
            return Result<DocumentContentDto>.Failure(new Error("Graph.ReadError", ex.Message));
        }
    }

    public async Task<Result<IEnumerable<DriveLibraryDto>>> ListLibrariesAsync(string siteId, CancellationToken ct = default)
    {
        try
        {
            var drives = await _graphClient.Sites[siteId].Drives.GetAsync(cancellationToken: ct);
            var libraries = drives?.Value?.Select(d => new DriveLibraryDto(
                d.Id!,
                d.Name!,
                d.Description ?? string.Empty,
                d.WebUrl!,
                d.DriveType!
            )) ?? Enumerable.Empty<DriveLibraryDto>();

            return Result<IEnumerable<DriveLibraryDto>>.Success(libraries);
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Failed listing libraries for site {SiteId}", siteId);
            return Result<IEnumerable<DriveLibraryDto>>.Failure(new Error("Graph.ListLibrariesError", ex.Message));
        }
    }

    public async Task<Result<IEnumerable<FolderItemDto>>> BrowseFolderAsync(string driveId, string folderPath, CancellationToken ct = default)
    {
        try
        {
            // In Graph SDK v5, use .Items["root"] instead of .Root to access .Children or .ItemWithPath()
            var children = string.IsNullOrWhiteSpace(folderPath) || folderPath == "/"
                ? await _graphClient.Drives[driveId].Items["root"].Children.GetAsync(cancellationToken: ct)
                : await _graphClient.Drives[driveId].Items["root"].ItemWithPath(folderPath).Children.GetAsync(cancellationToken: ct);

            var items = children?.Value?.Select(i => new FolderItemDto(
                i.Id!,
                i.Name!,
                i.Folder != null,
                i.Size ?? 0,
                i.LastModifiedDateTime ?? DateTimeOffset.UtcNow,
                i.WebUrl!
            )) ?? Enumerable.Empty<FolderItemDto>();

            return Result<IEnumerable<FolderItemDto>>.Success(items);
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Failed to browse folder {Path} on drive {DriveId}", folderPath, driveId);
            return Result<IEnumerable<FolderItemDto>>.Failure(new Error("Graph.BrowseError", ex.Message));
        }
    }

    public async Task<Result<DocumentMetadataDto>> GetDocumentMetadataAsync(string driveId, string fileId, CancellationToken ct = default)
    {
        try
        {
            var item = await _graphClient.Drives[driveId].Items[fileId].GetAsync(config =>
            {
                config.QueryParameters.Expand = new[] { "listItem" };
            }, ct);

            if (item == null)
                return Result<DocumentMetadataDto>.Failure(new Error("Graph.NotFound", "Document not found."));

            var tags = new Dictionary<string, string>();
            if (item.ListItem?.Fields?.AdditionalData != null)
            {
                foreach (var kvp in item.ListItem.Fields.AdditionalData)
                {
                    if (kvp.Value is string val)
                        tags[kvp.Key] = val;
                }
            }

            return Result<DocumentMetadataDto>.Success(new DocumentMetadataDto(
                item.Id!,
                item.Name!,
                item.CreatedBy?.User?.DisplayName ?? "Unknown",
                item.LastModifiedBy?.User?.DisplayName ?? "Unknown",
                item.CreatedDateTime ?? DateTimeOffset.MinValue,
                item.LastModifiedDateTime ?? DateTimeOffset.MinValue,
                item.Size ?? 0,
                item.Publication?.Level ?? "1.0",
                item.File?.MimeType ?? "application/octet-stream",
                tags
            ));
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Failed retrieving metadata for file {FileId}", fileId);
            return Result<DocumentMetadataDto>.Failure(new Error("Graph.MetadataError", ex.Message));
        }
    }

    public async Task<Result<IEnumerable<DocumentDto>>> GetRecentDocumentsAsync(string siteId, int limit = 10, CancellationToken ct = default)
    {
        try
        {
            var drives = await _graphClient.Sites[siteId].Drives.GetAsync(cancellationToken: ct);
            var mainDrive = drives?.Value?.FirstOrDefault();
            if (mainDrive == null)
                return Result<IEnumerable<DocumentDto>>.Failure(new Error("Graph.DriveNotFound", "No default drive found."));

            var recentItems = await _graphClient.Drives[mainDrive.Id].Recent.GetAsync(cancellationToken: ct);
            var results = recentItems?.Value?.Take(limit).Select(item => new DocumentDto(
                item.Id!,
                item.Name!,
                item.WebUrl!,
                mainDrive.Id!,
                item.LastModifiedDateTime ?? DateTimeOffset.UtcNow
            )) ?? Enumerable.Empty<DocumentDto>();

            return Result<IEnumerable<DocumentDto>>.Success(results);
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Failed getting recent documents for site {SiteId}", siteId);
            return Result<IEnumerable<DocumentDto>>.Failure(new Error("Graph.RecentError", ex.Message));
        }
    }

    public async Task<Result<Stream>> DownloadDocumentAsync(string driveId, string fileId, CancellationToken ct = default)
    {
        try
        {
            var stream = await _graphClient.Drives[driveId].Items[fileId].Content.GetAsync(cancellationToken: ct);
            if (stream == null)
                return Result<Stream>.Failure(new Error("Graph.DownloadError", "Stream was null."));

            return Result<Stream>.Success(stream);
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Failed downloading document {FileId}", fileId);
            return Result<Stream>.Failure(new Error("Graph.DownloadError", ex.Message));
        }
    }

    public async Task<Result<SiteInfoDto>> GetSiteInformationAsync(string siteId, CancellationToken ct = default)
    {
        try
        {
            var site = await _graphClient.Sites[siteId].GetAsync(cancellationToken: ct);
            if (site == null)
                return Result<SiteInfoDto>.Failure(new Error("Graph.SiteNotFound", "Site not found."));

            return Result<SiteInfoDto>.Success(new SiteInfoDto(
                site.Id!,
                site.DisplayName ?? string.Empty,
                site.Description ?? string.Empty,
                site.WebUrl!
            ));
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Error getting site information for {SiteId}", siteId);
            return Result<SiteInfoDto>.Failure(new Error("Graph.SiteError", ex.Message));
        }
    }

    public async Task<Result<List<SiteDto>>> ListSitesAsync(CancellationToken ct)
    {
        try
        {
            // 1. Call the dedicated GetAllSites endpoint in Microsoft Graph SDK v5
            var response = await _graphClient.Sites
                .GetAllSites
                .GetAsGetAllSitesGetResponseAsync(cancellationToken: ct);

            if (response?.Value == null)
            {
                return Result<List<SiteDto>>.Success(new List<SiteDto>());
            }

            // 2. Map Graph Site objects to your DTO
            var sites = response.Value.Select(s => new SiteDto
            {
                Id = s.Id,
                Name = s.DisplayName ?? s.Name,
                WebUrl = s.WebUrl,
                Description = s.Description
            }).ToList();

            return Result<List<SiteDto>>.Success(sites);
        }
        catch (Exception ex)
        {
            return Result<List<SiteDto>>.Failure(
    new Error("SharePoint.ListSitesFailed", $"Failed to list SharePoint sites: {ex.Message}")
);
        }
    }
}