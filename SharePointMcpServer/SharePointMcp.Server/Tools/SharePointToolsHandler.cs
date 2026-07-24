using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Server; // <-- ADD THIS NAMESPACE
using SharePointMcp.Application.Interfaces;
using SharePointMcp.Contracts.Requests;

namespace SharePointMcp.Server.Tools;

[McpServerToolType] // <-- Tells the SDK to scan this class for tools
public class SharePointToolsHandler
{
    private readonly ISharePointService _sharePointService;

    public SharePointToolsHandler(ISharePointService sharePointService)
    {
        _sharePointService = sharePointService;
    }

    [McpServerTool] // <-- Exposes SearchDocuments as an MCP tool
    [Description("Search SharePoint documents matching a query string across all indexed libraries.")]
    public async Task<string> SearchDocuments([Description("Search query parameters")] SearchDocumentsRequest request, CancellationToken ct)
    {
        var result = await _sharePointService.SearchDocumentsAsync(request.Query, ct);
        object response = result.IsSuccess ? result.Value! : result.Error;
        return JsonSerializer.Serialize(response);
    }

    [McpServerTool]
    [Description("Read and extract full plain text content of a document (PDF, Word, PPTX, TXT).")]
    public async Task<string> ReadDocument([Description("Target drive ID and file ID")] ReadDocumentRequest request, CancellationToken ct)
    {
        var result = await _sharePointService.ReadDocumentAsync(request.DriveId, request.FileId, ct);
        object response = result.IsSuccess ? result.Value! : result.Error;
        return JsonSerializer.Serialize(response);
    }

    [McpServerTool]
    [Description("List all document libraries for a given SharePoint Site ID.")]
    public async Task<string> ListLibraries([Description("Target SharePoint Site ID")] string siteId, CancellationToken ct)
    {
        var result = await _sharePointService.ListLibrariesAsync(siteId, ct);
        object response = result.IsSuccess ? result.Value! : result.Error;
        return JsonSerializer.Serialize(response);
    }

    [McpServerTool]
    [Description("Browse files and folders inside a given library path.")]
    public async Task<string> BrowseFolder([Description("Browse parameters")] BrowseFolderRequest request, CancellationToken ct)
    {
        var result = await _sharePointService.BrowseFolderAsync(request.DriveId, request.Path, ct);
        object response = result.IsSuccess ? result.Value! : result.Error;
        return JsonSerializer.Serialize(response);
    }

    [McpServerTool]
    [Description("Get detailed metadata for a document including author, modified date, size, and tags.")]
    public async Task<string> GetDocumentMetadata([Description("Metadata request specifications")] GetDocumentMetadataRequest request, CancellationToken ct)
    {
        var result = await _sharePointService.GetDocumentMetadataAsync(request.DriveId, request.FileId, ct);
        object response = result.IsSuccess ? result.Value! : result.Error;
        return JsonSerializer.Serialize(response);
    }

    [McpServerTool]
    [Description("Retrieve top recent documents modified in a SharePoint site.")]
    public async Task<string> RecentDocuments([Description("Site ID")] string siteId, [Description("Max items to fetch")] int limit, CancellationToken ct)
    {
        var result = await _sharePointService.GetRecentDocumentsAsync(siteId, limit, ct);
        object response = result.IsSuccess ? result.Value! : result.Error;
        return JsonSerializer.Serialize(response);
    }

    [McpServerTool]
    [Description("Get detailed information regarding a specific SharePoint site.")]
    public async Task<string> GetSiteInformation([Description("Target Site ID")] string siteId, CancellationToken ct)
    {
        var result = await _sharePointService.GetSiteInformationAsync(siteId, ct);
        object response = result.IsSuccess ? result.Value! : result.Error;
        return JsonSerializer.Serialize(response);
    }

    [McpServerTool]
    [Description("List all accessible SharePoint sites in the tenant.")]
    public async Task<string> ListSites(CancellationToken ct)
    {
        var result = await _sharePointService.ListSitesAsync(ct);
        object response = result.IsSuccess ? result.Value! : result.Error;
        return JsonSerializer.Serialize(response);
    }
}