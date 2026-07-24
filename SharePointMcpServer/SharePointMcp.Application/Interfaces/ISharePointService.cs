using SharePointMcp.Contracts.Dtos;
using SharePointMcp.Domain.Common;

namespace SharePointMcp.Application.Interfaces;

public interface ISharePointService
{
    Task<Result<IEnumerable<DocumentDto>>> SearchDocumentsAsync(string query, CancellationToken ct = default);
    Task<Result<DocumentContentDto>> ReadDocumentAsync(string driveId, string fileId, CancellationToken ct = default);
    Task<Result<IEnumerable<DriveLibraryDto>>> ListLibrariesAsync(string siteId, CancellationToken ct = default);
    Task<Result<IEnumerable<FolderItemDto>>> BrowseFolderAsync(string driveId, string folderPath, CancellationToken ct = default);
    Task<Result<DocumentMetadataDto>> GetDocumentMetadataAsync(string driveId, string fileId, CancellationToken ct = default);
    Task<Result<IEnumerable<DocumentDto>>> GetRecentDocumentsAsync(string siteId, int limit = 10, CancellationToken ct = default);
    Task<Result<Stream>> DownloadDocumentAsync(string driveId, string fileId, CancellationToken ct = default);
    Task<Result<SiteInfoDto>> GetSiteInformationAsync(string siteId, CancellationToken ct = default);
    Task<Result<List<SiteDto>>> ListSitesAsync(CancellationToken ct);
}