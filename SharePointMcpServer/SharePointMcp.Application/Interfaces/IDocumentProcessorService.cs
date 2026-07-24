namespace SharePointMcp.Application.Interfaces;

public interface IDocumentProcessorService
{
    Task<string> ExtractTextAsync(Stream stream, string mimeType, CancellationToken ct = default);
}