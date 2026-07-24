using System.Text;
using DocumentFormat.OpenXml.Packaging;
using Microsoft.Extensions.Logging;
using SharePointMcp.Application.Interfaces;
using UglyToad.PdfPig;

namespace SharePointMcp.Application.Services;

public class DocumentProcessorService : IDocumentProcessorService
{
    private readonly ILogger<DocumentProcessorService> _logger;

    public DocumentProcessorService(ILogger<DocumentProcessorService> logger)
    {
        _logger = logger;
    }

    public async Task<string> ExtractTextAsync(Stream stream, string mimeType, CancellationToken ct = default)
    {
        try
        {
            return mimeType.ToLowerInvariant() switch
            {
                "application/pdf" => ExtractPdfText(stream),
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document" => ExtractDocxText(stream),
                "application/vnd.openxmlformats-officedocument.presentationml.presentation" => ExtractPptxText(stream),
                "text/plain" or "text/markdown" => await ExtractPlainTextAsync(stream, ct),
                _ => throw new NotSupportedException($"MIME type '{mimeType}' is not supported for text extraction.")
            };
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Failed to extract text for MIME type {MimeType}", mimeType);
            throw;
        }
    }

    private static string ExtractPdfText(Stream stream)
    {
        var sb = new StringBuilder();
        using var pdf = PdfDocument.Open(stream);
        foreach (var page in pdf.GetPages())
        {
            sb.AppendLine(page.Text);
        }
        return sb.ToString();
    }

    private static string ExtractDocxText(Stream stream)
    {
        var sb = new StringBuilder();
        using var doc = WordprocessingDocument.Open(stream, false);
        var body = doc.MainDocumentPart?.Document.Body;
        if (body != null)
        {
            foreach (var paragraph in body.Descendants<DocumentFormat.OpenXml.Wordprocessing.Paragraph>())
            {
                sb.AppendLine(paragraph.InnerText);
            }
        }
        return sb.ToString();
    }

    private static string ExtractPptxText(Stream stream)
    {
        var sb = new StringBuilder();
        using var ppt = PresentationDocument.Open(stream, false);
        var slides = ppt.PresentationPart?.SlideParts;
        if (slides != null)
        {
            foreach (var slide in slides)
            {
                foreach (var text in slide.Slide.Descendants<DocumentFormat.OpenXml.Drawing.Text>())
                {
                    sb.Append(text.Text).Append(' ');
                }
                sb.AppendLine();
            }
        }
        return sb.ToString();
    }

    private static async Task<string> ExtractPlainTextAsync(Stream stream, CancellationToken ct)
    {
        using var reader = new StreamReader(stream, Encoding.UTF8);
        return await reader.ReadToEndAsync(ct);
    }
}