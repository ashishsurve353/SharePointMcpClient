using Serilog;
using SharePointMcp.Application.Configuration;
using SharePointMcp.Application.Interfaces;
using SharePointMcp.Application.Services;
using SharePointMcp.Graph.Authentication;
using SharePointMcp.Graph.Services;
using SharePointMcp.Server.Middleware;
using SharePointMcp.Server.Tools;

var builder = WebApplication.CreateBuilder(args);

// Serilog Configuration
Log.Logger = new LoggerConfiguration().ReadFrom.Configuration(builder.Configuration).CreateLogger();

builder.Host.UseSerilog();

// 1. Add CORS to allow browser-based MCP clients to connect
builder.Services.AddCors(options =>
{
    options.AddDefaultPolicy(policy =>
    {
        policy.AllowAnyOrigin()
              .AllowAnyHeader()
              .AllowAnyMethod();
    });
});

// Configure Strongly Typed Options
builder.Services.Configure<AzureEntraOptions>(builder.Configuration.GetSection("AzureEntra"));
builder.Services.Configure<VectorDbOptions>(builder.Configuration.GetSection("VectorDb"));

// Register Core Application & Graph Services
builder.Services.AddSingleton<GraphAuthProvider>();
builder.Services.AddTransient<IDocumentProcessorService, DocumentProcessorService>();
builder.Services.AddScoped<ISharePointService, GraphSharePointClient>();
builder.Services.AddScoped<SharePointToolsHandler>();

// Register MCP Server with HTTP Transport and Tools
builder.Services.AddMcpServer(options =>
{
    options.ServerInfo = new()
    {
        Name = "SharePoint Enterprise MCP Server",
        Version = "1.0.0"
    };
}).WithHttpTransport(httpOptions =>
{
    httpOptions.Stateless = true; // Enables simple HTTP request handling
})
.WithTools<SharePointToolsHandler>();

builder.Services.AddHealthChecks();

var app = builder.Build();

app.UseMiddleware<GlobalExceptionHandlingMiddleware>();

// 2. Enable CORS Middleware
app.UseCors();

app.UseRouting();

app.MapHealthChecks("/health");

// 3. Explicitly map MCP route to /mcp
app.MapMcp("/mcp");

Log.Information("Starting SharePoint MCP Server on .NET 9...");
await app.RunAsync();