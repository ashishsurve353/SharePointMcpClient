using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Extensions.AI;
using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;

namespace SharePointMcp.ConsoleRunner;

// Helper model to store discovered site info
internal record SharePointSiteInfo(string Id, string DisplayName, string WebUrl);

internal class Program
{
    private const string McpServerUrl = "https://localhost:7149/mcp";
    private const string OllamaEndpoint = "http://localhost:11434";
    private const string ModelId = "qwen2.5:1.5b";

    // Active state held in memory during the session
    private static SharePointSiteInfo? _activeSite = null;

    static async Task Main(string[] args)
    {
        Console.Title = "SharePoint MCP - Interactive Ollama Orchestrator (.NET 9)";
        Console.WriteLine("==================================================");
        Console.WriteLine("   SharePoint MCP Interactive Orchestrator       ");
        Console.WriteLine("==================================================\n");

        try
        {
            // -----------------------------------------------------------------
            // 1. Connect to C# MCP Server
            // -----------------------------------------------------------------
            Console.WriteLine($"[1/4] Connecting to C# MCP Server at {McpServerUrl}...");
            var transport = new HttpClientTransport(new HttpClientTransportOptions
            {
                Endpoint = new Uri(McpServerUrl)
            });
            await using var mcpClient = await McpClient.CreateAsync(transport);

            // -----------------------------------------------------------------
            // 2. Discover MCP Tools & Configure Auto-Injection Delegate
            // -----------------------------------------------------------------
            Console.WriteLine("[2/4] Fetching available MCP tools...");
            var mcpTools = await mcpClient.ListToolsAsync();

            List<AITool> chatTools = mcpTools.Select(tool => (AITool)AIFunctionFactory.Create(
                async (AIFunctionArguments args, CancellationToken ct) =>
                {
                    var normalizedArgs = new Dictionary<string, object?>();
                    foreach (var kvp in args)
                    {
                        normalizedArgs[kvp.Key] = kvp.Value;
                    }

                    // A. Fix Casing Mismatch (site_id / siteid -> siteId)
                    if (normalizedArgs.TryGetValue("site_id", out var siteIdVal) ||
                        normalizedArgs.TryGetValue("siteid", out siteIdVal))
                    {
                        normalizedArgs.Remove("site_id");
                        normalizedArgs.Remove("siteid");
                        normalizedArgs["siteId"] = siteIdVal;
                    }

                    // B. Auto-inject active siteId if model omitted it or passed empty/null
                    if (_activeSite != null && (!normalizedArgs.ContainsKey("siteId") ||
                        normalizedArgs["siteId"] == null ||
                        string.IsNullOrWhiteSpace(normalizedArgs["siteId"]?.ToString())))
                    {
                        normalizedArgs["siteId"] = _activeSite.Id;
                        Console.ForegroundColor = ConsoleColor.DarkGray;
                        Console.WriteLine($"   ℹ️ Auto-injected active siteId: {_activeSite.DisplayName}");
                        Console.ResetColor();
                    }

                    // C. JsonElement Unwrapping & Regex Delimiter Sanitization
                    if (normalizedArgs.TryGetValue("siteId", out var rawId) && rawId != null)
                    {
                        string? idStr = rawId switch
                        {
                            string s => s,
                            JsonElement element when element.ValueKind == JsonValueKind.String => element.GetString(),
                            _ => rawId.ToString()
                        };

                        if (!string.IsNullOrEmpty(idStr))
                        {
                            // Converts slash to comma ONLY if immediately followed by a GUID
                            string guidPattern = @"/(?=[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12})";
                            normalizedArgs["siteId"] = Regex.Replace(idStr, guidPattern, ",");
                        }
                    }

                    Console.ForegroundColor = ConsoleColor.DarkYellow;
                    Console.WriteLine($"\n[MCP Call] Invoking tool '{tool.Name}'");
                    foreach (var kvp in normalizedArgs)
                    {
                        Console.WriteLine($"   -> Arg: {kvp.Key} = {kvp.Value}");
                    }
                    Console.ResetColor();

                    return await mcpClient.CallToolAsync(tool.Name, normalizedArgs);
                },
                tool.Name,
                tool.Description
            )).ToList();

            Console.WriteLine($"      Found {chatTools.Count} tools registered on server.\n");

            // -----------------------------------------------------------------
            // 3. Interactive Domain Onboarding & Site Discovery Phase
            // -----------------------------------------------------------------
            Console.WriteLine("[3/4] Domain Setup Phase");
            Console.ForegroundColor = ConsoleColor.Yellow;
            Console.Write("Enter SharePoint Domain URL (e.g. https://76xw75.sharepoint.com/): ");
            Console.ResetColor();

            string? domainInput = Console.ReadLine()?.Trim();
            if (string.IsNullOrWhiteSpace(domainInput))
            {
                domainInput = "https://76xw75.sharepoint.com/"; // Default fallback
            }

            // Standardize domain host
            string hostDomain = domainInput.Replace("https://", "").Replace("http://", "").Split('/')[0];
            Console.WriteLine($"\n🔍 Searching sites under domain '{hostDomain}'...");

            // Fetch sites directly from MCP server
            var siteListResult = await mcpClient.CallToolAsync("list_sites", new Dictionary<string, object?> { ["search"] = hostDomain });

            List<SharePointSiteInfo> discoveredSites = ParseSitesFromMcpResult(siteListResult);

            if (discoveredSites.Count == 0)
            {
                Console.ForegroundColor = ConsoleColor.Yellow;
                Console.WriteLine($"⚠️ No specific site list returned. Using root domain context for '{hostDomain}'.");
                Console.ResetColor();
                _activeSite = new SharePointSiteInfo(hostDomain, hostDomain, domainInput);
            }
            else
            {
                Console.ForegroundColor = ConsoleColor.Green;
                Console.WriteLine($"\nFound {discoveredSites.Count} site(s) on domain:\n");
                Console.ResetColor();

                for (int i = 0; i < discoveredSites.Count; i++)
                {
                    Console.WriteLine($"  [{i + 1}] {discoveredSites[i].DisplayName}");
                    Console.WriteLine($"      URL: {discoveredSites[i].WebUrl}");
                    Console.WriteLine($"      ID : {discoveredSites[i].Id}\n");
                }

                Console.ForegroundColor = ConsoleColor.Cyan;
                Console.Write($"Select a site to work with (1-{discoveredSites.Count}) [Default: 1]: ");
                Console.ResetColor();

                string? selectionInput = Console.ReadLine()?.Trim();
                if (int.TryParse(selectionInput, out int selectedIdx) && selectedIdx >= 1 && selectedIdx <= discoveredSites.Count)
                {
                    _activeSite = discoveredSites[selectedIdx - 1];
                }
                else
                {
                    _activeSite = discoveredSites[0];
                }
            }

            Console.ForegroundColor = ConsoleColor.Green;
            Console.WriteLine($"\n✅ Active Site Set: '{_activeSite.DisplayName}'");
            Console.WriteLine($"   Site ID: {_activeSite.Id}\n");
            Console.ResetColor();

            // -----------------------------------------------------------------
            // 4. Initialize Ollama Client & Set System Context
            // -----------------------------------------------------------------
            Console.WriteLine($"[4/4] Initializing Ollama client ({ModelId})...");
            IChatClient chatClient = new ChatClientBuilder(
                new OllamaChatClient(new Uri(OllamaEndpoint), ModelId))
                .UseFunctionInvocation()
                .Build();

            var chatOptions = new ChatOptions
            {
                Tools = chatTools,
                ToolMode = ChatToolMode.Auto,
                Temperature = 0.0f,
                AdditionalProperties = new()
                {
                    ["num_ctx"] = 4096,
                    ["num_predict"] = 512,
                    ["top_p"] = 0.1
                }
            };

            var jsonOptions = new JsonSerializerOptions
            {
                WriteIndented = true,
                DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull
            };

            // Prime chat history with System Instruction containing active site context
            List<ChatMessage> chatHistory = new()
            {
                new ChatMessage(ChatRole.System,
                    $"You are an AI assistant managing SharePoint resources. " +
                    $"The user is currently working with active SharePoint site '{_activeSite.DisplayName}' " +
                    $"(ID: '{_activeSite.Id}', URL: '{_activeSite.WebUrl}'). " +
                    $"Whenever the user asks for libraries, documents, folders, or metadata without specifying a site ID, " +
                    $"use the active site ID '{_activeSite.Id}'.")
            };

            Console.WriteLine("\n==================================================");
            Console.WriteLine("✅ Ready! Ask questions naturally (e.g., 'list libraries', 'recent documents').");
            Console.WriteLine("Type 'exit' to quit.");
            Console.WriteLine("==================================================\n");

            // -----------------------------------------------------------------
            // 5. Interactive Chat Loop
            // -----------------------------------------------------------------
            while (true)
            {
                Console.ForegroundColor = ConsoleColor.Cyan;
                Console.Write($"[{_activeSite.DisplayName}] User > ");
                Console.ResetColor();

                string? userPrompt = Console.ReadLine();
                if (string.IsNullOrWhiteSpace(userPrompt)) continue;
                if (userPrompt.Equals("exit", StringComparison.OrdinalIgnoreCase)) break;

                chatHistory.Add(new ChatMessage(ChatRole.User, userPrompt));

                // Display Outgoing Request Payload JSON
                var outgoingPayload = new
                {
                    model = ModelId,
                    messages = chatHistory.Select(m => new { role = m.Role.Value, content = m.Text }),
                    options = new
                    {
                        temperature = chatOptions.Temperature,
                        tool_choice = chatOptions.ToolMode?.ToString(),
                        tools = mcpTools.Select(t => new { name = t.Name, description = t.Description })
                    }
                };

                Console.ForegroundColor = ConsoleColor.DarkGray;
                Console.WriteLine("\n================ [ OUTGOING JSON REQUEST PAYLOAD ] ================");
                Console.WriteLine(JsonSerializer.Serialize(outgoingPayload, jsonOptions));
                Console.WriteLine("===================================================================\n");
                Console.ResetColor();

                Console.ForegroundColor = ConsoleColor.Yellow;
                Console.WriteLine("🤖 Processing query with Ollama...");
                Console.ResetColor();

                try
                {
                    var response = await chatClient.GetResponseAsync(chatHistory, chatOptions);

                    Console.ForegroundColor = ConsoleColor.Green;
                    if (!string.IsNullOrWhiteSpace(response.Text))
                    {
                        Console.WriteLine($"\nOllama > {response.Text}\n");
                        chatHistory.Add(new ChatMessage(ChatRole.Assistant, response.Text));
                    }
                    Console.ResetColor();
                }
                catch (Exception ex)
                {
                    Console.ForegroundColor = ConsoleColor.Red;
                    Console.WriteLine($"\n❌ Execution Error: {ex.Message}\n");
                    Console.ResetColor();
                }

                Console.WriteLine(new string('-', 50));
            }
        }
        catch (Exception ex)
        {
            Console.ForegroundColor = ConsoleColor.Red;
            Console.WriteLine($"\n❌ Startup Error: {ex.Message}");
            Console.ResetColor();
        }
    }

    /// <summary>
    /// Parses tool output from list_sites into strongly-typed SharePointSiteInfo objects
    /// </summary>
    /// <summary>
    /// Parses tool output from list_sites into strongly-typed SharePointSiteInfo objects
    /// </summary>
    /// <summary>
    /// Parses tool output from list_sites into strongly-typed SharePointSiteInfo objects
    /// </summary>
    private static List<SharePointSiteInfo> ParseSitesFromMcpResult(CallToolResult result)
    {
        var sites = new List<SharePointSiteInfo>();
        try
        {
            if (result?.Content == null) return sites;

            foreach (var block in result.Content)
            {
                // Serialize the block directly to JSON to extract the text property safely
                string blockJson = JsonSerializer.Serialize(block);
                using var blockDoc = JsonDocument.Parse(blockJson);

                string? rawText = null;

                // Check if block has a "text" or "Text" property
                if (blockDoc.RootElement.TryGetProperty("text", out var tProp) ||
                    blockDoc.RootElement.TryGetProperty("Text", out tProp))
                {
                    rawText = tProp.GetString();
                }

                if (string.IsNullOrWhiteSpace(rawText)) continue;

                // Handle double-encoded / escaped JSON strings
                using var doc = JsonDocument.Parse(rawText);
                JsonElement root = doc.RootElement;

                if (root.ValueKind == JsonValueKind.String)
                {
                    string innerJson = root.GetString()!;
                    using var innerDoc = JsonDocument.Parse(innerJson);
                    ParseSitesJsonArray(innerDoc.RootElement, sites);
                }
                else
                {
                    ParseSitesJsonArray(root, sites);
                }
            }
        }
        catch (Exception ex)
        {
            Console.ForegroundColor = ConsoleColor.DarkGray;
            Console.WriteLine($"[Debug] Could not parse sites JSON: {ex.Message}");
            Console.ResetColor();
        }
        return sites;
    }

    private static void ParseSitesJsonArray(JsonElement element, List<SharePointSiteInfo> sites)
    {
        if (element.ValueKind == JsonValueKind.Object && element.TryGetProperty("sites", out var sitesArray))
        {
            element = sitesArray;
        }

        if (element.ValueKind == JsonValueKind.Array)
        {
            foreach (var item in element.EnumerateArray())
            {
                // Check PascalCase "Id" first, fallback to camelCase "id"
                string id = GetPropertyString(item, "Id") ?? GetPropertyString(item, "id") ?? "";

                // Check PascalCase "Name" first, fallback to "displayName"
                string name = GetPropertyString(item, "Name")
                           ?? GetPropertyString(item, "displayName")
                           ?? GetPropertyString(item, "name")
                           ?? "Unnamed Site";

                // Check PascalCase "WebUrl" first, fallback to "webUrl"
                string url = GetPropertyString(item, "WebUrl") ?? GetPropertyString(item, "webUrl") ?? "";

                if (!string.IsNullOrEmpty(id))
                {
                    sites.Add(new SharePointSiteInfo(id, name, url));
                }
            }
        }
    }

    private static string? GetPropertyString(JsonElement element, string propertyName)
    {
        if (element.TryGetProperty(propertyName, out var prop) && prop.ValueKind != JsonValueKind.Null)
        {
            return prop.GetString();
        }
        return null;
    } 
}