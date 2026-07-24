using Microsoft.Extensions.AI;
using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;

namespace SharePointMcp.ConsoleRunner;

internal class Program
{
    // Configuration Settings
    private const string McpServerUrl = "https://localhost:7149/mcp";
    private const string OllamaEndpoint = "http://localhost:11434";
    private const string ModelId = "qwen2.5:1.5b";

    static async Task Main(string[] args)
    {
        Console.Title = "SharePoint MCP - Ollama Orchestrator (.NET 9)";
        Console.WriteLine("==================================================");
        Console.WriteLine("   SharePoint MCP Orchestrator starting up...    ");
        Console.WriteLine("==================================================\n");

        try
        {
            // -----------------------------------------------------------------
            // 1. Setup MCP Client Transport & Connect to C# Server
            // -----------------------------------------------------------------
            Console.WriteLine($"[1/3] Connecting to C# MCP Server at {McpServerUrl}...");

            var transport = new HttpClientTransport(new HttpClientTransportOptions
            {
                Endpoint = new Uri(McpServerUrl)
            });

            await using var mcpClient = await McpClient.CreateAsync(transport);

            // -----------------------------------------------------------------
            // 2. Discover MCP Tools & Map to AITool List
            // -----------------------------------------------------------------
            // 2. Discover MCP Tools & Map to AITool List
            Console.WriteLine("[2/3] Fetching available MCP tools...");
            var mcpTools = await mcpClient.ListToolsAsync();

            List<AITool> chatTools = mcpTools.Select(tool => (AITool)AIFunctionFactory.Create(
     async (AIFunctionArguments args, CancellationToken ct) =>
     {
         // 1. Convert incoming arguments to a mutable dictionary
         var normalizedArgs = new Dictionary<string, object?>();

         foreach (var kvp in args)
         {
             normalizedArgs[kvp.Key] = kvp.Value;
         }

         // 2. Fix parameter name casing (site_id / siteid -> siteId)
         if (normalizedArgs.TryGetValue("site_id", out var siteIdVal) ||
             normalizedArgs.TryGetValue("siteid", out siteIdVal))
         {
             normalizedArgs.Remove("site_id");
             normalizedArgs.Remove("siteid");
             normalizedArgs["siteId"] = siteIdVal;
         }
         Console.WriteLine("beforr replacing /");
         // 3. Extract string value from string OR JsonElement
         if (normalizedArgs.TryGetValue("siteId", out var rawId) && rawId != null)
         {
             Console.WriteLine("inside replacing /");
             string? idStr = rawId switch
             {
                 string s => s,
                 JsonElement element when element.ValueKind == JsonValueKind.String => element.GetString(),
                 _ => rawId.ToString()
             };

             if (!string.IsNullOrEmpty(idStr))
             {
                 Console.WriteLine(idStr);
                 // Regex matches a slash ONLY if followed by a GUID: /12345678-1234-1234-1234-123456789abc
                 // This leaves site paths like domain.com:/sites/HR untouched!
                 string guidPattern = @"/(?=[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12})";

                 string cleanedId = Regex.Replace(idStr, guidPattern, ",");

                 normalizedArgs["siteId"] = cleanedId;
                 Console.WriteLine(cleanedId);
             }
         }

         Console.ForegroundColor = ConsoleColor.DarkYellow;
         Console.WriteLine($"\n[MCP Call] Invoking tool '{tool.Name}'");
         foreach (var kvp in normalizedArgs)
         {
             Console.WriteLine($"   -> Normalized Arg: {kvp.Key} = {kvp.Value}");
         }
         Console.ResetColor();

         // 4. Send normalized arguments to MCP Server
         return await mcpClient.CallToolAsync(tool.Name, normalizedArgs);
     },
     tool.Name,
     tool.Description
 )).ToList();

            Console.WriteLine($"      Found {chatTools.Count} tools registered on server.\n");

            // -----------------------------------------------------------------
            // 3. Initialize Ollama Client with Function Invocation Middleware
            // -----------------------------------------------------------------
            Console.WriteLine($"[3/3] Initializing Ollama client ({ModelId})...");

            // Create inner client
            IChatClient ollamaClient = new OllamaChatClient(new Uri(OllamaEndpoint), ModelId);

            // Wrap in ChatClientBuilder with function invocation pipeline
            IChatClient chatClient = new ChatClientBuilder(ollamaClient)
                .UseFunctionInvocation()
                .Build();

            // Optimized ChatOptions for Tool Calling
            var chatOptions = new ChatOptions
            {
                Tools = chatTools,
                ToolMode = ChatToolMode.Auto,
                Temperature = 0.0f, // Deterministic output for tool schema matching
                AdditionalProperties = new()
                {
                    ["num_ctx"] = 4096,   // Limits context buffer to fit comfortably in VRAM
                    ["num_predict"] = 512, // Prevents overly long text generation
                    ["top_p"] = 0.1       // High confidence token selection
                }
            };

            // JSON Serializer options for outgoing payload display
            var jsonOptions = new JsonSerializerOptions
            {
                WriteIndented = true,
                DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull
            };

            // Maintain conversation context
            List<ChatMessage> chatHistory = new();

            Console.WriteLine("\n✅ Ready! Enter your prompts below (Type 'exit' to quit).\n");

            // -----------------------------------------------------------------
            // 4. Interactive Chat Loop
            // -----------------------------------------------------------------
            while (true)
            {
                Console.ForegroundColor = ConsoleColor.Cyan;
                Console.Write("User > ");
                Console.ResetColor();

                string? userPrompt = Console.ReadLine();

                if (string.IsNullOrWhiteSpace(userPrompt))
                    continue;

                if (userPrompt.Equals("exit", StringComparison.OrdinalIgnoreCase))
                    break;

                // Add user prompt to conversation history
                var userMessage = new ChatMessage(ChatRole.User, userPrompt);
                chatHistory.Add(userMessage);

                // -------------------------------------------------------------
                // 5. Construct & Print Outgoing JSON Payload
                // -------------------------------------------------------------
                var outgoingPayload = new
                {
                    model = ModelId,
                    messages = chatHistory.Select(m => new
                    {
                        role = m.Role.Value,
                        content = m.Text
                    }),
                    options = new
                    {
                        temperature = chatOptions.Temperature,
                        tool_choice = chatOptions.ToolMode?.ToString(),
                        tools = mcpTools.Select(t => new
                        {
                            name = t.Name,
                            description = t.Description
                        })
                    }
                };

                string jsonPayloadString = JsonSerializer.Serialize(outgoingPayload, jsonOptions);

                Console.ForegroundColor = ConsoleColor.DarkGray;
                Console.WriteLine("\n================ [ OUTGOING JSON REQUEST PAYLOAD ] ================");
                Console.WriteLine(jsonPayloadString);
                Console.WriteLine("===================================================================\n");
                Console.ResetColor();

                Console.ForegroundColor = ConsoleColor.Yellow;
                Console.WriteLine("🤖 Sending request to Ollama & executing tools...");
                Console.ResetColor();

                // -------------------------------------------------------------
                // 6. Execute Request & Print Tool/Text Response
                // -------------------------------------------------------------
                try
                {
                    var response = await chatClient.GetResponseAsync(chatHistory, chatOptions);

                    Console.ForegroundColor = ConsoleColor.Green;

                    if (!string.IsNullOrWhiteSpace(response.Text))
                    {
                        Console.WriteLine($"\nOllama > {response.Text}\n");
                        chatHistory.Add(new ChatMessage(ChatRole.Assistant, response.Text));
                    }
                    else
                    {
                        // Fallback check to inspect function calls if plain text is empty
                        var toolCalls = response.Messages
                            .SelectMany(m => m.Contents)
                            .OfType<FunctionCallContent>();

                        if (toolCalls.Any())
                        {
                            foreach (var call in toolCalls)
                            {
                                Console.WriteLine($"\n🛠️  Executed Tool: {call.Name}");
                                Console.WriteLine($"   Arguments: {JsonSerializer.Serialize(call.Arguments)}");
                            }
                        }
                        else
                        {
                            Console.WriteLine("\nOllama > (No response returned)");
                        }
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
}