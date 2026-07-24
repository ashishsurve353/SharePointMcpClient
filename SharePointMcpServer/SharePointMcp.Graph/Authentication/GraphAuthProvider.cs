using Azure.Identity;
using Microsoft.Extensions.Options;
using SharePointMcp.Application.Configuration;

namespace SharePointMcp.Graph.Authentication;

public class GraphAuthProvider
{
    private readonly AzureEntraOptions _options;
    private ClientSecretCredential? _credential;

    public GraphAuthProvider(IOptions<AzureEntraOptions> options)
    {
        _options = options.Value;
    }

    public ClientSecretCredential GetCredential()
    {
        return _credential ??= new ClientSecretCredential(
            _options.TenantId,
            _options.ClientId,
            _options.ClientSecret,
            new TokenCredentialOptions
            {
                AuthorityHost = AzureAuthorityHosts.AzurePublicCloud
            });
    }
}