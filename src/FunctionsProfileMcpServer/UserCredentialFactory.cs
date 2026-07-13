using Azure.Core;
using Azure.Identity;
using Microsoft.Azure.Functions.Worker.Extensions.Mcp;

namespace FunctionsProfileMcpServer;

/// <summary>
/// Builds a <see cref="TokenCredential"/> that represents the signed-in user so that
/// downstream calls (SharePoint REST, Microsoft Graph) run as that user via the
/// On-Behalf-Of (OBO) flow.
///
/// This mirrors the official Azure-Samples/remote-mcp-functions-dotnet pattern, with an
/// added client-secret OBO branch for testing the real exchange locally:
///   * Client-secret OBO (opt-in): when AZURE_TENANT_ID, OBO_CLIENT_ID, and OBO_CLIENT_SECRET
///     are set and a user assertion token is forwarded, run the genuine OBO exchange with a
///     client secret. Use this locally with a user token minted via
///     `az account get-access-token --resource api://&lt;OBO_CLIENT_ID&gt;`.
///   * Local development: no signed-in user, so we fall back to the local developer identity
///     (az login, VS Code, Visual Studio, azd). NOTE: this does NOT exercise OBO.
///   * Production: built-in auth (App Service Authentication) has already authenticated the
///     user and placed their token in HTTP headers. We extract the user's token and tenant,
///     then exchange them for a downstream token using the OBO flow, proving the app's identity
///     with a managed identity federated credential (no client secret).
/// </summary>
internal static class UserCredentialFactory
{
    public static TokenCredential Create(ToolInvocationContext context, bool isDevelopment)
    {
        // Opt-in client-secret OBO: exercises the real exchange, including locally.
        if (TryBuildClientSecretObo(context, out var clientSecretObo))
        {
            return clientSecretObo!;
        }

        if (isDevelopment)
        {
            // Developer identity fallback — direct token, NOT an OBO exchange.
            return new ChainedTokenCredential(
                new AzureCliCredential(),
                new VisualStudioCodeCredential(),
                new VisualStudioCredential(),
                new AzureDeveloperCliCredential());
        }

        return BuildOnBehalfOfCredential(context);
    }

    /// <summary>
    /// Builds an <see cref="OnBehalfOfCredential"/> that uses a client secret to perform the
    /// OBO exchange. Enabled when AZURE_TENANT_ID, OBO_CLIENT_ID, and OBO_CLIENT_SECRET are set
    /// and the caller forwarded a user assertion token. Intended for local end-to-end OBO tests.
    /// </summary>
    private static bool TryBuildClientSecretObo(ToolInvocationContext context, out OnBehalfOfCredential? credential)
    {
        credential = null;

        var tenantId = Environment.GetEnvironmentVariable("AZURE_TENANT_ID");
        var clientId = Environment.GetEnvironmentVariable("OBO_CLIENT_ID");
        var clientSecret = Environment.GetEnvironmentVariable("OBO_CLIENT_SECRET");

        if (string.IsNullOrEmpty(tenantId)
            || string.IsNullOrEmpty(clientId)
            || string.IsNullOrEmpty(clientSecret)
            || !TryGetUserToken(context, out var userAssertion))
        {
            return false;
        }

        credential = new OnBehalfOfCredential(tenantId, clientId, clientSecret, userAssertion);
        return true;
    }

    /// <summary>
    /// Reads the user's bearer token from the incoming MCP request. Built-in auth stores it
    /// in <c>X-MS-TOKEN-AAD-ACCESS-TOKEN</c>; MCP clients that forward tokens directly use
    /// the <c>Authorization</c> header (this is the case for Foundry OAuth identity passthrough).
    /// </summary>
    public static bool TryGetUserToken(ToolInvocationContext context, out string token)
    {
        token = string.Empty;
        if (!context.TryGetHttpTransport(out var transport) || transport is null)
        {
            return false;
        }

        if (transport.Headers.TryGetValue("X-MS-TOKEN-AAD-ACCESS-TOKEN", out var storeToken)
            && !string.IsNullOrEmpty(storeToken))
        {
            token = storeToken;
            return true;
        }

        if (transport.Headers.TryGetValue("Authorization", out var authHeader)
            && authHeader.StartsWith("Bearer ", StringComparison.OrdinalIgnoreCase))
        {
            token = authHeader["Bearer ".Length..].Trim();
            return !string.IsNullOrEmpty(token);
        }

        return false;
    }

    private static OnBehalfOfCredential BuildOnBehalfOfCredential(ToolInvocationContext context)
    {
        if (!TryGetUserToken(context, out var userToken))
        {
            throw new InvalidOperationException(
                "No access token found. Is built-in auth (App Service Authentication) enabled with token store, " +
                "or is the MCP client forwarding a Bearer token?");
        }

        var tenantId = GetTenantId(context);
        var clientAssertionCallback = BuildClientAssertionCallback();

        var clientId = Environment.GetEnvironmentVariable("WEBSITE_AUTH_CLIENT_ID")
            ?? throw new InvalidOperationException("WEBSITE_AUTH_CLIENT_ID is not set.");

        return new OnBehalfOfCredential(tenantId, clientId, clientAssertionCallback, userToken);
    }

    private static string GetTenantId(ToolInvocationContext context)
    {
        if (!context.TryGetHttpTransport(out var transport) || transport is null
            || !transport.Headers.TryGetValue("X-MS-CLIENT-PRINCIPAL", out var encodedPrincipal))
        {
            throw new InvalidOperationException("X-MS-CLIENT-PRINCIPAL header is missing.");
        }

        var decoded = System.Text.Encoding.UTF8.GetString(Convert.FromBase64String(encodedPrincipal));
        using var doc = System.Text.Json.JsonDocument.Parse(decoded);

        if (doc.RootElement.TryGetProperty("claims", out var claims)
            && claims.ValueKind == System.Text.Json.JsonValueKind.Array)
        {
            foreach (var claim in claims.EnumerateArray())
            {
                if (claim.TryGetProperty("typ", out var typ)
                    && (typ.GetString() == "tid"
                        || typ.GetString() == "http://schemas.microsoft.com/identity/claims/tenantid"))
                {
                    return claim.GetProperty("val").GetString()
                        ?? throw new InvalidOperationException("Tenant ID claim has a null value.");
                }
            }
        }

        throw new InvalidOperationException("Could not find tenant ID claim in X-MS-CLIENT-PRINCIPAL.");
    }

    private static Func<CancellationToken, Task<string>> BuildClientAssertionCallback()
    {
        var federatedMiClientId = Environment.GetEnvironmentVariable("OVERRIDE_USE_MI_FIC_ASSERTION_CLIENTID")
            ?? throw new InvalidOperationException("OVERRIDE_USE_MI_FIC_ASSERTION_CLIENTID is not set.");

        var tokenExchangeAudience = Environment.GetEnvironmentVariable("TokenExchangeAudience")
            ?? "api://AzureADTokenExchange";
        var managedIdentity = new ManagedIdentityCredential(
            ManagedIdentityId.FromUserAssignedClientId(federatedMiClientId));

        return async cancellationToken =>
            (await managedIdentity.GetTokenAsync(
                new TokenRequestContext([$"{tokenExchangeAudience}/.default"]),
                cancellationToken).ConfigureAwait(false)).Token;
    }
}
