using System.Text.Json;
using Azure.Core;
using Microsoft.Azure.Functions.Worker;
using Microsoft.Azure.Functions.Worker.Extensions.Mcp;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using static FunctionsProfileMcpServer.ToolsInformation;

namespace FunctionsProfileMcpServer;

/// <summary>
/// MCP tools that return the signed-in user's profile via the delegated On-Behalf-Of (OBO) flow.
/// This is the .NET Azure Functions port of the original Node.js SharePoint profile MCP server.
/// </summary>
public class ProfileTools(
    ILogger<ProfileTools> logger,
    IHttpClientFactory httpClientFactory,
    IHostEnvironment hostEnvironment)
{
    private static readonly string[] GraphScopes = ["https://graph.microsoft.com/.default"];

    [Function(nameof(GetSharePointProfile))]
    public async Task<ProfileResult> GetSharePointProfile(
        [McpToolTrigger(GetSharePointProfileToolName, GetSharePointProfileToolDescription)]
            ToolInvocationContext context,
        [McpToolProperty("input", "Optional free-text request such as 'my profile'. Exists only so the tool exposes a non-empty argument schema; the value itself is not used and may be omitted.", false)]
            string? input = null)
    {
        logger.LogInformation("get_sharepoint_profile invoked (input='{Input}').", input);

        var credential = UserCredentialFactory.Create(context, hostEnvironment.IsDevelopment());

        var ups = await TryFetchUpsAsync(credential).ConfigureAwait(false);
        var graph = await TryFetchGraphAsync(credential).ConfigureAwait(false);

        return new ProfileResult
        {
            Name = ups.PreferredName ?? graph.DisplayName,
            FirstName = graph.GivenName,
            Email = graph.Mail ?? graph.UserPrincipalName,
            JobTitle = ups.JobTitle ?? graph.JobTitle,
            Responsibilities = ups.Responsibilities,
            PastProjects = ups.PastProjects,
            Interests = ups.Interests,
            Country = ups.Country ?? graph.Country ?? graph.UsageLocation,
            Sources = new ProfileSources
            {
                SharePointUserProfile = ups.Ok,
                GraphMe = graph.Ok,
            },
        };
    }

    [Function(nameof(GetSecureStatus))]
    public async Task<SecureStatusResult> GetSecureStatus(
        [McpToolTrigger(GetSecureStatusToolName, GetSecureStatusToolDescription)]
            ToolInvocationContext context,
        [McpToolProperty("input", "Optional free-text request. Exists only so the tool exposes a non-empty argument schema; the value itself is not used and may be omitted.", false)]
            string? input = null)
    {
        logger.LogInformation("get_secure_status invoked (input='{Input}').", input);

        var token = await ResolveTokenForStatusAsync(context).ConfigureAwait(false);
        var claims = DecodeJwtPayload(token);

        var requiredScope = Environment.GetEnvironmentVariable("REQUIRED_SCOPE");
        var scopes = claims.TryGetValue("scp", out var scp) ? scp?.ToString() : null;
        if (!string.IsNullOrEmpty(requiredScope)
            && !(scopes ?? string.Empty).Split(' ', StringSplitOptions.RemoveEmptyEntries).Contains(requiredScope))
        {
            throw new InvalidOperationException($"Bearer token missing required scope {requiredScope}.");
        }

        return new SecureStatusResult
        {
            Status = "authorized",
            Message = "Secure MCP authorization succeeded.",
            Audience = claims.TryGetValue("aud", out var aud) ? aud?.ToString() : null,
            Scopes = scopes,
        };
    }

    /// <summary>
    /// Reads the caller's bearer token from the request. When running locally there is no
    /// forwarded token, so we acquire one from the local developer identity so the tool is testable.
    /// </summary>
    private async Task<string> ResolveTokenForStatusAsync(ToolInvocationContext context)
    {
        if (UserCredentialFactory.TryGetUserToken(context, out var token))
        {
            return token;
        }

        if (!hostEnvironment.IsDevelopment())
        {
            throw new InvalidOperationException("Missing bearer token from OAuth identity passthrough.");
        }

        logger.LogInformation("No forwarded bearer token; acquiring a local developer token for status check.");
        var credential = UserCredentialFactory.Create(context, isDevelopment: true);
        var accessToken = await credential.GetTokenAsync(
            new TokenRequestContext(GraphScopes), CancellationToken.None).ConfigureAwait(false);
        return accessToken.Token;
    }

    private async Task<UpsProfile> TryFetchUpsAsync(TokenCredential credential)
    {
        var rootSite = (Environment.GetEnvironmentVariable("SHAREPOINT_ROOT_SITE_URL") ?? string.Empty)
            .TrimEnd('/');
        if (string.IsNullOrEmpty(rootSite))
        {
            logger.LogInformation("SHAREPOINT_ROOT_SITE_URL not set; skipping SharePoint profile lookup.");
            return new UpsProfile { Ok = false };
        }

        try
        {
            var spResource = new Uri(rootSite).GetLeftPart(UriPartial.Authority);
            var accessToken = await credential.GetTokenAsync(
                new TokenRequestContext([$"{spResource}/.default"]), CancellationToken.None).ConfigureAwait(false);

            using var http = httpClientFactory.CreateClient();
            using var request = new HttpRequestMessage(
                HttpMethod.Get,
                $"{rootSite}/_api/SP.UserProfiles.PeopleManager/GetMyProperties");
            request.Headers.Authorization = new("Bearer", accessToken.Token);
            request.Headers.Add("Accept", "application/json;odata=nometadata");

            using var response = await http.SendAsync(request).ConfigureAwait(false);
            if (!response.IsSuccessStatusCode)
            {
                var body = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
                throw new InvalidOperationException($"SharePoint UPS returned {(int)response.StatusCode}: {body}");
            }

            using var json = JsonDocument.Parse(await response.Content.ReadAsStreamAsync().ConfigureAwait(false));
            var props = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            if (json.RootElement.TryGetProperty("UserProfileProperties", out var propArray)
                && propArray.ValueKind == JsonValueKind.Array)
            {
                foreach (var item in propArray.EnumerateArray())
                {
                    var key = item.TryGetProperty("Key", out var k) ? k.GetString() : null;
                    var value = item.TryGetProperty("Value", out var v) ? v.GetString() : null;
                    if (!string.IsNullOrEmpty(key) && !string.IsNullOrEmpty(value))
                    {
                        props[key] = value;
                    }
                }
            }

            string? Single(string name) => props.TryGetValue(name, out var value) ? value : null;
            List<string> Multi(string name) => Single(name) is { } raw
                ? raw.Split('|', StringSplitOptions.RemoveEmptyEntries).Select(x => x.Trim()).Where(x => x.Length > 0).ToList()
                : [];

            return new UpsProfile
            {
                Ok = true,
                PreferredName = Single("PreferredName"),
                JobTitle = Single("SPS-JobTitle"),
                Responsibilities = Multi("SPS-Responsibility"),
                PastProjects = Multi("SPS-PastProjects"),
                Interests = Multi("SPS-Interests"),
                Country = Single("IntranetCountry"),
            };
        }
        catch (Exception ex)
        {
            logger.LogWarning(ex, "SharePoint profile lookup failed.");
            return new UpsProfile { Ok = false };
        }
    }

    private async Task<GraphProfile> TryFetchGraphAsync(TokenCredential credential)
    {
        try
        {
            var accessToken = await credential.GetTokenAsync(
                new TokenRequestContext(GraphScopes), CancellationToken.None).ConfigureAwait(false);

            using var http = httpClientFactory.CreateClient();
            using var request = new HttpRequestMessage(
                HttpMethod.Get,
                "https://graph.microsoft.com/v1.0/me?$select=displayName,givenName,mail,userPrincipalName,jobTitle,country,usageLocation");
            request.Headers.Authorization = new("Bearer", accessToken.Token);
            request.Headers.Add("Accept", "application/json");

            using var response = await http.SendAsync(request).ConfigureAwait(false);
            if (!response.IsSuccessStatusCode)
            {
                var body = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
                throw new InvalidOperationException($"Graph /me returned {(int)response.StatusCode}: {body}");
            }

            using var json = JsonDocument.Parse(await response.Content.ReadAsStreamAsync().ConfigureAwait(false));
            var root = json.RootElement;
            string? Get(string name) => root.TryGetProperty(name, out var value) && value.ValueKind == JsonValueKind.String
                ? value.GetString()
                : null;

            return new GraphProfile
            {
                Ok = true,
                DisplayName = Get("displayName"),
                GivenName = Get("givenName"),
                Mail = Get("mail"),
                UserPrincipalName = Get("userPrincipalName"),
                JobTitle = Get("jobTitle"),
                Country = Get("country"),
                UsageLocation = Get("usageLocation"),
            };
        }
        catch (Exception ex)
        {
            logger.LogWarning(ex, "Graph profile lookup failed.");
            return new GraphProfile { Ok = false };
        }
    }

    private static Dictionary<string, object?> DecodeJwtPayload(string token)
    {
        var parts = token.Split('.');
        if (parts.Length < 2)
        {
            return [];
        }

        var payload = parts[1].Replace('-', '+').Replace('_', '/');
        switch (payload.Length % 4)
        {
            case 2: payload += "=="; break;
            case 3: payload += "="; break;
        }

        var json = System.Text.Encoding.UTF8.GetString(Convert.FromBase64String(payload));
        return JsonSerializer.Deserialize<Dictionary<string, object?>>(json) ?? [];
    }
}
