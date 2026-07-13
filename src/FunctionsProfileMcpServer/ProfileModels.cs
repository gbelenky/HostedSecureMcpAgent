using System.Text.Json.Serialization;

namespace FunctionsProfileMcpServer;

/// <summary>Combined SharePoint + Graph profile returned by <c>get_sharepoint_profile</c>.</summary>
public sealed class ProfileResult
{
    [JsonPropertyName("name")] public string? Name { get; set; }
    [JsonPropertyName("firstName")] public string? FirstName { get; set; }
    [JsonPropertyName("email")] public string? Email { get; set; }
    [JsonPropertyName("jobTitle")] public string? JobTitle { get; set; }
    [JsonPropertyName("responsibilities")] public List<string> Responsibilities { get; set; } = [];
    [JsonPropertyName("pastProjects")] public List<string> PastProjects { get; set; } = [];
    [JsonPropertyName("interests")] public List<string> Interests { get; set; } = [];
    [JsonPropertyName("country")] public string? Country { get; set; }
    [JsonPropertyName("sources")] public ProfileSources Sources { get; set; } = new();
}

public sealed class ProfileSources
{
    [JsonPropertyName("sharePointUserProfile")] public bool SharePointUserProfile { get; set; }
    [JsonPropertyName("graphMe")] public bool GraphMe { get; set; }
}

/// <summary>Authorization status returned by <c>get_secure_status</c>.</summary>
public sealed class SecureStatusResult
{
    [JsonPropertyName("status")] public string Status { get; set; } = string.Empty;
    [JsonPropertyName("message")] public string Message { get; set; } = string.Empty;
    [JsonPropertyName("audience")] public string? Audience { get; set; }
    [JsonPropertyName("scopes")] public string? Scopes { get; set; }
}

internal sealed class UpsProfile
{
    public bool Ok { get; set; }
    public string? PreferredName { get; set; }
    public string? JobTitle { get; set; }
    public List<string> Responsibilities { get; set; } = [];
    public List<string> PastProjects { get; set; } = [];
    public List<string> Interests { get; set; } = [];
    public string? Country { get; set; }
}

internal sealed class GraphProfile
{
    public bool Ok { get; set; }
    public string? DisplayName { get; set; }
    public string? GivenName { get; set; }
    public string? Mail { get; set; }
    public string? UserPrincipalName { get; set; }
    public string? JobTitle { get; set; }
    public string? Country { get; set; }
    public string? UsageLocation { get; set; }
}
