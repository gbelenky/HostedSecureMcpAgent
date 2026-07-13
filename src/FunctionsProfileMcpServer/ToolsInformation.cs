namespace FunctionsProfileMcpServer;

internal sealed class ToolsInformation
{
    // Returns the signed-in user's SharePoint + Graph profile via delegated OBO.
    public const string GetSharePointProfileToolName = "get_sharepoint_profile";
    public const string GetSharePointProfileToolDescription =
        "Return the signed-in user's SharePoint user profile and Graph /me profile using delegated OBO.";

    // Simple authorization status check for compatibility with the original SecureMcpDemo test.
    public const string GetSecureStatusToolName = "get_secure_status";
    public const string GetSecureStatusToolDescription =
        "Return a simple authorization status for compatibility with the original SecureMcpDemo test.";
}
