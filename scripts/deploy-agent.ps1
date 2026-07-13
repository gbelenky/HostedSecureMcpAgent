<#
.SYNOPSIS
    Deploy the HostedSecureMcpAgent as a DECLARATIVE (prompt) Foundry agent with an
    inline MCP tool that uses Foundry-connection OAuth pass-through.

.DESCRIPTION
    MCP-connection OAuth pass-through (forwarding the signed-in user's identity to the
    MCP server so it can do an on-behalf-of exchange) is a DECLARATIVE-agent platform
    feature. A hosted *code* agent (a container) authenticates to the Foundry responses
    engine with its own Managed Identity and does NOT forward the end-user identity, so
    the connection token is never minted and the MCP function is never invoked. This
    script therefore creates the agent as kind=prompt via the data-plane Agents API.

    Idempotent: if an agent with the same name and a DIFFERENT kind exists (e.g. a stale
    hosted/code agent from `azd deploy`), it is force-deleted and recreated. If it already
    exists as a prompt agent, a new version is published.

.NOTES
    Do NOT run `azd deploy` for this agent — it would try to (re)create a hosted/code
    agent named HostedSecureMcpAgent and fail with an "Agent kind mismatch" error.
#>
[CmdletBinding()]
param(
    [string]$ProjectEndpoint = "https://rsc-fdr-swc.services.ai.azure.com/api/projects/prj-fdr-swc",
    [string]$DefinitionPath  = (Join-Path $PSScriptRoot "..\infra\agent-prompt.json"),
    [string]$ApiVersion      = "v1"
)

$ErrorActionPreference = "Stop"

$def  = Get-Content $DefinitionPath -Raw | ConvertFrom-Json
$name = $def.name
if (-not $name) { throw "agent-prompt.json must contain a top-level 'name'." }

Write-Host "Acquiring data-plane token (https://ai.azure.com)..."
$tok = (az account get-access-token --resource https://ai.azure.com --query accessToken -o tsv).Trim()
if (-not $tok) { throw "Failed to get access token. Run 'az login' first." }
$hdr = @{ Authorization = "Bearer $tok"; "Content-Type" = "application/json" }

$agentUri  = "$ProjectEndpoint/agents/$name`?api-version=$ApiVersion"
$createUri = "$ProjectEndpoint/agents`?api-version=$ApiVersion"
$verUri    = "$ProjectEndpoint/agents/$name/versions`?api-version=$ApiVersion"
$body      = @{ definition = $def.definition } | ConvertTo-Json -Depth 10

function Get-ExistingKind {
    try {
        $r = Invoke-WebRequest -Uri $agentUri -Headers $hdr -UseBasicParsing -ErrorAction Stop
        return ($r.Content | ConvertFrom-Json).versions.latest.definition.kind
    } catch {
        if ($_.Exception.Response -and [int]$_.Exception.Response.StatusCode -eq 404) { return $null }
        throw
    }
}

$existingKind = Get-ExistingKind
if ($existingKind -eq "prompt") {
    Write-Host "Agent '$name' already exists as prompt - publishing a new version..."
    Invoke-WebRequest -Uri $verUri -Method Post -Headers $hdr -Body $body -UseBasicParsing | Out-Null
}
else {
    if ($existingKind) {
        Write-Host "Agent '$name' exists as kind='$existingKind' (not prompt). Force-deleting..."
        Invoke-WebRequest -Uri "$ProjectEndpoint/agents/$name`?api-version=$ApiVersion&force=true" `
            -Method Delete -Headers $hdr -UseBasicParsing | Out-Null
        for ($i = 0; $i -lt 15; $i++) {
            Start-Sleep 4
            if ($null -eq (Get-ExistingKind)) { break }
        }
    }
    Write-Host "Creating agent '$name' as prompt..."
    $create = @{ name = $name; definition = $def.definition } | ConvertTo-Json -Depth 10
    Invoke-WebRequest -Uri $createUri -Method Post -Headers $hdr -Body $create -UseBasicParsing | Out-Null
}

Write-Host "Verifying with a live profile call..."
$test = '{"model":"gpt-4o","input":"get my sharepoint profile","stream":false}'
$respUri = "$ProjectEndpoint/agents/$name/endpoint/protocols/openai/responses?api-version=$ApiVersion"
$r = Invoke-WebRequest -Uri $respUri -Method Post -Headers $hdr -Body $test -UseBasicParsing
$out = ($r.Content | ConvertFrom-Json).output
$types = ($out | ForEach-Object { $_.type }) -join ", "
Write-Host "Output items: $types"
if ($types -match "mcp_call") {
    Write-Host "SUCCESS: '$name' invoked the MCP tool and returned a result." -ForegroundColor Green
} else {
    Write-Warning "Agent responded but did not call the MCP tool. Check consent on the SharePointProfile connection."
}
