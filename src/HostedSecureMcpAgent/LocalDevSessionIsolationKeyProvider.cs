// Copyright (c) Microsoft. All rights reserved.

#pragma warning disable OPENAI001 // Foundry hosting APIs are experimental

using Azure.AI.AgentServer.Responses;
using Azure.AI.AgentServer.Responses.Models;
using Microsoft.Agents.AI.Foundry.Hosting;

namespace FoundryToolboxServerSide;

/// <summary>
/// Local-development fallback for <see cref="HostedSessionIsolationKeyProvider"/>.
///
/// In production the Foundry platform injects the <c>x-agent-user-id</c> header and the default
/// <see cref="PlatformHostedSessionIsolationKeyProvider"/> derives the session user from it. When the
/// agent runs outside the platform (local <c>dotnet run</c>, the Foundry Toolkit Agent Inspector /
/// Test Tool, or curl), that header is absent and the default provider returns <see langword="null"/>,
/// which the hosting layer surfaces as HTTP 500.
///
/// This provider supplies a stable fallback user id so local clients can exercise the agent. It is
/// only registered when USE_DIRECT_MCP is enabled, so the production pass-through path is unaffected.
/// </summary>
internal sealed class LocalDevSessionIsolationKeyProvider(string fallbackUserId = "local-dev-user")
    : HostedSessionIsolationKeyProvider
{
    public override ValueTask<HostedSessionContext?> GetKeysAsync(
        ResponseContext context, CreateResponse request, CancellationToken cancellationToken)
        => ValueTask.FromResult<HostedSessionContext?>(new HostedSessionContext(fallbackUserId));
}
