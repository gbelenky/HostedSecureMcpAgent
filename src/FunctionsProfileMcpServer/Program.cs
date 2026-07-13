using Azure.Monitor.OpenTelemetry.Exporter;
using Microsoft.Azure.Functions.Worker.Builder;
using Microsoft.Azure.Functions.Worker.OpenTelemetry;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using OpenTelemetry;

var builder = FunctionsApplication.CreateBuilder(args);

builder.ConfigureFunctionsWebApplication();

// Observability: export worker + host telemetry to Application Insights via OpenTelemetry.
// Reads APPLICATIONINSIGHTS_CONNECTION_STRING from the environment.
builder.Services.AddOpenTelemetry()
    .UseFunctionsWorkerDefaults()
    .UseAzureMonitorExporter();

// Shared HttpClient for the SharePoint REST + Graph calls.
builder.Services.AddHttpClient();

builder.Build().Run();
