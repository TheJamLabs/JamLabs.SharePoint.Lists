using Microsoft.Extensions.Logging;

namespace JamLabs.SharePoint.Lists.Diagnostics;

public sealed class StructuredLoggerDiagnosticsEmitter : IDiagnosticsEmitter
{
    private readonly ILogger<StructuredLoggerDiagnosticsEmitter> _logger;

    public StructuredLoggerDiagnosticsEmitter(ILogger<StructuredLoggerDiagnosticsEmitter> logger)
    {
        _logger = logger;
    }

    public ValueTask EmitAsync(DiagnosticsEvent diagnosticsEvent, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();

        var level = diagnosticsEvent.Severity switch
        {
            DiagnosticsSeverity.Info => LogLevel.Information,
            DiagnosticsSeverity.Warning => LogLevel.Warning,
            _ => LogLevel.Error,
        };

        _logger.Log(
            level,
            "Operation={OperationName} Org={OrganizationKey} Site={SiteId} List={ListId} Model={ModelName} DurationMs={DurationMs} Severity={Severity} ErrorCategory={ErrorCategory} Message={Message}",
            diagnosticsEvent.OperationName,
            diagnosticsEvent.OrganizationKey,
            diagnosticsEvent.SiteId ?? string.Empty,
            diagnosticsEvent.ListId ?? string.Empty,
            diagnosticsEvent.ModelName ?? string.Empty,
            diagnosticsEvent.Duration.TotalMilliseconds,
            diagnosticsEvent.Severity,
            diagnosticsEvent.ErrorCategory?.ToString() ?? string.Empty,
            diagnosticsEvent.Message);

        return ValueTask.CompletedTask;
    }
}
