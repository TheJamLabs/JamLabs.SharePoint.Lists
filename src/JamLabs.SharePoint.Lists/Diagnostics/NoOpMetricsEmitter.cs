namespace JamLabs.SharePoint.Lists.Diagnostics;

public sealed class NoOpMetricsEmitter : IMetricsEmitter
{
    public ValueTask EmitGraphRequestAsync(GraphRequestMetric metric, CancellationToken cancellationToken)
    {
        _ = metric;
        cancellationToken.ThrowIfCancellationRequested();
        return ValueTask.CompletedTask;
    }

    public ValueTask EmitProvisioningDriftAsync(ProvisioningDriftMetric metric, CancellationToken cancellationToken)
    {
        _ = metric;
        cancellationToken.ThrowIfCancellationRequested();
        return ValueTask.CompletedTask;
    }

    public ValueTask EmitMigrationOutcomeAsync(MigrationOutcomeMetric metric, CancellationToken cancellationToken)
    {
        _ = metric;
        cancellationToken.ThrowIfCancellationRequested();
        return ValueTask.CompletedTask;
    }
}
