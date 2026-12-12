using System.Net;
using System.Text;
using Microsoft.Extensions.DependencyInjection;
using JamLabs.SharePoint.Lists.Attributes;
using JamLabs.SharePoint.Lists.Coordination;
using JamLabs.SharePoint.Lists.Diagnostics;
using JamLabs.SharePoint.Lists.Graph;
using JamLabs.SharePoint.Lists.Mapping;
using JamLabs.SharePoint.Lists.Metadata;
using JamLabs.SharePoint.Lists.Migrations;
using JamLabs.SharePoint.Lists.Monitoring;
using JamLabs.SharePoint.Lists.Options;
using JamLabs.SharePoint.Lists.Permissions;
using JamLabs.SharePoint.Lists.Provisioning;
using JamLabs.SharePoint.Lists.Recommendations;
using JamLabs.SharePoint.Lists.Repositories;
using JamLabs.SharePoint.Lists.Status;
using JamLabs.SharePoint.Lists.Sync;
using JamLabs.SharePoint.Lists.Validation;

namespace JamLabs.SharePoint.Lists.Tests;

public sealed class FileDistributedLockProviderTests
{
    [Fact]
    public async Task FileDistributedLockProvider_times_out_when_scope_is_already_locked()
    {
        var lockRoot = Path.Combine(Path.GetTempPath(), "jamlabs-lock-tests", Guid.NewGuid().ToString("N"));
        var provider = new FileDistributedLockProvider(new FileDistributedLockProviderOptions
        {
            LockDirectoryPath = lockRoot,
        });

        var request = new DistributedLockRequest(
            "org-a",
            "RiskRegister",
            "provisioning.reconcile",
            TimeSpan.FromMilliseconds(250),
            TimeSpan.FromMilliseconds(25));

        await using var first = await provider.AcquireAsync(request, CancellationToken.None);
        var second = await provider.AcquireAsync(request, CancellationToken.None);

        Assert.Equal(DistributedLockOutcome.Acquired, first.Outcome);
        Assert.Equal(DistributedLockOutcome.TimedOut, second.Outcome);

        await second.DisposeAsync();
    }
}
