using JamLabs.SharePoint.Lists.Monitoring;
using JamLabs.SharePoint.Lists.Options;

namespace JamLabs.SharePoint.Lists.Validation;

public enum ConfigurationIssueSeverity
{
    Info,
    Warning,
    Error,
}

public sealed record ConfigurationIssue(ConfigurationIssueSeverity Severity, string Code, string Message);

public sealed record EntraApplicationValidationReport(string OrganizationKey, IReadOnlyList<ConfigurationIssue> Issues)
{
    public bool IsValid => Issues.All(issue => issue.Severity != ConfigurationIssueSeverity.Error);
}

public sealed class EntraApplicationConfigurationValidator
{
    private readonly ISharePointConfigurationRegistry _configurationRegistry;
    private readonly ExpirationMonitor _expirationMonitor;

    public EntraApplicationConfigurationValidator(
        ISharePointConfigurationRegistry configurationRegistry,
        ExpirationMonitor expirationMonitor)
    {
        _configurationRegistry = configurationRegistry;
        _expirationMonitor = expirationMonitor;
    }

    public EntraApplicationValidationReport Validate(string organizationKey)
    {
        var options = _configurationRegistry.Get(organizationKey);
        var issues = new List<ConfigurationIssue>
        {
            new(
                ConfigurationIssueSeverity.Info,
                "sites-selected",
                "Grant Microsoft Graph application permission Sites.Selected and assign the app to the target site."),
        };

        if (options.Scope != "https://graph.microsoft.com/.default")
        {
            issues.Add(new(
                ConfigurationIssueSeverity.Warning,
                "custom-scope",
                $"Scope '{options.Scope}' differs from the default Graph application scope."));
        }

        if (!string.IsNullOrWhiteSpace(options.ClientSecret) && !options.ClientSecretExpiresOn.HasValue)
        {
            issues.Add(new(
                ConfigurationIssueSeverity.Warning,
                "secret-expiry-missing",
                "ClientSecretExpiresOn is not configured, so secret expiry cannot be monitored."));
        }

        foreach (var alert in _expirationMonitor.GetAlerts(organizationKey))
        {
            issues.Add(new(
                alert.Severity switch
                {
                    ExpirationAlertSeverity.Error => ConfigurationIssueSeverity.Error,
                    ExpirationAlertSeverity.Warning => ConfigurationIssueSeverity.Warning,
                    _ => ConfigurationIssueSeverity.Info,
                },
                alert.Code,
                alert.Message));
        }

        return new EntraApplicationValidationReport(organizationKey, issues);
    }

    public IReadOnlyList<EntraApplicationValidationReport> ValidateAll()
    {
        return _configurationRegistry.OrganizationKeys
            .Select(Validate)
            .ToArray();
    }
}
