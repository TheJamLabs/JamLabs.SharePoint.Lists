using System.Diagnostics;
using System.Net;
using System.Net.Http.Headers;
using Azure.Identity;
using JamLabs.SharePoint.Lists.Diagnostics;
using JamLabs.SharePoint.Lists.Graph;
using JamLabs.SharePoint.Lists.Options;
using JamLabs.SharePoint.Lists.Permissions;
using JamLabs.SharePoint.Lists.Status;

namespace JamLabs.SharePoint.Lists.Permissions;

public sealed class GraphPermissionValidator : IPermissionValidator, IAggregatePermissionValidator
{
    private readonly ISharePointConfigurationRegistry _configurationRegistry;
    private readonly IGraphAccessTokenProviderFactory _tokenProviderFactory;
    private readonly IHttpClientFactory _httpClientFactory;
    private readonly IDiagnosticsEmitter _diagnosticsEmitter;
    private readonly IOperationalStatusStore _statusStore;

    public GraphPermissionValidator(
        ISharePointConfigurationRegistry configurationRegistry,
        IGraphAccessTokenProviderFactory tokenProviderFactory,
        IHttpClientFactory httpClientFactory,
        IDiagnosticsEmitter diagnosticsEmitter,
        IOperationalStatusStore? statusStore = null)
    {
        _configurationRegistry = configurationRegistry;
        _tokenProviderFactory = tokenProviderFactory;
        _httpClientFactory = httpClientFactory;
        _diagnosticsEmitter = diagnosticsEmitter;
        _statusStore = statusStore ?? new InMemoryOperationalStatusStore();
    }

    public async Task<IReadOnlyList<PermissionStateResult>> ValidateAsync(
        string organizationKey,
        PermissionValidationMode mode,
        CancellationToken cancellationToken)
    {
        if (string.IsNullOrWhiteSpace(organizationKey))
        {
            throw new ArgumentException("Organization key is required.", nameof(organizationKey));
        }

        var options = _configurationRegistry.Get(organizationKey);
        return await ValidateForOptionsAsync(organizationKey, options, mode, cancellationToken).ConfigureAwait(false);
    }

    public async Task<IReadOnlyList<AggregatePermissionValidationResult>> ValidateAllAsync(
        string organizationKey,
        PermissionValidationMode mode,
        IReadOnlyList<PermissionValidationTarget>? explicitTargets,
        CancellationToken cancellationToken)
    {
        if (string.IsNullOrWhiteSpace(organizationKey))
        {
            throw new ArgumentException("Organization key is required.", nameof(organizationKey));
        }

        var baseOptions = _configurationRegistry.Get(organizationKey);
        var targets = ResolveTargets(organizationKey, baseOptions, explicitTargets);
        var results = new List<AggregatePermissionValidationResult>(targets.Count);

        foreach (var target in targets)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var checks = await ValidateForOptionsAsync(
                    organizationKey,
                    CloneOptionsWithListId(baseOptions, target.ListId),
                    mode,
                    cancellationToken)
                .ConfigureAwait(false);
            results.Add(new AggregatePermissionValidationResult(
                target.ListId,
                target.ModelType,
                FoldOutcome(checks),
                checks));
            await _statusStore.RecordPermissionAsync(
                organizationKey,
                target.ListId,
                FoldOutcome(checks),
                DateTimeOffset.UtcNow,
                cancellationToken).ConfigureAwait(false);
        }

        return results;
    }

    private async Task<IReadOnlyList<PermissionStateResult>> ValidateForOptionsAsync(
        string organizationKey,
        SharePointListOptions options,
        PermissionValidationMode mode,
        CancellationToken cancellationToken)
    {
        string token;
        try
        {
            token = await _tokenProviderFactory.Create(organizationKey)
                .GetAccessTokenAsync(cancellationToken)
                .ConfigureAwait(false);
        }
        catch (Exception ex)
        {
            await _diagnosticsEmitter.EmitAsync(
                new DiagnosticsEvent(
                    "permissions.token.acquire",
                    organizationKey,
                    options.SiteId,
                    options.ListId,
                    "token",
                    TimeSpan.Zero,
                    DiagnosticsSeverity.Error,
                    ex.Message,
                    GetTokenErrorCategory(ex)),
                cancellationToken).ConfigureAwait(false);

            return new[]
            {
                new PermissionStateResult(
                    "token",
                    PermissionStateOutcome.Partial,
                    $"Token acquisition failed: {ex.Message}"),
            };
        }

        var site = await ProbeSiteAsync(organizationKey, options, token, cancellationToken).ConfigureAwait(false);
        var list = await ProbeListAsync(organizationKey, options, token, cancellationToken).ConfigureAwait(false);
        var results = new List<PermissionStateResult> { site, list };

        // NOTE: Sites.Selected permissions are assigned manually via SharePoint UI or PnP PowerShell,
        // NOT via the Graph API. The ApplyAndValidate mode is deprecated and no longer performs assignment.
        // See docs/deployment-runbook.md step 1b for the correct manual assignment process.
        if (mode == PermissionValidationMode.ApplyAndValidate)
        {
            // Assignment is manual — we only validate, never assign.
            // The caller should grant permissions via SharePoint UI or PowerShell per the runbook.
            results.Add(new PermissionStateResult(
                "assignment",
                PermissionStateOutcome.Partial,
                "Permission assignment is manual (SharePoint UI or PowerShell). See deployment-runbook.md step 1b."));
        }

        await _statusStore.RecordPermissionAsync(
            organizationKey,
            options.ListId,
            FoldOutcome(results),
            DateTimeOffset.UtcNow,
            cancellationToken).ConfigureAwait(false);

        return results;
    }

    private IReadOnlyList<PermissionValidationTarget> ResolveTargets(
        string organizationKey,
        SharePointListOptions options,
        IReadOnlyList<PermissionValidationTarget>? explicitTargets)
    {
        if (explicitTargets is { Count: > 0 })
        {
            return explicitTargets
                .Where(target => !string.IsNullOrWhiteSpace(target.ListId))
                .GroupBy(target => target.ListId, StringComparer.OrdinalIgnoreCase)
                .Select(group => group.First())
                .ToArray();
        }

        var typedBindings = _configurationRegistry.GetTypedListBindings(organizationKey);
        if (typedBindings.Count == 0)
        {
            return new[] { new PermissionValidationTarget(options.ListId) };
        }

        return typedBindings
            .Select(binding => new PermissionValidationTarget(binding.ListId, binding.ModelType))
            .GroupBy(target => target.ListId, StringComparer.OrdinalIgnoreCase)
            .Select(group => group.First())
            .ToArray();
    }

    private async Task<PermissionStateResult> ProbeSiteAsync(
        string organizationKey,
        SharePointListOptions options,
        string token,
        CancellationToken cancellationToken)
    {
        return await ProbeAsync(
            organizationKey,
            options,
            token,
            $"sites/{Uri.EscapeDataString(options.SiteId)}?$select=id",
            "site",
            cancellationToken).ConfigureAwait(false);
    }

    private async Task<PermissionStateResult> ProbeListAsync(
        string organizationKey,
        SharePointListOptions options,
        string token,
        CancellationToken cancellationToken)
    {
        return await ProbeAsync(
            organizationKey,
            options,
            token,
            $"sites/{Uri.EscapeDataString(options.SiteId)}/lists/{Uri.EscapeDataString(options.ListId)}?$select=id,displayName",
            "list",
            cancellationToken).ConfigureAwait(false);
    }

    private async Task<PermissionStateResult> ProbeAsync(
        string organizationKey,
        SharePointListOptions options,
        string token,
        string requestUri,
        string scope,
        CancellationToken cancellationToken)
    {
        var start = Stopwatch.GetTimestamp();
        using var request = new HttpRequestMessage(HttpMethod.Get, BuildRequestUri(options.BaseUrl, requestUri));
        request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);

        var httpClient = _httpClientFactory.CreateClient("JamLabs.SharePoint.Lists.Graph");
        using var response = await httpClient.SendAsync(request, cancellationToken).ConfigureAwait(false);
        PermissionStateResult result;
        FrameworkErrorCategory? errorCategory = null;
        if (response.IsSuccessStatusCode)
        {
            result = new PermissionStateResult(scope, PermissionStateOutcome.Granted, "Access verified.");
        }
        else
        {
            (result, errorCategory) = response.StatusCode switch
            {
                HttpStatusCode.Forbidden => (
                    new PermissionStateResult(
                        scope,
                        PermissionStateOutcome.Missing,
                        "Permission is missing for this scope."),
                    FrameworkErrorCategory.Authorization),
                HttpStatusCode.NotFound => (
                    new PermissionStateResult(
                        scope,
                        PermissionStateOutcome.Conflict,
                        "Configured scope target was not found."),
                    FrameworkErrorCategory.Configuration),
                HttpStatusCode.BadGateway or HttpStatusCode.ServiceUnavailable or HttpStatusCode.GatewayTimeout => (
                    new PermissionStateResult(
                        scope,
                        PermissionStateOutcome.Partial,
                        $"Transient Graph response {(int)response.StatusCode} ({response.ReasonPhrase})."),
                    FrameworkErrorCategory.GraphTransientFailure),
                _ => (
                    new PermissionStateResult(
                        scope,
                        PermissionStateOutcome.Partial,
                        $"Unexpected Graph response {(int)response.StatusCode} ({response.ReasonPhrase})."),
                    FrameworkErrorCategory.GraphPermanentFailure),
            };
        }

        await _diagnosticsEmitter.EmitAsync(
            new DiagnosticsEvent(
                "permissions.validate.scope",
                organizationKey,
                options.SiteId,
                options.ListId,
                scope,
                Stopwatch.GetElapsedTime(start),
                GetSeverity(result.Outcome),
                result.Message ?? "Permission probe completed.",
                errorCategory),
            cancellationToken).ConfigureAwait(false);

        return result;
    }

    private static DiagnosticsSeverity GetSeverity(PermissionStateOutcome outcome) =>
        outcome switch
        {
            PermissionStateOutcome.Granted => DiagnosticsSeverity.Info,
            PermissionStateOutcome.Missing or PermissionStateOutcome.Partial => DiagnosticsSeverity.Warning,
            _ => DiagnosticsSeverity.Error,
        };

    private static FrameworkErrorCategory? GetErrorCategory(HttpStatusCode statusCode) =>
        statusCode switch
        {
            HttpStatusCode.OK or HttpStatusCode.Created or HttpStatusCode.NoContent => null,
            HttpStatusCode.Forbidden or HttpStatusCode.Unauthorized => FrameworkErrorCategory.Authorization,
            HttpStatusCode.NotFound => FrameworkErrorCategory.Configuration,
            HttpStatusCode.BadGateway or HttpStatusCode.ServiceUnavailable or HttpStatusCode.GatewayTimeout =>
                FrameworkErrorCategory.GraphTransientFailure,
            _ => FrameworkErrorCategory.GraphPermanentFailure,
        };

    private static FrameworkErrorCategory GetTokenErrorCategory(Exception ex) =>
        ex switch
        {
            AuthenticationFailedException => FrameworkErrorCategory.Authorization,
            UnauthorizedAccessException => FrameworkErrorCategory.Authorization,
            InvalidOperationException or ArgumentException => FrameworkErrorCategory.Configuration,
            _ => FrameworkErrorClassifier.Classify(ex),
        };

    private static PermissionStateOutcome FoldOutcome(IReadOnlyList<PermissionStateResult> checks)
    {
        if (checks.Any(check => check.Outcome == PermissionStateOutcome.Conflict))
        {
            return PermissionStateOutcome.Conflict;
        }

        if (checks.Any(check => check.Outcome == PermissionStateOutcome.Missing))
        {
            return PermissionStateOutcome.Missing;
        }

        if (checks.Any(check => check.Outcome == PermissionStateOutcome.Partial))
        {
            return PermissionStateOutcome.Partial;
        }

        return PermissionStateOutcome.Granted;
    }

    private static SharePointListOptions CloneOptionsWithListId(SharePointListOptions source, string listId)
    {
        return new SharePointListOptions
        {
            TenantId = source.TenantId,
            ClientId = source.ClientId,
            SiteId = source.SiteId,
            ListId = listId,
            ClientSecret = source.ClientSecret,
            ClientSecretExpiresOn = source.ClientSecretExpiresOn,
            CertificateThumbprint = source.CertificateThumbprint,
            UseManagedIdentity = source.UseManagedIdentity,
            ManagedIdentityClientId = source.ManagedIdentityClientId,
            CertificateStoreName = source.CertificateStoreName,
            CertificateStoreLocation = source.CertificateStoreLocation,
            ExpirationWarningDays = source.ExpirationWarningDays,
            BaseUrl = source.BaseUrl,
            Scope = source.Scope,
        };
    }

    private static Uri BuildRequestUri(string baseUrl, string requestUri)
    {
        if (Uri.TryCreate(requestUri, UriKind.Absolute, out var absoluteUri))
        {
            return absoluteUri;
        }

        return new Uri(new Uri(baseUrl.TrimEnd('/') + "/"), requestUri.TrimStart('/'));
    }
}
