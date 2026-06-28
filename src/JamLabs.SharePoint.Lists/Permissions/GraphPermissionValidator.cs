using System.Diagnostics;
using System.Net;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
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

        if (mode == PermissionValidationMode.ApplyAndValidate)
        {
            var assignmentOutcomes = new List<PermissionStateResult>();
            if (site.Outcome == PermissionStateOutcome.Missing)
            {
                assignmentOutcomes.Add(await ApplyAssignmentAsync(
                    organizationKey,
                    options,
                    token,
                    scope: "site",
                    $"sites/{Uri.EscapeDataString(options.SiteId)}/permissions",
                    cancellationToken).ConfigureAwait(false));
            }

            if (list.Outcome == PermissionStateOutcome.Missing)
            {
                assignmentOutcomes.Add(await ApplyAssignmentAsync(
                    organizationKey,
                    options,
                    token,
                    scope: "list",
                    $"sites/{Uri.EscapeDataString(options.SiteId)}/lists/{Uri.EscapeDataString(options.ListId)}/permissions",
                    cancellationToken).ConfigureAwait(false));
            }

            var finalSite = await ProbeSiteAsync(organizationKey, options, token, cancellationToken).ConfigureAwait(false);
            var finalList = await ProbeListAsync(organizationKey, options, token, cancellationToken).ConfigureAwait(false);
            results[0] = finalSite;
            results[1] = finalList;

            var assignmentOutcome = BuildAssignmentOutcome(site, list, finalSite, finalList, assignmentOutcomes);
            results.Add(assignmentOutcome);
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

    private async Task<PermissionStateResult> ApplyAssignmentAsync(
        string organizationKey,
        SharePointListOptions options,
        string token,
        string scope,
        string requestUri,
        CancellationToken cancellationToken)
    {
        var start = Stopwatch.GetTimestamp();
        using var response = await TryAssignAsync(
            options,
            token,
            requestUri,
            cancellationToken).ConfigureAwait(false);

        var errorCategory = GetErrorCategory(response.StatusCode);
        var outcome = response.IsSuccessStatusCode
            ? PermissionStateOutcome.Granted
            : response.StatusCode == HttpStatusCode.NotFound
                ? PermissionStateOutcome.Conflict
                : PermissionStateOutcome.Partial;
        var message = response.IsSuccessStatusCode
            ? $"Assignment applied for {scope}."
            : $"Assignment request failed for {scope} with {(int)response.StatusCode} ({response.ReasonPhrase}).";

        await _diagnosticsEmitter.EmitAsync(
            new DiagnosticsEvent(
                "permissions.assign.scope",
                organizationKey,
                options.SiteId,
                options.ListId,
                scope,
                Stopwatch.GetElapsedTime(start),
                GetSeverity(outcome),
                message,
                errorCategory),
            cancellationToken).ConfigureAwait(false);

        return new PermissionStateResult(scope, outcome, message);
    }

    private async Task<HttpResponseMessage> TryAssignAsync(
        SharePointListOptions options,
        string token,
        string requestUri,
        CancellationToken cancellationToken)
    {
        var v2Payload = JsonSerializer.Serialize(
            new
            {
                roles = new[] { "write" },
                grantedToIdentitiesV2 = new[]
                {
                    new
                    {
                        application = new
                        {
                            id = options.ClientId,
                            displayName = options.ClientId,
                        },
                    },
                },
            });

        var v2Response = await PostPermissionAssignmentAsync(
            options,
            token,
            requestUri,
            v2Payload,
            cancellationToken).ConfigureAwait(false);
        if (v2Response.IsSuccessStatusCode ||
            (v2Response.StatusCode != HttpStatusCode.BadRequest &&
             v2Response.StatusCode != HttpStatusCode.UnprocessableEntity))
        {
            return v2Response;
        }

        v2Response.Dispose();
        var legacyPayload = JsonSerializer.Serialize(
            new
            {
                roles = new[] { "write" },
                grantedToIdentities = new[]
                {
                    new
                    {
                        application = new
                        {
                            id = options.ClientId,
                            displayName = options.ClientId,
                        },
                    },
                },
            });

        return await PostPermissionAssignmentAsync(
            options,
            token,
            requestUri,
            legacyPayload,
            cancellationToken).ConfigureAwait(false);
    }

    private async Task<HttpResponseMessage> PostPermissionAssignmentAsync(
        SharePointListOptions options,
        string token,
        string requestUri,
        string payload,
        CancellationToken cancellationToken)
    {
        using var request = new HttpRequestMessage(HttpMethod.Post, BuildRequestUri(options.BaseUrl, requestUri));
        request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
        request.Content = new StringContent(payload, Encoding.UTF8, "application/json");

        var httpClient = _httpClientFactory.CreateClient("JamLabs.SharePoint.Lists.Graph");
        return await httpClient.SendAsync(request, cancellationToken).ConfigureAwait(false);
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

    private static PermissionStateResult BuildAssignmentOutcome(
        PermissionStateResult initialSite,
        PermissionStateResult initialList,
        PermissionStateResult finalSite,
        PermissionStateResult finalList,
        IReadOnlyList<PermissionStateResult> assignmentAttempts)
    {
        if (initialSite.Outcome == PermissionStateOutcome.Granted &&
            initialList.Outcome == PermissionStateOutcome.Granted)
        {
            return new PermissionStateResult(
                "assignment",
                PermissionStateOutcome.Granted,
                "No assignment action required.");
        }

        if (finalSite.Outcome == PermissionStateOutcome.Granted &&
            finalList.Outcome == PermissionStateOutcome.Granted)
        {
            return new PermissionStateResult(
                "assignment",
                PermissionStateOutcome.Granted,
                "Assignment applied and validated.");
        }

        if (assignmentAttempts.Any(attempt => attempt.Outcome == PermissionStateOutcome.Conflict))
        {
            return new PermissionStateResult(
                "assignment",
                PermissionStateOutcome.Conflict,
                "Assignment encountered target conflicts. Check site/list identifiers.");
        }

        return new PermissionStateResult(
            "assignment",
            PermissionStateOutcome.Partial,
            "Assignment could not fully converge permission state.");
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
