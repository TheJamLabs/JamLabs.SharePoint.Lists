using System.Net;

namespace JamLabs.SharePoint.Lists.Diagnostics;

internal static class FrameworkErrorClassifier
{
    public static FrameworkErrorCategory Classify(Exception exception)
    {
        return exception switch
        {
            ArgumentException => FrameworkErrorCategory.Configuration,
            InvalidOperationException => FrameworkErrorCategory.SchemaConflict,
            UnauthorizedAccessException => FrameworkErrorCategory.Authorization,
            HttpRequestException { StatusCode: HttpStatusCode.Forbidden or HttpStatusCode.Unauthorized } =>
                FrameworkErrorCategory.Authorization,
            HttpRequestException { StatusCode: HttpStatusCode.Conflict or HttpStatusCode.PreconditionFailed } =>
                FrameworkErrorCategory.SchemaConflict,
            HttpRequestException { StatusCode: HttpStatusCode.TooManyRequests } =>
                FrameworkErrorCategory.GraphTransientFailure,
            HttpRequestException { StatusCode: HttpStatusCode.BadGateway or HttpStatusCode.ServiceUnavailable or HttpStatusCode.GatewayTimeout } =>
                FrameworkErrorCategory.GraphTransientFailure,
            HttpRequestException => FrameworkErrorCategory.GraphPermanentFailure,
            _ => FrameworkErrorCategory.GraphPermanentFailure,
        };
    }
}
