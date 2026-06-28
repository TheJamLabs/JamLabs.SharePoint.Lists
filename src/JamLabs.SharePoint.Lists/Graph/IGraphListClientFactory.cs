namespace JamLabs.SharePoint.Lists.Graph;

public interface IGraphListClientFactory
{
    IGraphListClient Create(string organizationKey, string? listIdOverride = null);
}
