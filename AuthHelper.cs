using Microsoft.Graph;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.Logging;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using Azure.Identity;
using Azure.Core;
using System.IO;


public class CachedToken 
{ // not needed - changed auth method
    public string AccessToken { get; set; } = string.Empty;
    public DateTimeOffset ExpiresOn { get; set; }
    public string TenantId { get; set; } = string.Empty;
    public string ClientId { get; set; } = string.Empty;
    public string[] Scopes { get; set; } = Array.Empty<string>();
}

public static class AuthHelper
{
    private static readonly string TokenCacheFolder = @"C:\ServiceTokens";
    private static readonly string TokenCacheFile = Path.Combine(TokenCacheFolder, "teams_token.json");

    public static async Task<GraphServiceClient> GetGraphClientAsync(IConfiguration config, ILogger? logger = null, bool forceRefresh = false)
    {
        var tenantId = config["TeamsService:TenantId"];
        var clientId = config["TeamsService:ClientId"];

        if (!forceRefresh)
        {
            var cachedToken = await GetCachedTokenAsync(logger);
            if (cachedToken is { } token && !IsTokenExpired(token))
            {
                logger?.LogInformation("✅ Using cached token");
                FileLogger.Log("✅ Using cached token");
                return CreateGraphClientWithToken(token);
            }
        }

        try
        {
            logger?.LogInformation("🔐 Device code authentication starting...");
            FileLogger.Log("🔐 Device code authentication starting...");

            var options = new DeviceCodeCredentialOptions
            {
                TenantId = tenantId,
                ClientId = clientId,
                AuthorityHost = AzureAuthorityHosts.AzurePublicCloud,
                DeviceCodeCallback = async (code, cancellation) =>
                {
                    var message = $"🔐 Authentication Required\n➡ Visit: {code.VerificationUri}\n🔑 Enter Code: {code.UserCode}";
                    logger?.LogInformation(message);
                    FileLogger.Log(message);
                    Console.WriteLine(message);
                    await Task.Delay(1000, cancellation);
                }
            };

            var credential = new DeviceCodeCredential(options);
            var scopes = new[] { "https://graph.microsoft.com/.default" };
            var graphClient = new GraphServiceClient(credential, scopes);

            var user = await graphClient.Me.GetAsync();
            if (user != null)
            {
                var tokenContext = new TokenRequestContext(scopes);
                var tokenResult = await credential.GetTokenAsync(tokenContext, CancellationToken.None);

                await CacheTokenAsync(new CachedToken
                {
                    AccessToken = tokenResult.Token,
                    ExpiresOn = tokenResult.ExpiresOn,
                    TenantId = tenantId,
                    ClientId = clientId,
                    Scopes = scopes
                }, logger);

                logger?.LogInformation("✅ Token fetched & cached successfully");
                FileLogger.Log("✅ Token fetched & cached successfully");
            }

            return graphClient;
        }
        catch (Exception ex)
        {
            logger?.LogError(ex, "❌ Device code authentication failed");
            FileLogger.LogError("❌ Device code authentication failed", ex);
            throw new InvalidOperationException("Authentication failed. Please run the application in console mode first to authenticate.", ex);
        }
    }

    private static GraphServiceClient CreateGraphClientWithToken(CachedToken token)
    {
        var tokenCredential = new SimpleTokenCredential(token.AccessToken);
        return new GraphServiceClient(tokenCredential);
    }

    private static async Task<CachedToken?> GetCachedTokenAsync(ILogger? logger)
    {
        try
        {
            if (!File.Exists(TokenCacheFile))
            {
                logger?.LogInformation("ℹ No cached token file");
                FileLogger.Log("ℹ No cached token file");
                return null;
            }

            var encryptedData = await File.ReadAllBytesAsync(TokenCacheFile);
            var decryptedJson = DecryptData(encryptedData);
            var token = JsonSerializer.Deserialize<CachedToken>(decryptedJson);

            logger?.LogInformation("✅ Loaded cached token");
            FileLogger.Log("✅ Loaded cached token");
            return token;
        }
        catch (Exception ex)
        {
            logger?.LogWarning(ex, "⚠ Failed to load token from cache");
            FileLogger.LogError("⚠ Failed to load token from cache", ex);
            return null;
        }
    }

    private static async Task CacheTokenAsync(CachedToken token, ILogger? logger)
    {
        try
        {
            Directory.CreateDirectory(TokenCacheFolder);
            var json = JsonSerializer.Serialize(token, new JsonSerializerOptions { WriteIndented = true });
            var encryptedData = EncryptData(json);
            await File.WriteAllBytesAsync(TokenCacheFile, encryptedData);
            logger?.LogInformation("✅ Token cached to file");
            FileLogger.Log("✅ Token cached to file");
        }
        catch (Exception ex)
        {
            logger?.LogError(ex, "❌ Failed to cache token");
            FileLogger.LogError("❌ Failed to cache token", ex);
        }
    }

    private static bool IsTokenExpired(CachedToken token)
    {
        return token.ExpiresOn <= DateTimeOffset.UtcNow.AddMinutes(5);
    }

    private static byte[] EncryptData(string plainText)
    {
        byte[] data = Encoding.UTF8.GetBytes(plainText);
        return ProtectedData.Protect(data, null, DataProtectionScope.LocalMachine);
    }

    private static string DecryptData(byte[] encryptedData)
    {
        byte[] data = ProtectedData.Unprotect(encryptedData, null, DataProtectionScope.LocalMachine);
        return Encoding.UTF8.GetString(data);
    }
}
