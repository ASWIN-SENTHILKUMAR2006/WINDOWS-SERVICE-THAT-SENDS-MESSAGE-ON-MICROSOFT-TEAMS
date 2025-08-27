using Microsoft.Graph;
using Microsoft.Graph.Models;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Configuration;
using System.Text.Json;

public class TeamsService
{
    private readonly GraphServiceClient _graphClient;
    private readonly ILogger<Worker> _logger;
    private readonly IConfiguration _configuration;

    private readonly string _groupChatCacheFile = "groupChatId.txt";
    private readonly string _cachedMembersPath = "groupChatMembers.json";

    public TeamsService(GraphServiceClient graphClient, ILogger<Worker> logger, IConfiguration configuration)
    {
        _graphClient = graphClient ?? throw new ArgumentNullException(nameof(graphClient));
        _logger = logger;
        _configuration = configuration;
    }

    // ========== INDIVIDUAL MESSAGE ==========
    public async Task<string> SendMessageToUserAsync(string senderId, string recipientEmail, string message)
    {
        var targetUser = await _graphClient.Users[recipientEmail].GetAsync();
        if (targetUser == null) return null;

        var chat = await GetOrCreateOneOnOneChatAsync(senderId, targetUser.Id);
        if (chat == null) return null;

        var msg = new ChatMessage
        {
            Body = new ItemBody
            {
                Content = message,
                ContentType = BodyType.Text
            }
        };

        var result = await _graphClient.Chats[chat.Id].Messages.PostAsync(msg);
        return result?.Id;
    }

    private async Task<Chat> GetOrCreateOneOnOneChatAsync(string currentUserId, string targetUserId)
    {
        var chats = await _graphClient.Me.Chats.GetAsync(req =>
        {
            req.QueryParameters.Filter = "chatType eq 'oneOnOne'";
            req.QueryParameters.Expand = new[] { "members" };
        });

        foreach (var chat in chats?.Value ?? new())
        {
            foreach (var member in chat.Members)
            {
                if (member is AadUserConversationMember aad && aad.UserId == targetUserId)
                    return chat;
            }
        }

        var requestBody = new Chat
        {
            ChatType = ChatType.OneOnOne,
            Members = new List<ConversationMember>
            {
                CreateMember(currentUserId),
                CreateMember(targetUserId)
            }
        };

        return await _graphClient.Chats.PostAsync(requestBody);
    }

    private AadUserConversationMember CreateMember(string userId) => new()
    {
        OdataType = "#microsoft.graph.aadUserConversationMember",
        Roles = new List<string> { "owner" },
        AdditionalData = new Dictionary<string, object>
        {
            { "user@odata.bind", $"https://graph.microsoft.com/v1.0/users('{userId}')" }
        }
    };

    // ========== INDIVIDUAL ADAPTIVE CARD ==========
    public async Task<string> SendAdaptiveCardToUserAsync(string senderId, string recipientEmail, string adaptiveCardJson)
    {
        var targetUser = await _graphClient.Users[recipientEmail].GetAsync();
        if (targetUser == null)
        {
            _logger.LogWarning("❌ Target user not found: {recipientEmail}", recipientEmail);
            return null;
        }

        var chat = await GetOrCreateOneOnOneChatAsync(senderId, targetUser.Id);
        if (chat == null)
        {
            _logger.LogWarning("❌ Failed to create or retrieve chat for {recipientEmail}", recipientEmail);
            FileLogger.Log($"❌ Failed to create or retrieve chat for {recipientEmail}");
            return null;
        }

        const string attachmentId = "1";

        var chatMessage = new ChatMessage
        {
            Body = new ItemBody
            {
                ContentType = BodyType.Html,
                Content = $"<div>📢 Please see the summary below:</div><attachment id=\"{attachmentId}\"></attachment>"
            },
            Attachments = new List<ChatMessageAttachment>
            {
                new ChatMessageAttachment
                {
                    Id = attachmentId,
                    ContentType = "application/vnd.microsoft.card.adaptive",
                    Content = adaptiveCardJson.Trim()
                }
            }
        };

        var result = await _graphClient.Chats[chat.Id].Messages.PostAsync(chatMessage);
        return result?.Id;
    }

    // ========== GROUP MESSAGE ==========
    public async Task<string> SendMessageToGroupChatAsync(string chatId, string message)
    {
        var msg = new ChatMessage
        {
            Body = new ItemBody
            {
                Content = message,
                ContentType = BodyType.Text
            }
        };

        var result = await _graphClient.Chats[chatId].Messages.PostAsync(msg);
        return result?.Id;
    }

    public async Task<string> SendAdaptiveCardToGroupChatAsync(string chatId, string adaptiveCardJson)
    {
        const string attachmentId = "1";

        var chatMessage = new ChatMessage
        {
            Body = new ItemBody
            {
                ContentType = BodyType.Html,
                Content = $"<div>📢 Group Notification:</div><attachment id=\"{attachmentId}\"></attachment>"
            },
            Attachments = new List<ChatMessageAttachment>
            {
                new ChatMessageAttachment
                {
                    Id = attachmentId,
                    ContentType = "application/vnd.microsoft.card.adaptive",
                    Content = adaptiveCardJson.Trim()
                }
            }
        };

        var result = await _graphClient.Chats[chatId].Messages.PostAsync(chatMessage);
        return result?.Id;
    }

    // ========== GROUP CHAT HANDLER ========== adaptive check with numbers and creates new group
    public async Task<string> GetOrCreateGroupChatIdAsync()
    {
        var configMembers = _configuration.GetSection("TeamsService:GroupChatMembers").Get<List<string>>() ?? new List<string>();
        configMembers = configMembers.Distinct(StringComparer.OrdinalIgnoreCase).ToList(); // Remove duplicates
        var storedChatId = _configuration["TeamsService:GroupChatId"];

        if (File.Exists(_cachedMembersPath))
        {
            var cached = JsonSerializer.Deserialize<List<string>>(File.ReadAllText(_cachedMembersPath)) ?? new();
            cached = cached.Distinct(StringComparer.OrdinalIgnoreCase).ToList();

            if (configMembers.OrderBy(x => x).SequenceEqual(cached.OrderBy(x => x)) && !string.IsNullOrEmpty(storedChatId))
            {
                _logger.LogInformation("✅ Using cached group chat ID from appsettings.json.");
                FileLogger.Log("✅ Using cached group chat ID from appsettings.json.");
                return storedChatId;
            }
        }

        _logger.LogInformation("🔄 Creating new group chat due to changed members or missing ID...");
        FileLogger.Log("🔄 Creating new group chat due to changed members or missing ID...");

       var participants = new List<ConversationMember>();
        foreach (var email in configMembers)
        {
            var user = await _graphClient.Users[email].GetAsync();
            if (user == null)
            {
                _logger.LogWarning("⚠️ User not found: {email}", email);
                continue;
            }

            participants.Add(new AadUserConversationMember
            {
                OdataType = "#microsoft.graph.aadUserConversationMember",
                Roles = new List<string> { "owner" },
                AdditionalData = new Dictionary<string, object>
                {
                    { "user@odata.bind", $"https://graph.microsoft.com/v1.0/users('{user.Id}')" }
                }
            });
        }

        var chat = new Chat
        {
            ChatType = ChatType.Group,
            Topic = "sts_teamAutomation notification group",
            Members = participants
        };

        var createdChat = await _graphClient.Chats.PostAsync(chat);
        var newChatId = createdChat?.Id;

        if (!string.IsNullOrEmpty(newChatId))
        {
            File.WriteAllText(_groupChatCacheFile, newChatId);
            File.WriteAllText(_cachedMembersPath, JsonSerializer.Serialize(configMembers));
            _logger.LogInformation($"✅ Group chat created: {newChatId}");
            FileLogger.Log($"✅ Group chat created: {newChatId}");
            _logger.LogWarning("📝 Please update 'appsettings.json' → TeamsService:GroupChatId = \"{0}\"", newChatId);
            FileLogger.Log($"📝 Please update 'appsettings.json' → TeamsService:GroupChatId = \"{newChatId}\"");
        }

        return newChatId;
    }

    // ==================Static Sends to existing groups ==============
    public async Task<string> SendAdaptiveCardToConfiguredGroupChatAsync(string adaptiveCardJson)
    {
        var chatId = _configuration["TeamsService:GroupChatId"];
        if (string.IsNullOrWhiteSpace(chatId))
        {
            _logger.LogError("❌ GroupChatId is missing in appsettings.json.");
            return null;
        }

        const string attachmentId = "1";

        var chatMessage = new ChatMessage
        {
            Body = new ItemBody
            {
                ContentType = BodyType.Html,
                Content = $"<div>📢 Group Notification:</div><attachment id=\"{attachmentId}\"></attachment>"
            },
            Attachments = new List<ChatMessageAttachment>
        {
            new ChatMessageAttachment
            {
                Id = attachmentId,
                ContentType = "application/vnd.microsoft.card.adaptive",
                Content = adaptiveCardJson.Trim()
            }
        }
        };

        try
        {
            var result = await _graphClient.Chats[chatId].Messages.PostAsync(chatMessage);
            return result?.Id;
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "❌ Failed to send Adaptive Card to configured group chat (ID: {chatId})", chatId);
            FileLogger.Log($"❌ Failed to send Adaptive Card to configured group chat: {ex.Message}");
            return null;
        }
    }

}
