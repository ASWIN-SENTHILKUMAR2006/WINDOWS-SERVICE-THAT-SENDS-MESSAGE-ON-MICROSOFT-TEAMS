using Microsoft.Data.SqlClient;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using Microsoft.Graph.Models;
using System.Data;
using System.Text.Json;

public class Worker : BackgroundService
{
    private readonly ILogger<Worker> _logger;
    private readonly IConfiguration _config;

    public Worker(ILogger<Worker> logger, IConfiguration config)
    {
        _logger = logger;
        _config = config;
    }

    private readonly string _chatCacheFilePath = Path.Combine(AppContext.BaseDirectory, "group_chat_id.cache");

    protected override async Task ExecuteAsync(CancellationToken stoppingToken)
    {
        _logger.LogInformation("✅ Teams Service Started");
        FileLogger.Log("🔁 Worker execution started");

        try
        {
            var client = await AuthHelper.GetGraphClientAsync(_config, _logger);
            var teamsService = new TeamsService(client, _logger, _config);

            var currentUser = await client.Me.GetAsync();
            if (currentUser == null)
            {
                _logger.LogError("❌ Could not authenticate current user.");
                FileLogger.Log("❌ Could not authenticate current user.");
                return;
            }

            _logger.LogInformation($"Authenticated as: {currentUser.DisplayName} ({currentUser.UserPrincipalName})");

            while (!stoppingToken.IsCancellationRequested)
            {
                var now = DateTime.Now;
                var todayString = now.Date.ToString("yyyy-MM-dd");
                var runDates = _config.GetSection("Schedule:RunDates").Get<List<string>>() ?? new();
                var startTime = TimeSpan.Parse(_config["Schedule:StartTime"]);
                var endTime = TimeSpan.Parse(_config["Schedule:EndTime"]);
                double intervalHours = double.Parse(_config["TeamsService:IntervalHours"]);
                var currentTime = now.TimeOfDay;

                if (runDates.Contains(todayString) && currentTime >= startTime && currentTime <= endTime)
                {
                    _logger.LogInformation("📅 Date matched and within scheduled window. Executing task...");
                    FileLogger.Log("📅 Date matched and within scheduled window. Executing task...");

                    try
                    {
                        _logger.LogInformation("📊 Fetching data from database...");
                        FileLogger.Log("📊 Fetching data from database...");
                        var userCardsMap = await GetUserWiseAdaptiveCardsAsync();

                        foreach (var kvp in userCardsMap)
                        {
                            string recipientEmail = kvp.Key;
                            var cards = kvp.Value;
                            int index = 1;

                            foreach (var cardJson in cards)
                            {
                                try
                                {
                                    _logger.LogInformation($"📤 Sending card {index} to {recipientEmail}...");
                                    FileLogger.Log($"📤 Sending card {index} to {recipientEmail}...");
                                    var messageId = await teamsService.SendAdaptiveCardToUserAsync(currentUser.Id, recipientEmail, cardJson);
                                    _logger.LogInformation($"✅ Sent to {recipientEmail}, ID: {messageId}");
                                    FileLogger.Log($"Sent card {index} to {recipientEmail}, ID: {messageId}");
                                }
                                catch (Exception ex)
                                {
                                    if (ex.Message.Contains("token is expired") || ex.Message.Contains("Lifetime validation failed"))
                                    {
                                        _logger.LogWarning("🔄 Token expired. Re-authenticating...");
                                        FileLogger.Log("🔄 Token expired. Re-authenticating...");
                                        client = await AuthHelper.GetGraphClientAsync(_config, _logger, forceRefresh: true);
                                        teamsService = new TeamsService(client, _logger, _config);

                                        try
                                        {
                                            var messageId = await teamsService.SendAdaptiveCardToUserAsync(currentUser.Id, recipientEmail, cardJson);
                                            _logger.LogInformation($"✅ Retried and sent to {recipientEmail}, ID: {messageId}");
                                        }
                                        catch (Exception retryEx)
                                        {
                                            _logger.LogError(retryEx, $"❌ Retry failed for {recipientEmail}. Skipping...");
                                            FileLogger.LogError($"Retry failed for {recipientEmail}. Skipping...", retryEx);
                                        }
                                    }
                                    else
                                    {
                                        _logger.LogError(ex, $"❌ Failed to send card {index} to {recipientEmail}");
                                    }
                                }

                                index++;
                                await Task.Delay(200, stoppingToken);
                            }
                        }

                        FileLogger.Log("✅ Completed messaging cycle for individuals");


                        // Send to group chat -- dynamic implementation
                        /* try
                         {
                             var groupChatId = await teamsService.GetOrCreateGroupChatIdAsync(); // ✅ Corrected method call
                             foreach (var cardJson in userCardsMap.Values.SelectMany(x => x).Distinct())
                             {
                                 _logger.LogInformation("📢 Sending group chat message...");
                                 FileLogger.Log("📢 Sending group chat message...");
                                 var groupResult = await teamsService.SendAdaptiveCardToGroupChatAsync(groupChatId, cardJson);
                                 _logger.LogInformation($"✅ Sent to group chat, ID: {groupResult}");
                                 FileLogger.Log($"✅ Sent to group chat, ID: {groupResult}");
                             }
                         }*/

                        try
                        {
                            var uniqueCards = userCardsMap.Values.SelectMany(x => x).Distinct();
                            foreach (var cardJson in uniqueCards)
                            {
                                _logger.LogInformation("📢 Sending adaptive card to static group chat...");
                                FileLogger.Log("📢 Sending adaptive card to static group chat...");

                                var result = await teamsService.SendAdaptiveCardToConfiguredGroupChatAsync(cardJson);

                                if (!string.IsNullOrEmpty(result))
                                {
                                    _logger.LogInformation($"✅ Sent to configured group chat. Message ID: {result}");
                                    FileLogger.Log($"✅ Sent to configured group chat. Message ID: {result}");
                                }
                                else
                                {
                                    _logger.LogWarning("⚠️ Failed to send adaptive card to configured group chat.");
                                    FileLogger.Log("⚠️ Failed to send adaptive card to configured group chat.");
                                }
                            }
                        }

                        catch (Exception ex)
                        {
                            _logger.LogError(ex, "❌ Failed to send message to group chat");
                            FileLogger.LogError("Failed to send message to group chat", ex);
                        }

                        await Task.Delay(TimeSpan.FromHours(intervalHours), stoppingToken);
                    }
                    catch (Exception ex)
                    {
                        _logger.LogError(ex, "❌ Error in message loop.");

                        if (ex.Message.Contains("authentication") || ex.Message.Contains("unauthorized"))
                        {
                            _logger.LogWarning("🔐 Authentication issue detected. Re-authenticating...");
                            FileLogger.Log("🔐 Authentication issue detected. Re-authenticating...");

                            try
                            {
                                client = await AuthHelper.GetGraphClientAsync(_config, _logger, forceRefresh: true);
                                teamsService = new TeamsService(client, _logger, _config);
                                continue;
                            }
                            catch (Exception refreshEx)
                            {
                                _logger.LogError(refreshEx, "❌ Re-authentication failed. Exiting loop.");
                                FileLogger.Log("❌ Re-authentication failed. Exiting loop.");
                                break;
                            }
                        }

                        await Task.Delay(TimeSpan.FromMinutes(5), stoppingToken);
                    }
                }
                else
                {
                    _logger.LogInformation($"⏸ Not in RunDates or outside time window. Waiting...");
                    FileLogger.Log("⏸ Not in RunDates or outside time window. Waiting...");
                    await Task.Delay(TimeSpan.FromHours(1), stoppingToken);
                }
            }
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "❌ Fatal error in Worker service");
            FileLogger.Log("❌ Fatal error in Worker service");
        }
    }

    private async Task<Dictionary<string, List<string>>> GetUserWiseAdaptiveCardsAsync()
    {
        var builder = new SqlConnectionStringBuilder
        {
            DataSource = _config["SqlConfig:Server"],
            UserID = _config["SqlConfig:User"],
            Password = _config["SqlConfig:Password"],
            InitialCatalog = _config["SqlConfig:Database"]
        };

        var userCardMap = new Dictionary<string, List<string>>();

        try
        {
            await using var connection = new SqlConnection(builder.ConnectionString);
            await connection.OpenAsync();

            using var command = new SqlCommand("SP_STSCount", connection)
            {
                CommandType = CommandType.StoredProcedure
            };

            command.Parameters.AddWithValue("@UserName", _config["SqlConfig:UserName"]);

            var dataTable = new DataTable();
            await using (var reader = await command.ExecuteReaderAsync())
            {
                dataTable.Load(reader);
            }

            var grouped = dataTable.AsEnumerable().GroupBy(row => row["Email"].ToString());

            foreach (var group in grouped)
            {
                var userEmail = group.Key;
                var userTable = dataTable.Clone();

                foreach (var row in group)
                {
                    userTable.ImportRow(row);
                }

                var cards = BuildAdaptiveCardsJsonList(userTable);
                userCardMap[userEmail] = cards;
            }

            return userCardMap;
        }
        catch (Exception ex)
        {
            _logger.LogError($"❌ SQL fetch failed: {ex.Message}");
            return new Dictionary<string, List<string>>();
        }
    }

    private List<string> BuildAdaptiveCardsJsonList(DataTable table, int batchSize = 15)
    {
        var cardJsonList = new List<string>();
        int totalRows = table.Rows.Count;
        int totalBatches = (int)Math.Ceiling(totalRows / (double)batchSize);

        for (int batch = 0; batch < totalBatches; batch++)
        {
            var body = new List<object>
            {
                new Dictionary<string, object>
                {
                    ["type"] = "TextBlock",
                    ["text"] = "📝 Jira Summary Report",
                    ["weight"] = "Bolder",
                    ["size"] = "Medium"
                },
                new Dictionary<string, object>
                {
                    ["type"] = "TextBlock",
                    ["text"] = $"Generated at {DateTime.Now:yyyy-MM-dd HH:mm:ss}",
                    ["spacing"] = "None",
                    ["isSubtle"] = true
                },
                new Dictionary<string, object>
                {
                    ["type"] = "ColumnSet",
                    ["columns"] = new List<Dictionary<string, object>>
                    {
                        CreateColumn("Jira ID"),
                        CreateColumn("Issue Type"),
                        CreateColumn("Priority")
                    }
                }
            };

            for (int i = batch * batchSize; i < Math.Min((batch + 1) * batchSize, totalRows); i++)
            {
                var row = table.Rows[i];

                body.Add(new Dictionary<string, object>
                {
                    ["type"] = "ColumnSet",
                    ["columns"] = new List<Dictionary<string, object>>
                    {
                        CreateColumn(row["JiraId"].ToString()),
                        CreateColumn(row["IssueType"].ToString()),
                        CreateColumn(row["Priority"].ToString())
                    }
                });
            }

            var card = new Dictionary<string, object>
            {
                ["type"] = "AdaptiveCard",
                ["version"] = "1.4",
                ["$schema"] = "http://adaptivecards.io/schemas/adaptive-card.json",
                ["body"] = body
            };

            cardJsonList.Add(JsonSerializer.Serialize(card));
        }

        return cardJsonList;
    }

    private Dictionary<string, object> CreateColumn(string text)
    {
        return new Dictionary<string, object>
        {
            ["type"] = "Column",
            ["width"] = "stretch",
            ["items"] = new List<Dictionary<string, object>>
            {
                new Dictionary<string, object>
                {
                    ["type"] = "TextBlock",
                    ["text"] = text,
                    ["wrap"] = true
                }
            }
        };
    }
}
