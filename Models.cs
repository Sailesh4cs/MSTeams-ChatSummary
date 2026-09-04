using System.Net;
using System.Net.Http;
using System.Text.Json;
using System.Text.RegularExpressions;
using Microsoft.Extensions.Logging;

namespace TeamsConversationSummary;

public sealed record ChatCard(string Id, string Title, int MemberCount, DateTimeOffset LastActivity, string Preview, string Accent);
public sealed record ChatPage(IReadOnlyList<ChatCard> Chats, string? NextLink);
public sealed record RawTeamsMessage(string Id, DateTimeOffset CreatedDateTime, string? MessageType, string? From, string? DisplayName, string? Content, string? Importance);
public sealed record NormalizedMessage(string Id, DateTimeOffset SentAt, string Sender, string Text, string Importance);
public sealed record ProcessedConversation(ChatCard Chat, IReadOnlyList<NormalizedMessage> Messages, int RemovedCount, DateTimeOffset From, DateTimeOffset To);
public sealed record SummaryPayload(string? ConversationId, string Content);
public sealed class GraphApiException(HttpStatusCode statusCode) : Exception("Microsoft Graph could not complete the request.")
{
    public HttpStatusCode StatusCode { get; } = statusCode;
}

public sealed class MessageProcessor
{
    private static readonly Regex Html = new("<[^>]+>", RegexOptions.Compiled);
    private static readonly Regex Whitespace = new("\\s+", RegexOptions.Compiled);

    public ProcessedConversation Process(ChatCard chat, IEnumerable<RawTeamsMessage> raw, DateTimeOffset from, DateTimeOffset to)
    {
        var source = raw.ToList();
        var cleaned = source
            .Where(m => string.Equals(m.MessageType, "message", StringComparison.OrdinalIgnoreCase))
            .Where(m => m.CreatedDateTime >= from && m.CreatedDateTime <= to)
            .Select(m => new NormalizedMessage(m.Id, m.CreatedDateTime, m.DisplayName ?? m.From ?? "Unknown", Normalize(m.Content), m.Importance ?? "normal"))
            .Where(m => !string.IsNullOrWhiteSpace(m.Text))
            .OrderBy(m => m.SentAt)
            .ToList();
        return new ProcessedConversation(chat, cleaned, source.Count - cleaned.Count, from, to);
    }

    private static string Normalize(string? value)
    {
        var decoded = WebUtility.HtmlDecode(Html.Replace(value ?? string.Empty, " "));
        return Whitespace.Replace(decoded, " ").Trim();
    }
}

public sealed class TeamsGraphService(IHttpClientFactory factory, ILogger<TeamsGraphService> logger)
{
    private async Task EnsureGraphSuccessAsync(HttpResponseMessage response, string operation, CancellationToken ct)
    {
        if (response.IsSuccessStatusCode) return;
        // Deliberately do not log the response body: it can contain user data.
        logger.LogWarning("Microsoft Graph {Operation} failed with HTTP status {StatusCode}", operation, (int)response.StatusCode);
        await response.Content.LoadIntoBufferAsync(ct);
        throw new GraphApiException(response.StatusCode);
    }

    public async Task<ChatPage> GetGroupChatsPageAsync(string? token, string? nextLink, CancellationToken ct)
    {
        if (string.IsNullOrWhiteSpace(token)) return new ChatPage([], null);
        using var client = factory.CreateClient();
        client.DefaultRequestHeaders.Authorization = new("Bearer", token);
        var chats = new List<ChatCard>();
        var url = nextLink ?? "https://graph.microsoft.com/v1.0/me/chats?$filter=chatType%20eq%20'group'&$top=5";
        logger.LogInformation("Requesting one Microsoft Graph group-chat page with a maximum of five items.");
        using var response = await client.GetAsync(url, ct);
        await EnsureGraphSuccessAsync(response, "list group chats", ct);
        using var document = JsonDocument.Parse(await response.Content.ReadAsStringAsync(ct));
        foreach (var c in document.RootElement.GetProperty("value").EnumerateArray())
        {
            var id = c.GetProperty("id").GetString()!;
            var title = c.TryGetProperty("topic", out var topic) && !string.IsNullOrWhiteSpace(topic.GetString()) ? topic.GetString()! : "Untitled group chat";
            var activity = c.TryGetProperty("lastUpdatedDateTime", out var last) && last.TryGetDateTimeOffset(out var parsed) ? parsed : DateTimeOffset.UtcNow;
            chats.Add(new ChatCard(id, title, 0, activity, "Open to prepare a summary", Demo.Accents[chats.Count % Demo.Accents.Length]));
        }
        var graphNextLink = document.RootElement.TryGetProperty("@odata.nextLink", out var link) ? link.GetString() : null;
        logger.LogInformation("Microsoft Graph returned {GroupChatCount} group chats. More pages: {HasMorePages}", chats.Count, !string.IsNullOrWhiteSpace(graphNextLink));
        return new ChatPage(chats, graphNextLink);
    }

    public async Task<ProcessedConversation> GetConversationAsync(string id, DateTimeOffset from, DateTimeOffset to, string? token, CancellationToken ct)
    {
        if (string.IsNullOrWhiteSpace(token)) throw new UnauthorizedAccessException();
        using var client = factory.CreateClient();
        client.DefaultRequestHeaders.Authorization = new("Bearer", token);
        using var chatResponse = await client.GetAsync($"https://graph.microsoft.com/v1.0/chats/{Uri.EscapeDataString(id)}", ct);
        await EnsureGraphSuccessAsync(chatResponse, "get group chat details", ct);
        using var chatDocument = JsonDocument.Parse(await chatResponse.Content.ReadAsStringAsync(ct));
        if (!chatDocument.RootElement.TryGetProperty("chatType", out var chatType) || chatType.GetString() != "group") throw new KeyNotFoundException("Group chat not found.");
        var chatTitle = chatDocument.RootElement.TryGetProperty("topic", out var chatTopic) && !string.IsNullOrWhiteSpace(chatTopic.GetString()) ? chatTopic.GetString()! : "Untitled group chat";
        var chatActivity = chatDocument.RootElement.TryGetProperty("lastUpdatedDateTime", out var updated) && updated.TryGetDateTimeOffset(out var parsedActivity) ? parsedActivity : DateTimeOffset.UtcNow;
        var chat = new ChatCard(id, chatTitle, 0, chatActivity, "Open to prepare a summary", "violet");
        var messages = new List<RawTeamsMessage>();
        var next = $"https://graph.microsoft.com/v1.0/chats/{Uri.EscapeDataString(id)}/messages?$top=50";
        // Graph returns newest-first and pages through @odata.nextLink. Stop once the
        // oldest retrieved page is outside the selected period.
        while (!string.IsNullOrWhiteSpace(next))
        {
            using var response = await client.GetAsync(next, ct);
            await EnsureGraphSuccessAsync(response, "list chat messages", ct);
            using var document = JsonDocument.Parse(await response.Content.ReadAsStringAsync(ct));
            var page = document.RootElement.GetProperty("value").EnumerateArray().Select(m => new RawTeamsMessage(
                m.GetProperty("id").GetString()!, m.GetProperty("createdDateTime").GetDateTimeOffset(),
                m.TryGetProperty("messageType", out var type) ? type.GetString() : null,
                m.TryGetProperty("from", out var sender) && sender.TryGetProperty("user", out var user) && user.TryGetProperty("id", out var senderId) ? senderId.GetString() : null,
                m.TryGetProperty("from", out var person) && person.TryGetProperty("user", out var personUser) && personUser.TryGetProperty("displayName", out var name) ? name.GetString() : null,
                m.TryGetProperty("body", out var body) && body.TryGetProperty("content", out var content) ? content.GetString() : null,
                m.TryGetProperty("importance", out var importance) ? importance.GetString() : null)).ToList();
            messages.AddRange(page);
            if (page.Count == 0 || page.Min(m => m.CreatedDateTime) < from) break;
            next = document.RootElement.TryGetProperty("@odata.nextLink", out var link) ? link.GetString() : null;
        }
        return new MessageProcessor().Process(chat, messages, from, to);
    }
}

public static class Demo
{
    public static readonly string[] Accents = ["violet", "blue", "orange"];
    public static readonly IReadOnlyList<ChatCard> Chats = [
        new("sentiments-analyzer", "Sentiments Analyzer", 6, DateTimeOffset.UtcNow.AddHours(-2), "Design review and next milestones", "violet"),
        new("delivery-squad", "Delivery Squad", 5, DateTimeOffset.UtcNow.AddDays(-1), "Release preparation discussion", "blue"),
        new("product-feedback", "Product Feedback", 4, DateTimeOffset.UtcNow.AddDays(-2), "Customer feedback themes", "orange")];
    public static readonly IReadOnlyList<RawTeamsMessage> Messages = [
        new("1", DateTimeOffset.UtcNow.AddHours(-26), "message", "preeti", "Preeti Gupta", "<p>I have added the group-chat flow to the prototype. Please review the filters.</p>", "normal"),
        new("2", DateTimeOffset.UtcNow.AddHours(-25), "message", "arjun", "Arjun Mehta", "<p>The date range and participant filters look good. We should remove system events before summarizing.</p>", "normal"),
        new("3", DateTimeOffset.UtcNow.AddHours(-24), "systemEventMessage", null, null, "Preeti Gupta added Alex", "normal"),
        new("4", DateTimeOffset.UtcNow.AddHours(-23), "message", "alex", "Alex Morgan", "<p>Agreed. I will validate the Graph permissions and OAuth consent today.</p>", "high"),
        new("5", DateTimeOffset.UtcNow.AddHours(-2), "message", "preeti", "Preeti Gupta", "<p>Decision: use a manual agent handoff for now. We can paste the cleaned transcript and render the returned summary here.</p>", "normal")];
}
