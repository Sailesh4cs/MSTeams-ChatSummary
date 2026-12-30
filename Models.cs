using System.Net;
using System.Net.Http;
using System.Text.Json;
using System.Text.RegularExpressions;
using Microsoft.Extensions.Logging;

namespace TeamsConversationSummary;

public sealed record ChatCard(string Id, string Title, int MemberCount, DateTimeOffset CreatedAt, DateTimeOffset LastActivity, string Preview, string Accent, string ChatType = "group");
public sealed record ChatPage(IReadOnlyList<ChatCard> Chats, string? NextLink, IReadOnlyList<ChatCard> Pending);
public sealed record ChatCursor(string? NextLink, IReadOnlyList<ChatCard> Pending);
public sealed record RawTeamsMessage(string Id, DateTimeOffset CreatedDateTime, string? MessageType, string? From, string? DisplayName, string? Content, string? Importance);
public sealed record NormalizedMessage(string Id, DateTimeOffset SentAt, string Sender, string Text, string Importance);
public sealed record ProcessedConversation(ChatCard Chat, IReadOnlyList<NormalizedMessage> Messages, int RemovedCount, DateTimeOffset From, DateTimeOffset To);
public sealed record SummaryPayload(string? ConversationId, string Content);
public sealed class GraphApiException(HttpStatusCode statusCode, string? userMessage = null) : Exception("Microsoft Graph could not complete the request.")
{
    public HttpStatusCode StatusCode { get; } = statusCode;
    // Safe, actionable text shown to the user; never contains Graph response content.
    public string? UserMessage { get; } = userMessage;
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
    private static string? GetString(JsonElement element, string propertyName)
    {
        return element.ValueKind == JsonValueKind.Object &&
               element.TryGetProperty(propertyName, out var value) &&
               value.ValueKind == JsonValueKind.String
            ? value.GetString()
            : null;
    }

    private static string? GetNestedString(JsonElement element, params string[] propertyNames)
    {
        var current = element;
        foreach (var propertyName in propertyNames)
        {
            if (current.ValueKind != JsonValueKind.Object || !current.TryGetProperty(propertyName, out current)) return null;
        }
        return current.ValueKind == JsonValueKind.String ? current.GetString() : null;
    }

    private static RawTeamsMessage? ParseMessage(JsonElement message)
    {
        if (message.ValueKind != JsonValueKind.Object) return null;
        var id = GetString(message, "id");
        if (string.IsNullOrWhiteSpace(id)) return null;
        var created = message.TryGetProperty("createdDateTime", out var createdValue) && createdValue.TryGetDateTimeOffset(out var sentAt)
            ? sentAt
            : DateTimeOffset.MinValue;
        return new RawTeamsMessage(
            id,
            created,
            GetString(message, "messageType"),
            GetNestedString(message, "from", "user", "id"),
            GetNestedString(message, "from", "user", "displayName"),
            GetNestedString(message, "body", "content"),
            GetString(message, "importance"));
    }

    private async Task EnsureGraphSuccessAsync(HttpResponseMessage response, string operation, CancellationToken ct)
    {
        if (response.IsSuccessStatusCode) return;
        // Deliberately do not log the response body: it can contain user data.
        logger.LogWarning("Microsoft Graph {Operation} failed with HTTP status {StatusCode}", operation, (int)response.StatusCode);
        await response.Content.LoadIntoBufferAsync(ct);
        throw new GraphApiException(response.StatusCode);
    }

    private static ChatCard? ParseConversation(JsonElement chat, int accentIndex)
    {
        var type = GetString(chat, "chatType");
        if (type is not ("group" or "meeting")) return null;
        var id = GetString(chat, "id");
        if (string.IsNullOrWhiteSpace(id)) return null;
        var created = chat.TryGetProperty("createdDateTime", out var createdValue) && createdValue.TryGetDateTimeOffset(out var parsedCreated) ? parsedCreated : DateTimeOffset.UtcNow;
        var activity = GetNestedString(chat, "lastMessagePreview", "createdDateTime") is { } preview && DateTimeOffset.TryParse(preview, out var parsedPreview)
            ? parsedPreview
            : created;
        var topic = GetString(chat, "topic");
        var title = string.IsNullOrWhiteSpace(topic)
            ? $"{(type == "meeting" ? "Meeting chat" : "Group chat")} · {created:dd MMM yyyy}"
            : topic;
        return new ChatCard(id, title, 0, created, activity, type == "meeting" ? "Chat messages and meeting transcripts" : "Open to prepare a summary", Demo.Accents[accentIndex % Demo.Accents.Length], type);
    }

    public async Task<ChatPage> GetGroupChatsPageAsync(string? token, ChatCursor? cursor, CancellationToken ct)
    {
        if (string.IsNullOrWhiteSpace(token)) return new ChatPage([], null, []);
        using var client = factory.CreateClient();
        client.DefaultRequestHeaders.Authorization = new("Bearer", token);
        var chats = new List<ChatCard>();
        var pending = cursor?.Pending.ToList() ?? [];
        var next = cursor?.NextLink ?? "https://graph.microsoft.com/v1.0/me/chats?$expand=lastMessagePreview&$orderby=lastMessagePreview/createdDateTime%20desc&$top=5";
        while (chats.Count < 5)
        {
            while (pending.Count > 0 && chats.Count < 5) { chats.Add(pending[0]); pending.RemoveAt(0); }
            if (chats.Count == 5 || string.IsNullOrWhiteSpace(next)) break;
            logger.LogInformation("Requesting a small, most-recent Teams chat page to fill five conversation cards.");
            using var response = await client.GetAsync(next, ct);
            await EnsureGraphSuccessAsync(response, "list conversations", ct);
            using var document = JsonDocument.Parse(await response.Content.ReadAsStringAsync(ct));
            pending.AddRange(document.RootElement.GetProperty("value").EnumerateArray().Select((c, i) => ParseConversation(c, chats.Count + pending.Count + i)).OfType<ChatCard>());
            next = document.RootElement.TryGetProperty("@odata.nextLink", out var link) ? link.GetString() : null;
        }
        logger.LogInformation("Returned {ChatCount} group or meeting chats. More pages: {HasMorePages}", chats.Count, !string.IsNullOrWhiteSpace(next) || pending.Count > 0);
        return new ChatPage(chats, next, pending);
    }

    public async Task<ProcessedConversation> GetConversationAsync(string id, DateTimeOffset from, DateTimeOffset to, string? token, CancellationToken ct)
    {
        if (string.IsNullOrWhiteSpace(token)) throw new UnauthorizedAccessException();
        using var client = factory.CreateClient();
        client.DefaultRequestHeaders.Authorization = new("Bearer", token);
        using var chatResponse = await client.GetAsync($"https://graph.microsoft.com/v1.0/chats/{Uri.EscapeDataString(id)}", ct);
        await EnsureGraphSuccessAsync(chatResponse, "get group chat details", ct);
        using var chatDocument = JsonDocument.Parse(await chatResponse.Content.ReadAsStringAsync(ct));
        var type = GetString(chatDocument.RootElement, "chatType");
        if (type is not ("group" or "meeting")) throw new KeyNotFoundException("Conversation not found.");
        var chatTitle = GetString(chatDocument.RootElement, "topic");
        var chatCreated = chatDocument.RootElement.TryGetProperty("createdDateTime", out var createdChat) && createdChat.TryGetDateTimeOffset(out var parsedCreatedChat) ? parsedCreatedChat : DateTimeOffset.UtcNow;
        var chatActivity = chatDocument.RootElement.TryGetProperty("lastUpdatedDateTime", out var updated) && updated.TryGetDateTimeOffset(out var parsedActivity) ? parsedActivity : chatCreated;
        chatTitle ??= $"{(type == "meeting" ? "Meeting chat" : "Group chat")} · {chatCreated:dd MMM yyyy}";
        var chat = new ChatCard(id, chatTitle, 0, chatCreated, chatActivity, "Open to prepare a summary", "violet", type);
        var messages = new List<RawTeamsMessage>();
        var next = $"https://graph.microsoft.com/v1.0/chats/{Uri.EscapeDataString(id)}/messages?$top=50";
        // Graph returns newest-first and pages through @odata.nextLink. Stop once the
        // oldest retrieved page is outside the selected period.
        while (!string.IsNullOrWhiteSpace(next))
        {
            using var response = await client.GetAsync(next, ct);
            await EnsureGraphSuccessAsync(response, "list chat messages", ct);
            using var document = JsonDocument.Parse(await response.Content.ReadAsStringAsync(ct));
            var page = document.RootElement.GetProperty("value").EnumerateArray()
                .Select(ParseMessage)
                .OfType<RawTeamsMessage>()
                .ToList();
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
        new("sentiments-analyzer", "Sentiments Analyzer", 6, DateTimeOffset.UtcNow.AddDays(-10), DateTimeOffset.UtcNow.AddHours(-2), "Design review and next milestones", "violet"),
        new("delivery-squad", "Delivery Squad", 5, DateTimeOffset.UtcNow.AddDays(-30), DateTimeOffset.UtcNow.AddDays(-1), "Release preparation discussion", "blue"),
        new("product-feedback", "Product Feedback", 4, DateTimeOffset.UtcNow.AddDays(-45), DateTimeOffset.UtcNow.AddDays(-2), "Customer feedback themes", "orange")];
    public static readonly IReadOnlyList<RawTeamsMessage> Messages = [
        new("1", DateTimeOffset.UtcNow.AddHours(-26), "message", "preeti", "Preeti Gupta", "<p>I have added the group-chat flow to the prototype. Please review the filters.</p>", "normal"),
        new("2", DateTimeOffset.UtcNow.AddHours(-25), "message", "arjun", "Arjun Mehta", "<p>The date range and participant filters look good. We should remove system events before summarizing.</p>", "normal"),
        new("3", DateTimeOffset.UtcNow.AddHours(-24), "systemEventMessage", null, null, "Preeti Gupta added Alex", "normal"),
        new("4", DateTimeOffset.UtcNow.AddHours(-23), "message", "alex", "Alex Morgan", "<p>Agreed. I will validate the Graph permissions and OAuth consent today.</p>", "high"),
        new("5", DateTimeOffset.UtcNow.AddHours(-2), "message", "preeti", "Preeti Gupta", "<p>Decision: use a manual agent handoff for now. We can paste the cleaned transcript and render the returned summary here.</p>", "normal")];
}
