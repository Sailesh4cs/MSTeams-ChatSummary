using System.Net;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace TeamsConversationSummary;

public sealed record ChatCard(string Id, string Title, int MemberCount, DateTimeOffset LastActivity, string Preview, string Accent);
public sealed record RawTeamsMessage(string Id, DateTimeOffset CreatedDateTime, string? MessageType, string? From, string? DisplayName, string? Content, string? Importance);
public sealed record NormalizedMessage(string Id, DateTimeOffset SentAt, string Sender, string Text, string Importance);
public sealed record ProcessedConversation(ChatCard Chat, IReadOnlyList<NormalizedMessage> Messages, int RemovedCount, DateTimeOffset From, DateTimeOffset To);
public sealed record SummaryPayload(string? ConversationId, string Content);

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

public sealed class TeamsGraphService(IHttpClientFactory factory, IConfiguration configuration)
{
    private readonly bool _demo = configuration.GetValue("Graph:UseDemoDataWhenDisconnected", true);

    public async Task<IReadOnlyList<ChatCard>> GetGroupChatsAsync(string? token, CancellationToken ct)
    {
        if (string.IsNullOrWhiteSpace(token)) return _demo ? Demo.Chats : [];
        using var client = factory.CreateClient();
        client.DefaultRequestHeaders.Authorization = new("Bearer", token);
        using var response = await client.GetAsync("https://graph.microsoft.com/v1.0/me/chats?$filter=chatType%20eq%20'group'&$top=50", ct);
        response.EnsureSuccessStatusCode();
        using var document = JsonDocument.Parse(await response.Content.ReadAsStringAsync(ct));
        return document.RootElement.GetProperty("value").EnumerateArray().Select((c, index) =>
        {
            var id = c.GetProperty("id").GetString()!;
            var title = c.TryGetProperty("topic", out var topic) && !string.IsNullOrWhiteSpace(topic.GetString()) ? topic.GetString()! : "Untitled group chat";
            var activity = c.TryGetProperty("lastUpdatedDateTime", out var last) && last.TryGetDateTimeOffset(out var parsed) ? parsed : DateTimeOffset.UtcNow;
            return new ChatCard(id, title, 3, activity, "Open to prepare a summary", Demo.Accents[index % Demo.Accents.Length]);
        }).OrderByDescending(c => c.LastActivity).ToList();
    }

    public async Task<ProcessedConversation> GetConversationAsync(string id, DateTimeOffset from, DateTimeOffset to, string? token, CancellationToken ct)
    {
        var chat = (await GetGroupChatsAsync(token, ct)).FirstOrDefault(c => c.Id == id) ?? throw new KeyNotFoundException("Chat not found.");
        if (string.IsNullOrWhiteSpace(token)) return new MessageProcessor().Process(chat, Demo.Messages, from, to);
        using var client = factory.CreateClient();
        client.DefaultRequestHeaders.Authorization = new("Bearer", token);
        var messages = new List<RawTeamsMessage>();
        var next = $"https://graph.microsoft.com/v1.0/chats/{Uri.EscapeDataString(id)}/messages?$top=50";
        // Graph returns newest-first and pages through @odata.nextLink. Stop once the
        // oldest retrieved page is outside the selected period.
        while (!string.IsNullOrWhiteSpace(next))
        {
            using var response = await client.GetAsync(next, ct);
            response.EnsureSuccessStatusCode();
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
