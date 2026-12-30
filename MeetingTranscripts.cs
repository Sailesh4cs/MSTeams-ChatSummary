using System.Globalization;
using System.Net;
using System.Net.Http.Headers;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace TeamsConversationSummary;

public sealed record TranscriptInfo(string Id, DateTimeOffset? CreatedAt, DateTimeOffset? EndedAt);
public sealed record MeetingTranscriptList(string ChatId, string MeetingTitle, IReadOnlyList<TranscriptInfo> Transcripts);
public sealed record TranscriptUtterance(double StartSeconds, double EndSeconds, string Speaker, string Text);
public sealed record SpeakerStat(string Speaker, int Turns, int Words, double SpeakingSeconds, double SharePercent);
public sealed record MeetingTranscript(
    string ChatId,
    string TranscriptId,
    string MeetingTitle,
    bool SpeakerAttributed,
    double DurationSeconds,
    IReadOnlyList<TranscriptUtterance> Utterances,
    IReadOnlyList<SpeakerStat> Speakers);

public static class TranscriptParser
{
    public const string UnknownSpeaker = "Unknown speaker";
    private static readonly Regex Voice = new(@"<v\s+([^>]+)>", RegexOptions.Compiled);
    private static readonly Regex Tags = new("<[^>]+>", RegexOptions.Compiled);
    private static readonly Regex Whitespace = new(@"\s+", RegexOptions.Compiled);
    private static readonly Regex Words = new(@"[\p{L}\p{N}']+", RegexOptions.Compiled);

    // Teams emits WebVTT, splitting long turns into many short cues. Consecutive
    // cues from the same speaker are merged so the transcript reads as turns.
    public static IReadOnlyList<TranscriptUtterance> Parse(string? vtt)
    {
        var cues = new List<TranscriptUtterance>();
        var blocks = Regex.Split((vtt ?? string.Empty).Replace("\r\n", "\n"), @"\n\s*\n");
        foreach (var block in blocks)
        {
            var lines = block.Split('\n');
            var timing = Array.FindIndex(lines, l => l.Contains("-->"));
            if (timing < 0) continue;
            var parts = lines[timing].Split("-->", StringSplitOptions.TrimEntries);
            if (!TryParseTime(parts[0], out var start) || !TryParseTime(parts[1].Split(' ')[0], out var end)) continue;
            var raw = string.Join(" ", lines.Skip(timing + 1));
            var voice = Voice.Match(raw);
            var speaker = voice.Success ? WebUtility.HtmlDecode(voice.Groups[1].Value.Trim()) : UnknownSpeaker;
            var text = Whitespace.Replace(WebUtility.HtmlDecode(Tags.Replace(raw, " ")), " ").Trim();
            if (text.Length == 0) continue;

            if (cues.Count > 0 && cues[^1].Speaker == speaker)
                cues[^1] = cues[^1] with { EndSeconds = Math.Max(cues[^1].EndSeconds, end), Text = $"{cues[^1].Text} {text}" };
            else
                cues.Add(new TranscriptUtterance(start, end, speaker, text));
        }
        return cues;
    }

    public static IReadOnlyList<SpeakerStat> Analyze(IReadOnlyList<TranscriptUtterance> utterances)
    {
        var total = utterances.Sum(u => Math.Max(0, u.EndSeconds - u.StartSeconds));
        return utterances
            .GroupBy(u => u.Speaker)
            .Select(g =>
            {
                var seconds = g.Sum(u => Math.Max(0, u.EndSeconds - u.StartSeconds));
                return new SpeakerStat(g.Key, g.Count(), g.Sum(u => Words.Matches(u.Text).Count), Math.Round(seconds, 1), total > 0 ? Math.Round(seconds / total * 100, 1) : 0);
            })
            .OrderByDescending(s => s.SpeakingSeconds)
            .ToList();
    }

    private static bool TryParseTime(string value, out double seconds)
    {
        seconds = 0;
        // WebVTT allows both hh:mm:ss.fff and mm:ss.fff.
        var formats = new[] { @"h\:mm\:ss\.fff", @"hh\:mm\:ss\.fff", @"mm\:ss\.fff", @"h\:mm\:ss\.FFFFFFF", @"hh\:mm\:ss\.FFFFFFF" };
        if (!TimeSpan.TryParseExact(value.Trim(), formats, CultureInfo.InvariantCulture, out var time)) return false;
        seconds = time.TotalSeconds;
        return true;
    }
}

public sealed class MeetingTranscriptService(IHttpClientFactory factory, ILogger<MeetingTranscriptService> logger)
{
    private const string Graph = "https://graph.microsoft.com/v1.0";
    private const string UnattributedFormat = "application/vnd.microsoft.graph.transcript+text";

    public async Task<MeetingTranscriptList> ListAsync(string chatId, string? token, CancellationToken ct)
    {
        using var client = CreateClient(token);
        var (meetingId, title) = await ResolveMeetingAsync(client, chatId, ct);
        var transcripts = new List<TranscriptInfo>();
        string? next = $"{Graph}/me/onlineMeetings/{Uri.EscapeDataString(meetingId)}/transcripts";
        while (!string.IsNullOrWhiteSpace(next))
        {
            using var response = await client.GetAsync(next, ct);
            await EnsureSuccessAsync(response, "list meeting transcripts", ct);
            using var document = JsonDocument.Parse(await response.Content.ReadAsStringAsync(ct));
            foreach (var item in document.RootElement.GetProperty("value").EnumerateArray())
            {
                var id = GetString(item, "id");
                if (!string.IsNullOrWhiteSpace(id)) transcripts.Add(new TranscriptInfo(id, GetDate(item, "createdDateTime"), GetDate(item, "endDateTime")));
            }
            next = GetString(document.RootElement, "@odata.nextLink");
        }
        logger.LogInformation("Found {TranscriptCount} transcripts for the selected meeting chat.", transcripts.Count);
        return new MeetingTranscriptList(chatId, title, transcripts.OrderByDescending(t => t.CreatedAt).ToList());
    }

    public async Task<MeetingTranscript> GetAsync(string chatId, string transcriptId, string? token, CancellationToken ct)
    {
        using var client = CreateClient(token);
        var (meetingId, title) = await ResolveMeetingAsync(client, chatId, ct);
        var url = $"{Graph}/me/onlineMeetings/{Uri.EscapeDataString(meetingId)}/transcripts/{Uri.EscapeDataString(transcriptId)}/content";

        var attributed = true;
        var content = await TryGetContentAsync(client, url, "text/vtt", ct);
        if (content is null)
        {
            // The tenant disallows speaker attribution; the unattributed format is still permitted.
            attributed = false;
            content = await TryGetContentAsync(client, url, UnattributedFormat, ct)
                ?? throw new GraphApiException(HttpStatusCode.Forbidden, "Transcript content is not available for your account.");
        }

        var utterances = TranscriptParser.Parse(content);
        var duration = utterances.Count == 0 ? 0 : utterances.Max(u => u.EndSeconds) - utterances.Min(u => u.StartSeconds);
        return new MeetingTranscript(chatId, transcriptId, title, attributed, Math.Round(duration, 1), utterances, TranscriptParser.Analyze(utterances));
    }

    private HttpClient CreateClient(string? token)
    {
        if (string.IsNullOrWhiteSpace(token)) throw new UnauthorizedAccessException();
        var client = factory.CreateClient();
        client.DefaultRequestHeaders.Authorization = new("Bearer", token);
        return client;
    }

    // Returns null only when the tenant blocks speaker-attributed content.
    private async Task<string?> TryGetContentAsync(HttpClient client, string url, string format, CancellationToken ct)
    {
        using var request = new HttpRequestMessage(HttpMethod.Get, url);
        request.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue(format));
        using var response = await client.SendAsync(request, ct);
        if (response.IsSuccessStatusCode) return await response.Content.ReadAsStringAsync(ct);
        var code = await ReadErrorCodeAsync(response, ct);
        if (code == "SpeakerAttributionNotAllowed" && format != UnattributedFormat) return null;
        throw CreateException(response.StatusCode, code, "get transcript content");
    }

    private async Task<(string MeetingId, string Title)> ResolveMeetingAsync(HttpClient client, string chatId, CancellationToken ct)
    {
        using var chatResponse = await client.GetAsync($"{Graph}/chats/{Uri.EscapeDataString(chatId)}", ct);
        await EnsureSuccessAsync(chatResponse, "get meeting chat details", ct);
        using var chat = JsonDocument.Parse(await chatResponse.Content.ReadAsStringAsync(ct));
        if (GetString(chat.RootElement, "chatType") != "meeting")
            throw new GraphApiException(HttpStatusCode.BadRequest, "Spoken transcripts are only available for meeting chats.");
        var joinWebUrl = chat.RootElement.TryGetProperty("onlineMeetingInfo", out var info) ? GetString(info, "joinWebUrl") : null;
        if (string.IsNullOrWhiteSpace(joinWebUrl))
            throw new GraphApiException(HttpStatusCode.NotFound, "This meeting chat is not linked to an online meeting.");

        var filter = Uri.EscapeDataString($"JoinWebUrl eq '{joinWebUrl.Replace("'", "''")}'");
        using var meetingResponse = await client.GetAsync($"{Graph}/me/onlineMeetings?$filter={filter}", ct);
        await EnsureSuccessAsync(meetingResponse, "find online meeting", ct);
        using var meetings = JsonDocument.Parse(await meetingResponse.Content.ReadAsStringAsync(ct));
        var meeting = meetings.RootElement.GetProperty("value").EnumerateArray().FirstOrDefault();
        var meetingId = meeting.ValueKind == JsonValueKind.Object ? GetString(meeting, "id") : null;
        if (string.IsNullOrWhiteSpace(meetingId))
            throw new GraphApiException(HttpStatusCode.NotFound, "Microsoft Graph did not return this meeting for your account. Only the organizer and invited attendees can read its transcripts.");
        var title = GetString(meeting, "subject") ?? GetString(chat.RootElement, "topic") ?? "Teams meeting";
        return (meetingId, title);
    }

    private async Task EnsureSuccessAsync(HttpResponseMessage response, string operation, CancellationToken ct)
    {
        if (response.IsSuccessStatusCode) return;
        throw CreateException(response.StatusCode, await ReadErrorCodeAsync(response, ct), operation);
    }

    private GraphApiException CreateException(HttpStatusCode status, string? code, string operation)
    {
        // Only the Graph error code is logged; the body can contain user data.
        logger.LogWarning("Microsoft Graph {Operation} failed with HTTP status {StatusCode} and code {ErrorCode}", operation, (int)status, code ?? "none");
        var message = (status, code) switch
        {
            (HttpStatusCode.Forbidden, "GraphAccessToTranscriptsDisabled") => "Your tenant administrator has turned off Microsoft Graph access to meeting transcripts.",
            (HttpStatusCode.Forbidden, _) or (HttpStatusCode.Unauthorized, _) => "Transcript access was denied. Sign in with transcript access, and ask an administrator to consent to OnlineMeetings.Read and OnlineMeetingTranscript.Read.All if prompted.",
            (HttpStatusCode.NotFound, _) => "The meeting or transcript was not found. Transcription may not have been turned on, or the meeting may have expired.",
            _ => null
        };
        return new GraphApiException(status, message);
    }

    private static async Task<string?> ReadErrorCodeAsync(HttpResponseMessage response, CancellationToken ct)
    {
        try
        {
            using var document = JsonDocument.Parse(await response.Content.ReadAsStringAsync(ct));
            var error = document.RootElement.GetProperty("error");
            return error.TryGetProperty("innerError", out var inner) && GetString(inner, "code") is { } innerCode ? innerCode : GetString(error, "code");
        }
        catch (Exception exception) when (exception is JsonException or KeyNotFoundException or InvalidOperationException)
        {
            return null;
        }
    }

    private static string? GetString(JsonElement element, string name) =>
        element.ValueKind == JsonValueKind.Object && element.TryGetProperty(name, out var value) && value.ValueKind == JsonValueKind.String ? value.GetString() : null;

    private static DateTimeOffset? GetDate(JsonElement element, string name) =>
        element.TryGetProperty(name, out var value) && value.ValueKind == JsonValueKind.String && value.TryGetDateTimeOffset(out var date) ? date : null;
}
