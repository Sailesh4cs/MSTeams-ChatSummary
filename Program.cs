using System.Security.Cryptography;
using System.Diagnostics;
using System.Text;
using System.Text.Json;
using Microsoft.AspNetCore.DataProtection;
using Microsoft.AspNetCore.Diagnostics;
using TeamsConversationSummary;

// Visual Studio can launch the compiled executable with bin\Debug\net9.0 as
// the current directory. Find the actual web root so index.html and its assets
// remain available in both that mode and `dotnet run`.
static string FindContentRoot()
{
    for (DirectoryInfo? directory = new(AppContext.BaseDirectory); directory is not null; directory = directory.Parent)
    {
        if (Directory.Exists(Path.Combine(directory.FullName, "wwwroot"))) return directory.FullName;
    }

    return Directory.GetCurrentDirectory();
}

var contentRoot = FindContentRoot();
var builder = WebApplication.CreateBuilder(new WebApplicationOptions
{
    Args = args,
    ContentRootPath = contentRoot,
    WebRootPath = Path.Combine(contentRoot, "wwwroot")
});
// Supports local secrets even when Visual Studio launches the compiled .exe
// with ASPNETCORE_ENVIRONMENT set to Production.
builder.Configuration.AddUserSecrets<Program>(optional: true);
builder.Services.AddHttpClient();
builder.Services.AddDataProtection();
builder.Services.AddProblemDetails();
builder.Services.AddSingleton<TeamsGraphService>();
builder.Services.AddSingleton<MeetingTranscriptService>();
var app = builder.Build();

app.UseExceptionHandler(errorApp => errorApp.Run(async context =>
{
    var failure = context.Features.Get<IExceptionHandlerFeature>()?.Error;
    var logger = context.RequestServices.GetRequiredService<ILogger<Program>>();
    var statusCode = failure switch
    {
        UnauthorizedAccessException => StatusCodes.Status401Unauthorized,
        KeyNotFoundException => StatusCodes.Status404NotFound,
        GraphApiException graphError => (int)graphError.StatusCode,
        _ => StatusCodes.Status500InternalServerError
    };

    logger.LogError(failure, "Unhandled request failure. TraceId: {TraceId}; Path: {Path}; StatusCode: {StatusCode}",
        context.TraceIdentifier, context.Request.Path, statusCode);
    await Results.Problem(
        statusCode: statusCode,
        title: statusCode == 500 ? "An unexpected error occurred." : "The request could not be completed.",
        detail: (failure as GraphApiException)?.UserMessage,
        extensions: new Dictionary<string, object?> { ["traceId"] = context.TraceIdentifier }).ExecuteAsync(context);
}));

app.Use(async (context, next) =>
{
    var logger = context.RequestServices.GetRequiredService<ILogger<Program>>();
    var started = Stopwatch.GetTimestamp();
    context.Response.Headers["X-Correlation-ID"] = context.TraceIdentifier;
    using (logger.BeginScope(new Dictionary<string, object?> { ["TraceId"] = context.TraceIdentifier }))
    {
        await next();
        logger.LogInformation("HTTP {Method} {Path} responded {StatusCode} in {ElapsedMs}ms",
            context.Request.Method, context.Request.Path, context.Response.StatusCode,
            Stopwatch.GetElapsedTime(started).TotalMilliseconds);
    }
});

app.UseDefaultFiles();
app.UseStaticFiles();

string? GetAccessToken(HttpContext context, IDataProtectionProvider protection)
{
    var protectedToken = context.Request.Cookies["graph_token"];
    if (string.IsNullOrWhiteSpace(protectedToken)) return null;
    try { return protection.CreateProtector("graph-token").Unprotect(protectedToken); }
    catch { return null; }
}

// The dashboard is private: opening it begins the Microsoft Entra sign-in flow.
app.Use(async (context, next) =>
{
    if ((context.Request.Path == "/" || context.Request.Path == "/index.html") &&
        string.IsNullOrWhiteSpace(context.Request.Cookies["graph_token"]))
    {
        context.Response.Redirect("/auth/login");
        return;
    }
    await next();
});

app.MapGet("/api/chats", async (string? cursor, TeamsGraphService graph, HttpContext context, IDataProtectionProvider protection, CancellationToken ct) =>
{
    var token = GetAccessToken(context, protection);
    if (string.IsNullOrWhiteSpace(token)) return Results.Unauthorized();
    ChatCursor? cursorState = null;
    if (!string.IsNullOrWhiteSpace(cursor))
    {
        try { cursorState = JsonSerializer.Deserialize<ChatCursor>(protection.CreateProtector("graph-chat-cursor").Unprotect(cursor)); }
        catch { return Results.BadRequest(new { error = "The chat page cursor is invalid or has expired." }); }
    }
    var page = await graph.GetGroupChatsPageAsync(token, cursorState, ct);
    var hasMore = !string.IsNullOrWhiteSpace(page.NextLink) || page.Pending.Count > 0;
    var nextCursor = hasMore ? protection.CreateProtector("graph-chat-cursor").Protect(JsonSerializer.Serialize(new ChatCursor(page.NextLink, page.Pending))) : null;
    context.Response.Headers["X-Page-Size"] = page.Chats.Count.ToString();
    context.Response.Headers["X-Has-More-Chats"] = (!string.IsNullOrWhiteSpace(nextCursor)).ToString();
    return Results.Ok(new { value = page.Chats, nextCursor });
});

app.MapGet("/api/chats/{id}/messages", async (string id, DateTimeOffset? from, DateTimeOffset? to, TeamsGraphService graph, HttpContext context, IDataProtectionProvider protection, CancellationToken ct) =>
{
    var token = GetAccessToken(context, protection);
    if (string.IsNullOrWhiteSpace(token)) return Results.Unauthorized();
    var end = to ?? DateTimeOffset.UtcNow;
    var start = from ?? end.AddDays(-30);
    return Results.Ok(await graph.GetConversationAsync(id, start, end, token, ct));
});

app.MapGet("/api/chats/{id}/transcripts", async (string id, MeetingTranscriptService transcripts, HttpContext context, IDataProtectionProvider protection, CancellationToken ct) =>
{
    var token = GetAccessToken(context, protection);
    if (string.IsNullOrWhiteSpace(token)) return Results.Unauthorized();
    return Results.Ok(await transcripts.ListAsync(id, token, ct));
});

// Transcript IDs are base64-like and may contain '/', so they are passed as a query value.
app.MapGet("/api/chats/{id}/transcript", async (string id, string transcriptId, MeetingTranscriptService transcripts, HttpContext context, IDataProtectionProvider protection, CancellationToken ct) =>
{
    var token = GetAccessToken(context, protection);
    if (string.IsNullOrWhiteSpace(token)) return Results.Unauthorized();
    if (string.IsNullOrWhiteSpace(transcriptId)) return Results.BadRequest(new { error = "Select a transcript." });
    return Results.Ok(await transcripts.GetAsync(id, transcriptId, token, ct));
});

app.MapPost("/api/summary", (SummaryPayload summary, HttpContext context) =>
{
    if (string.IsNullOrWhiteSpace(summary.Content)) return Results.BadRequest(new { error = "Paste the agent response first." });
    context.Response.Cookies.Append("latest_summary", Convert.ToBase64String(Encoding.UTF8.GetBytes(summary.Content)), new CookieOptions { HttpOnly = true, Secure = context.Request.IsHttps, SameSite = SameSiteMode.Lax, MaxAge = TimeSpan.FromDays(1) });
    return Results.Ok(new { saved = true });
});

app.MapGet("/api/summary", (HttpContext context) =>
{
    var value = context.Request.Cookies["latest_summary"];
    return string.IsNullOrWhiteSpace(value) ? Results.Ok(new { content = "" }) : Results.Ok(new { content = Encoding.UTF8.GetString(Convert.FromBase64String(value)) });
});

app.MapGet("/auth/login", (bool? transcripts, HttpContext context, IConfiguration config, IDataProtectionProvider protection) =>
{
    var clientId = config["AzureAd:ClientId"];
    if (string.IsNullOrWhiteSpace(clientId) || string.IsNullOrWhiteSpace(config["AzureAd:ClientSecret"]))
        return Results.Content("<h2>Microsoft Entra configuration is required</h2><p>Add the client ID and client secret to local user secrets, then restart the app.</p>", "text/html", statusCode: StatusCodes.Status503ServiceUnavailable);
    var state = Convert.ToHexString(RandomNumberGenerator.GetBytes(32));
    var protector = protection.CreateProtector("oauth-state");
    context.Response.Cookies.Append("oauth_state", protector.Protect(state), new CookieOptions { HttpOnly = true, Secure = context.Request.IsHttps, SameSite = SameSiteMode.Lax, MaxAge = TimeSpan.FromMinutes(10) });
    var tenant = config["AzureAd:TenantId"] ?? "common";
    var redirect = config["AzureAd:RedirectUri"] ?? $"{context.Request.Scheme}://{context.Request.Host}/auth/callback";
    // Transcript scopes need admin consent, so they are requested only on demand.
    // Ordinary chat sign-in keeps working in tenants that have not consented yet.
    var scopes = "openid profile offline_access User.Read Chat.Read Chat.ReadBasic";
    if (transcripts == true) scopes += " OnlineMeetings.Read OnlineMeetingTranscript.Read.All";
    var url = $"https://login.microsoftonline.com/{Uri.EscapeDataString(tenant)}/oauth2/v2.0/authorize?client_id={Uri.EscapeDataString(clientId)}&response_type=code&redirect_uri={Uri.EscapeDataString(redirect)}&response_mode=query&scope={Uri.EscapeDataString(scopes)}&state={state}";
    return Results.Redirect(url);
});

app.MapGet("/auth/callback", async (string? code, string? state, HttpContext context, IConfiguration config, IDataProtectionProvider protection, IHttpClientFactory factory, ILogger<Program> logger) =>
{
    try
    {
        var expected = protection.CreateProtector("oauth-state").Unprotect(context.Request.Cookies["oauth_state"] ?? "");
        if (string.IsNullOrWhiteSpace(code) || state != expected) return Results.Redirect("/?auth=failed");
        using var body = new FormUrlEncodedContent(new Dictionary<string, string> { ["client_id"] = config["AzureAd:ClientId"]!, ["client_secret"] = config["AzureAd:ClientSecret"]!, ["code"] = code, ["redirect_uri"] = config["AzureAd:RedirectUri"]!, ["grant_type"] = "authorization_code" });
        var tenant = config["AzureAd:TenantId"] ?? "common";
        var response = await factory.CreateClient().PostAsync($"https://login.microsoftonline.com/{tenant}/oauth2/v2.0/token", body);
        response.EnsureSuccessStatusCode();
        using var token = JsonDocument.Parse(await response.Content.ReadAsStringAsync());
        var accessToken = token.RootElement.GetProperty("access_token").GetString()!;
        var protectedToken = protection.CreateProtector("graph-token").Protect(accessToken);
        context.Response.Cookies.Append("graph_token", protectedToken, new CookieOptions { HttpOnly = true, Secure = context.Request.IsHttps, SameSite = SameSiteMode.Lax, MaxAge = TimeSpan.FromMinutes(55) });
        return Results.Redirect("/?auth=connected");
    }
    catch (Exception exception)
    {
        logger.LogError(exception, "Microsoft Entra callback failed. TraceId: {TraceId}", context.TraceIdentifier);
        return Results.Content($"<h2>Microsoft sign-in failed</h2><p>Verify the tenant, client ID, client secret, redirect URI, and Graph permissions in the app registration.</p><p>Support ID: {context.TraceIdentifier}</p>", "text/html", statusCode: StatusCodes.Status401Unauthorized);
    }
});

app.MapGet("/auth/logout", (HttpContext context) => { context.Response.Cookies.Delete("graph_token"); return Results.Redirect("/"); });
// Keep the dashboard reachable even when a development host requests a client-side route.
app.MapFallbackToFile("index.html");
app.Run();
