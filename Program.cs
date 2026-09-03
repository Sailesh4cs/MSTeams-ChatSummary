using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using Microsoft.AspNetCore.DataProtection;
using TeamsConversationSummary;

var builder = WebApplication.CreateBuilder(args);
builder.Services.AddHttpClient();
builder.Services.AddDataProtection();
builder.Services.AddSingleton<TeamsGraphService>();
var app = builder.Build();
app.UseHttpsRedirection();
app.UseDefaultFiles();
app.UseStaticFiles();

app.MapGet("/api/chats", async (TeamsGraphService graph, HttpContext context, CancellationToken ct) =>
    Results.Ok(await graph.GetGroupChatsAsync(context.Request.Cookies["graph_token"], ct)));

app.MapGet("/api/chats/{id}/messages", async (string id, DateTimeOffset? from, DateTimeOffset? to, TeamsGraphService graph, HttpContext context, CancellationToken ct) =>
{
    var end = to ?? DateTimeOffset.UtcNow;
    var start = from ?? end.AddDays(-30);
    return Results.Ok(await graph.GetConversationAsync(id, start, end, context.Request.Cookies["graph_token"], ct));
});

app.MapPost("/api/summary", (SummaryPayload summary, HttpContext context) =>
{
    if (string.IsNullOrWhiteSpace(summary.Content)) return Results.BadRequest(new { error = "Paste the agent response first." });
    context.Response.Cookies.Append("latest_summary", Convert.ToBase64String(Encoding.UTF8.GetBytes(summary.Content)), new CookieOptions { HttpOnly = true, Secure = true, SameSite = SameSiteMode.Lax, MaxAge = TimeSpan.FromDays(1) });
    return Results.Ok(new { saved = true });
});

app.MapGet("/api/summary", (HttpContext context) =>
{
    var value = context.Request.Cookies["latest_summary"];
    return string.IsNullOrWhiteSpace(value) ? Results.Ok(new { content = "" }) : Results.Ok(new { content = Encoding.UTF8.GetString(Convert.FromBase64String(value)) });
});

app.MapGet("/auth/login", (HttpContext context, IConfiguration config, IDataProtectionProvider protection) =>
{
    var clientId = config["AzureAd:ClientId"];
    if (string.IsNullOrWhiteSpace(clientId)) return Results.Redirect("/?auth=configure");
    var state = Convert.ToHexString(RandomNumberGenerator.GetBytes(32));
    var protector = protection.CreateProtector("oauth-state");
    context.Response.Cookies.Append("oauth_state", protector.Protect(state), new CookieOptions { HttpOnly = true, Secure = true, SameSite = SameSiteMode.Lax, MaxAge = TimeSpan.FromMinutes(10) });
    var tenant = config["AzureAd:TenantId"] ?? "common";
    var redirect = config["AzureAd:RedirectUri"] ?? $"{context.Request.Scheme}://{context.Request.Host}/auth/callback";
    var url = $"https://login.microsoftonline.com/{Uri.EscapeDataString(tenant)}/oauth2/v2.0/authorize?client_id={Uri.EscapeDataString(clientId)}&response_type=code&redirect_uri={Uri.EscapeDataString(redirect)}&response_mode=query&scope={Uri.EscapeDataString("openid profile offline_access User.Read Chat.Read Chat.ReadBasic")}&state={state}";
    return Results.Redirect(url);
});

app.MapGet("/auth/callback", async (string? code, string? state, HttpContext context, IConfiguration config, IDataProtectionProvider protection, IHttpClientFactory factory) =>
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
        context.Response.Cookies.Append("graph_token", token.RootElement.GetProperty("access_token").GetString()!, new CookieOptions { HttpOnly = true, Secure = true, SameSite = SameSiteMode.Lax, MaxAge = TimeSpan.FromMinutes(55) });
        return Results.Redirect("/?auth=connected");
    }
    catch { return Results.Redirect("/?auth=failed"); }
});

app.MapGet("/auth/logout", (HttpContext context) => { context.Response.Cookies.Delete("graph_token"); return Results.Redirect("/"); });
// Keep the dashboard reachable even when a development host requests a client-side route.
app.MapFallbackToFile("index.html");
app.Run();
