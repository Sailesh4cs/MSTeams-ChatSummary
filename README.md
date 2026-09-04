# Teams Conversation Summary

A .NET 9 dashboard for group-chat summaries. It uses Microsoft Entra OAuth to obtain delegated Microsoft Graph access, retrieves group chats, processes chat messages, and provides a deliberate manual handoff to an external agent.

## Run

```powershell
dotnet run
```

Opening the dashboard starts Microsoft Entra sign-in. After sign-in, the cards contain only group chats available to that signed-in user; no demo data is used.

## Microsoft Entra setup

1. Register a **Web** application in Microsoft Entra ID.
2. Add `http://localhost:5000/auth/callback` as a **Web** redirect URI (or update `AzureAd:RedirectUri`). Do not register it as a Mobile and desktop application redirect.
3. Add delegated Microsoft Graph permissions: `Chat.Read`, `Chat.ReadBasic`, and `User.Read`; grant tenant consent as required.
4. Set `AzureAd:TenantId`, `AzureAd:ClientId`, and `AzureAd:ClientSecret` with local user secrets or environment variables. Do not commit a real secret or enter it in the web page.

For example, run these commands locally and replace the placeholder values without sharing them in chat:

```powershell
dotnet user-secrets set "AzureAd:TenantId" "YOUR_TENANT_ID"
dotnet user-secrets set "AzureAd:ClientId" "YOUR_CLIENT_ID"
dotnet user-secrets set "AzureAd:ClientSecret" "YOUR_CLIENT_SECRET"
```

The app requests `/me/chats` and `/chats/{chat-id}/messages`. Access to Teams chat messages is tenant-policy dependent; an administrator may need to consent to the permissions.

## Processing pipeline

`Microsoft Entra OAuth -> /me/chats (group chats only) -> raw Teams JSON -> MessageProcessor -> normalize -> remove system/noise -> chronological sort -> copy to agent -> paste structured summary -> dashboard`

The external agent is deliberately not called from this application yet. This preserves the requested interim workflow and avoids placing an agent API credential in the Teams app.

## Error handling and logs

Every request receives an `X-Correlation-ID` response header. Unhandled errors are written to the configured ASP.NET Core logs with this support ID and returned as safe Problem Details JSON; Graph response bodies, OAuth authorization codes, access tokens, and client secrets are never logged. Use the support ID to find the matching server log entry.
