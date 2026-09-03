# Teams Conversation Summary

A .NET 9 dashboard for group-chat summaries. It uses Microsoft Entra OAuth to obtain delegated Microsoft Graph access, retrieves group chats, processes chat messages, and provides a deliberate manual handoff to an external agent.

## Run

```powershell
dotnet run
```

Open the HTTPS URL reported by ASP.NET Core. The app works with representative demo data until Entra credentials are configured.

## Microsoft Entra setup

1. Register a **Web** application in Microsoft Entra ID.
2. Add `https://localhost:7080/auth/callback` as a redirect URI (or update `AzureAd:RedirectUri`).
3. Add delegated Microsoft Graph permissions: `Chat.Read`, `Chat.ReadBasic`, and `User.Read`; grant tenant consent as required.
4. Set `AzureAd:TenantId`, `AzureAd:ClientId`, and `AzureAd:ClientSecret` with user secrets or environment variables. Do not commit a real secret.

The app requests `/me/chats` and `/chats/{chat-id}/messages`. Access to Teams chat messages is tenant-policy dependent; an administrator may need to consent to the permissions.

## Processing pipeline

`Microsoft Graph -> raw Teams JSON -> MessageProcessor -> normalize -> remove system/noise -> chronological sort -> copy to agent -> paste structured summary -> dashboard`

The external agent is deliberately not called from this application yet. This preserves the requested interim workflow and avoids placing an agent API credential in the Teams app.
