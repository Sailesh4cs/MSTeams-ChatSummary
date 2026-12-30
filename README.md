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

## Spoken meeting transcripts

For a **meeting chat**, the dashboard shows a **Spoken transcript** tab. It finds the meeting from the chat's `onlineMeetingInfo.joinWebUrl`, lists the meeting's transcripts, downloads the selected one as WebVTT, and shows:

- a speaker participation analysis: talk time, share of talk time, turns, and words per speaker
- a clean, timestamped transcript (consecutive lines by the same speaker are merged) that can be copied to the agent, like the chat transcript

Setup:

1. Add the delegated Microsoft Graph permissions `OnlineMeetings.Read` and `OnlineMeetingTranscript.Read.All` to the app registration, then **grant admin consent** (`OnlineMeetingTranscript.Read.All` always requires it).
2. In the dashboard, select **Sign in with transcript access**. This signs in with `/auth/login?transcripts=true`. The normal sign-in does not request these scopes, so chat summaries keep working before an administrator has consented.

Limitations:

- Only the meeting organizer and invited attendees can read a transcript, and only if transcription was started during the meeting. Expired meetings return no transcripts.
- A Teams administrator can turn off Graph access to transcripts (the app then shows an explanatory 403 error) or turn off speaker attribution (the app then retrieves the transcript without speaker names).
- Ad hoc calls and channel meetings are not covered: only meetings that have a meeting chat.

## Processing pipeline

`Microsoft Entra OAuth -> /me/chats (group chats only) -> raw Teams JSON -> MessageProcessor -> normalize -> remove system/noise -> chronological sort -> copy to agent -> paste structured summary -> dashboard`

The external agent is deliberately not called from this application yet. This preserves the requested interim workflow and avoids placing an agent API credential in the Teams app.

## Error handling and logs

Every request receives an `X-Correlation-ID` response header. Unhandled errors are written to the configured ASP.NET Core logs with this support ID and returned as safe Problem Details JSON; Graph response bodies, OAuth authorization codes, access tokens, and client secrets are never logged. Use the support ID to find the matching server log entry.
