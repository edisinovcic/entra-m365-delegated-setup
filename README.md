# entra-m365-delegated-setup

One-command Azure CLI (`az`) script to create a hardened, **single-tenant, delegated-only** Microsoft Entra ID app registration for user-scoped Microsoft 365 **Mail, Calendar, and Teams** Graph v1.0 access.

## Security Properties
- **Single-tenant only** (`AzureADMyOrg`).
- **Zero Application (app-only) permissions** — strictly **Delegated** scopes acting only as the signed-in user (never tenant-wide access to other users' mailboxes or chats).
- **Zero client secrets** — Public Client with Auth Code + **PKCE** on loopback `http://127.0.0.1` (RFC 8252).
- **Single-user locked** — sets `appRoleAssignmentRequired = true` on the Enterprise Application and assigns **only** the specified `--user-upn`.
- **Dynamic scope lookup** — resolves Microsoft Graph delegated scope GUIDs directly from the tenant's Graph Service Principal (`00000003-0000-0000-c000-000000000000`), avoiding hardcoded UUIDs.
- **Idempotent** — safe to re-run if the app already exists.

## Delegated Scopes Requested
| Area | Delegated Scopes |
| :--- | :--- |
| Core | `openid`, `profile`, `offline_access`, `User.Read` |
| Mail | `Mail.ReadWrite`, `Mail.Send`, `MailboxSettings.ReadWrite` |
| Calendar | `Calendars.Read` |
| Teams Chats | `Chat.Read`, `ChatMessage.Send` |
| Teams Channels | `Team.ReadBasic.All`, `Channel.ReadBasic.All`, `ChannelMessage.Read.All`, `ChannelMessage.Send` |
| Optional (`--include-files`) | `Files.Read.All`, `Sites.Read.All` |

## Usage

Prerequisites: Azure CLI (`az`) + `jq`, signed in as an Entra tenant admin (`az login --allow-no-subscriptions`).

```bash
chmod +x setup-entra-m365-delegated-app.sh

# 1. Inspect planned configuration without making any changes:
./setup-entra-m365-delegated-app.sh --user-upn user@example.com --dry-run

# 2. Create the single-tenant app, lock it to the user, and grant admin consent:
./setup-entra-m365-delegated-app.sh --user-upn user@example.com --app-name "Communications Hub"
```

At completion, the script outputs only **two non-secret IDs**:
- `HUB_M365_CLIENT_ID`
- `HUB_M365_TENANT_ID`

Pass `--skip-consent` to print the browser admin-consent URL instead of running `az ad app permission admin-consent`.
