#!/usr/bin/env bash
# setup-entra-m365-delegated-app.sh
#
# Creates a hardened, single-tenant, delegated-only Microsoft Entra ID app
# registration for user-scoped Microsoft 365 Mail, Calendar, and Teams Graph
# v1.0 access (Auth Code + PKCE, zero client secrets, zero Application/app-only
# permissions).
#
# Prerequisites:
#   - Azure CLI (`az`) logged in as a tenant admin (`az login --allow-no-subscriptions`)
#   - `jq` installed
#
# Usage:
#   ./setup-entra-m365-delegated-app.sh --user-upn user@example.com --dry-run
#   ./setup-entra-m365-delegated-app.sh --user-upn user@example.com
#   ./setup-entra-m365-delegated-app.sh --user-upn user@example.com --app-name "Communications Hub" --include-files

set -euo pipefail

GRAPH_APP_ID="00000003-0000-0000-c000-000000000000"
APP_NAME="Personal M365 Graph Client"
REDIRECT_URI="http://127.0.0.1"
USER_UPN=""
DRY_RUN=false
INCLUDE_FILES=false
SKIP_CONSENT=false

# Delegated scopes ONLY (zero Application / app-only permissions).
BASE_SCOPES=(
  "openid"
  "profile"
  "offline_access"
  "User.Read"
  "Mail.ReadWrite"
  "Mail.Send"
  "MailboxSettings.ReadWrite"
  "Calendars.Read"
  "Chat.Read"
  "ChatMessage.Send"
  "Team.ReadBasic.All"
  "Channel.ReadBasic.All"
  "ChannelMessage.Read.All"
  "ChannelMessage.Send"
)

OPTIONAL_FILE_SCOPES=(
  "Files.Read.All"
  "Sites.Read.All"
)

usage() {
  cat <<'USAGE'
Usage: setup-entra-m365-delegated-app.sh --user-upn <user@domain> [options]

Options:
  --user-upn <upn>     Required. User principal name to restrict app assignment to (e.g. user@example.com).
  --app-name <name>    Display name for the Entra ID app (default: "Personal M365 Graph Client").
  --include-files      Also add optional delegated Files.Read.All and Sites.Read.All scopes.
  --skip-consent       Register & configure the app without running `az ad app permission admin-consent`
                       (prints the 1-click admin consent URL instead).
  --dry-run            Print planned configuration and scopes without modifying Entra ID.
  -h, --help           Show this help message.
USAGE
}

while [[ $# -gt 0 ]]; do
  case "$1" in
    --user-upn)
      USER_UPN="${2:-}"
      shift 2
      ;;
    --app-name)
      APP_NAME="${2:-}"
      shift 2
      ;;
    --include-files)
      INCLUDE_FILES=true
      shift
      ;;
    --skip-consent)
      SKIP_CONSENT=true
      shift
      ;;
    --dry-run)
      DRY_RUN=true
      shift
      ;;
    -h|--help)
      usage
      exit 0
      ;;
    *)
      echo "Error: unknown argument: $1" >&2
      usage >&2
      exit 2
      ;;
  esac
done

if [[ -z "$USER_UPN" ]]; then
  echo "Error: --user-upn is required (e.g. --user-upn user@example.com)." >&2
  usage >&2
  exit 2
fi

SCOPES=("${BASE_SCOPES[@]}")
if [[ "$INCLUDE_FILES" == "true" ]]; then
  SCOPES+=("${OPTIONAL_FILE_SCOPES[@]}")
fi

echo "=== Planned Microsoft Entra ID App Registration ==="
echo "  App Name         : $APP_NAME"
echo "  Tenant Scope     : AzureADMyOrg (Single-tenant ONLY)"
echo "  Auth Flow        : Public Client + Auth Code PKCE (zero client secret)"
echo "  Redirect URI     : $REDIRECT_URI (Mobile & desktop / loopback)"
echo "  Assigned User    : $USER_UPN (appRoleAssignmentRequired = true)"
echo "  App-Only Perms   : NONE (Delegated ONLY)"
echo "  Delegated Scopes : ${SCOPES[*]}"
echo "  Admin Consent    : $( [[ "$SKIP_CONSENT" == "true" ]] && echo "URL only (--skip-consent)" || echo "Automatic via az CLI" )"
echo ""

if [[ "$DRY_RUN" == "true" ]]; then
  echo "[DRY-RUN] No changes were made to Microsoft Entra ID."
  exit 0
fi

for bin in az jq; do
  if ! command -v "$bin" >/dev/null 2>&1; then
    echo "Error: required dependency '$bin' not found in PATH." >&2
    exit 1
  fi
done

TENANT_ID="$(az account show --query tenantId -o tsv 2>/dev/null || true)"
if [[ -z "$TENANT_ID" ]]; then
  echo "Error: Azure CLI is not logged in. Run 'az login --allow-no-subscriptions' first." >&2
  exit 1
fi
echo "Connected to Entra tenant: $TENANT_ID"

# 1. Verify target user exists in this tenant before creating anything.
USER_OBJ_ID="$(az ad user show --id "$USER_UPN" --query id -o tsv 2>/dev/null || true)"
if [[ -z "$USER_OBJ_ID" ]]; then
  echo "Error: user '$USER_UPN' not found in tenant $TENANT_ID." >&2
  exit 1
fi

# 2. Resolve Microsoft Graph delegated scope IDs dynamically from the tenant's Graph SP.
echo "Resolving Microsoft Graph delegated scope IDs..."
GRAPH_SCOPES_JSON="$(az ad sp show --id "$GRAPH_APP_ID" --query "oauth2PermissionScopes[].{value:value,id:id}" -o json)"

RESOURCE_ACCESS_ITEMS=()
MISSING_SCOPES=()
for scope in "${SCOPES[@]}"; do
  sid="$(printf '%s' "$GRAPH_SCOPES_JSON" | jq -r --arg s "$scope" '.[] | select(.value == $s) | .id' | head -n 1)"
  if [[ -z "$sid" ]]; then
    MISSING_SCOPES+=("$scope")
  else
    RESOURCE_ACCESS_ITEMS+=("$(jq -nc --arg id "$sid" '{id:$id,type:"Scope"}')")
  fi
done

if [[ ${#MISSING_SCOPES[@]} -gt 0 ]]; then
  echo "Error: could not resolve Graph delegated scope(s): ${MISSING_SCOPES[*]}" >&2
  exit 1
fi

REQUIRED_RESOURCE_ACCESS="$(printf '%s\n' "${RESOURCE_ACCESS_ITEMS[@]}" | jq -s --arg app "$GRAPH_APP_ID" '[{resourceAppId:$app,resourceAccess:.}]')"

# 3. Create or reuse single-tenant app registration (idempotent by exact displayName).
EXISTING_APP_ID="$(az ad app list --display-name "$APP_NAME" --query "[?displayName=='$APP_NAME'].appId | [0]" -o tsv)"
if [[ -n "$EXISTING_APP_ID" ]]; then
  APP_ID="$EXISTING_APP_ID"
  echo "Reusing existing app registration: $APP_ID"
else
  echo "Creating single-tenant app registration '$APP_NAME'..."
  APP_ID="$(az ad app create \
    --display-name "$APP_NAME" \
    --sign-in-audience AzureADMyOrg \
    --enable-id-token-issuance false \
    --enable-access-token-issuance false \
    --is-fallback-public-client false \
    --public-client-redirect-uris "$REDIRECT_URI" \
    --query appId -o tsv)"
  echo "Created app registration: $APP_ID"
fi

APP_OBJ_ID="$(az ad app show --id "$APP_ID" --query id -o tsv)"

# 4. Enforce single-tenant, loopback PKCE redirect, and delegated-only scopes via Graph PATCH.
echo "Applying delegated-only permissions and PKCE settings..."
PATCH_PAYLOAD="$(jq -nc \
  --arg redirect "$REDIRECT_URI" \
  --argjson rra "$REQUIRED_RESOURCE_ACCESS" \
  '{
    signInAudience: "AzureADMyOrg",
    isFallbackPublicClient: false,
    publicClient: { redirectUris: [$redirect] },
    requiredResourceAccess: $rra
  }')"

az rest \
  --method PATCH \
  --uri "https://graph.microsoft.com/v1.0/applications/${APP_OBJ_ID}" \
  --headers "Content-Type=application/json" \
  --body "$PATCH_PAYLOAD" >/dev/null

# 5. Ensure Enterprise Application (Service Principal) exists & lock to assigned user only.
SP_OBJ_ID="$(az ad sp show --id "$APP_ID" --query id -o tsv 2>/dev/null || true)"
if [[ -z "$SP_OBJ_ID" ]]; then
  echo "Creating Enterprise Application (Service Principal)..."
  SP_OBJ_ID="$(az ad sp create --id "$APP_ID" --query id -o tsv)"
fi

echo "Hardening Enterprise Application (appRoleAssignmentRequired = true)..."
az rest \
  --method PATCH \
  --uri "https://graph.microsoft.com/v1.0/servicePrincipals/${SP_OBJ_ID}" \
  --headers "Content-Type=application/json" \
  --body '{"appRoleAssignmentRequired":true}' >/dev/null

# Assign ONLY the target user (default role 00000000-0000-0000-0000-000000000000).
EXISTING_ASSIGN="$(az rest --method GET \
  --uri "https://graph.microsoft.com/v1.0/servicePrincipals/${SP_OBJ_ID}/appRoleAssignedTo" \
  --query "value[?principalId=='${USER_OBJ_ID}'].id | [0]" -o tsv 2>/dev/null || true)"

if [[ -z "$EXISTING_ASSIGN" ]]; then
  echo "Assigning app exclusively to $USER_UPN..."
  ASSIGN_BODY="$(jq -nc --arg uid "$USER_OBJ_ID" --arg spid "$SP_OBJ_ID" \
    '{principalId:$uid,resourceId:$spid,appRoleId:"00000000-0000-0000-0000-000000000000"}')"
  az rest \
    --method POST \
    --uri "https://graph.microsoft.com/v1.0/servicePrincipals/${SP_OBJ_ID}/appRoleAssignedTo" \
    --headers "Content-Type=application/json" \
    --body "$ASSIGN_BODY" >/dev/null
else
  echo "User $USER_UPN is already assigned."
fi

# 6. Admin consent.
CONSENT_URL="https://login.microsoftonline.com/${TENANT_ID}/adminconsent?client_id=${APP_ID}"
if [[ "$SKIP_CONSENT" == "true" ]]; then
  echo ""
  echo "Skipping automatic admin consent (--skip-consent)."
  echo "Approve via browser: $CONSENT_URL"
else
  echo "Granting tenant admin consent for delegated scopes..."
  if ! az ad app permission admin-consent --id "$APP_ID"; then
    echo "Warning: CLI admin-consent did not complete; approve in browser instead:" >&2
    echo "  $CONSENT_URL" >&2
  fi
fi

echo ""
echo "=================================================================="
echo "DONE — Return these two non-secret IDs:"
echo ""
echo "  HUB_M365_CLIENT_ID=${APP_ID}"
echo "  HUB_M365_TENANT_ID=${TENANT_ID}"
echo ""
echo "Security summary:"
echo "  - Single-tenant only (AzureADMyOrg)"
echo "  - Zero client secrets (Public Client + PKCE loopback http://127.0.0.1)"
echo "  - Zero Application (app-only) permissions — strictly delegated as $USER_UPN"
echo "  - Enterprise App restricted to $USER_UPN only (appRoleAssignmentRequired=true)"
echo "=================================================================="
