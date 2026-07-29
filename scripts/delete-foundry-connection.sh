#!/usr/bin/env bash
#
# delete-foundry-connection.sh
#
# Deletes a "stuck" Microsoft Foundry connection (e.g. a RemoteTool / custom
# connection) that cannot be removed via the Foundry portal, `azd ai`, or the
# data-plane REST API because the underlying secret in the Foundry-managed
# Key Vault has been deleted/corrupted ("the secrets in Key Vault have been
# deleted or corrupted by the customer").
#
# Strategy (in order):
#   1. Locate the connection at BOTH account and project scope.
#   2. Delete it via the ARM control plane (bypasses the broken secret read).
#   3. If that still fails with a corrupted-secret error, optionally overwrite
#      the connection with a valid dummy secret (--overwrite) and delete again.
#
# Foundry connections are Microsoft.CognitiveServices/accounts[/projects]/connections
# resources -- NOT Microsoft.Web/connections ("API Connections"), which is why
# they don't show up under API Connections in the portal.
#
# Requirements: az CLI (logged in), jq.
# Required RBAC on the account scope: "Azure AI Owner" (a.k.a. Foundry Owner),
# Contributor, or Owner.
#
set -euo pipefail

API_VERSION="2025-06-01"
MGMT="https://management.azure.com"

# ---------------------------------------------------------------------------
# Args
# ---------------------------------------------------------------------------
SUBSCRIPTION=""
RESOURCE_GROUP=""
ACCOUNT=""
PROJECT=""
CONNECTION=""
OVERWRITE="false"
YES="false"

usage() {
  cat <<EOF
Usage: $(basename "$0") -g <resource-group> -a <account> -c <connection> [options]

Required:
  -g, --resource-group   Resource group of the Foundry (AI Services) account.
  -a, --account          Foundry / Cognitive Services account name.
  -c, --connection       Connection name to delete.

Options:
  -s, --subscription     Subscription id or name (defaults to current az context).
  -p, --project          Foundry project name. If omitted, the script searches
                         account scope first, then every project it finds.
      --overwrite        If ARM delete fails with a corrupted-secret error,
                         overwrite the connection with a valid dummy secret and
                         retry the delete.
  -y, --yes              Do not prompt for confirmation before deleting.
  -h, --help             Show this help.

Examples:
  $(basename "$0") -g rg-ai -a myfoundry -c ups-remote-tool
  $(basename "$0") -g rg-ai -a myfoundry -p proj1 -c ups-remote-tool --overwrite -y
EOF
}

while [[ $# -gt 0 ]]; do
  case "$1" in
    -s|--subscription)   SUBSCRIPTION="$2"; shift 2 ;;
    -g|--resource-group) RESOURCE_GROUP="$2"; shift 2 ;;
    -a|--account)        ACCOUNT="$2"; shift 2 ;;
    -p|--project)        PROJECT="$2"; shift 2 ;;
    -c|--connection)     CONNECTION="$2"; shift 2 ;;
    --overwrite)         OVERWRITE="true"; shift ;;
    -y|--yes)            YES="true"; shift ;;
    -h|--help)           usage; exit 0 ;;
    *) echo "Unknown argument: $1" >&2; usage; exit 1 ;;
  esac
done

# ---------------------------------------------------------------------------
# Validation
# ---------------------------------------------------------------------------
command -v az >/dev/null 2>&1 || { echo "ERROR: az CLI not found." >&2; exit 1; }
command -v jq >/dev/null 2>&1 || { echo "ERROR: jq not found." >&2; exit 1; }

[[ -z "$RESOURCE_GROUP" ]] && { echo "ERROR: --resource-group is required." >&2; usage; exit 1; }
[[ -z "$ACCOUNT"        ]] && { echo "ERROR: --account is required." >&2; usage; exit 1; }
[[ -z "$CONNECTION"     ]] && { echo "ERROR: --connection is required." >&2; usage; exit 1; }

if [[ -z "$SUBSCRIPTION" ]]; then
  SUBSCRIPTION="$(az account show --query id -o tsv)"
  echo "Using current subscription: $SUBSCRIPTION"
fi

ACCOUNT_BASE="$MGMT/subscriptions/$SUBSCRIPTION/resourceGroups/$RESOURCE_GROUP/providers/Microsoft.CognitiveServices/accounts/$ACCOUNT"

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

# List connection names at a given base URL. Prints names one per line.
list_connections() {
  local base="$1"
  az rest --method get --url "${base}/connections?api-version=${API_VERSION}" 2>/dev/null \
    | jq -r '.value[]?.name' 2>/dev/null || true
}

# Return 0 if a connection named $CONNECTION exists at $base.
connection_exists() {
  local base="$1"
  list_connections "$base" | grep -Fxq "$CONNECTION"
}

# Attempt ARM delete. Prints server output; returns az exit code.
arm_delete() {
  local base="$1"
  local url="${base}/connections/${CONNECTION}?api-version=${API_VERSION}"
  echo "  DELETE $url"
  az rest --method delete --url "$url" 2>&1
}

# Overwrite the connection with a valid dummy custom-keys secret, preserving
# category/target from the existing definition where possible.
overwrite_connection() {
  local base="$1"
  local url="${base}/connections/${CONNECTION}?api-version=${API_VERSION}"

  echo "  Reading existing connection definition to preserve category/target..."
  local existing category target
  existing="$(az rest --method get --url "$url" 2>/dev/null || echo '{}')"
  category="$(echo "$existing" | jq -r '.properties.category // "CustomKeys"')"
  target="$(echo "$existing"   | jq -r '.properties.target   // "https://placeholder.invalid"')"

  echo "  Overwriting with valid dummy secret (category=$category, target=$target)..."
  local body
  body="$(jq -n --arg cat "$category" --arg tgt "$target" '{
    properties: {
      category: $cat,
      authType: "CustomKeys",
      target: $tgt,
      credentials: { keys: { placeholder: "placeholder-value" } },
      isSharedToAll: false
    }
  }')"

  az rest --method put --url "$url" \
    --headers "Content-Type=application/json" \
    --body "$body" >/dev/null
  echo "  Overwrite PUT succeeded."
}

# ---------------------------------------------------------------------------
# Resolve the scope where the connection lives
# ---------------------------------------------------------------------------
echo "=========================================================="
echo "Foundry account : $ACCOUNT (rg: $RESOURCE_GROUP)"
echo "Connection      : $CONNECTION"
echo "=========================================================="

TARGET_BASE=""
TARGET_SCOPE=""

if [[ -n "$PROJECT" ]]; then
  # Explicit project scope only.
  PROJECT_BASE="${ACCOUNT_BASE}/projects/${PROJECT}"
  echo "Checking project scope: $PROJECT ..."
  if connection_exists "$PROJECT_BASE"; then
    TARGET_BASE="$PROJECT_BASE"; TARGET_SCOPE="project:$PROJECT"
  fi
else
  # Account scope first.
  echo "Checking account scope ..."
  if connection_exists "$ACCOUNT_BASE"; then
    TARGET_BASE="$ACCOUNT_BASE"; TARGET_SCOPE="account"
  else
    # Search every project under the account.
    echo "Not at account scope. Enumerating projects ..."
    PROJECTS="$(az rest --method get \
      --url "${ACCOUNT_BASE}/projects?api-version=${API_VERSION}" 2>/dev/null \
      | jq -r '.value[]?.name' 2>/dev/null || true)"
    for prj in $PROJECTS; do
      PROJECT_BASE="${ACCOUNT_BASE}/projects/${prj}"
      echo "  Checking project: $prj ..."
      if connection_exists "$PROJECT_BASE"; then
        TARGET_BASE="$PROJECT_BASE"; TARGET_SCOPE="project:$prj"
        break
      fi
    done
  fi
fi

if [[ -z "$TARGET_BASE" ]]; then
  echo "ERROR: Connection '$CONNECTION' not found at account scope or any project scope." >&2
  echo "       Verify the name (case-sensitive) and that you have read access." >&2
  exit 2
fi

echo "Found connection at scope: $TARGET_SCOPE"

# ---------------------------------------------------------------------------
# Confirm
# ---------------------------------------------------------------------------
if [[ "$YES" != "true" ]]; then
  read -r -p "Delete connection '$CONNECTION' at $TARGET_SCOPE? [y/N] " ans
  case "$ans" in
    y|Y|yes|YES) ;;
    *) echo "Aborted."; exit 0 ;;
  esac
fi

# ---------------------------------------------------------------------------
# Step 1: ARM delete
# ---------------------------------------------------------------------------
echo "----------------------------------------------------------"
echo "Attempting ARM control-plane delete ..."
set +e
DEL_OUT="$(arm_delete "$TARGET_BASE")"
DEL_RC=$?
set -e
echo "$DEL_OUT"

if [[ $DEL_RC -eq 0 ]]; then
  if connection_exists "$TARGET_BASE"; then
    echo "WARNING: delete call returned success but connection still present. Re-checking ..."
  else
    echo "SUCCESS: Connection '$CONNECTION' deleted."
    exit 0
  fi
fi

# ---------------------------------------------------------------------------
# Diagnose failure
# ---------------------------------------------------------------------------
if echo "$DEL_OUT" | grep -qiE 'forbidden|authoriz|does not have permission|403'; then
  echo "----------------------------------------------------------" >&2
  echo "RBAC ERROR: The current principal lacks delete rights on the account." >&2
  echo "Grant 'Azure AI Owner' (Foundry Owner) and retry:" >&2
  echo "  az role assignment create --assignee <objectId> --role \"Azure AI Owner\" \\" >&2
  echo "    --scope \"/subscriptions/$SUBSCRIPTION/resourceGroups/$RESOURCE_GROUP/providers/Microsoft.CognitiveServices/accounts/$ACCOUNT\"" >&2
  exit 3
fi

CORRUPTED=false
if echo "$DEL_OUT" | grep -qiE 'secret|key ?vault|deleted or corrupted'; then
  CORRUPTED=true
fi

if [[ "$CORRUPTED" == "true" ]]; then
  echo "----------------------------------------------------------"
  echo "Detected corrupted/missing secret in the managed Key Vault."
  if [[ "$OVERWRITE" == "true" ]]; then
    echo "Attempting overwrite-then-delete recovery ..."
    overwrite_connection "$TARGET_BASE"
    echo "Retrying ARM delete after overwrite ..."
    set +e
    DEL_OUT2="$(arm_delete "$TARGET_BASE")"
    DEL_RC2=$?
    set -e
    echo "$DEL_OUT2"
    if [[ $DEL_RC2 -eq 0 ]] && ! connection_exists "$TARGET_BASE"; then
      echo "SUCCESS: Connection '$CONNECTION' deleted after overwrite."
      exit 0
    fi
    echo "ERROR: Overwrite-then-delete did not resolve it." >&2
    echo "       Open a Microsoft support ticket -- the managed Key Vault secret" >&2
    echo "       must be cleaned up server-side." >&2
    exit 4
  else
    echo "Re-run with --overwrite to attempt automatic recovery, e.g.:" >&2
    echo "  $(basename "$0") -g $RESOURCE_GROUP -a $ACCOUNT ${PROJECT:+-p $PROJECT }-c $CONNECTION --overwrite" >&2
    echo "If overwrite also fails, open a Microsoft support ticket." >&2
    exit 4
  fi
fi

echo "ERROR: Delete failed for an unrecognized reason (see output above)." >&2
exit 5
