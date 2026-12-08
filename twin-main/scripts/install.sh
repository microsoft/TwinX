#!/usr/bin/env bash
# Twin Local Agent Installer (macOS / Linux)
# Usage: curl -fsSL https://<your-relay>/install.sh | bash
#
# Installs the twin-main local agent into ~/.twin/twin-main-<version>/, writes a
# `twin` shim on PATH that runs it with data stored under ~/.twin/data, and
# installs the optional @github/copilot CLI.
#
# This is the IDENTITY-LESS code bundle. After install, finish onboarding by
# opening http://127.0.0.1:7321 and dropping your twin-bundle.zip.

set -euo pipefail

TWIN_HOME="$HOME/.twin"
BIN_DIR="$TWIN_HOME/bin"
DATA_DIR="$TWIN_HOME/data"

# --- tiny color helpers -------------------------------------------------------
if [ -t 1 ]; then
  C_CYAN=$'\033[36m'; C_GREEN=$'\033[32m'; C_YELLOW=$'\033[33m'; C_GRAY=$'\033[90m'; C_RESET=$'\033[0m'
else
  C_CYAN=''; C_GREEN=''; C_YELLOW=''; C_GRAY=''; C_RESET=''
fi
say()  { printf '  %s\n' "$*"; }
ok()   { printf '  %s%s%s\n' "$C_GREEN" "$*" "$C_RESET"; }
warn() { printf '  %s%s%s\n' "$C_YELLOW" "$*" "$C_RESET"; }
die()  { printf '\n  %sError:%s %s\n' $'\033[31m' "$C_RESET" "$*" >&2; exit 1; }

# --- Relay origin (injected by Twin Relay at serve time; override via TWIN_RELAY) ---
resolve_twin_relay_url() {
  local default_url="${1:-__TWIN_RELAY_URL__}"
  local raw="${TWIN_RELAY:-}"
  raw="${raw#"${raw%%[![:space:]]*}"}"
  raw="${raw%"${raw##*[![:space:]]}"}"
  if [ -n "$raw" ]; then
    raw="${raw%/}"
  elif [[ "$default_url" =~ ^https?:// ]]; then
    raw="${default_url%/}"
  else
    printf "TWIN_RELAY is required when running install.sh directly. Export TWIN_RELAY='https://<your-relay>' or run the installer served by your Twin Relay.\n" >&2
    return 1
  fi
  local re='^https?://[][A-Za-z0-9._~:/-]+$'
  if [[ "$raw" == *$'\n'* || "$raw" == *$'\r'* || ! "$raw" =~ $re ]]; then
    printf 'Invalid TWIN_RELAY URL: %s. Use an http(s):// relay base URL.\n' "$raw" >&2
    return 1
  fi
  printf '%s' "$raw"
}

RELAY_URL="$(resolve_twin_relay_url)" || exit 1

printf '\n  %sTwin Local Agent Installer%s\n' "$C_CYAN" "$C_RESET"
say "Relay: $RELAY_URL"
printf '\n'

# --- Node 24 floor; Node 26 LTS is the default --------------------------------
node_major_version() {
  local ver="$1"
  printf '%s' "$ver" | sed -E 's/^v([0-9]+).*/\1/'
}

ensure_node() {
  local node_ver="" node_major=0 os_name=""
  os_name="$(uname -s 2>/dev/null || true)"
  if command -v node >/dev/null 2>&1; then
    node_ver="$(node --version 2>/dev/null || true)"
    node_major="$(node_major_version "$node_ver")"
    case "$node_major" in ''|*[!0-9]*) node_major=0 ;; esac
  fi

  if [ "$node_major" -lt 24 ]; then
    if [ -n "$node_ver" ]; then
      warn "Node $node_ver found, but Node.js 24+ is required (Node 26 LTS recommended)."
    fi
    if [ "${TWIN_AUTOMATIC:-}" != 1 ] && [ "$os_name" = "Darwin" ] && command -v brew >/dev/null 2>&1; then
      local brew_ok=0
      if brew list --formula node >/dev/null 2>&1; then
        say "Upgrading Node.js via Homebrew..."
        brew upgrade node && brew_ok=1
      else
        say "Installing Node.js via Homebrew..."
        brew install node && brew_ok=1
      fi
      if [ "$brew_ok" = 1 ]; then
        brew link --overwrite node >/dev/null 2>&1 || true
        local brew_prefix=""
        brew_prefix="$(brew --prefix 2>/dev/null || true)"
        if [ -n "$brew_prefix" ] && [ -d "$brew_prefix/bin" ]; then
          export PATH="$brew_prefix/bin:$PATH"
        fi
        hash -r 2>/dev/null || true
        if command -v node >/dev/null 2>&1; then
          node_ver="$(node --version 2>/dev/null || true)"
          node_major="$(node_major_version "$node_ver")"
          case "$node_major" in ''|*[!0-9]*) node_major=0 ;; esac
        fi
      else
        warn "Homebrew Node.js installation failed."
      fi
    fi
  fi

  if [ "$node_major" -lt 24 ]; then
    local hint="https://nodejs.org"
    if [ "$os_name" = "Darwin" ]; then
      hint="run 'brew install node' or download from https://nodejs.org"
    fi
    if [ -n "$node_ver" ]; then
      die "Node.js 24+ required (found $node_ver). Node 26 LTS is recommended: $hint"
    else
      die "Node.js not found. Install an approved Node.js 26 LTS build: $hint"
    fi
  fi

  NODE_VER="$node_ver"
  NODE_MAJOR="$node_major"
  if [ "$NODE_MAJOR" -eq 24 ] || [ "$NODE_MAJOR" -eq 26 ]; then
    ok "Node $NODE_VER OK"
  else
    warn "Node $NODE_VER found; Node 26 LTS is recommended. Native compatibility will be checked after install."
  fi
}

ensure_node

# --- npm registry (scoped to Twin installation commands only) ----------------
resolve_twin_npm_registry() {
  local raw="${TWIN_NPM_REGISTRY:-}"
  raw="${raw#"${raw%%[![:space:]]*}"}"
  raw="${raw%"${raw##*[![:space:]]}"}"
  [ -z "$raw" ] && return 0
  case "$raw" in
    http://*|https://*) ;;
    *) printf 'Invalid TWIN_NPM_REGISTRY URL: %s\n' "$raw" >&2; return 1 ;;
  esac
  case "$raw" in
    *@*|*\?*|*#*) printf 'Invalid TWIN_NPM_REGISTRY URL: %s\n' "$raw" >&2; return 1 ;;
  esac
  if ! printf '%s' "$raw" | grep -Eq '^https?://[A-Za-z0-9[][][A-Za-z0-9._~:/-]*$'; then
    printf 'Invalid TWIN_NPM_REGISTRY URL: %s\n' "$raw" >&2
    return 1
  fi
  printf '%s' "$raw"
}

with_twin_npm_registry() (
  registry="$(resolve_twin_npm_registry)" || exit $?
  if [ -n "$registry" ]; then
    export npm_config_registry="$registry"
  fi
  "$@"
)

# --- ZIP extraction dependency -----------------------------------------------
ensure_unzip() {
  command -v unzip >/dev/null 2>&1 && return 0
  command -v apt-get >/dev/null 2>&1 || die "unzip not found. Install unzip with your system package manager and rerun the installer."
  local elevate=()
  if [ "$EUID" -ne 0 ]; then
    command -v sudo >/dev/null 2>&1 || die "Installing unzip requires sudo. Ask an administrator to install unzip, then rerun the installer."
    elevate=(sudo)
  fi
  say "Installing required unzip package..."
  ${elevate[@]+"${elevate[@]}"} apt-get update || die "Could not refresh package lists. Install unzip manually and rerun the installer."
  ${elevate[@]+"${elevate[@]}"} apt-get install -y unzip || die "Could not install unzip. Install it manually and rerun the installer."
  command -v unzip >/dev/null 2>&1 || die "unzip is still unavailable after installation."
}

# --- Resolve the exact or published version -----------------------------------
fetch_version_metadata() {
  local relay_url="$1"
  local url="$relay_url/agent/version.json"
  local body http_code
  if body="$(curl -fsSL "$url")"; then
    printf '%s' "$body"
    return 0
  fi
  http_code="$(curl -sSL -o /dev/null -w '%{http_code}' "$url" 2>/dev/null || true)"
  if [ "$http_code" = "404" ]; then
    printf '\n' >&2
    die "No staged Twin client bundle is published at $url (HTTP 404). This Relay does not currently host prebuilt client packages — either ask the Relay administrator to stage and promote a twin-main bundle, or install twin-main from source."
  fi
  printf '\n' >&2
  die "could not fetch $url${http_code:+ (HTTP $http_code)}"
}

FORCE_VALUE="${TWIN_FORCE:-}"
SEMVER='^(0|[1-9][0-9]*)\.(0|[1-9][0-9]*)\.(0|[1-9][0-9]*)(-[0-9A-Za-z]+([.-][0-9A-Za-z]+)*)?$'
if [[ "$FORCE_VALUE" =~ $SEMVER ]]; then
  VERSION="$FORCE_VALUE"
  ZIP_NAME="twin-main-$VERSION.zip"
  EXPECTED_HASH=''
  say "Installing exact version v$VERSION (published version unchanged)"
  warn "Direct-version install: no published SHA256 is available for this bundle."
else
  if [[ "$FORCE_VALUE" != '1' && "$FORCE_VALUE" =~ ^[vV]?[0-9] ]]; then
    die "Invalid TWIN_FORCE value. Use an exact version or 1/true for the published version."
  fi
  printf '  Checking latest version...'
  META_JSON="$(fetch_version_metadata "$RELAY_URL")" || exit 1
read -r VERSION ZIP_NAME EXPECTED_HASH <<EOF
$(printf '%s' "$META_JSON" | node -e 'let s="";process.stdin.on("data",d=>s+=d).on("end",()=>{const m=JSON.parse(s);process.stdout.write([m.version||"",m.bundle||"",m.sha256||""].join(" "))})')
EOF
  if [ -z "$VERSION" ] || [ -z "$ZIP_NAME" ]; then
    printf '\n'; die "version.json is missing version/bundle fields"
  fi
  printf ' %sv%s%s\n' "$C_GREEN" "$VERSION" "$C_RESET"
fi

# --- Version-isolated install dir ---------------------------------------------
INSTALL_DIR="$TWIN_HOME/twin-main-$VERSION"
FRESH_INSTALL=0
if [ "${TWIN_AUTOMATIC:-}" = 1 ] && [ -n "${TWIN_INSTALL_DIR:-}" ]; then
  INSTALL_DIR="$(node -p 'require("path").resolve(process.env.TWIN_INSTALL_DIR)')"
  [ "$(dirname "$INSTALL_DIR")" = "$TWIN_HOME" ] || die "Invalid automatic staging parent"
  case "$(basename "$INSTALL_DIR")" in .auto-update-*) ;; *) die "Invalid automatic staging directory" ;; esac
fi
EXPECTED_HASH="${TWIN_EXPECTED_SHA256:-$EXPECTED_HASH}"
if [ -n "$EXPECTED_HASH" ] && ! printf '%s' "$EXPECTED_HASH" | grep -Eq '^[0-9a-fA-F]{64}$'; then
  die "Invalid expected SHA256"
fi
if [ -f "$INSTALL_DIR/package.json" ] && [ -z "${TWIN_FORCE:-}" ]; then
  ok "Already up to date (v$VERSION)"
else
  [ -n "${TWIN_FORCE:-}" ] && say "Force reinstalling v$VERSION"

  # --- Download + verify sha256 -----------------------------------------------
  printf '[twin-update] downloading\n'
  DL_DIR="$(mktemp -d -t twin-main-dl.XXXXXX)"
  TMP_ZIP="$DL_DIR/$ZIP_NAME"
  printf '  Downloading %s...' "$ZIP_NAME"
  curl -fsSL "$RELAY_URL/agent/$ZIP_NAME" -o "$TMP_ZIP" || { rm -rf "$DL_DIR"; die "download failed"; }
  SIZE_MB="$(node -e 'console.log((require("fs").statSync(process.argv[1]).size/1048576).toFixed(1))' "$TMP_ZIP")"
  printf ' %s%sMB%s\n' "$C_GREEN" "$SIZE_MB" "$C_RESET"

  if [ -n "$EXPECTED_HASH" ]; then
    printf '[twin-update] verifying\n'
    if command -v shasum >/dev/null 2>&1; then
      ACTUAL_HASH="$(shasum -a 256 "$TMP_ZIP" | awk '{print $1}')"
    else
      ACTUAL_HASH="$(sha256sum "$TMP_ZIP" | awk '{print $1}')"
    fi
    if [ "$(printf '%s' "$ACTUAL_HASH" | tr 'A-Z' 'a-z')" != "$(printf '%s' "$EXPECTED_HASH" | tr 'A-Z' 'a-z')" ]; then
      rm -rf "$DL_DIR"
      die "sha256 mismatch (expected $EXPECTED_HASH, got $ACTUAL_HASH). Aborting."
    fi
    ok "sha256 verified"
  fi

  # --- Extract to temp, then overlay into INSTALL_DIR -------------------------
  printf '[twin-update] installing\n'
  printf '  Installing to %s...' "$INSTALL_DIR"
  TMP_EXTRACT="$(mktemp -d -t twin-main-extract.XXXXXX)"
  if command -v tar >/dev/null 2>&1 && tar -tf "$TMP_ZIP" >/dev/null 2>&1; then
    tar -xf "$TMP_ZIP" -C "$TMP_EXTRACT"
  else
    ensure_unzip
    unzip -q "$TMP_ZIP" -d "$TMP_EXTRACT"
  fi
  rm -rf "$DL_DIR"

  # Replace cleanly: drop the old version dir, then move the fresh tree in.
  rm -rf "$INSTALL_DIR"
  mkdir -p "$(dirname "$INSTALL_DIR")"
  mv "$TMP_EXTRACT" "$INSTALL_DIR"
  FRESH_INSTALL=1
  printf ' %sdone%s\n' "$C_GREEN" "$C_RESET"

fi

# --- Ensure better-sqlite3 matches THIS Node and platform ----------------------
printf '[twin-update] preparing\n'
if [ "$FRESH_INSTALL" = 1 ]; then
  # The shared ZIP is built on Windows. Recreate Unix executables and install
  # this platform's SQLite binding before attempting to load the native module.
  say "Preparing native SQLite for $NODE_VER on $(uname -s)-$(uname -m)..."
  if ! ( cd "$INSTALL_DIR" && with_twin_npm_registry npm rebuild prebuild-install better-sqlite3 ); then
    die "Native SQLite installation failed. See npm output above; a missing prebuilt may need Xcode CLT / build-essential."
  fi
fi
# Outside the download branch: an unchanged version can break after a Node upgrade.
if [ -f "$INSTALL_DIR/dist/native-sqlite.js" ]; then
  with_twin_npm_registry node "$INSTALL_DIR/dist/native-sqlite.js" || die "Native SQLite repair failed; installation was not completed."
else
  # Older bundles do not contain the shared repair entrypoint.
  probe_sqlite() (
    cd "$INSTALL_DIR"
    node --input-type=commonjs -e 'const db = new (require("better-sqlite3"))(":memory:"); db.close();'
  )
  if ! probe_sqlite >/dev/null 2>&1; then
    say "Rebuilding better-sqlite3 for $NODE_VER on $(uname -s)-$(uname -m)..."
    if ! ( cd "$INSTALL_DIR" && with_twin_npm_registry npm rebuild better-sqlite3 ); then
      die "SQLite rebuild failed. See npm output above; a missing prebuilt may need Xcode CLT / build-essential."
    fi
    probe_sqlite || die "SQLite still cannot load after rebuild; installation was not completed."
    ok "Native SQLite repair verified"
  fi
fi

# --- Install optional @github/copilot CLI (excluded from bundle) --------------
# Runs after the Node-24 gate has passed. Non-fatal: getOrCreateCopilotClient()
# retries on first session use if this is skipped.
COPILOT_CLI_READY=0
printf '  Installing optional @github/copilot CLI (~265 MB, one-time)...'
if with_twin_npm_registry node "$INSTALL_DIR/dist/index.js" install-cli >/dev/null 2>&1; then
  printf ' %sdone%s\n' "$C_GREEN" "$C_RESET"
  COPILOT_CLI_READY=1
else
  printf ' %swill install on first use%s\n' "$C_YELLOW" "$C_RESET"
fi

# --- Copilot CLI sign-in ------------------------------------------------------
ensure_copilot_login() {
  local install_dir="$1"
  local status=""
  if status="$(node "$install_dir/dist/index.js" login --check 2>&1)"; then
    ok "Copilot CLI (${status:-authenticated})"
    return 0
  fi
  case "$status" in
    *"unknown command"*login*)
      return 2
      ;;
  esac
  if [ -t 0 ]; then
    warn "Copilot CLI is not signed in. Running copilot login..."
    if node "$install_dir/dist/index.js" login; then
      if status="$(node "$install_dir/dist/index.js" login --check 2>/dev/null)"; then
        ok "Copilot CLI (${status:-authenticated})"
        return 0
      fi
    fi
  elif ( exec 3<>/dev/tty ) 2>/dev/null; then
    warn "Copilot CLI is not signed in. Running copilot login..."
    if node "$install_dir/dist/index.js" login </dev/tty >/dev/tty 2>&1; then
      if status="$(node "$install_dir/dist/index.js" login --check 2>/dev/null)"; then
        ok "Copilot CLI (${status:-authenticated})"
        return 0
      fi
    fi
  fi
  warn "Copilot CLI sign-in not completed. Run: twin login (or send /login in your Owner 1:1 chat) for GitHub Copilot CLI; 'az login' / 'twin auth login' is separate (Azure Relay only)."
  return 1
}

COPILOT_AUTH_OK=0
COPILOT_LOGIN_UNSUPPORTED=0
COPILOT_SIGNIN_CMD="copilot login"
if [ "${TWIN_AUTOMATIC:-}" != 1 ] && [ "$COPILOT_CLI_READY" = 1 ]; then
  if ensure_copilot_login "$INSTALL_DIR"; then
    COPILOT_AUTH_OK=1
  else
    rc=$?
    if [ "$rc" -eq 2 ]; then
      COPILOT_LOGIN_UNSUPPORTED=1
      bundled_cli="$(node --input-type=module -e 'import { pathToFileURL } from "node:url"; const { resolveCopilotCliPath } = await import(pathToFileURL(process.argv[1]).href); console.log(resolveCopilotCliPath(process.argv[2]));' "$INSTALL_DIR/dist/agent/sdk-manager.js" "$INSTALL_DIR" 2>/dev/null || true)"
      if [ -n "$bundled_cli" ]; then
        COPILOT_SIGNIN_CMD="\"$bundled_cli\" login"
      fi
      warn "Copilot CLI sign-in skipped: Twin v${VERSION:-unknown} does not support 'twin login' (added in v0.8.40). Run: $COPILOT_SIGNIN_CMD (or 'gh auth login --web' for github.com). Note: 'az login' / 'twin auth login' only authenticates Azure Relay."
    fi
  fi
fi

# --- Azure CLI + az login (needed for Twin relay auth) ------------------------
ensure_azure_cli() {
  local os_name="" az_user=""
  os_name="$(uname -s 2>/dev/null || true)"

  if ! command -v az >/dev/null 2>&1; then
    if [ "$os_name" = "Darwin" ] && command -v brew >/dev/null 2>&1; then
      say "Azure CLI not found. Installing via Homebrew..."
      if brew install azure-cli; then
        hash -r 2>/dev/null || true
      else
        warn "Azure CLI installation failed."
      fi
    fi
  fi

  if command -v az >/dev/null 2>&1; then
    az_user="$(az account show --query 'user.name' -o tsv 2>/dev/null || true)"
    if [[ "$az_user" == *@* ]]; then
      ok "az login: $az_user"
      return 0
    fi
    if [ -t 0 ]; then
      warn "Azure CLI found but not logged in. Running az login..."
      say "(A browser window will open - sign in with your Microsoft account)"
      if az login; then
        az_user="$(az account show --query 'user.name' -o tsv 2>/dev/null || true)"
        if [[ "$az_user" == *@* ]]; then
          ok "az login: $az_user"
          return 0
        fi
      fi
    elif ( exec 3<>/dev/tty ) 2>/dev/null; then
      warn "Azure CLI found but not logged in. Running az login..."
      say "(A browser window will open - sign in with your Microsoft account)"
      if az login </dev/tty >/dev/tty 2>&1; then
        az_user="$(az account show --query 'user.name' -o tsv 2>/dev/null || true)"
        if [[ "$az_user" == *@* ]]; then
          ok "az login: $az_user"
          return 0
        fi
      fi
    fi
    warn "az login not completed. Twin requires 'az login' to connect to the relay."
    return 1
  fi

  if [ "$os_name" = "Darwin" ]; then
    warn "Azure CLI not found. Install it with 'brew install azure-cli' then run: az login"
  else
    warn "Azure CLI not found. Install it from https://aka.ms/installazurecli then run: az login"
  fi
  return 1
}

AZ_AUTH_OK=0
if [ "${TWIN_AUTOMATIC:-}" != 1 ]; then
  if ensure_azure_cli; then
    AZ_AUTH_OK=1
  fi
fi

# --- Shim on PATH -------------------------------------------------------------
if [ -n "$EXPECTED_HASH" ]; then
  printf '%s' "$EXPECTED_HASH" > "$INSTALL_DIR/.bundle-sha256"
  node -p 'process.versions.modules' > "$INSTALL_DIR/.bundle-node-abi"
fi
if [ "${TWIN_AUTOMATIC:-}" != 1 ]; then
# Runs `twin start` with the per-bot data ROOT in the user folder. TWIN_DATA_ROOT
# keeps data stable across version bumps; the versioned code dir is replaced on
# update. Each bot lives in <root>/<botAppId>; `twin start` auto-selects the one
# bot, prompts when several exist, or onboards when the root is empty.
mkdir -p "$BIN_DIR" "$DATA_DIR"
SHIM="$BIN_DIR/twin"
cat > "$SHIM" <<EOF
#!/usr/bin/env bash
export TWIN_DATA_ROOT="$DATA_DIR"
exec node "$INSTALL_DIR/dist/index.js" "\$@"
EOF
chmod +x "$SHIM"

# $SHELL is the login shell, not necessarily the shell running curl | bash.
PROFILE_SHELL="$(ps -p "$PPID" -o comm= 2>/dev/null)" || PROFILE_SHELL=""
PROFILE_SHELL="${PROFILE_SHELL##*/}"
PROFILE_SHELL="${PROFILE_SHELL#-}"
case "$PROFILE_SHELL" in
  bash|zsh|sh|dash|ksh) ;;
  *)
    PROFILE_SHELL="${SHELL:-sh}"
    PROFILE_SHELL="${PROFILE_SHELL##*/}"
    warn "Could not identify the invoking shell; using ${SHELL:-sh} for PATH setup."
    ;;
esac
PROFILE=""
LINE="export PATH=\"\$PATH:$BIN_DIR\""
case "$PROFILE_SHELL" in
  zsh) PROFILE="${ZDOTDIR:-$HOME}/.zshrc" ;;
  bash) [ -f "$HOME/.bash_profile" ] && PROFILE="$HOME/.bash_profile" || PROFILE="$HOME/.bashrc" ;;
  sh|dash|ksh|'') PROFILE="$HOME/.profile" ;;
  *) warn "Shell $PROFILE_SHELL is not configured automatically. Add $BIN_DIR to its PATH." ;;
esac
if [ -n "$PROFILE" ] && ! grep -qsFx "$LINE" "$PROFILE"; then
  mkdir -p "$(dirname "$PROFILE")"
  printf '\n# Added by Twin installer\n%s\n' "$LINE" >> "$PROFILE"
  warn "Added to PATH in $PROFILE (open a new terminal or: source \"$PROFILE\")"
fi

# --- Garbage-collect old version dirs -----------------------------------------
# Keep the current version + the previous one (override with $TWIN_KEEP).
KEEP="${TWIN_KEEP:-2}"
case "$KEEP" in ''|*[!0-9]*) KEEP=2 ;; esac
[ "$KEEP" -lt 1 ] && KEEP=2
# Sort version dirs newest-first, skip the first $KEEP, never remove the current.
# `|| true` keeps `set -e`/pipefail from aborting when there's nothing to prune.
{ ls -1d "$TWIN_HOME"/twin-main-* 2>/dev/null \
  | sed -E 's@.*/twin-main-@@' \
  | sort -t. -k1,1nr -k2,2nr -k3,3nr \
  | tail -n +"$((KEEP + 1))" \
  | while IFS= read -r v; do
      [ "$v" = "$VERSION" ] && continue
      rm -rf "$TWIN_HOME/twin-main-$v" && say "${C_GRAY}Removed old twin-main-$v${C_RESET}"
    done; } || true
fi

printf '\n'
ok "Installed twin-main v$VERSION"
printf '\n'
say "Next steps:"
if [ "$COPILOT_AUTH_OK" != 1 ] && [ "${TWIN_AUTOMATIC:-}" != 1 ]; then
  if [ "$COPILOT_LOGIN_UNSUPPORTED" = 1 ]; then
    say "  0. Run: $COPILOT_SIGNIN_CMD  (or 'gh auth login --web' for github.com - Copilot CLI sign-in; 'twin login' requires Twin 0.8.40+)"
  else
    say "  0. Run: twin login  (GitHub Copilot CLI sign-in, or send /login in your Owner 1:1 chat; separate from Azure Relay 'az login' / 'twin auth login')"
  fi
fi
say "  1. Open a NEW terminal, then run:  twin start"
say "  2. Open http://127.0.0.1:7321 and drop your twin-bundle.zip to onboard"
say "     (the code bundle carries no identity - onboarding wires your bot)"
if [ "$AZ_AUTH_OK" != 1 ] && [ "${TWIN_AUTOMATIC:-}" != 1 ]; then
  say "  3. Sign in: the agent uses your 'az login'; if missing, run 'az login'"
fi
printf '\n'
printf '  %sData + logs live under: %s%s\n' "$C_GRAY" "$DATA_DIR" "$C_RESET"
printf '  %sUninstall any time:     rm -rf %s%s\n' "$C_GRAY" "$TWIN_HOME" "$C_RESET"
printf '\n'
