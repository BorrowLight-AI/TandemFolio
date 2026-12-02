#!/usr/bin/env bash
set -euo pipefail

bundle_root="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd)"
check_only=0
update=0
target="codex"

usage() {
  echo 'Usage: bash install.sh [--check] [--update] [--target=codex|antigravity|all]' >&2
}

while [[ $# -gt 0 ]]; do
  case "$1" in
    --check)
      check_only=1
      shift
      ;;
    --update)
      update=1
      shift
      ;;
    --target=*)
      target="${1#--target=}"
      shift
      ;;
    --target)
      if [[ $# -lt 2 ]]; then
        usage
        exit 1
      fi
      target="$2"
      shift 2
      ;;
    *)
      usage
      exit 1
      ;;
  esac
done

case "$target" in
  codex|antigravity|all) ;;
  *)
    usage
    exit 1
    ;;
esac

if ! command -v node >/dev/null 2>&1; then
  echo 'Install Node.js 22.12+ from https://nodejs.org/, then reopen Terminal.' >&2
  exit 1
fi
node "$bundle_root/verify.mjs"
if [[ "$check_only" -eq 1 ]]; then exit 0; fi

install_codex() {
  if ! command -v codex >/dev/null 2>&1; then
    echo 'Codex CLI is required. Install it, then run this script again.' >&2
    exit 1
  fi
  codex --version
  if [[ "$update" -ne 1 ]]; then codex plugin marketplace add "$bundle_root"; fi
  codex plugin add tandemfolio@tandemfolio-releases
  echo 'TandemFolio installed for Codex. Keep this folder in place and start a new Codex task.'
}

install_antigravity() {
  local agy_source="$bundle_root/antigravity/tandemfolio"
  local agy_dest="${TANDEMFOLIO_ANTIGRAVITY_PLUGIN_DIR:-$HOME/.gemini/config/plugins/tandemfolio}"
  if [[ ! -f "$agy_source/plugin.json" ]]; then
    echo 'Antigravity plugin bundle is missing from this release package.' >&2
    exit 1
  fi
  local dest_parent dest_name staging_dir
  dest_parent="$(dirname -- "$agy_dest")"
  dest_name="$(basename -- "$agy_dest")"
  mkdir -p "$dest_parent"
  staging_dir="$dest_parent/.${dest_name}.staging-$$"
  rm -rf "$staging_dir"
  trap 'rm -rf "${staging_dir:-}"' EXIT
  cp -R "$agy_source" "$staging_dir"
  if [[ ! -f "$staging_dir/plugin.json" || ! -f "$staging_dir/mcp_config.json" ]]; then
    echo 'Antigravity staging verification failed.' >&2
    exit 1
  fi
  rm -rf "$agy_dest"
  mv "$staging_dir" "$agy_dest"
  trap - EXIT
  echo "TandemFolio installed for Antigravity at $agy_dest."
}

if [[ "$target" == "codex" || "$target" == "all" ]]; then
  install_codex
fi
if [[ "$target" == "antigravity" || "$target" == "all" ]]; then
  install_antigravity
fi
