#!/usr/bin/env bash
# Run the tickmark CLI from wherever it is available:
#   1. an installed `tickmark` on PATH
#   2. the repo this skill lives in (Claude Code plugin install, or a git clone)
#   3. straight from GitHub via uvx (e.g. a Codex skill copied on its own)
set -euo pipefail

if command -v tickmark >/dev/null 2>&1; then
  exec tickmark "$@"
fi

here="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
root="$(cd "$here/../../.." && pwd)"

if ! command -v uvx >/dev/null 2>&1; then
  echo "tickmark: install it with 'pip install tickmark' or install uv (https://docs.astral.sh/uv/)" >&2
  exit 127
fi

if [ -f "$root/pyproject.toml" ] && grep -q '^name = "tickmark"' "$root/pyproject.toml"; then
  exec uvx --quiet --from "$root" tickmark "$@"
fi

exec uvx --quiet --from "git+https://github.com/santharhtut007007-sudo/tickmark" tickmark "$@"
