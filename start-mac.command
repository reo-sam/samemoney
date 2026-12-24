#!/bin/sh
# Starts SameMoney. Keep this window open while you use the page.
cd "$(dirname "$0")" || exit 1
PATH="$HOME/.local/bin:/opt/homebrew/bin:/usr/local/bin:$PATH"
if ! command -v uv >/dev/null 2>&1; then
  echo "SameMoney needs uv, a free tool that fetches Python for it."
  echo "Install it from https://docs.astral.sh/uv/getting-started/installation/ and start this again."
  exit 1
fi
exec uv run --frozen --no-dev samemoney "$@"
