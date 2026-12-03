#!/usr/bin/env bash
# End-to-end test: build synthetic backups (tar.gz and zip), run the extractor, check the workbooks.
# Usage: bash tests/run_tests.sh
set -euo pipefail

HERE="$(cd "$(dirname "$0")" && pwd)"
ROOT="$(dirname "$HERE")"
WORK="$(mktemp -d)"
trap 'rm -rf "$WORK"' EXIT

for fmt in tar zip; do
  echo "== Synthetic backup ($fmt format) =="
  flag=""; [ "$fmt" = "zip" ] && flag="--zip"
  python3 "$HERE/make_fake.py" "$WORK/$fmt/Inbox" $flag > /dev/null
  python3 "$ROOT/extract_mbz_logs.py" --inbox "$WORK/$fmt/Inbox" --outbox "$WORK/$fmt/Outbox" --system-user svc_sync
  python3 "$HERE/check_output.py" "$WORK/$fmt/Outbox"
  echo
done
echo "All test runs passed."
