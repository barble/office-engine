#!/usr/bin/env bash
# Names the tests of a `bun test --retry` log that passed only when they were run again, in the job's summary and as
# warnings on the run: a flaky test is to be fixed, not retried for ever. The log is the first argument.
set -euo pipefail
log=$1
[ -f "$log" ] || exit 0
retried=$(grep -E '^\(pass\) .* \(attempt [0-9]+\)' "$log" | sed -E 's/^\(pass\) //; s/ \[[0-9.]+ms\]$//' || true)
[ -n "$retried" ] || exit 0
{
  echo '### Passed only when run again'
  echo
  echo "$retried" | sed 's/^/- /'
} >> "${GITHUB_STEP_SUMMARY:-/dev/stdout}"
# (a workflow command takes its message with % and line ends escaped)
echo "$retried" | while IFS= read -r t; do
  t=${t//'%'/'%25'}
  t=${t//$'\r'/'%0D'}
  echo "::warning title=Flaky test::$t"
done
