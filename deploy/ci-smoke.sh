#!/bin/sh
# Only run on a disposable hosted runner. No client data or credentials.
set -eu
test "$GITHUB_ACTIONS" = true
test "$RUNNER_ENVIRONMENT" = github-hosted
test ! -e /opt/audit-flow
test ! -e /var/lib/audit-flow
sudo useradd --system --user-group --shell /usr/sbin/nologin auditflow
sudo install -d -o auditflow -g auditflow -m 0700 /var/lib/audit-flow
sudo install -d /opt/audit-flow
sudo cp -R core adapters rules references deploy isolated.py /opt/audit-flow/
python -m venv --system-site-packages "$RUNNER_TEMP/afenv"
sudo cp -R "$RUNNER_TEMP/afenv" /opt/audit-flow/.venv
sudo -u auditflow touch /var/lib/audit-flow/canary
if sudo -u nobody cat /var/lib/audit-flow/canary 2>/dev/null; then exit 1; fi
sudo sh /opt/audit-flow/deploy/audit-flow selftest
git check-ignore data/raw/secret.xlsx data/output/report.xlsx sample.afpack >/dev/null
