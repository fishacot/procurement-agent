#!/usr/bin/env bash
# Offline checks for the Flask application. Install project dependencies first.
set -euo pipefail
cd -- "$(dirname -- "$0")"

export AUTH_PROVIDER=dev
export PROCUREMENT_LOAD_DOTENV=0
export RUN_LLM_INTEGRATION_TESTS=0

for path in README.md VERSION .env.example .gitignore Dockerfile compose.yaml vibe.yaml SECURITY.md SECURITY-CHANGELOG.md; do
    test -s "$path" || { printf 'Missing %s\n' "$path" >&2; exit 1; }
done
for directory in app agent rules tests; do
    test -d "$directory"
done

if git ls-files --error-unmatch .env >/dev/null 2>&1; then
    printf 'A local .env file is tracked\n' >&2
    exit 1
fi

if command -v gitleaks >/dev/null 2>&1; then
    gitleaks git --redact
else
    printf 'gitleaks not available. Run secret scanning before deployment.\n'
fi

if command -v docker >/dev/null 2>&1; then
    docker compose config --quiet
fi

python -m unittest discover -s tests
