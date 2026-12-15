#!/usr/bin/env bash
# Installs the denylist pre-commit hook into this local clone's .git/hooks.
# Run once per clone: bash tests/scripts/install_hooks.sh
set -euo pipefail
REPO_ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/../.." && pwd)"
HOOK="$REPO_ROOT/.git/hooks/pre-commit"

cat > "$HOOK" <<'EOF'
#!/usr/bin/env bash
# Installed by tests/scripts/install_hooks.sh — real-client denylist check.
set -e
REPO_ROOT="$(git rev-parse --show-toplevel)"
python3 "$REPO_ROOT/tests/scripts/check_denylist.py"
EOF
chmod +x "$HOOK"
echo "Installed pre-commit hook -> $HOOK"
