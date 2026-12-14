#!/usr/bin/env bash
# Deploy AirOffice Download Portal to https://evergreen-8b.vercel.app/airoffice
# Preserves 100% of /masterbrain and Evergreen-8B Cloudflare Worker routes via portal/evergreen-gateway/vercel.json.
set -euo pipefail

ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
PORTAL_DIR="$ROOT/portal/evergreen-gateway"

python3 "$ROOT/scripts/generate-manifest.py"

if [ -z "${VERCEL_TOKEN:-}" ] && [ -f "$HOME/.masterbrain-vercel.env" ]; then
  # shellcheck disable=SC1090
  source "$HOME/.masterbrain-vercel.env"
fi

if [ -z "${VERCEL_TOKEN:-}" ]; then
  echo "INFO: VERCEL_TOKEN is not set; portal bundle is ready at $PORTAL_DIR."
  echo "To publish live to https://evergreen-8b.vercel.app/airoffice, run:"
  echo "  VERCEL_TOKEN=<your_token> bash scripts/deploy-evergreen-portal.sh"
  exit 0
fi

echo "==> Deploying Evergreen-8B Gateway + /masterbrain + /airoffice Portal to Vercel Production..."
cd "$PORTAL_DIR"
npx --yes vercel deploy --prod --yes --token "$VERCEL_TOKEN"
echo "==> Live at: https://evergreen-8b.vercel.app/airoffice"
