#!/bin/bash
# Push MBB Brand Chart (PBI visual) to https://github.com/ddkaiyi/PBI-self-develop-.git
set -e
cd "$(dirname "$0")"
REPO="https://github.com/ddkaiyi/PBI-self-develop-.git"

if [ ! -d .git ]; then
  git init
  git remote add origin "$REPO"
fi
git add -A
git status
echo "---"
echo "Commit and push? Run:"
echo "  git commit -m 'MBB Brand Chart - PBI custom visual'"
echo "  git branch -M main"
echo "  git push -u origin main"
echo ""
echo "If the remote repo already has content, you may need:"
echo "  git pull origin main --allow-unrelated-histories   # then resolve any conflicts"
echo "  git push -u origin main"
