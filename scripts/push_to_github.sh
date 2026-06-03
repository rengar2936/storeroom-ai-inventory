#!/usr/bin/env sh
set -eu

if [ "$#" -ne 1 ]; then
  echo "Usage: $0 git@github.com:OWNER/REPO.git"
  echo "   or: $0 https://github.com/OWNER/REPO.git"
  exit 1
fi

REMOTE_URL="$1"

git init
git add .
git commit -m "Initial sanitized Docker release"
git branch -M main
git remote add origin "$REMOTE_URL"
git push -u origin main
