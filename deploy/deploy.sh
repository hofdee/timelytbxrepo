#!/usr/bin/env bash
# Push the Apps Script code to ONE environment and update its web-app deployment.
#   ./deploy/deploy.sh staging            both scripts to staging
#   ./deploy/deploy.sh prod               both scripts to production (must be on a clean, up-to-date main)
#   ./deploy/deploy.sh staging write      only the write script (or: read)
#   ./deploy/deploy.sh staging all --first   FIRST TIME ONLY: push the code, no web-app deployment yet
#                                            (the deployment id does not exist until you create the web app in the editor)
# Needs: clasp (logged in), node, git.  Ids live in deploy/environments.local.json (git-ignored).
set -euo pipefail

ENV="${1:-}"; WHICH="${2:-all}"; FIRST=0; [ "${3:-}" = "--first" ] && FIRST=1
case "$ENV" in staging|prod) ;; *) echo "Usage: $0 staging|prod [read|write|all]"; exit 1;; esac
case "$WHICH" in read|write|all) ;; *) echo "Usage: $0 staging|prod [read|write|all]"; exit 1;; esac

ROOT="$(cd "$(dirname "$0")/.." && pwd)"
# Real ids go in deploy/environments.local.json (git-ignored, copy of environments.json). The tracked environments.json is only the template.
CFG="$ROOT/deploy/environments.local.json"; [ -f "$CFG" ] || CFG="$ROOT/deploy/environments.json"
cd "$ROOT"
command -v cygpath >/dev/null 2>&1 && CFG="$(cygpath -m "$CFG")"

getid() { CFG_FILE="$CFG" E="$ENV" P="$1" K="$2" node -e "const path=require('path');const f=path.resolve(process.env.CFG_FILE);const c=require(f);const v=(c[process.env.E]||{})[process.env.P]?.[process.env.K];if(!v||/^PUT_/.test(v)){console.error(path.basename(f)+': '+process.env.E+'.'+process.env.P+'.'+process.env.K+' is not filled in');process.exit(2)}console.log(v)"; }

SHA="$(git rev-parse --short HEAD)"; BRANCH="$(git rev-parse --abbrev-ref HEAD)"
if [ "$ENV" = "prod" ]; then
  if [ "$BRANCH" != "main" ]; then echo "Production deploys only from main (you are on $BRANCH)."; exit 1; fi
  if [ -n "$(git status --porcelain)" ]; then echo "Working tree is not clean. Commit or stash first."; exit 1; fi
  git fetch -q origin main
  if [ "$(git rev-parse HEAD)" != "$(git rev-parse origin/main)" ]; then echo "main is not the same as origin/main. Run: git pull origin main"; exit 1; fi
  echo "About to deploy $SHA to PRODUCTION ($WHICH)."; read -r -p "Type 'prod' to continue: " a; [ "$a" = "prod" ] || { echo "Cancelled."; exit 1; }
fi

deploy_one() {   # $1 = read|write
  local part="$1" dir="$ROOT/scripts/$1" sid did
  sid="$(getid "$part" scriptId)"
  if [ "$FIRST" = "1" ]; then did=""; else did="$(getid "$part" deploymentId)"; fi
  echo "== $ENV / $part: script ${sid:0:8}…  deployment ${did:0:8}"
  cd "$dir"
  [ -f .clasp.json ] && cp .clasp.json .clasp.json.keep
  trap 'cd "'"$dir"'"; if [ -f .clasp.json.keep ]; then mv -f .clasp.json.keep .clasp.json; else rm -f .clasp.json; fi' RETURN
  printf '{"scriptId":"%s","rootDir":"."}\n' "$sid" > .clasp.json
  clasp push -f
  if [ "$FIRST" = "1" ]; then echo "Code pushed. Now create the web app deployment in the editor (Deploy > New deployment), then fill in its deployment id."; else
    clasp deploy -i "$did" -d "$ENV $SHA $(date +%Y-%m-%d_%H:%M)"; fi
  cd "$ROOT"
}

[ "$WHICH" = "read"  ] || [ "$WHICH" = "all" ] && deploy_one read
[ "$WHICH" = "write" ] || [ "$WHICH" = "all" ] && deploy_one write
echo "Done: $SHA deployed to $ENV."
if [ "$ENV" = "staging" ]; then echo "Next: test on the staging address, then: git checkout main && git merge staging && git push && ./deploy/deploy.sh prod"; fi
