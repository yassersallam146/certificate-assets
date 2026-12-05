#!/bin/bash
# Publishes the certificate check page + the Firestore rules.
# Run in Google Cloud Shell:   bash ca/verify-site/deploy.sh
set -e
cd "$(dirname "$0")"
P=eagle-generator
SITE=ame-certificates
cp ../app/firestore.rules firestore.rules
if ! firebase hosting:sites:get "$SITE" --project "$P" >/dev/null 2>&1; then
  echo ">> creating site $SITE"
  firebase hosting:sites:create "$SITE" --project "$P"
fi
firebase deploy --only hosting,firestore:rules --project "$P" --non-interactive
echo
echo "DONE  https://$SITE.web.app"
