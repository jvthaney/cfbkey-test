#!/bin/bash
#
# rebuild.sh  -  rebuild the website from the workbook, then open it.
#
# USAGE (in Terminal, from anywhere):
#   bash "$HOME/Documents/Zooplankton Key/Code/rebuild.sh"              # build everything
#   bash "$HOME/Documents/Zooplankton Key/Code/rebuild.sh" --limit 5    # quick test: first 5 species
#   bash "$HOME/Documents/Zooplankton Key/Code/rebuild.sh" --only bosmina-longirostris
#
# The site is written to the "docs" folder, which is what GitHub Pages publishes.
# Anything typed after the script name (--limit, --only, --content ...) is passed
# on to build_site.py.
#
# --clean empties docs/ before building, so the site depends only on the workbook and
# content and never on what an earlier build left behind. Without it a page written
# months ago survives for ever, even when the build would no longer produce it: that is
# how forwarding pages for the identification pages sat at html/idpages/ pointing at
# addresses that no longer existed. CNAME and .nojekyll are kept. The clean runs only
# after the workbook has opened, so a broken workbook cannot wipe the site, and it
# refuses to run at all when cfbkey_local is not attached, because the pictures live
# only in docs/ in that case. To see what it would remove, run:
#     bash Code/rebuild.sh --clean-dry-run
#
# --redirects leaves a small forwarding page at every OLD web address (the
# html/Organisms/... and html/choices/... paths), so citations and bookmarks from the
# old site still work. Keep it on.
#
# While this is a TEST copy, the build adds a "do not index" tag so it does not turn
# up in search results beside the live UNH site. Remove --noindex from the last line
# when this site is meant to replace the old one.

ZK="$HOME/Documents/Zooplankton Key"
PY="$HOME/miniconda3/envs/video/bin/python"

# the workbook: in data/ (tidy, recommended) or still at the top level
WB="$ZK/data/cfbkey_workbook.xlsx"
[ -f "$WB" ] || WB="$ZK/cfbkey_workbook.xlsx"

if [ ! -x "$PY" ]; then
  echo "Could not find Python at $PY"
  echo "Open Terminal, run:  conda activate video  then  which python  and put that path in rebuild.sh"
  exit 1
fi
if [ ! -f "$WB" ]; then
  echo "Could not find the workbook. Looked in:"
  echo "  $ZK/data/cfbkey_workbook.xlsx"
  echo "  $ZK/cfbkey_workbook.xlsx"
  exit 1
fi

"$PY" "$ZK/Code/build_site.py" \
  --workbook "$WB" \
  --old-site "$ZK/cfbkey_local" \
  --content "$ZK/content" \
  --out "$ZK/docs" \
  --clean \
  --redirects \
  --noindex "$@" && open "$ZK/docs/index.html"
