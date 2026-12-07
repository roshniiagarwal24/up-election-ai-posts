# build_ai_posts_site.py

## Purpose
Builds a static web page (`site/index.html`) listing the AI-made posts from official party and party-media accounts in the UP 2027 election run-up. It is the artefact for the article. Meme pages and unofficial campaign pages are left out.

## Usage
```bash
# fetch live numbers, then build
python3 scripts/build_ai_posts_site.py

# rebuild from the saved data without network
python3 scripts/build_ai_posts_site.py --offline

# use a different spreadsheet
python3 scripts/build_ai_posts_site.py --xlsx "/path/to/examples.xlsx"
```
Open `site/index.html` in a browser. The whole `site/` folder can be hosted as-is on any static host.

## Inputs / outputs
- **Input:** `~/Downloads/examples ai india politicians.xlsx` (column A hyperlink, column B account, column E tag). Only rows whose account is in the `ACCOUNTS` list in the script are used: `@bjp4up`, `@incuttarpradesh`, `@spmediacell`, `@mediacellsp`.
- **Fetched per post:** caption, posted date, likes, comments (X: replies; also views), thumbnail.
  - Instagram: the public page's meta description.
  - X: `api.fxtwitter.com`.
- **Written:** `site/index.html`, `site/img/*.jpg` (local thumbnails), `data/site_fetch/posts.json` (cache used by `--offline`).
- The short description and the "how we know it is AI" line for each post are written in the `INFO` table in the script, keyed by post id. A new post needs an entry there or it is skipped.

## Dependencies
- Python 3, `openpyxl`
- Network access to instagram.com, api.fxtwitter.com and the thumbnail CDNs (not needed with `--offline`)

## Change log

### 2026-12-07
- Initial version: filters the examples sheet to official party accounts (15 posts), pulls caption, date, likes and comments, and writes a filterable static page.
