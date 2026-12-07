#!/usr/bin/env python3
"""Build the static article site of AI posts from official UP party accounts.

Reads the examples spreadsheet, keeps only rows from official party accounts,
pulls caption / date / likes / comments from the public pages, and writes
site/index.html (plus thumbnails in site/img/).

Usage:
    python3 scripts/build_ai_posts_site.py            # fetch live, then build
    python3 scripts/build_ai_posts_site.py --offline  # rebuild from cached data
"""
import argparse
import datetime as dt
import html
import json
import re
import urllib.request
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
CACHE = ROOT / "data" / "site_fetch" / "posts.json"
SITE = ROOT / "site"
DEFAULT_XLSX = Path.home() / "Downloads" / "examples ai india politicians.xlsx"

# account -> (party, display name, accent colour)
ACCOUNTS = {
    "@bjp4up": ("BJP", "BJP Uttar Pradesh", "#e8731a"),
    "@incuttarpradesh": ("Congress", "Uttar Pradesh Congress", "#1b8a5a"),
    "@spmediacell": ("Samajwadi Party", "Samajwadi Party Media Cell (Instagram)", "#d6283a"),
    "@mediacellsp": ("Samajwadi Party", "Samajwadi Party Media Cell (X)", "#d6283a"),
}

# Short description and how we know it is AI, keyed by the post id in the link.
INFO = {
    "DfL2T3Ohz32": ("Video of two locomotives labelled 'विकास' and 'प्रचार' racing on a cracking track under the words 'डबल इंजन की सरकार'. An attack on the BJP's double-engine claim over rising prices.", "Assessed"),
    "DfeVKvdjuRA": ("Split image, 'तब' (then) against 'अब' (now): smoke and unrest on one side, a lit-up Diwali night on the other. BJP's pitch that festivals are now safe.", "Assessed"),
    "Des4qschHFA": ("Dussehra post turning the chief minister into a ten-headed Ravana, titled 'कलयुग का दशानन'.", "Assessed"),
    "DfZnCm4li1s": ("'तब' against 'अब' newspaper front pages: crime and unemployment before 2017, investment and growth now.", "Assessed"),
    "DfYpRaKDmiG": ("Animated clip of a family collecting grain at a ration shop under the BJP lotus. Promotes free ration as a reason to vote BJP.", "Labelled AI (on-screen 'AI Generated' mark)"),
    "DeturKijVwB": ("Cartoon chameleon standing in for Akhilesh Yadav; the one-word caption 'गिरगिटेश' calls him a flip-flopper.", "Assessed"),
    "Dc5r3unR0jU": ("Staged clip of the chief minister asking for a cut on projects. Accuses the government of corruption.", "Assessed"),
    "DdBhHx1xqUE": ("Staged office scene: Yogi at a desk going through papers with an official sitting opposite. Says it shows the truth behind the government's PR.", "Labelled AI (on-screen 'AI Generated' mark)"),
    "DfSST1cjYcL": ("Cartoon of Akhilesh Yadav running away shouting 'मैं चुनाव नहीं लड़ूँगा!' while SP workers say 'ये तो अभी से भागने लगे!'.", "Assessed"),
    "2112882192330440937": ("Yogi look-alike in a green saree dancing in front of a village hut under an 'NDA महोत्सव यूपी' banner. Posted as a reply to BJP's AI clips.", "Caption says AI; NewsMeter confirmed"),
    "2099730787428176156": ("Film-style clip with a 'PDA का इंसाफ' logo: a man in a white suit smoking in a warehouse of liquor crates, armed men behind him. Casts the chief minister as a villain called 'Ajay Seth'.", "Assessed (matches the SP's AI short film)"),
    "2108207207821242387": ("Yogi look-alike asleep in a bedroom hung with portraits of Mughal rulers and paintings of bulldozers. Mocks BJP leaders for thinking about Mughal names around the clock.", "Marked 'AI'; Alt News confirmed"),
    "2112135009394139475": ("Yogi look-alike in saffron doing an exaggerated stretch-run in a village courtyard under the banner 'सत्ताईस की हार का सदमा लग गया'.", "NewsMeter confirmed"),
    "2096979521270603870": ("Film poster 'CHILAM MAN, directed by: BJ Party': Yogi holding up a smoking chillum over a heap of clay pipes.", "Assessed"),
    "2116793781865595051": ("Cartoon of Yogi as a delighted schoolboy giving a wrong answer in a history class while a teacher points at a 'ग़लत जवाब' sign.", "Assessed"),
}

PARTY_ORDER = {"BJP": 0, "Congress": 1, "Samajwadi Party": 2}


def post_id(url):
    return url.rstrip("/").split("/")[-1]


def read_sheet(xlsx):
    ws = openpyxl.load_workbook(xlsx).active
    rows = []
    for r in ws.iter_rows(min_row=2):
        acct = (r[1].value or "").split(" ")[0]
        if acct in ACCOUNTS and r[0].hyperlink:
            rows.append({"url": r[0].hyperlink.target, "account": acct, "ai_use": r[4].value})
    return rows


def fetch(p):
    u = p["url"]
    if "x.com" in u:
        api = "https://api.fxtwitter.com/status/" + post_id(u)
        req = urllib.request.Request(api, headers={"User-Agent": "Mozilla/5.0"})
        t = json.loads(urllib.request.urlopen(req, timeout=25).read())["tweet"]
        media = t.get("media") or {}
        thumb = None
        if media.get("videos"):
            thumb = media["videos"][0].get("thumbnail_url")
        elif media.get("photos"):
            thumb = media["photos"][0]["url"]
        when = dt.datetime.strptime(t["created_at"], "%a %b %d %H:%M:%S %z %Y")
        when = when.astimezone(dt.timezone(dt.timedelta(hours=5, minutes=30)))
        p.update(platform="X", likes=f"{t['likes']:,}", comments=f"{t['replies']:,}",
                 views=f"{t['views']:,}" if t.get("views") else None,
                 date=when.strftime("%d %b %Y").lstrip("0"), caption=t["text"], thumb_src=thumb)
    else:
        req = urllib.request.Request(u, headers={"User-Agent": "facebookexternalhit/1.1", "Accept-Language": "en"})
        page = urllib.request.urlopen(req, timeout=25).read().decode("utf-8", "replace")
        og = html.unescape(re.search(r'property="og:description" content="([^"]*)"', page).group(1))
        m = re.match(r'([\d,\.KM]+) likes, ([\d,\.KM]+) comments - \S+ on (.+?): "(.*)"\. ?$', og, re.S)
        img = re.search(r'property="og:image" content="([^"]*)"', page)
        when = dt.datetime.strptime(m.group(3), "%B %d, %Y")
        p.update(platform="Instagram", likes=m.group(1), comments=m.group(2), views=None,
                 date=when.strftime("%d %b %Y").lstrip("0"), caption=m.group(4),
                 thumb_src=html.unescape(img.group(1)) if img else None)
    # thumbnail kept locally so the page still shows it if the CDN link expires
    fn = f"img/{p['account'].strip('@')}-{post_id(u)}.jpg"
    if p.get("thumb_src"):
        try:
            data = urllib.request.urlopen(urllib.request.Request(p["thumb_src"], headers={"User-Agent": "Mozilla/5.0"}), timeout=25).read()
            (SITE / fn).write_bytes(data)
            p["img"] = fn
        except Exception:
            p["img"] = None
    return p


def card(p):
    party, name, colour = ACCOUNTS[p["account"]]
    desc, how = INFO[post_id(p["url"])]
    e = html.escape
    views = f'<span><b>{e(p["views"])}</b> views</span>' if p.get("views") else ""
    img = (f'<a class="thumb" href="{e(p["url"])}" target="_blank" rel="noopener"><img src="{e(p["img"])}" alt="" loading="lazy"></a>'
           if p.get("img") else "")
    return f'''
<article class="card" data-party="{e(party)}" style="--accent:{colour}">
  {img}
  <div class="body">
    <div class="meta"><span class="party">{e(party)}</span><span class="platform">{e(p["platform"])}</span><span class="ai">{e(p["ai_use"] or "")}</span></div>
    <h3>{e(name)} <small>{e(p["account"])}</small></h3>
    <p class="posted">Posted {e(p["date"])}</p>
    <blockquote>{e(p["caption"])}</blockquote>
    <p class="desc">{e(desc)}</p>
    <p class="how"><b>How we know it is AI:</b> {e(how)}</p>
    <div class="stats"><span><b>{e(p["likes"])}</b> likes</span><span><b>{e(p["comments"])}</b> comments</span>{views}</div>
    <a class="open" href="{e(p["url"])}" target="_blank" rel="noopener">View original post &#8599;</a>
  </div>
</article>'''


PAGE = """<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>AI posts from official party accounts, UP 2027</title>
<style>
  :root {{ --ink:#1c1c1e; --muted:#666; --line:#e6e3dd; --bg:#faf8f4; }}
  * {{ box-sizing:border-box; }}
  body {{ margin:0; background:var(--bg); color:var(--ink); font:16px/1.5 Georgia,"Times New Roman",serif; }}
  header, main, footer {{ max-width:1020px; margin:0 auto; padding:0 20px; }}
  header {{ padding-top:48px; padding-bottom:12px; }}
  h1 {{ font-size:2.1rem; line-height:1.2; margin:0 0 12px; }}
  .lede {{ color:var(--muted); font-size:1.05rem; max-width:720px; margin:0 0 20px; }}
  .filters {{ display:flex; flex-wrap:wrap; gap:8px; margin:20px 0 24px; font-family:system-ui,sans-serif; }}
  .filters button {{ border:1px solid var(--line); background:#fff; padding:7px 14px; border-radius:20px; cursor:pointer; font-size:.9rem; }}
  .filters button.on {{ background:var(--ink); color:#fff; border-color:var(--ink); }}
  .count {{ font-family:system-ui,sans-serif; color:var(--muted); font-size:.9rem; margin-left:auto; align-self:center; }}
  .card {{ display:flex; gap:20px; background:#fff; border:1px solid var(--line); border-left:5px solid var(--accent); border-radius:6px; padding:18px; margin-bottom:18px; }}
  .thumb {{ flex:0 0 200px; }}
  .thumb img {{ width:200px; height:260px; object-fit:cover; border-radius:4px; display:block; background:#eee; }}
  .body {{ min-width:0; flex:1; }}
  .meta {{ display:flex; flex-wrap:wrap; gap:6px; font-family:system-ui,sans-serif; font-size:.72rem; text-transform:uppercase; letter-spacing:.04em; }}
  .meta span {{ padding:2px 8px; border-radius:3px; background:#f0eee8; }}
  .meta .party {{ background:var(--accent); color:#fff; }}
  .meta .ai {{ background:#fff3cd; }}
  h3 {{ margin:10px 0 0; font-size:1.2rem; }}
  h3 small {{ font:400 .85rem system-ui,sans-serif; color:var(--muted); margin-left:4px; }}
  .posted {{ margin:2px 0 10px; color:var(--muted); font:.85rem system-ui,sans-serif; }}
  blockquote {{ margin:0 0 10px; padding:6px 12px; border-left:3px solid var(--line); white-space:pre-line; font-size:1.02rem; }}
  .desc {{ margin:0 0 8px; }}
  .how {{ margin:0 0 12px; color:var(--muted); font:.85rem system-ui,sans-serif; }}
  .stats {{ display:flex; flex-wrap:wrap; gap:18px; font:.9rem system-ui,sans-serif; margin-bottom:10px; }}
  .open {{ font:600 .9rem system-ui,sans-serif; color:var(--accent); text-decoration:none; }}
  .open:hover {{ text-decoration:underline; }}
  footer {{ padding:20px 20px 60px; color:var(--muted); font:.85rem/1.5 system-ui,sans-serif; }}
  @media (max-width:640px) {{ .card {{ flex-direction:column; }} .thumb, .thumb img {{ width:100%; flex-basis:auto; }} .thumb img {{ height:240px; }} }}
</style>
</head>
<body>
<header>
  <h1>AI-made posts from official party accounts in the run-up to UP 2027</h1>
  <p class="lede">{n} posts from the official accounts of the BJP, Congress and Samajwadi Party in Uttar Pradesh, made with AI to mock, attack or promote. Each entry shows the caption, when it was posted and how many people reacted.</p>
  <div class="filters" id="filters">
    <button class="on" data-f="all">All</button>
    {buttons}
    <span class="count" id="count"></span>
  </div>
</header>
<main id="list">{cards}
</main>
<footer>
  <p><b>About this page.</b> Only official party and party-media accounts are included; meme pages and unofficial campaign pages are left out. Likes, comments and views were read from the public post pages on {fetched}. Instagram rounds counts above 10,000 (for example "37K"). On X, "comments" means replies.</p>
  <p>"Labelled" means the post or a news fact-check says it is AI. "Assessed" means we judged it from how the image or video looks, and the party has not said so.</p>
</footer>
<script>
  const cards = [...document.querySelectorAll('.card')];
  const count = document.getElementById('count');
  function show(f) {{
    let n = 0;
    cards.forEach(c => {{ const ok = f === 'all' || c.dataset.party === f; c.style.display = ok ? '' : 'none'; if (ok) n++; }});
    count.textContent = n + ' post' + (n === 1 ? '' : 's');
  }}
  document.getElementById('filters').addEventListener('click', e => {{
    const b = e.target.closest('button'); if (!b) return;
    document.querySelectorAll('#filters button').forEach(x => x.classList.toggle('on', x === b));
    show(b.dataset.f);
  }});
  show('all');
</script>
</body>
</html>
"""


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--offline", action="store_true", help="rebuild from cached data/site_fetch/posts.json")
    ap.add_argument("--xlsx", default=str(DEFAULT_XLSX))
    args = ap.parse_args()
    (SITE / "img").mkdir(parents=True, exist_ok=True)
    CACHE.parent.mkdir(parents=True, exist_ok=True)

    if args.offline:
        posts = json.loads(CACHE.read_text())
        fetched = posts[0].get("fetched", "an earlier date")
    else:
        posts = [fetch(p) for p in read_sheet(args.xlsx)]
        fetched = dt.date.today().strftime("%d %B %Y").lstrip("0")
        for p in posts:
            p["fetched"] = fetched
        CACHE.write_text(json.dumps(posts, ensure_ascii=False, indent=1))

    posts = [p for p in posts if p["account"] in ACCOUNTS and post_id(p["url"]) in INFO]
    posts.sort(key=lambda p: (PARTY_ORDER[ACCOUNTS[p["account"]][0]],
                              -dt.datetime.strptime(p["date"], "%d %b %Y").toordinal()))
    parties = sorted({ACCOUNTS[p["account"]][0] for p in posts}, key=PARTY_ORDER.get)
    buttons = "\n    ".join(f'<button data-f="{html.escape(x)}">{html.escape(x)}</button>' for x in parties)
    (SITE / "index.html").write_text(PAGE.format(n=len(posts), buttons=buttons,
                                                 cards="".join(card(p) for p in posts), fetched=fetched),
                                     encoding="utf-8")
    print(f"Wrote {SITE / 'index.html'} with {len(posts)} posts")


if __name__ == "__main__":
    main()
