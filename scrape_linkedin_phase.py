"""
scrape_linkedin_phase.py  --  LinkedIn employee scraper, phase-based

For each company:
  1. If no LinkedIn URL → search DuckDuckGo for "company name" site:linkedin.com/company
  2. Verify the found LinkedIn page is correct
  3. Scrape all employees from /people/ tab (click "Show more" until exhausted)

Usage:
  python scrape_linkedin_phase.py list            # show categories + counts
  python scrape_linkedin_phase.py <category>      # scrape one category
  python scrape_linkedin_phase.py retry-zeros     # redo companies that got 0

Examples:
  python scrape_linkedin_phase.py BPO
  python scrape_linkedin_phase.py "Finance & Banking"
  python scrape_linkedin_phase.py retry-zeros

Output:  executives_<category>.json  (resumes on restart)
Excel:   node export_executives.js
"""

import asyncio, json, re, sys
from pathlib import Path
from urllib.parse import quote_plus

DIR  = Path(__file__).parent
VENV = DIR / "linkedin_verifier" / ".venv"
sys.path.insert(0, str(VENV / "Lib" / "site-packages"))
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
sys.stderr.reconfigure(encoding='utf-8', errors='replace')

from playwright.async_api import async_playwright, TimeoutError as PWTimeout

USER_DATA = str(DIR / "linkedin_verifier" / "edge_profile")

# ── helpers ─────────────────────────────────────────────────────────────────

def safe_name(cat):
    return re.sub(r'[^a-z0-9]+', '_', cat.lower()).strip('_')

def out_path(cat):
    return DIR / f"executives_{safe_name(cat)}.json"

def load_json(p):
    return json.loads(p.read_text('utf-8')) if p.exists() else []

def save_json(p, data):
    p.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding='utf-8')

# ── JS: grab all visible employee cards ─────────────────────────────────────
GRAB_JS = """() => {
    // Returns true for lines that are LinkedIn UI noise, not real data
    const skip = s => {
        const t = s.trim();
        if (t.length <= 1) return true;
        // Pure connection badge: "· 2nd", "·\\u00a02nd", "3rd+", "2nd"
        if (/^\\W*\\d+(st|nd|rd|th)\\+?\\W*$/i.test(t)) return true;
        // "2nd degree connection", "3rd+ degree connection"
        if (/\\d+(st|nd|rd|th)\\+?\\s+(degree\\s+)?connection/i.test(t)) return true;
        // "mutual connection", "X and Y other mutual connections"
        if (/mutual connection/i.test(t)) return true;
        // Button labels
        if (/^(connect|follow|message|pending|you|open to work)$/i.test(t)) return true;
        return false;
    };

    const out  = [];
    const seen = new Set();

    // Each person has TWO /in/ links: photo (empty innerText) + name (has text).
    // Only process the name link.
    for (const a of document.querySelectorAll('a[href*="linkedin.com/in/"]')) {
        const aText = (a.innerText || '').trim();
        if (!aText) continue;  // skip photo links

        const href = a.href || '';
        const m = href.match(/\\/in\\/([\\.\\w%-]+)/);
        if (!m) continue;
        const slug = m[1].split('?')[0];
        if (seen.has(slug) || slug.length < 3) continue;

        // Walk up to artdeco-entity-lockup__content — the wrapper that holds
        // name + connection badge + job title as separate child divs
        let content = a;
        for (let i = 0; i < 5; i++) {
            content = content.parentElement;
            if (!content) break;
            if ((content.className || '').includes('artdeco-entity-lockup__content')) break;
        }

        const name = aText;
        let title  = '';

        if (content) {
            // Get all text lines, strip noise — whatever remains after the name is the title
            const lines = (content.innerText || '').split('\\n')
                .map(s => s.trim())
                .filter(s => s.length > 1 && !skip(s));
            // lines[0] = name, lines[1] = job title (if present)
            if (lines.length >= 2) title = lines[1];
        }

        if (name.length < 2 || name.length > 80 || skip(name)) continue;
        out.push({ href, name, title });
        seen.add(slug);
    }
    return out;
}"""

# ── JS: click "Show more results" button ────────────────────────────────────
SHOW_MORE_JS = """() => {
    const kw = ['show more', 'load more', 'see more'];
    for (const el of document.querySelectorAll('button, span[role="button"]')) {
        const t = (el.innerText || el.textContent || '').toLowerCase().trim();
        if (kw.some(k => t.includes(k)) && el.offsetParent !== null) {
            el.click(); return true;
        }
    }
    return false;
}"""

# ── Junior-level title blocklist ─────────────────────────────────────────────
# Skip people whose title clearly marks them as entry/junior level.
# BD role names don't follow global standards, so we only block obvious ones
# and keep everything else (including empty titles).
_JUNIOR_BLOCK = re.compile(
    r'''
    ^intern(ship)?$                             |  # intern / internship only
    \bmanagement\s+trainee\b                    |  # management trainee
    \bgraduate\s+trainee\b                      |  # graduate trainee
    ^trainee\b                                  |  # trainee [engineer/officer/etc]
    \bprobationary\s+officer\b                  |  # probationary officer (banking)
    ^junior\s                                   |  # junior anything
    ^teller\b                                   |  # bank teller
    ^(cash\s+)?teller\b                         |  # teller / cash teller
    ^receptionist\b                             |  # receptionist
    \bdata\s+entry\b                            |  # data entry operator
    ^front\s+desk\b                             |  # front desk
    ^fresher\b                                  |  # fresher / fresh graduate
    \bfresh\s+graduate\b                        |
    ^apprentice\b                               |  # apprentice
    ^(under)?graduate\s+student\b               |  # student
    ^student\b                                  |
    # "officer" alone = junior in BD banking; keep Senior Officer, Principal Officer, etc.
    ^officer$                                   |
    # "executive" alone = entry level in BD; keep Senior Exec, Chief Exec, Exec Director, etc.
    ^executive$                                 |
    ^junior\s+executive$                        |
    # agent / CSR roles
    ^(customer\s+service\s+)?(agent|representative)$  |
    \bcustomer\s+service\s+(agent|representative|executive)\b  |
    ^support\s+agent$                           |
    ^(voice|chat|email)\s+support\s+agent$      |
    # associate + clearly-junior noun (keep: Associate Director, Associate VP, Associate Partner)
    ^associate\s+(engineer|developer|analyst|officer|executive|consultant)$
    ''',
    re.VERBOSE | re.IGNORECASE
)

def is_junior(title: str) -> bool:
    if not title:
        return False  # no title = unknown level, keep them
    return bool(_JUNIOR_BLOCK.search(title.strip()))


def parse_people(raw, seen):
    out = []
    for item in raw:
        href  = item.get('href', '')
        name  = item.get('name', '').strip()
        title = item.get('title', '').strip()
        m = re.search(r'/in/([\w%-]+)', href)
        if not m or not name: continue
        slug = m.group(1).split('?')[0].rstrip('/')
        if slug in seen or len(slug) < 3: continue
        if len(name) > 80 or len(name) < 2: continue
        # Skip LinkedIn UI noise masquerading as names
        if re.search(r'works here|follows this|^\d+|^provides services', name, re.I): continue
        if re.search(r'[<>{}@#$%^&*]', name): continue
        # Skip clearly junior roles
        if is_junior(title): continue
        # Deduplicate title (LinkedIn sometimes renders it twice: "VP | VP")
        if title:
            parts = [p.strip() for p in title.split('|')]
            title = ' | '.join(dict.fromkeys(parts))
        seen.add(slug)
        out.append({'personName': name, 'title': title,
                    'linkedinProfile': f'https://www.linkedin.com/in/{slug}'})
    return out


# ── Search DuckDuckGo for the LinkedIn company page ─────────────────────────
async def search_for_linkedin(page, company_name):
    """
    Types company name into DuckDuckGo, returns first linkedin.com/company URL found.
    """
    query = f'{company_name} Bangladesh site:linkedin.com/company'
    search_url = f'https://duckduckgo.com/?q={quote_plus(query)}&ia=web'

    try:
        await page.goto(search_url, wait_until='domcontentloaded', timeout=20000)
        await asyncio.sleep(2.5)

        # DuckDuckGo wraps results in redirect URLs — extract the real href
        # from the data-href attribute or the actual href
        content = await page.content()

        # Method 1: look for linkedin.com/company in all hrefs + data attrs
        urls = re.findall(r'linkedin\.com/company/([\w.-]+)', content)
        if urls:
            # Take first result, skip generic ones
            for slug in urls:
                if slug.lower() in ('search', 'jobs', 'pub', ''): continue
                return f'https://www.linkedin.com/company/{slug.rstrip("/")}', 'ddg'

        # Method 2: look in actual anchor hrefs on page
        links = await page.eval_on_selector_all(
            'a', 'els => els.map(e => e.href || e.getAttribute("data-href") || "")'
        )
        for link in links:
            m = re.search(r'linkedin\.com/company/([\w.-]+)', link)
            if m:
                slug = m.group(1).rstrip('/')
                if slug.lower() not in ('search', 'jobs', 'pub', ''):
                    return f'https://www.linkedin.com/company/{slug}', 'ddg'

    except Exception as e:
        print(f'    [search-err] {e}')

    return None, None


# ── Verify that a LinkedIn company page actually loads ───────────────────────
async def verify_linkedin_page(page, li_url):
    """
    Returns slug if page loads, None if it's a 404/redirect, 'login' if login wall.
    """
    m = re.search(r'linkedin\.com/company/([\w.-]+)', li_url)
    if not m:
        return None
    slug = m.group(1).rstrip('/')

    try:
        await page.goto(f'https://www.linkedin.com/company/{slug}/',
                        wait_until='domcontentloaded', timeout=20000)
        await asyncio.sleep(1.5)
        url = page.url
        if any(x in url for x in ['authwall', 'login', 'checkpoint']): return 'login'
        content = await page.content()
        if 'page not found' in content.lower(): return None
        if re.search(r'/404|unavailable', url): return None
        return slug
    except:
        return None


# ── Scrape /people/ tab for all employees ───────────────────────────────────
async def scrape_people(page, slug, company_name, max_clicks=30):
    people = []
    seen   = set()
    try:
        await page.goto(f'https://www.linkedin.com/company/{slug}/people/',
                        wait_until='domcontentloaded', timeout=25000)
        await asyncio.sleep(3)
        url = page.url
        if any(x in url for x in ['authwall', 'login', 'checkpoint', 'sign-in']):
            return [], 'login'
        content = await page.content()
        if 'page not found' in content.lower():
            return [], 'not_found'

        await page.evaluate('window.scrollBy(0, 600)')
        await asyncio.sleep(2)

        prev = -1
        clicks = 0
        while clicks <= max_clicks:
            raw   = await page.evaluate(GRAB_JS)
            batch = parse_people(raw, seen)
            people.extend(batch)
            if len(people) == prev:
                break
            prev = len(people)
            await page.evaluate('window.scrollTo(0, document.body.scrollHeight)')
            await asyncio.sleep(1.5)
            clicked = await page.evaluate(SHOW_MORE_JS)
            if not clicked:
                await asyncio.sleep(2)
                clicked = await page.evaluate(SHOW_MORE_JS)
                if not clicked:
                    raw   = await page.evaluate(GRAB_JS)
                    batch = parse_people(raw, seen)
                    people.extend(batch)
                    break
            clicks += 1
            await asyncio.sleep(2.5)
    except PWTimeout:
        pass
    except Exception as e:
        if 'timeout' not in str(e).lower():
            print(f'    [warn] {e}')
    return people, ('ok' if people else 'empty')


# ── Main ─────────────────────────────────────────────────────────────────────
async def run(category, retry_zeros=False):
    confirmed_map = {e['name']: e['linkedin']
                     for e in load_json(DIR / 'confirmed_linkedin.json')}
    all_cos = load_json(DIR / 'companies_mega.json')

    if retry_zeros:
        old = load_json(DIR / 'executives_from_linkedin.json')
        targets = [{'name': e['companyName'], 'category': e['category'],
                    'linkedin': e.get('companyLinkedIn',''), 'website': e.get('website','')}
                   for e in old if not e.get('executives')]
        cat_label = 'retry-zeros'
        print(f'  Retrying {len(targets)} companies that had 0 employees\n')
    else:
        cos = [c for c in all_cos
               if c['category'] == category or category.lower() in c['category'].lower()]
        if not cos:
            cats = sorted(set(c['category'] for c in all_cos))
            print(f'Category "{category}" not found.\nAvailable: {", ".join(cats)}')
            sys.exit(1)
        targets = [{'name': c['name'], 'category': c['category'],
                    'linkedin': confirmed_map.get(c['name'], ''),
                    'website': c.get('website','')}
                   for c in cos]
        cat_label = category

    out_file = out_path(cat_label)
    existing = {e['companyName']: e for e in load_json(out_file)}

    total     = len(targets)
    already   = sum(1 for t in targets if t['name'] in existing)
    print('=' * 62)
    print(f'  LinkedIn Phase Scraper  —  {cat_label}')
    print('=' * 62)
    print(f'  Companies      : {total}  |  Already done: {already}  |  To do: {total-already}')
    print()

    # Retry browser launch up to 3 times — profile lock may still be held by a
    # prior Edge process that hasn't fully exited yet.
    ctx = None
    for _attempt in range(3):
        try:
            _pw_instance = async_playwright()
            pw = await _pw_instance.__aenter__()
            ctx = await pw.chromium.launch_persistent_context(
                user_data_dir=USER_DATA,
                headless=False,
                channel='msedge',
                args=['--no-sandbox', '--disable-blink-features=AutomationControlled'],
                viewport={'width': 1366, 'height': 768},
                locale='en-US',
            )
            break
        except Exception as e:
            print(f'  [browser launch attempt {_attempt+1} failed: {e}] retrying in 10s...')
            await asyncio.sleep(10)
    if ctx is None:
        print('[!] Could not launch browser after 3 attempts. Kill Edge manually and retry.')
        return

    async with ctx:
        page = await ctx.new_page()
        await page.set_extra_http_headers({'Accept-Language': 'en-US,en;q=0.9'})

        # Retry initial navigation — ERR_ABORTED can happen if the profile was
        # still being written when the browser started.
        for _nav in range(3):
            try:
                await page.goto('https://www.linkedin.com/feed/',
                                wait_until='domcontentloaded', timeout=25000)
                break
            except Exception as e:
                if _nav == 2:
                    raise
                print(f'  [nav attempt {_nav+1} failed: {e}] retrying in 8s...')
                await asyncio.sleep(8)
        await asyncio.sleep(2)
        if any(x in page.url for x in ['authwall', 'login', 'checkpoint', 'sign-in']):
            print('[!] Session expired — please log in to LinkedIn in the browser window.')
            print('    Waiting up to 3 minutes...')
            for _ in range(60):
                await asyncio.sleep(3)
                if not any(x in page.url for x in ['authwall', 'login', 'checkpoint', 'sign-in']):
                    print('[OK] Logged in!\n')
                    break
            else:
                print('[!] Timed out waiting for login. Re-run the script after logging in.')
                return
        else:
            print('[OK] Logged in.\n')

        done = 0
        total_people = sum(len(e.get('executives',[])) for e in existing.values())

        for t in targets:
            name = t['name']

            if name in existing:
                print(f'  [skip] {name[:60]}')
                continue

            done += 1
            li = t['linkedin']
            label = name[:54].ljust(54)
            print(f'  [{done}] {label}', end='', flush=True)

            # Step 1: find LinkedIn URL if we don't have one
            if not li:
                li, src = await search_for_linkedin(page, name)
                if li:
                    print(f' [found via search]', end='', flush=True)
                else:
                    print(f'  no LinkedIn found')
                    existing[name] = {
                        'companyName': name, 'category': t['category'],
                        'website': t['website'], 'companyLinkedIn': '',
                        'linkedinStatus': 'not_found', 'executives': []
                    }
                    save_json(out_file, list(existing.values()))
                    await asyncio.sleep(1.5)
                    continue

            # Step 2: verify the page exists on LinkedIn
            slug = await verify_linkedin_page(page, li)
            if slug == 'login':
                print(' [!] LOGIN WALL — stopping')
                break
            if not slug:
                # Try search anyway even if we had a confirmed URL (slug might be wrong)
                if t['linkedin']:  # only retry if confirmed URL was wrong
                    print(f' [bad slug, searching...]', end='', flush=True)
                    li, _ = await search_for_linkedin(page, name)
                    if li:
                        slug = await verify_linkedin_page(page, li)
                if not slug:
                    print(f'  page not found')
                    existing[name] = {
                        'companyName': name, 'category': t['category'],
                        'website': t['website'], 'companyLinkedIn': li or '',
                        'linkedinStatus': 'not_found', 'executives': []
                    }
                    save_json(out_file, list(existing.values()))
                    continue

            # Step 3: scrape employees
            people, status = await scrape_people(page, slug, name)
            total_people  += len(people)
            li_confirmed   = f'https://www.linkedin.com/company/{slug}'
            print(f'  {len(people):3d} people  [{status}]')

            existing[name] = {
                'companyName': name, 'category': t['category'],
                'website': t['website'], 'companyLinkedIn': li_confirmed,
                'linkedinStatus': status, 'executives': people,
            }
            save_json(out_file, list(existing.values()))
            await asyncio.sleep(3)

    with_ppl = sum(1 for e in existing.values() if e.get('executives'))
    print(f'\n{"="*62}')
    print(f'  Done: {done} processed  |  With people: {with_ppl}/{len(existing)}')
    print(f'  Total profiles: {total_people}')
    print(f'  Saved -> {out_file}')
    print(f'\n  Next: node export_executives.js')


def main():
    args = sys.argv[1:]
    if not args or args[0] in ('-h', '--help'):
        print(__doc__); sys.exit(0)

    cmd = args[0]

    if cmd == 'list':
        data = load_json(DIR / 'companies_mega.json')
        conf = {e['name'] for e in load_json(DIR / 'confirmed_linkedin.json')}
        cats = {}
        for c in data:
            cat = c['category']
            if cat not in cats: cats[cat] = {'total': 0, 'with_li': 0}
            cats[cat]['total'] += 1
            if c['name'] in conf: cats[cat]['with_li'] += 1
        print(f'\n{"Category":<30} {"Total":>6}  {"w/ LinkedIn":>11}')
        print('-' * 52)
        for cat, v in sorted(cats.items(), key=lambda x: -x[1]['total']):
            print(f'  {cat:<28} {v["total"]:>6}  {v["with_li"]:>11}')
        return

    retry = (cmd == 'retry-zeros')
    cat   = '' if retry else cmd
    asyncio.run(run(cat, retry_zeros=retry))


if __name__ == '__main__':
    main()
