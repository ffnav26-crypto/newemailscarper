"""
Flask Email Finder + Verifier
Single-file app. Usage:
1) pip install -r requirements.txt
2) python flask_email_scraper.py
3) Open http://127.0.0.1:5000/

Features:
- Accepts a search query (e.g. "exporters in delhi")
- Uses SerpApi or Bing (optional) if API key provided, otherwise falls back to DuckDuckGo HTML scraping
- Visits result pages, extracts emails with regex
- Verifies emails with MX lookup + SMTP connect (best-effort, may be blocked by remote servers)
- Displays results in a web table with copy buttons
- Allows downloading results as Excel
- Basic concurrency using asyncio + aiohttp

Notes & caveats:
- Respect robots.txt and site terms of service. Don't use this for unsolicited spam.
- SMTP verification is not 100% reliable and some mail servers block verification attempts.
- For production or large volume, use paid lead providers / official APIs (Hunter, Snov, ZeroBounce, etc.)

"""
from flask import Flask, request, render_template_string, send_file, jsonify
import asyncio
import aiohttp
import re
import pandas as pd
import io
import socket
import dns.resolver
import smtplib
from email.utils import parseaddr
from urllib.parse import quote_plus
import time

app = Flask(__name__)

# ----------------- Config -----------------
USER_AGENT = "Mozilla/5.0 (compatible; EmailFinderBot/1.0; +https://example.com)"
DEFAULT_TIMEOUT = 15
MAX_CONCURRENT_REQUESTS = 8
# Optional: set SERPAPI_KEY or BING_API_KEY in environment and implement API search
# For simplicity this example uses DuckDuckGo HTML search (no key)

# ----------------- Utilities -----------------
EMAIL_RE = re.compile(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}")

async def fetch(session, url):
    try:
        headers = {"User-Agent": USER_AGENT}
        async with session.get(url, timeout=DEFAULT_TIMEOUT, headers=headers) as resp:
            text = await resp.text()
            return text, url
    except Exception as e:
        return "", url

async def fetch_results(urls):
    emails = set()
    connector = aiohttp.TCPConnector(limit_per_host=MAX_CONCURRENT_REQUESTS)
    async with aiohttp.ClientSession(connector=connector) as session:
        tasks = [fetch(session, u) for u in urls]
        for fut in asyncio.as_completed(tasks):
            text, url = await fut
            found = set(EMAIL_RE.findall(text))
            for e in found:
                emails.add((e, url))
    return list(emails)

def duckduckgo_search(query, max_results=20):
    # Very lightweight scraping of DuckDuckGo "html" results
    q = quote_plus(query)
    base = f"https://html.duckduckgo.com/html/?q={q}"
    try:
        import requests
        r = requests.post(base, headers={"User-Agent": USER_AGENT}, timeout=DEFAULT_TIMEOUT)
        html = r.text
        # extract links
        links = re.findall(r'<a rel="nofollow" class="result__a" href="(.*?)"', html)
        if not links:
            # fallback: extract any http links
            links = re.findall(r'href="(https?://[^"]+)"', html)
        return links[:max_results]
    except Exception:
        return []

# ----------------- Verification -----------------

def has_mx(domain):
    try:
        answers = dns.resolver.resolve(domain, 'MX', lifetime=8)
        return [r.exchange.to_text() for r in answers]
    except Exception:
        return []


def smtp_check(email_address, from_address='verify@example.com'):
    # Best-effort SMTP check. Many servers will not allow this.
    name, addr = parseaddr(email_address)
    domain = addr.split('@')[-1]
    mxs = has_mx(domain)
    if not mxs:
        return False, 'no_mx'
    # try connect to first MX
    for mx in mxs:
        try:
            mx_host = mx.rstrip('.')
            server = smtplib.SMTP(timeout=8)
            server.connect(mx_host)
            server.helo('example.com')
            server.mail(from_address)
            code, resp = server.rcpt(addr)
            server.quit()
            # 250 or 251 indicates accepted
            if code in (250, 251):
                return True, 'accepted'
            else:
                return False, f'response_{code}'
        except Exception as e:
            continue
    return False, 'connect_failed'

# ----------------- Routes -----------------

INDEX_HTML = """
<!doctype html>
<title>Email Finder</title>
<meta name="viewport" content="width=device-width, initial-scale=1">
<link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/water.css@2/out/water.css">
<h1>Email Finder & Verifier</h1>
<p>Enter a search query (e.g. "exporters in delhi") and the app will search web results, extract emails, verify them, and show results. Use responsibly.</p>
<form id="searchForm" method="post" action="/search">
  <label>Query</label>
  <input name="query" required placeholder="exporters in delhi">
  <label>Max results (sites to visit)</label>
  <input name="max_results" type="number" value="20">
  <label>Verify emails?</label>
  <input type="checkbox" name="verify" checked>
  <button type="submit">Search</button>
</form>
<div id="results">{{ results_html|safe }}</div>
<script>
function copyText(t){ navigator.clipboard.writeText(t); alert('Copied: '+t); }
</script>
"""

RESULTS_TABLE = """
<h2>Results</h2>
<p>Found {{count}} unique emails.</p>
<button onclick="location.href='/download?token={{token}}'">Download Excel</button>
<table>
<thead><tr><th>Email</th><th>Source URL</th><th>Verified</th><th>Copy</th></tr></thead>
<tbody>
{% for e in emails %}
<tr>
  <td>{{e.email}}</td>
  <td><a href="{{e.source}}" target="_blank">open</a></td>
  <td>{{e.verified}}</td>
  <td><button onclick="navigator.clipboard.writeText('{{e.email}}')">Copy</button></td>
</tr>
{% endfor %}
</tbody>
</table>
"""

# small in-memory cache for excel data
EXCEL_CACHE = {}

@app.route('/')
def index():
    return render_template_string(INDEX_HTML, results_html='')

@app.route('/search', methods=['POST'])
def search():
    query = request.form.get('query')
    max_results = int(request.form.get('max_results') or 20)
    do_verify = bool(request.form.get('verify'))

    # 1) get search result links
    links = duckduckgo_search(query, max_results=max_results)
    if not links:
        return render_template_string(INDEX_HTML, results_html='<p>No search results found.</p>')

    # 2) fetch pages and extract emails
    loop = asyncio.new_event_loop()
    asyncio.set_event_loop(loop)
    emails_with_sources = loop.run_until_complete(fetch_results(links))

    # unique by email
    results = {}
    for email, src in emails_with_sources:
        results.setdefault(email.lower(), []).append(src)

    output = []
    for email, srcs in results.items():
        verified = 'skipped'
        detail = ''
        if do_verify:
            ok, info = smtp_check(email)
            verified = 'yes' if ok else f'no ({info})'
        output.append({'email': email, 'source': srcs[0], 'verified': verified})

    # Save to excel in memory
    df = pd.DataFrame(output)
    b = io.BytesIO()
    df.to_excel(b, index=False)
    b.seek(0)
    token = str(time.time())
    EXCEL_CACHE[token] = b.read()

    results_html = render_template_string(RESULTS_TABLE, emails=output, count=len(output), token=token)
    return render_template_string(INDEX_HTML, results_html=results_html)

@app.route('/download')
def download():
    token = request.args.get('token')
    data = EXCEL_CACHE.get(token)
    if not data:
        return 'No file', 404
    return send_file(io.BytesIO(data), download_name='emails.xlsx', as_attachment=True)

@app.route('/api/search')
def api_search():
    # simple JSON API
    q = request.args.get('q')
    max_results = int(request.args.get('max', 20))
    verify = request.args.get('verify', '1') == '1'
    links = duckduckgo_search(q, max_results=max_results)
    loop = asyncio.new_event_loop()
    asyncio.set_event_loop(loop)
    emails_with_sources = loop.run_until_complete(fetch_results(links))
    results = {}
    for email, src in emails_with_sources:
        results.setdefault(email.lower(), []).append(src)
    out = []
    for email, srcs in results.items():
        verified = False
        info = ''
        if verify:
            ok, info = smtp_check(email)
            verified = ok
        out.append({'email': email, 'sources': srcs, 'verified': verified, 'info': info})
    return jsonify(out)

if __name__ == '__main__':
    app.run(debug=True)
