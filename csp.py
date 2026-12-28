#!/usr/bin/env python3
"""Allows exactly the scripts written in index.html and no others.

Run after every change to a <script> in index.html:  python3 csp.py
Check only, changes nothing:                         python3 csp.py --check
Without this step the browser refuses the changed script and the app does not start.
"""
import base64, hashlib, os, re, sys

FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'index.html')
with open(FILE, encoding='utf-8', newline='') as f: page = f.read()
# The browser turns every line break into \n before it compares
text = page.replace('\r\n', '\n').replace('\r', '\n')
scripts = [m[2] for m in re.finditer(r'<script\b([^>]*)>(.*?)</script\s*>', text, re.S | re.I) if not re.search(r'\bsrc\s*=', m[1])]
hashes = ["'sha256-" + base64.b64encode(hashlib.sha256(s.encode()).digest()).decode() + "'" for s in scripts]

rule = re.search(r'(http-equiv="Content-Security-Policy" content="[^"]*?script-src )([^;"]*)', page)
if not rule or not hashes: sys.exit('No Content-Security-Policy or no script found in index.html')
others = [x for x in rule[2].split() if x != "'unsafe-inline'" and not x.startswith("'sha256-")]
new = page[:rule.start(2)] + ' '.join(dict.fromkeys(hashes + others)) + page[rule.end(2):]

if new == page: print('up to date,', len(hashes), 'scripts')
elif '--check' in sys.argv: sys.exit('index.html has changed scripts: run python3 csp.py')
else:
    with open(FILE, 'w', encoding='utf-8', newline='') as f: f.write(new)
    print('updated,', len(hashes), 'scripts')
