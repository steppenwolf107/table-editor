# Security rules

- The Content-Security-Policy in `index.html` allows only the scripts in that file, by their hash. Run `python3 csp.py` after every change to a `<script>` in `index.html`, and commit the result. With an outdated hash the app does not start.
- Do not bring back `'unsafe-inline'` in `script-src`, and use no `onclick="…"` attributes and no `javascript:` links.
- Everything from a file, the clipboard or the network is untrusted. Escape it or clean it before it becomes HTML.
- All apps on this github.io address share one browser storage, so a hole in one app exposes the data of all.
