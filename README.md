# Companies Contact Directory — دليل بيانات الاتصال للشركات
Current version: **v3.2** · ITOC · IT Operations Center — Sulaiman Al Rajhi University

Arabic RTL web platform (Google Apps Script + Google Sheets) for contact data of companies, vendors and partners. Access: @sr.edu.sa only; every sign-in logged to the `AccessLog` tab.

## Access
Platform link (SRU accounts only): https://ictsru.github.io/dir/ → opens the Apps Script web app. The landing page (`index.html`) reads `VERSION` live.

## Automatic deployment
Every push to `main` that changes `src/`, `assets/` or `index.html` runs `.github/workflows/deploy.yml`:
1. bumps the version (x.9 → (x+1).0; manual run with *major* → x.0) in `VERSION`, `src/Code.gs`, `src/Index.html`, README
2. prepends a CHANGELOG entry built from the commit messages
3. `clasp push` + `clasp deploy` to the existing deployment (the `/exec` URL never changes)
4. commits a snapshot to `releases/vX.Y/`, tags `vX.Y`, publishes a GitHub Release with a zip

Required repository secrets: `CLASPRC_JSON`, `SCRIPT_ID`, `DEPLOYMENT_ID`. Never commit `.clasprc.json`.
Prerequisite: Apps Script API enabled at https://script.google.com/home/usersettings for the account in `CLASPRC_JSON`.

## Structure

| Path | Purpose |
|---|---|
| `src/` | Apps Script source (`Code.gs`, `Index.html`, `appsscript.json`) — edit here |
| `assets/logos/` | SRU, ICTD, ITOC logos |
| `docs/` | Sheet schema |
| `releases/vX.Y/` | Auto-generated per-version snapshots |
| `scripts/bump_version.py` | Version + changelog helper |
