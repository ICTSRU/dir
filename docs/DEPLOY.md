# Deployment — Companies Contact Directory v1.2
1. Open the backend Google Sheet (ID is set in `Code.gs` → `SHEET_ID`).
2. Extensions → Apps Script. Paste `Code.gs`; add an HTML file named `Index` and paste `Index.html`.
3. Run `setup` once and authorize (creates tabs `Companies`, `AccessLog`, `Lists`).
4. Deploy → New deployment → Web app → Execute as *User accessing the web app*, Access *Anyone within sr.edu.sa*. The `/exec` URL is the platform link.
5. Updating: replace the two files, then Deploy → Manage deployments → Edit → New version (URL stays the same).
Admins (delete rights): `ADMINS` array in `Code.gs`.
