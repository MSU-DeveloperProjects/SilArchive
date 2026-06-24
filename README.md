# The Sil Archive

Static frontend plus a small Node API for guest access to PDFs stored in SharePoint.

The browser never receives the Microsoft Entra client secret. Guests use the static app, the static app calls the API, and the API privately calls Microsoft Graph.

## Architecture

```text
Guest browser -> static site on DigitalOcean Spaces -> Node API -> Microsoft Graph -> SharePoint PDFs
```

The app loads one SharePoint folder at a time. It does not crawl the whole 818 GB archive and does not download PDFs until a visitor opens one.

## Microsoft Entra Setup

Because guest access uses the backend, configure the app registration with **application permissions**, not delegated browser permissions.

Recommended tighter setup:

- `Sites.Selected` application permission
- Grant the app read access only to the `TheSilhouetteArchive` SharePoint site

Simpler broad setup:

- `Sites.Read.All` application permission
- `Files.Read.All` application permission
- Admin consent required

Rotate any client secret that was pasted into chat or browser code before production.

## Local Backend Setup

Create a local `.env` file from `.env.example` and put the real secret there:

```powershell
Copy-Item .env.example .env
notepad .env
```

Required values:

```text
TENANT_ID=52e54255-72b0-4649-951a-2de4c170009d
CLIENT_ID=be644f57-997f-49cd-9cff-86d67dd83b03
CLIENT_SECRET=your-secret-here
SHAREPOINT_HOSTNAME=mcmastersu.sharepoint.com
SHAREPOINT_SITE_PATH=/sites/TheSilhouetteArchive
SHAREPOINT_LIBRARY_NAME=Documents
SHAREPOINT_FOLDER_PATH=Past Volumes/Years
CORS_ALLOWED_ORIGINS=http://localhost:8080
```

Run the API:

```powershell
npm start
```

The API will listen on:

```text
http://localhost:8787
```

## Local Frontend Setup

In another terminal, serve the static frontend:

```powershell
python -m http.server 8080
```

Open:

```text
http://localhost:8080/
```

The frontend reads `config.js` and calls:

```js
api: {
  baseUrl: "http://localhost:8787"
}
```

## API Endpoints

```text
GET /api/health
GET /api/folder
GET /api/folder?folderId={sharepoint-drive-item-id}
GET /api/pdf?id={sharepoint-drive-item-id}
```

`/api/folder` returns only the configured root archive folder. Clicking a folder calls `/api/folder?folderId=...`. Clicking a PDF streams it through `/api/pdf?id=...`.

## Deploy Backend to DigitalOcean App Platform

1. Push this repo to GitHub.
2. Create a new DigitalOcean App Platform app from the repo.
3. Set the run command:

```text
npm start
```

4. Set environment variables from `.env.example` in App Platform.
5. Set `CORS_ALLOWED_ORIGINS` to your static site URL, for example:

```text
https://your-space-url-or-custom-domain
```

6. Deploy the app.
7. Copy the App Platform URL and update `config.js`:

```js
api: {
  baseUrl: "https://your-api-app.ondigitalocean.app"
}
```

## Deploy Frontend to DigitalOcean Spaces

Upload these static files to Spaces:

- `index.html`
- `styles.css`
- `app.js`
- `config.js`

Do not upload `.env`.