# DG Auto — Excel Uploader

Small app to upload an Excel/CSV file, edit the first sheet in the browser and download the edited file.

## Prerequisites
- Node.js 18+ (LTS recommended)
- npm

## Quick setup

1. Clone the repository

```bash
git clone https://github.com/mahanth-ks-te/dg-auto-excel-upload.git
cd dg-auto-excel-upload
```

2. Install dependencies

```bash
# install root dev deps (concurrently)
npm install

# install backend and frontend deps (optional if using root install)
npm install --prefix backend
npm install --prefix frontend
```

3. Run (development)

This project includes a convenience script that runs backend and frontend together.

```bash
# runs backend (http://localhost:3000) and frontend (http://localhost:4200)
npm run dev
```

Or run only one side:

```bash
# backend only
npm run backend

# frontend only
npm run frontend
```

4. Build for production

```bash
# build frontend
npm --prefix frontend run build
```

## Local URLs
- Backend API: `http://localhost:3000` (health: `/health`) 
- Frontend dev server: `http://localhost:4200`

The frontend is configured to proxy `/api` requests to the backend (see `frontend/proxy.conf.json`).

## Notes
- Download filename sanitization and format selection are handled by the backend.
- No extra environment variables are required for local development.

If you want, I can add a short contribution section, CI configuration, or a development Dockerfile.
