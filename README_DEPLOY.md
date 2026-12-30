# Kundli Sahi Hai — Vedic Jyotish Cloud API

Single-source Swiss Ephemeris (`pyswisseph`, Sidereal Lahiri) FastAPI service powering:
- **Website + PWA (`kundlisahihai.com`)**: `POST /api/preview` (fast free Kundali & Dasha preview)
- **n8n Workflow A**: `POST /api/full-kundali` (5-tab 100% color-coded Hindi `.xlsx` in Base64 + enriched AI JSON)
- **Direct Excel Download**: `POST /api/full-kundali/excel`

## Quick Deploy on Render.com (2–3 Minutes)
1. Unzip this folder on your computer.
2. Create a **Private** repository on [GitHub](https://github.com/new) named `kundli-sahi-hai-api` and upload all files from this folder.
3. Log in to [Render.com](https://dashboard.render.com) (using GitHub) → click **New +** → **Blueprint** (or **Web Service**).
4. Select `kundli-sahi-hai-api` → Render automatically detects `render.yaml` / `Dockerfile` and generates a secure `API_KEY`.
5. Click **Apply / Deploy** and wait 2–3 minutes until status shows **Live**.
6. Copy your live URL (e.g. `https://kundli-sahi-hai-api.onrender.com`) and your `API_KEY` (from Render → **Environment** tab).

## Quick Test
- Open `https://<your-render-url>/health` in your browser → should return `{"status": "ok", ...}`.
- Open `https://<your-render-url>/docs` in your browser → interactive Swagger UI to test `/api/preview` and `/api/full-kundali`.

## Sample JSON Body (for n8n HTTP Request Node)
```json
{
  "ticket_id": "KSH-20261230-001",
  "name": "Jaykishan Birla",
  "dob": "14 Feb 1980",
  "tob": "02:09:30 PM",
  "place": "Sikar, Rajasthan",
  "preferred_language": "Hindi",
  "question": "मेरा अगला 2 साल करियर कैसा रहेगा?"
}
```
Header for `/api/full-kundali`:
- `x-api-key`: `<your-API_KEY-from-Render>`
