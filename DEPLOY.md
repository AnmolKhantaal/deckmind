# Deploying DeckMind

Three options ranked by effort: Railway (5 min), Render (10 min), self-host (manual).

---

## Option 1 — Railway (easiest, $5/mo, no cold starts)

1. Push your repo to GitHub (exclude `.env` — it's in `.gitignore`)
2. Go to railway.app → New Project → Deploy from GitHub repo
3. Select the repo → set **Root Directory** to `backend`
4. Add environment variable: `ANTHROPIC_API_KEY` = your key
5. Railway auto-detects the Dockerfile and deploys
6. Copy the generated URL (e.g. `https://deckmind-backend.up.railway.app`)
7. Open `frontend/index.html`, change line:
   ```js
   const API = "https://deckmind-backend.up.railway.app";
   ```
8. Host `frontend/index.html` on Netlify (drag & drop at netlify.com/drop)

---

## Option 2 — Render (free tier, sleeps after 15min idle)

1. Push to GitHub
2. render.com → New → Web Service → connect repo
3. Set **Root Directory** to `backend`
4. Build command: `pip install -r requirements.txt`
5. Start command: `uvicorn server:app --host 0.0.0.0 --port $PORT`
6. Add env var: `ANTHROPIC_API_KEY`
7. Free tier URL: `https://your-app.onrender.com`
8. Update `const API` in `frontend/index.html`
9. Drop `frontend/index.html` on netlify.com/drop

**Note:** Free tier sleeps — first request after idle takes ~30s to wake up.

---

## Option 3 — Share just the frontend (backend runs locally)

If you want to demo to someone on the same network:

1. Find your local IP:
   ```
   ipconfig   (Windows)
   ```
2. Start backend:
   ```
   uvicorn server:app --host 0.0.0.0 --port 8001
   ```
3. In `frontend/index.html` change:
   ```js
   const API = "http://192.168.1.X:8001";   // your local IP
   ```
4. Send them the `index.html` file — they open it in a browser,
   it calls your machine's backend over the local network.

---

## Option 4 — GitHub repo share (others run it themselves)

```bash
cd DeckMind
git init
git add .
git commit -m "DeckMind MVP"
gh repo create deckmind --public --push
```

Share the GitHub URL. Anyone can clone, add their own `ANTHROPIC_API_KEY`
to `backend/.env`, and run it locally.

---

## CORS

The backend already has `allow_origins=["*"]` so any frontend domain
can call it. For production, restrict this in `server.py`:

```python
allow_origins=["https://your-netlify-app.netlify.app"]
```
