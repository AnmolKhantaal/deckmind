# DeckMind

AI-powered presentation generator. Type a prompt → get a native PPTX in 30 seconds.

## Structure

```
DeckMind/
├── backend/          # FastAPI server + AI + PPTX renderer
│   ├── server.py     # 13 REST endpoints
│   ├── ai_service.py # Claude API calls
│   ├── prism.py      # PPTX renderer (20 slide types)
│   ├── requirements.txt
│   ├── Dockerfile
│   └── .env          # your ANTHROPIC_API_KEY (never commit this)
└── frontend/
    └── index.html    # single-file web app (no build step)
```

## Run locally

**Backend**
```bash
cd backend
pip install -r requirements.txt
# create .env with: ANTHROPIC_API_KEY=sk-ant-...
uvicorn server:app --host 0.0.0.0 --port 8001
```

**Frontend** — open `frontend/index.html` directly in your browser.

## API endpoints

| Method | Path | What it does |
|--------|------|--------------|
| GET | /health | Status check |
| POST | /generate | Prompt → PPTX |
| POST | /generate-from-doc | .docx/.pdf/.txt → PPTX |
| POST | /judge | Score a deck 0–100 |
| POST | /patch | Apply quick fixes → PPTX |
| POST | /chat-refine | Edit deck via instruction |
| POST | /generate-script | Presenter script .docx |
| POST | /brand-apply | Custom brand colors + font |
| POST | /remix | Rewrite for new audience |
| POST | /compress | Cut to target slide count |
| POST | /translate | Translate to any language |
| POST | /one-pager | Compress to 1 summary slide |
| GET | /last-slides | Get last generated slides JSON |

## Deploy

See DEPLOY.md for Railway, Render, and Netlify instructions.
