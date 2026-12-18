# SlideCraft: prompt + images -> PowerPoint

1. Install Python 3.10+ and run:
   ```
   python -m venv .venv && source .venv/bin/activate   # Windows: .venv\Scripts\activate
   pip install -r requirements.txt
   cp .env.example .env     # then add your Gemini API key
   uvicorn main:app --reload
   ```
2. Open http://127.0.0.1:8000

Flow: add a prompt and/or images (book page photos work: the model reads the text) ->
**Generate outline** -> edit slides -> **Download .pptx**.

PDFs use RAG (`rag.py`, LangChain): type a topic to get slides on it, or leave the prompt empty for an overview.

Layout: `main.py` (API + PPTX builder), `static/index.html` (UI). Add themes in `THEMES` in `main.py`
(colors, fonts, accent bar position); the page picks them up automatically from `/api/config`.

**Limits** (all in `.env`): `MAX_SLIDES` (default `0` = no limit), `MAX_IMAGES` (default 40 photos per deck),
`SLIDES_PER_CALL` (default 12). Decks longer than `SLIDES_PER_CALL` are planned first (one call for every slide
title), then written in batches, so very large decks take a few minutes. Photos can be added in several rounds and
removed individually; each slide also has an "Upload picture" button for your own image.
Next steps: user accounts, project storage (Postgres + S3), more layouts, PDF export, background job queue.

## Deploying for all employees

1. In `.env` set `APP_USERS` (one `name:password` per employee), a long random `SECRET_KEY`,
   and your `GEMINI_API_KEY`. Keep `.env` private; never commit it.
2. Run with Docker on any server or cloud: `docker compose up -d --build` (site on port 8000).
3. Put HTTPS in front (Nginx, Caddy, or your cloud load balancer), then set `HTTPS_ONLY=1`.
4. Uploads and generated files are deleted automatically after `KEEP_HOURS`.
   Each employee can make `DAILY_LIMIT` decks per day (counter resets if the app restarts).

Hosting options: internal VM (point a name like slides.company.local at it), AWS/Azure/GCP
container services, or Render/Railway (deploy from the Dockerfile; mount a volume for uploads).
Run a single worker; for many users or several servers, move limits and sessions to Redis
and use company single sign-on (Microsoft Entra ID or Google) in place of `APP_USERS`.

## Pictures: your images vs. extra pictures

A **Pictures** option on the form (default **Auto**) decides what happens to uploaded images:

| Option | Result |
|---|---|
| Put my images on the slides, nothing else | Each uploaded image is shown whole on the slide it fits best. No other pictures. |
| My images + other relevant pictures | Your images on their slides; other slides get pictures found online or generated. |
| Only extract the data | Images are read for their text and diagrams. No pictures on any slide. |
| Read my images, add other pictures | Default: uploads are source material; diagrams are cropped, or pictures found/generated. |

**Auto** reads the prompt ("add this image in the ppt", "only extract the data", "add my image and also other images"),
using a small model call with a phrase-matching fallback. Every uploaded image is used exactly once in the two "my images"
modes; if there are more images than slides, extra slides are added and you are told.
