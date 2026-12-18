"""Slide visuals: crop a diagram out of an uploaded photo, find an image online, or generate one.

Every function returns a bool / filename and never raises, so one failed picture never breaks the deck.
Order used for each slide (see resolve): the model's first choice, then the fallbacks.
"""
import base64, io, json, os, threading, uuid
from pathlib import Path
from urllib import parse, request as urlrequest

from PIL import Image

import rag

IMAGE_MODEL = os.getenv("IMAGE_MODEL", "gemini-2.5-flash-image")
MAX_GEN = int(os.getenv("MAX_GENERATED_PER_DECK", "4"))     # image generation costs money/quota
UA = "SlideCraft/1.0 (internal presentation tool)"
MAX_BYTES = 8 * 1024 * 1024
_lock = threading.Lock()


def _save(img, path):
    if img.mode in ("RGBA", "LA", "P"):                       # flatten transparency onto white
        img = img.convert("RGBA"); bg = Image.new("RGB", img.size, "white"); bg.paste(img, mask=img.split()[-1]); img = bg
    img = img.convert("RGB"); img.thumbnail((1600, 1600)); img.save(path, "JPEG", quality=88)


def _get(url, accept="*/*"):
    req = urlrequest.Request(url, headers={"User-Agent": UA, "Accept": accept})
    with urlrequest.urlopen(req, timeout=20) as r:
        data = r.read(MAX_BYTES + 1)
    if len(data) > MAX_BYTES:
        raise ValueError("too large")
    return data


# 1) crop a figure out of an uploaded photo ------------------------------------------------------
def crop(src, box, out):
    try:
        img = Image.open(src).convert("RGB"); W, H = img.size
        y0, x0, y1, x1 = [max(0.0, min(1000.0, float(v))) for v in box]
        if y1 <= y0 or x1 <= x0:
            return False
        frac = (x1 - x0) * (y1 - y0) / 1e6
        if frac < 0.03 or frac > 0.80:                        # too tiny, or basically the whole page
            return False
        px, py = (x1 - x0) * 0.03, (y1 - y0) * 0.03           # small margin so labels are not cut
        l, t = max(0, (x0 - px) / 1000 * W), max(0, (y0 - py) / 1000 * H)
        r, b = min(W, (x1 + px) / 1000 * W), min(H, (y1 + py) / 1000 * H)
        if r - l < 200 or b - t < 150:
            return False
        _save(img.crop((int(l), int(t), int(r), int(b))), out)
        return True
    except Exception as e:
        print("crop failed:", e); return False


# 2) find an image online -------------------------------------------------------------------------
def _commons(query):
    """Wikimedia Commons: free, no key, openly licensed. Good for diagrams and real photos."""
    qs = parse.urlencode({"action": "query", "format": "json", "generator": "search", "gsrsearch": f"{query} filetype:bitmap",
                          "gsrnamespace": 6, "gsrlimit": 10, "prop": "imageinfo", "iiprop": "url|size|mime", "iiurlwidth": 1280})
    pages = json.loads(_get("https://commons.wikimedia.org/w/api.php?" + qs)).get("query", {}).get("pages", {}).values()
    urls = []
    for p in sorted(pages, key=lambda p: p.get("index", 0)):
        ii = (p.get("imageinfo") or [{}])[0]
        if ii.get("mime") in ("image/jpeg", "image/png") and ii.get("width", 0) >= 600 and ii.get("height", 0) >= 400:
            urls.append(ii.get("thumburl") or ii.get("url"))
    return urls


def _google(query):
    """Google Programmable Search (image search). Needs GOOGLE_API_KEY and GOOGLE_CSE_ID in .env."""
    key, cx = os.getenv("GOOGLE_API_KEY", "").strip(), os.getenv("GOOGLE_CSE_ID", "").strip()
    if not (key and cx):
        return []
    qs = parse.urlencode({"key": key, "cx": cx, "q": query, "searchType": "image", "num": 6, "imgSize": "large", "safe": "active"})
    return [i["link"] for i in json.loads(_get("https://www.googleapis.com/customsearch/v1?" + qs)).get("items", [])]


def search(query, out):
    for finder in (_commons, _google):
        try:
            urls = finder(query)
        except Exception as e:
            print(f"{finder.__name__} failed: {e}"); continue
        for u in urls[:5]:
            try:
                img = Image.open(io.BytesIO(_get(u, "image/*")))
                img.load()
                if img.width >= 500 and img.height >= 300:
                    _save(img, out); return True
            except Exception:
                continue
    return False


# 3) generate an image ---------------------------------------------------------------------------
def generate(prompt, out):
    text = (f"Create a clean, simple educational illustration for a presentation slide: {prompt}. "
            "Flat vector style, plain light background, no text, no letters, no labels, no watermark.")
    payload = {"contents": [{"parts": [{"text": text}]}], "generationConfig": {"responseModalities": ["TEXT", "IMAGE"]}}
    try:
        reply = rag.call_gemini(f"{IMAGE_MODEL}:generateContent", payload, tries=2, timeout=90)
        for p in reply["candidates"][0]["content"]["parts"]:
            d = p.get("inlineData") or p.get("inline_data")
            if d:
                _save(Image.open(io.BytesIO(base64.b64decode(d["data"]))), out); return True
    except Exception as e:
        print("generate failed:", e)
    return False


def _take_gen(budget):
    with _lock:
        if budget["gen"] <= 0:
            return False
        budget["gen"] -= 1; return True


def resolve(v, folder: Path, n, title, budget):
    """Turn the model's 'visual' hint for slide n into a saved jpg. Returns the file name or None."""
    if not isinstance(v, dict):
        return None
    name = f"v{n}_{uuid.uuid4().hex[:5]}.jpg"; out = folder / name
    q = str(v.get("query") or v.get("prompt") or title)[:200]
    p = str(v.get("prompt") or v.get("query") or title)[:300]
    src = v.get("source")
    if src == "crop":
        try:
            if crop(folder / f"{int(v['image'])}.jpg", v["box"], out): return name
        except Exception:
            pass
    if src in ("crop", "search") and search(q, out): return name
    if src in ("crop", "search", "generate") and _take_gen(budget) and generate(p, out): return name
    if src == "generate" and search(q, out): return name
    return None


def fetch_one(mode, text, folder: Path, n):
    """For the editor buttons: 'search' or 'generate' one picture from the user's own words."""
    name = f"v{n}_{uuid.uuid4().hex[:5]}.jpg"; out = folder / name
    ok = search(text, out) if mode == "search" else generate(text, out)
    return name if ok else None
