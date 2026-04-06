"""
decode_record.py
Processes a folder of record images using:

Google Gemini Flash (free) → reads label text, condition, comments from photo
Discogs API (free) → authoritative metadata (release date, genre, etc.)
pandas + openpyxl → writes results to Excel

Setup:

Install Miniconda (if you don't have conda already):
Download from: https://www.anaconda.com/download/success
Run the installer, then restart your terminal.
Verify with: conda --version

Create and activate a dedicated conda environment (keeps your work env untouched):
conda create -n radio python=3.11 -y
conda activate radio

Install dependencies:
pip install google-generativeai requests pandas openpyxl Pillow

To deactivate when done:
conda deactivate

API Keys:
GEMINI_API_KEY → https://aistudio.google.com (free, no credit card)
DISCOGS_TOKEN → discogs.com > Settings > Developers > Generate Token (free)
"""

import os
import json
import time
import requests
import pandas as pd
import google.generativeai as genai
from PIL import Image
from pathlib import Path

# ---------------------------------------------------------------------------
# CONFIGURATION — fill these in or set as environment variables
# ---------------------------------------------------------------------------
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "AIzaSyCdrzQIj_H1H1LAgMIPuvBuofmcexdDOLg")
DISCOGS_TOKEN = os.getenv("DISCOGS_TOKEN", "uCXwGHSRqBtkAQCyCzYpedJOicSCvIjmhJZAmVem")

IMAGE_FOLDER = r"/Users/aidenfockens/Documents/radio/records/"
OUTPUT_EXCEL = r"/Users/aidenfockens/Documents/radio/records.xlsx"

IMAGE_EXTENSIONS = {".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tiff"}

# Discogs rate limit: 60 requests/min for authenticated users
DISCOGS_DELAY_SECONDS = 1.1

# Genre-to-symbol mapping
GENRE_SYMBOLS = {
    # Core Genres
    "Jazz": "-Z",
    "Country": "-4",
    "Blues": "-5",
    "Rock": "-6",
    "Pop": "-P",
    "Metal": "-M",
    "Hip Hop": "-U",
    "Reggae": "-R",
    "Electronic": "-EL",
    "Folk": "-F",
    "World": "-I",
    # Subgenres and Related Categories
    "Funk": "-U",  # Grouped with Hip Hop
    "Soul": "-U",  # Grouped with Hip Hop
    "Latin": "-P",  # Grouped with Pop
    # Classical and Easy Listening
    "Classical": "-EZ",
    "Easy Listening": "-EZ",
    "Stage & Screen": "-EZ",
    "Soundtrack": "-EZ",
    "Children's": "-EZ",
    # Miscellaneous
    "NCP": "-X",
    "Non-Music": "-X",
    "Experimental": "-X",
    "Ambient": "-EL",  # Grouped with Electronic
    "Various Artists": "-VA",
}

# ---------------------------------------------------------------------------
def setup_gemini():
    genai.configure(api_key=GEMINI_API_KEY)
    return genai.GenerativeModel("gemini-2.5-flash")

GEMINI_PROMPT = """
You are an expert vinyl record analyst. Examine this image of a vinyl record or its sleeve/cover.

Extract the following information and return it as valid JSON ONLY (no markdown, no extra text):
{
"artist": "Artist or band name, or null if unreadable",
"album": "Album or record title, or null if unreadable",
"catalog_number":"Label catalog number (e.g. 'RS-1', 'MCA-1234'), or null",
"label": "Record label name (e.g. 'Columbia', 'Blue Note'), or null",
"condition": "Physical condition: Mint / Near Mint / Very Good Plus / Very Good / Good / Fair / Poor — based on visible wear",
"comments": "Any handwritten notes, stickers, stamps, price tags, or other annotations visible on the record or sleeve. null if none."
}

Be concise. For condition, assess scratches, scuffs, label damage, and sleeve wear.
If the image shows both the record and sleeve, assess both.
"""

def analyze_image_with_gemini(model, image_path: Path) -> dict:
    """Send image to Gemini Flash and extract record info."""
    try:
        img = Image.open(image_path)
        response = model.generate_content([GEMINI_PROMPT, img])
        text = response.text.strip()

        # Strip markdown code fences if present
        if text.startswith("```"):
            text = text.split("```")[1]
            if text.startswith("json"):
                text = text[4:]

        return json.loads(text)

    except json.JSONDecodeError:
        print(f"  ⚠ Gemini returned non-JSON for {image_path.name}, storing raw text.")
        return {"artist": None, "album": None, "catalog_number": None,
                "label": None, "condition": None, "comments": response.text[:300]}
    except Exception as e:
        print(f"  ✗ Gemini error for {image_path.name}: {e}")
        return {"artist": None, "album": None, "catalog_number": None,
                "label": None, "condition": None, "comments": f"ERROR: {e}"}

def search_discogs(artist: str, album: str, catalog_number: str = None) -> dict:
    """
    Search Discogs for authoritative metadata.
    Returns dict with release_date, genre, style, country, discogs_url.
    """
    empty = {"release_date": None, "genre": None, "style": None,
             "country": None, "discogs_url": None}

    headers = {
        "Authorization": f"Discogs token={DISCOGS_TOKEN}",
        "User-Agent": "RecordCatalogScript/1.0"
    }

    # Build query — prefer catalog number if available (most precise)
    params = {}
    if catalog_number:
        params = {"catno": catalog_number, "type": "release"}
    elif artist and album:
        params = {"artist": artist, "release_title": album, "type": "release"}
    elif artist:
        params = {"artist": artist, "type": "release"}
    else:
        return empty

    try:
        time.sleep(DISCOGS_DELAY_SECONDS)  # Respect rate limit
        r = requests.get(
            "https://api.discogs.com/database/search",
            params=params,
            headers=headers,
            timeout=10
        )
        r.raise_for_status()
        results = r.json().get("results", [])

        if not results:
            # Fallback: try just artist + album without catalog number
            if catalog_number and (artist or album):
                return search_discogs(artist, album, catalog_number=None)
            return empty

        top = results[0]
        return {
            "release_date": f"-{top.get('year')}" if top.get("year") else None,
            "genre":        " -".join([GENRE_SYMBOLS.get(g, g) for g in top.get("genre", [])]),
            "style":        ", ".join(top.get("style", [])),
            "country":      top.get("country"),
            "discogs_url":  f"https://www.discogs.com{top.get('uri', '')}"
        }

    except requests.HTTPError as e:
        print(f"  ⚠ Discogs HTTP error: {e}")
        return empty
    except Exception as e:
        print(f"  ⚠ Discogs error: {e}")
        return empty

def process_folder(image_folder: str, output_excel: str):
    folder = Path(image_folder)
    if not folder.exists():
        raise FileNotFoundError(f"Image folder not found: {image_folder}")

    images = [f for f in sorted(folder.iterdir())
              if f.suffix.lower() in IMAGE_EXTENSIONS]

    if not images:
        print(f"No supported images found in {image_folder}")
        return

    print(f"Found {len(images)} image(s). Starting processing...\n")

    model = setup_gemini()
    rows = []

    for i, img_path in enumerate(images, 1):
        print(f"[{i}/{len(images)}] {img_path.name}")

        # Step 1: Vision analysis
        print("  → Gemini: analysing image...")
        gemini_data = analyze_image_with_gemini(model, img_path)
        artist   = gemini_data.get("artist")
        album    = gemini_data.get("album")
        cat_num  = gemini_data.get("catalog_number")
        condition = gemini_data.get("condition")
        comments  = gemini_data.get("comments")

        # Format artist, album, and condition
        artist = f'"{artist.title()}"' if artist else None
        album = f'"{album.title()}"' if album else None
        condition = f'"{condition}"' if condition else None
        comments = f"-{comments}-" if comments else None

        print(f"     Artist: {artist} | Album: {album} | Cat#: {cat_num}")

        # Step 2: Discogs lookup
        print("  → Discogs: fetching metadata...")
        discogs_data = search_discogs(artist, album, cat_num)
        print(f"     Year: {discogs_data['release_date']} | Genre: {discogs_data['genre']}")

        rows.append({
            "Filename":     img_path.name,
            "Artist":       artist,
            "Album":        album,
            "Release Date": discogs_data["release_date"],
            "Genre":        discogs_data["genre"],
            "Condition":    condition,
            "Comments":     comments,
            "Discogs URL":  discogs_data["discogs_url"],
        })
        print()

    # Step 3: Write to Excel
    df = pd.DataFrame(rows)
    output_path = Path(output_excel)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    df.to_excel(output_excel, index=False, engine="openpyxl")

    print(f"✓ Done! {len(rows)} records written to:\n  {output_excel}")

if __name__ == "__main__":
    process_folder(IMAGE_FOLDER, OUTPUT_EXCEL)