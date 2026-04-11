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

# CHANGE THIS BASED ON YOUR FILE PATHS
path_to_repo= '/Users/aidenfockens/Documents'

IMAGE_FOLDER = f"{path_to_repo}/radio/records/"
OUTPUT_EXCEL = f"{path_to_repo}/radio/records.xlsx"



IMAGE_EXTENSIONS = {".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tiff"}

# Discogs rate limit: 60 requests/min for authenticated users
DISCOGS_DELAY_SECONDS = 1.1

# Gemini rate limit: ~15 requests/min for free tier
GEMINI_DELAY_SECONDS = 4.0  # ~15 requests/min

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
    "Ambient": "-X",  # Grouped with NCP
    "Various Artists": "-VA",
}

# ---------------------------------------------------------------------------
def setup_gemini():
    genai.configure(api_key=GEMINI_API_KEY)
    return genai.GenerativeModel("gemini-2.5-flash")

ACCEPTED_CONDITIONS = [
    "Near Mint",
    "Very Good",
    "Good",
    "Poor",
]

GEMINI_PROMPT = """
You are an expert vinyl record analyst. Examine this image of a vinyl record or its sleeve/cover.

Use only one of these physical condition labels when you answer: Near Mint, Very Good, Good, Poor.

Definitions:
- Near Mint: Looks to have never been played.
- Very Good: Light signs of use.
- Good: Used and played starting to show scratches.
- Poor: Rough, cracked, or just bad condition.

Extract the following information and return it as valid JSON ONLY (no markdown, no extra text):
{
"artist": "Artist or band name, or null if unreadable",
"album": "Album or record title, or null if unreadable",
"catalog_number":"Catalog number written in sharpie on a colored dot sticker in the top left corner of the record (e.g. 'RS-1', 'MCA-1234'), or null if none",
"label": "Record label name (e.g. 'Columbia', 'Blue Note'), or null",
"condition": "One of: Near Mint, Very Good, Good, Poor, or null if uncertain",
"sticker_number": "The small number written in sharpie on a sticker near the top of the image, or null if none.",
"comments": "Only handwritten notes written directly below the word 'Comments' on the front white label. Return only that note text and nothing else. Null if none."
}

Be concise. For condition, assess scratches, scuffs, label damage, and sleeve wear.
If the image shows both the record and sleeve, assess both.
"""

def analyze_image_with_gemini(model, image_path: Path) -> dict:
    """Send image to Gemini Flash and extract record info."""
    try:
        time.sleep(GEMINI_DELAY_SECONDS)  # Respect rate limit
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


def normalize_comments(comments: str | None) -> str | None:
    if not comments:
        return None
    normalized = " ".join(str(comments).split())
    if not normalized:
        return None
    lower = normalized.lower()
    if lower in ("none", "no comment", "no comments", "n/a", "na", "not applicable", "null", "nil", "nothing"):
        return None
    return normalized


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

    output_path = Path(output_excel)
    processed_filenames = set()
    existing_df = None

    # Load any existing Excel workbooks in the same output folder to avoid reprocessing images.
    if output_path.parent.exists():
        excel_files = sorted(output_path.parent.glob("*.xlsx"))
        for excel_file in excel_files:
            try:
                df_existing = pd.read_excel(excel_file, engine="openpyxl")
                if "Filename" in df_existing.columns:
                    processed_filenames.update(
                        str(name) for name in df_existing["Filename"].dropna()
                    )
                    print(f"Loaded {len(df_existing)} records from {excel_file.name}")
                else:
                    print(f"Skipping {excel_file.name}: no 'Filename' column found.")

                if excel_file == output_path:
                    existing_df = df_existing
            except Exception as e:
                print(f"Warning: unable to read {excel_file.name}: {e}")

    if processed_filenames:
        print(f"Found {len(processed_filenames)} already-processed image(s) in existing Excel file(s).\n")
    else:
        print("No existing processed records found. Starting fresh.\n")

    print(f"Found {len(images)} image(s). Starting processing...\n")

    model = setup_gemini()
    rows = []

    for i, img_path in enumerate(images, 1):
       # if img_path.name in processed_filenames:
       #     print(f"[{i}/{len(images)}] {img_path.name} - already processed, skipping.")
       #     continue

        print(f"[{i}/{len(images)}] {img_path.name}")

        # Step 1: Vision analysis
        print("  → Gemini: analysing image...")
        gemini_data = analyze_image_with_gemini(model, img_path)
        artist   = gemini_data.get("artist")
        album    = gemini_data.get("album")
        cat_num  = gemini_data.get("catalog_number")
        condition = gemini_data.get("condition")
        sticker_number = gemini_data.get("sticker_number")
        comments  = normalize_comments(gemini_data.get("comments"))

        # Normalize values
        artist = f'"{artist.title()}"' if artist else None
        album = f'"{album.title()}"' if album else None
        comments = f"-{comments}-" if comments else None

        if condition:
            normalized = str(condition).strip().title()
            if "near mint" in normalized.lower() or normalized == "Mint":
                condition = "Near Mint"
            elif "very good" in normalized.lower():
                condition = "Very Good"
            elif normalized.lower() == "good":
                condition = "Good"
            elif "poor" in normalized.lower() or "bad" in normalized.lower() or "rough" in normalized.lower():
                condition = "Poor"
            else:
                condition = None
        else:
            condition = None

        if condition:
            condition = f'"{condition}"'

        try:
            sticker_number = int(str(sticker_number).strip()) if sticker_number not in (None, "") else None
        except ValueError:
            sticker_number = None

        print(f"     Artist: {artist} | Album: {album} | Cat#: {cat_num}")

        # Step 2: Discogs lookup
        print("  → Discogs: fetching metadata...")
        discogs_data = search_discogs(artist, album, cat_num)
        print(f"     Year: {discogs_data['release_date']} | Genre: {discogs_data['genre']}")

        rows.append({
            "Filename":      img_path.name,
            "Sticker Number": sticker_number,
            "Artist":        artist,
            "Album":         album,
            "Release Date":  discogs_data["release_date"],
            "Genre":         discogs_data["genre"],
            "Condition":     condition,
            "Comments":      comments,
        })
        print()

    if not rows:
        print("No new images to process. Existing Excel already contains all found filenames.")
        return

    new_df = pd.DataFrame(rows)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    if existing_df is not None:
        final_df = pd.concat([existing_df, new_df], ignore_index=True)
    else:
        final_df = new_df

    final_df = final_df.drop(columns=["Discogs URL"], errors="ignore")

    if "Sticker Number" in final_df.columns:
        final_df["Sticker Number"] = pd.to_numeric(
            final_df["Sticker Number"], errors="coerce"
        ).astype("Int64")
        final_df = final_df.sort_values(
            ["Sticker Number", "Filename"], na_position="last"
        ).reset_index(drop=True)

    final_df.to_excel(output_excel, index=False, engine="openpyxl")

    print(f"✓ Done! {len(rows)} new record(s) written to:\n  {output_excel}")



def test_gemini_rate_limit(image_path: str, max_requests: int = 200):
    """
    Calls Gemini repeatedly on ONE image to find real rate limits.
    """
    print("\n🚀 Starting Gemini rate limit test...\n")

    model = setup_gemini()
    img = Image.open(image_path)

    success = 0
    failures = 0
    start_time = time.time()

    for i in range(max_requests):
        try:
            t0 = time.time()

            response = model.generate_content([GEMINI_PROMPT, img])
            _ = response.text  # force evaluation

            dt = time.time() - t0
            success += 1

            print(f"[{i+1}] ✅ Success ({dt:.2f}s)")

        except Exception as e:
            failures += 1
            print(f"[{i+1}] ❌ FAILED: {e}")

            # Stop if we hit rate limit
            if "429" in str(e) or "quota" in str(e).lower():
                print("\n🛑 RATE LIMIT HIT")
                break

    total_time = time.time() - start_time

    print("\n📊 RESULTS:")
    print(f"Total attempts: {success + failures}")
    print(f"Successful: {success}")
    print(f"Failed: {failures}")
    print(f"Total time: {total_time:.2f}s")
    if success > 0:
        print(f"Avg time/request: {total_time / success:.2f}s")
        print(f"Requests per minute: {(success / total_time) * 60:.2f}")







if __name__ == "__main__":
    process_folder(IMAGE_FOLDER, OUTPUT_EXCEL) 