"""Generate conceptual architectural renderings for the Central Ave project.

Uses Gemini 3 Pro Image Preview (Nano Banana Pro) with Marvin's flyer + the
site satellite aerial as reference inputs. Outputs two conceptual renderings
at different scales (Path A micro + Path B assemblage).
"""
import os
from pathlib import Path

from google import genai
from google.genai import types

API_KEY = os.environ.get("GEMINI_API_KEY")
if not API_KEY:
    raise RuntimeError("GEMINI_API_KEY is required")
MODEL = "gemini-3-pro-image-preview"

HERE = Path(__file__).parent
PROJECT = HERE.parent
ASSETS = PROJECT / "assets"
OUT_DIR = ASSETS / "renderings"
OUT_DIR.mkdir(exist_ok=True)

flyer_bytes = (ASSETS / "marvin-flyer.png").read_bytes()
aerial_bytes = (ASSETS / "SCR-20260414-jzrz.jpeg").read_bytes()

client = genai.Client(api_key=API_KEY)

PROMPTS = {
    "path-a-micro-hotel": (
        "Generate a conceptual architectural rendering of a 5-story boutique micro-hotel "
        "on a narrow urban corner lot in Cincinnati's West End, Central Avenue at West Liberty Street. "
        "Approximately 24 guest rooms total, with a ground-floor Ollie's Trolley restaurant. "
        "Type III wood-over-podium construction. Masonry and brick base at sidewalk level, "
        "lighter cladding on upper floors, tall windows on the street walls. "
        "Corner position with double frontage. Modern-but-contextual architecture that respects "
        "the neighborhood's late-19th-century industrial character. Late afternoon light, "
        "visible pedestrian activity, street trees. Conceptual architectural presentation rendering "
        "quality — soft colors, painterly but precise, not photorealistic. "
        "Use the satellite aerial image to understand site context and scale (the site is the "
        "highlighted corner parcel). Reference the other rendering image for the general "
        "architectural character direction, but scale the building down to 5 stories."
    ),
    "path-b-assemblage-boutique": (
        "Generate a conceptual architectural rendering of an 8-story boutique hotel with "
        "ground-floor Ollie's Trolley restaurant at 1601-1607 Central Avenue, West End Cincinnati. "
        "This is the full assemblage version — approximately 70 guest keys, built on an assembled "
        "parcel that extends west along West Liberty Street. Urban streetwall typology. "
        "Masonry base transitioning to lighter cladding above, large punched windows, "
        "ground-floor restaurant with outdoor terrace along West Liberty Street. "
        "Corner entry on Central Avenue, canopy and signage for Ollie's Trolley. "
        "Modern-contextual architecture suitable for a historic West End block. "
        "Warm evening light, active streetscape with pedestrians, neighborhood ambience. "
        "Conceptual architectural presentation rendering quality — painterly, refined, "
        "soft atmosphere, not photorealistic. Use the satellite aerial image to understand "
        "site context — the building sits on the full north side of the block between Central "
        "Avenue and the alley to the west. Reference the other rendering image for the general "
        "architectural character direction — similar proportions and scale."
    ),
}

for slug, prompt in PROMPTS.items():
    print(f"\n→ Generating: {slug}")
    try:
        response = client.models.generate_content(
            model=MODEL,
            contents=[
                types.Part.from_bytes(data=flyer_bytes, mime_type="image/png"),
                types.Part.from_bytes(data=aerial_bytes, mime_type="image/jpeg"),
                prompt,
            ],
            config=types.GenerateContentConfig(
                response_modalities=["IMAGE"],
            ),
        )
    except Exception as e:
        print(f"  error: {e}")
        continue

    saved = 0
    for candidate in response.candidates or []:
        for part in candidate.content.parts:
            if hasattr(part, "inline_data") and part.inline_data and part.inline_data.data:
                data = part.inline_data.data
                mime = getattr(part.inline_data, "mime_type", "") or ""
                if isinstance(data, str):
                    import base64
                    data = base64.b64decode(data)
                ext = "jpg" if "jpeg" in mime or "jpg" in mime else "png"
                out = OUT_DIR / f"{slug}.{ext}"
                out.write_bytes(data)
                print(f"  saved: {out}  ({len(data):,} bytes, {mime})")
                saved += 1
            elif hasattr(part, "text") and part.text:
                print(f"  text: {part.text[:200]}")
    if saved == 0:
        print(f"  ⚠ no image returned for {slug}")

print("\ndone.")
