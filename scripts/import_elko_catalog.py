"""Import the ELKO depot workbook into the HAWANA storefront catalog.

Reads the ELKO XLSX, extracts the product photos that are embedded as
floating images anchored to the MODELE column, normalises them for the web,
and merges the resulting ELKO products into ``src/data/catalog.json``.

ALSAMAH products already in the catalog are preserved untouched: only rows
whose ``brand`` is ELKO are replaced on each run, so the script is idempotent.

Usage::

    python scripts/import_elko_catalog.py
    python scripts/import_elko_catalog.py --dry-run
"""

from __future__ import annotations

import argparse
import collections
import io
import json
import re
import unicodedata
import zipfile
from pathlib import Path

try:  # hardened parser: the drawing XML comes from a supplier-supplied file
    from defusedxml import ElementTree as ET
except ImportError:  # pragma: no cover - fallback for bare environments
    from xml.etree import ElementTree as ET

import openpyxl
from PIL import Image

ROOT = Path(__file__).resolve().parents[1]
DEFAULT_INPUT = ROOT / "Les articles disponibles ELKO depot 17-08-2026.xlsx"
CATALOG = ROOT / "src" / "data" / "catalog.json"
IMAGE_DIR = ROOT / "public" / "assets" / "elko"
IMAGE_URL_BASE = "/assets/elko"
GENERATED_IMAGE_DIR = ROOT / "public" / "assets" / "elko-generated"
GENERATED_URL_BASE = "/assets/elko-generated"
REPORT = ROOT / "src" / "data" / "elko-import-report.json"

BRAND = "ELKO"
CANVAS = 900          # square output canvas, matches the storefront card ratio
CANVAS_BG = (235, 230, 220)  # #ebe6dc - the .product-image / .dialog-media background
MAX_UPSCALE = 3.2     # never blow a thumbnail up more than this
SUBJECT_FILL = 0.88   # share of the canvas the trimmed subject should occupy
LOWRES_MIN = 300      # source images smaller than this are flagged as low quality

NS = {
    "xdr": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
}
EMBED = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"

# Column layout of the ELKO workbook (1-indexed).
COL_DESC, COL_BARCODE, COL_COLOR, COL_SIZE = 3, 4, 5, 6
COL_COMPOSITION, COL_PRICE, COL_QTY = 7, 8, 9

SIZE_SPLIT = r"-\s*(?:XS|S|M|L|XL|XXL|2XL|3XL|4XL)\s*-"
SIZE_ORDER = ["XS", "S", "M", "L", "XL", "XXL", "2XL", "3XL", "4XL"]

SHEET_CATEGORY = {
    "MEN": ("homme", "Homme / ELKO"),
    "WOMEN": ("femme", "Femme / ELKO"),
}

COLORS = {
    "white": {
        "id": "blanc",
        "label": {"fr": "Blanc", "ar": "أبيض", "en": "White"},
        "hex": "#f5f5f0",
    },
    "black": {
        "id": "noir",
        "label": {"fr": "Noir", "ar": "أسود", "en": "Black"},
        "hex": "#1d1d1c",
    },
}

# The workbook labels every model in English. These are the shop-facing names.
MODELS = {
    "Boxer long leg": {
        "fr": "Boxer long", "ar": "بوكسر طويل", "en": "Long Leg Boxer",
        "short_fr": "Boxer long en coton, maintien souple et coupe nette.",
        "short_ar": "بوكسر طويل من القطن، بثبات مريح وقصّة أنيقة.",
        "short_en": "Long leg cotton boxer with a clean, steady fit.",
    },
    "Boxer brief": {
        "fr": "Boxer classique", "ar": "بوكسر كلاسيكي", "en": "Boxer Brief",
        "short_fr": "Boxer classique, coupe ajustée et confort quotidien.",
        "short_ar": "بوكسر كلاسيكي بقصّة محكمة وراحة يومية.",
        "short_en": "Classic boxer brief with an everyday, close fit.",
    },
    "Boxer brief 100% cotton": {
        "fr": "Boxer 100 % coton", "ar": "بوكسر قطن 100٪", "en": "100% Cotton Boxer Brief",
        "short_fr": "Boxer 100 % coton, respirant et doux au porter.",
        "short_ar": "بوكسر قطن 100٪، يسمح بالتهوية وناعم على البشرة.",
        "short_en": "Breathable 100% cotton boxer brief, soft to wear.",
    },
    "Boxer Short 100% cotton": {
        "fr": "Boxer court 100 % coton", "ar": "بوكسر قصير قطن 100٪", "en": "100% Cotton Short Boxer",
        "short_fr": "Boxer court en coton, léger et facile à porter.",
        "short_ar": "بوكسر قصير من القطن، خفيف وسهل الارتداء.",
        "short_en": "Short cotton boxer, light and easy to wear.",
    },
    "Men's slip 100% cotton": {
        "fr": "Slip homme 100 % coton", "ar": "سليب رجالي قطن 100٪", "en": "100% Cotton Men's Brief",
        "short_fr": "Slip homme en coton, l'essentiel du quotidien.",
        "short_ar": "سليب رجالي من القطن، أساسي ليومك.",
        "short_en": "Cotton men's brief, the everyday essential.",
    },
    "100% Cotton Crew Neck Short Sleeve": {
        "fr": "T-shirt col rond 100 % coton", "ar": "تي شيرت برقبة دائرية قطن 100٪",
        "en": "100% Cotton Crew Neck Tee",
        "short_fr": "T-shirt col rond en coton, coupe droite et tenue nette.",
        "short_ar": "تي شيرت برقبة دائرية من القطن، بقصّة مستقيمة وثبات أنيق.",
        "short_en": "Cotton crew neck tee with a straight, tidy cut.",
    },
    "100% Cotton V Neck Short Sleeve": {
        "fr": "T-shirt col V 100 % coton", "ar": "تي شيرت برقبة V قطن 100٪",
        "en": "100% Cotton V-Neck Tee",
        "short_fr": "T-shirt col V en coton, se porte seul ou en couche.",
        "short_ar": "تي شيرت برقبة V من القطن، يُلبس وحده أو كطبقة داخلية.",
        "short_en": "Cotton V-neck tee, worn alone or layered.",
    },
    "100% Cotton No Sleeve V-Neck": {
        "fr": "Débardeur col V 100 % coton", "ar": "قميص داخلي برقبة V قطن 100٪",
        "en": "100% Cotton V-Neck Tank",
        "short_fr": "Débardeur col V en coton, discret sous la chemise.",
        "short_ar": "قميص داخلي برقبة V من القطن، غير ظاهر تحت القميص.",
        "short_en": "Cotton V-neck tank that stays invisible under a shirt.",
    },
    "100% Cotton Tank Top": {
        "fr": "Débardeur 100 % coton", "ar": "قميص داخلي قطن 100٪", "en": "100% Cotton Tank Top",
        "short_fr": "Débardeur en coton, la base sous toutes les tenues.",
        "short_ar": "قميص داخلي من القطن، أساس لكل إطلالة.",
        "short_en": "Cotton tank top, the base layer under everything.",
    },
    "Women's slip": {
        "fr": "Slip femme", "ar": "سليب نسائي", "en": "Women's Brief",
        "short_fr": "Slip femme en coton, coupe nette et confort durable.",
        "short_ar": "سليب نسائي من القطن، بقصّة أنيقة وراحة تدوم.",
        "short_en": "Cotton women's brief with a clean cut and lasting comfort.",
    },
    "Long Sleeves": {
        "fr": "Haut manches longues", "ar": "توب بأكمام طويلة", "en": "Long Sleeve Top",
        "short_fr": "Haut à manches longues, chaud et près du corps.",
        "short_ar": "توب بأكمام طويلة، دافئ وملتصق بالجسم.",
        "short_en": "Long sleeve top, warm and close to the body.",
    },
    "Short Sleeves": {
        "fr": "Haut manches courtes", "ar": "توب بأكمام قصيرة", "en": "Short Sleeve Top",
        "short_fr": "Haut à manches courtes, souple et facile à superposer.",
        "short_ar": "توب بأكمام قصيرة، مرن وسهل التنسيق كطبقة.",
        "short_en": "Short sleeve top, supple and easy to layer.",
    },
    "Bretelles Wide Band": {
        "fr": "Top bretelles larges", "ar": "توب بحمالات عريضة", "en": "Wide Band Strap Top",
        "short_fr": "Top à bretelles larges, maintien confortable au quotidien.",
        "short_ar": "توب بحمالات عريضة، بثبات مريح طوال اليوم.",
        "short_en": "Wide band strap top with comfortable everyday support.",
    },
    "Top Bretelles": {
        "fr": "Top à bretelles", "ar": "توب بحمالات", "en": "Strap Top",
        "short_fr": "Top à bretelles fines, discret sous les vêtements.",
        "short_ar": "توب بحمالات رفيعة، غير ظاهر تحت الملابس.",
        "short_en": "Thin strap top that stays discreet under clothes.",
    },
}


def slugify(text: str) -> str:
    normalized = unicodedata.normalize("NFKD", text).encode("ascii", "ignore").decode("ascii")
    return re.sub(r"[^a-z0-9]+", "-", normalized.casefold()).strip("-") or "produit"


def clean(value) -> str:
    return " ".join(str(value).split()) if value is not None else ""


def model_of(description: str) -> str:
    return clean(re.split(SIZE_SPLIT, description)[0]).rstrip("-").strip()


def size_key(size: str) -> tuple[int, str]:
    upper = size.upper()
    return (SIZE_ORDER.index(upper) if upper in SIZE_ORDER else len(SIZE_ORDER), upper)


def read_anchors(zf: zipfile.ZipFile, drawing: str) -> dict[int, list[tuple[str, int]]]:
    """Map worksheet row -> [(media filename, rows covered by that image)]."""
    rel_path = f"xl/drawings/_rels/{drawing.split('/')[-1]}.rels"
    rels = ET.fromstring(zf.read(rel_path))
    targets = {r.get("Id"): r.get("Target").split("/")[-1] for r in rels}
    root = ET.fromstring(zf.read(drawing))

    spans: collections.Counter[str] = collections.Counter()
    placed: list[tuple[int, str]] = []
    for anchor in root:
        origin = anchor.find("xdr:from", NS)
        blip = anchor.find(".//a:blip", NS)
        if origin is None or blip is None:
            continue
        media = targets.get(blip.get(EMBED))
        if not media:
            continue
        row = int(origin.find("xdr:row", NS).text) + 1
        placed.append((row, media))
        spans[media] += 1

    by_row: dict[int, list[tuple[str, int]]] = collections.defaultdict(list)
    for row, media in placed:
        by_row[row].append((media, spans[media]))
    return by_row


def trim_border(image: Image.Image, tolerance: int = 14) -> Image.Image:
    """Drop the near-white margin so every subject fills its frame the same way."""
    greyscale = image.convert("L")
    mask = greyscale.point(lambda value: 255 if value < 255 - tolerance else 0)
    box = mask.getbbox()
    if not box:
        return image
    # Keep a small breathing margin around the subject.
    pad_x = max(2, (box[2] - box[0]) // 50)
    pad_y = max(2, (box[3] - box[1]) // 50)
    return image.crop(
        (
            max(0, box[0] - pad_x),
            max(0, box[1] - pad_y),
            min(image.width, box[2] + pad_x),
            min(image.height, box[3] + pad_y),
        )
    )


def normalise(raw: bytes) -> tuple[bytes, dict]:
    """Trim, then fit the photo onto a square white canvas at a consistent scale."""
    source = Image.open(io.BytesIO(raw))
    meta = {"sourceWidth": source.width, "sourceHeight": source.height}
    image = trim_border(source.convert("RGB"))
    meta["trimmedWidth"], meta["trimmedHeight"] = image.width, image.height

    # Fit the subject to a fixed share of the canvas so products look evenly
    # sized in the grid, but never upscale a thumbnail past MAX_UPSCALE.
    longest = max(image.width, image.height)
    target = min(round(CANVAS * SUBJECT_FILL), round(longest * MAX_UPSCALE))
    scale = target / longest
    resized = image.resize(
        (max(1, round(image.width * scale)), max(1, round(image.height * scale))),
        Image.LANCZOS,
    )

    canvas = Image.new("RGB", (CANVAS, CANVAS), CANVAS_BG)
    canvas.paste(resized, ((CANVAS - resized.width) // 2, (CANVAS - resized.height) // 2))

    buffer = io.BytesIO()
    canvas.save(buffer, format="WEBP", quality=88, method=6)
    meta["lowRes"] = min(source.width, source.height) < LOWRES_MIN
    return buffer.getvalue(), meta


def build(path: Path, write: bool) -> tuple[list[dict], list[dict]]:
    workbook = openpyxl.load_workbook(path, data_only=True)
    archive = zipfile.ZipFile(path)
    drawings = sorted(
        n for n in archive.namelist() if re.fullmatch(r"xl/drawings/drawing\d+\.xml", n)
    )

    products: dict[str, dict] = {}
    notes: list[dict] = []

    for index, sheet_name in enumerate(workbook.sheetnames):
        sheet = workbook[sheet_name]
        category, category_name = SHEET_CATEGORY.get(
            sheet_name.upper(), ("autres", f"ELKO / {sheet_name}")
        )
        anchors = read_anchors(archive, drawings[index]) if index < len(drawings) else {}

        groups: dict[tuple[str, str], list[dict]] = collections.OrderedDict()
        for row in range(2, sheet.max_row + 1):
            description = clean(sheet.cell(row, COL_DESC).value)
            if not description:
                continue
            colour = clean(sheet.cell(row, COL_COLOR).value).casefold()
            if colour not in COLORS:
                notes.append({"sheet": sheet_name, "row": row, "issue": f"couleur inconnue: {colour!r}"})
                continue
            groups.setdefault((model_of(description), colour), []).append(
                {
                    "row": row,
                    "size": clean(sheet.cell(row, COL_SIZE).value).upper(),
                    "qty": sheet.cell(row, COL_QTY).value or 0,
                    "price": sheet.cell(row, COL_PRICE).value,
                    "barcode": clean(sheet.cell(row, COL_BARCODE).value),
                    "composition": clean(sheet.cell(row, COL_COMPOSITION).value),
                }
            )

        for (model, colour), rows in groups.items():
            copy = MODELS.get(model)
            if not copy:
                notes.append({"sheet": sheet_name, "issue": f"modele sans traduction: {model!r}"})
                copy = {"fr": model, "ar": model, "en": model,
                        "short_fr": model, "short_ar": model, "short_en": model}

            # An image may be anchored on several rows of the same group; the
            # one covering the most rows is the group's real photo.
            tally: collections.Counter[str] = collections.Counter()
            for entry in rows:
                for media, span in anchors.get(entry["row"], []):
                    tally[media] += span
            media = tally.most_common(1)[0][0] if tally else None

            image_url = None
            image_kind = "missing"
            image_meta: dict = {}
            product_id = f"elko-{slugify(model)}"
            filename = f"{slugify(model)}-{COLORS[colour]['id']}.webp"
            generated_image = GENERATED_IMAGE_DIR / filename
            if media:
                payload, image_meta = normalise(archive.read(f"xl/media/{media}"))
                if write:
                    IMAGE_DIR.mkdir(parents=True, exist_ok=True)
                    (IMAGE_DIR / filename).write_bytes(payload)
                image_url = f"{IMAGE_URL_BASE}/{filename}"
                image_kind = "source"
                if image_meta.get("lowRes"):
                    notes.append({
                        "sheet": sheet_name, "product": model, "color": colour,
                        "issue": "photo source basse resolution",
                        "source": f"{image_meta['sourceWidth']}x{image_meta['sourceHeight']}",
                        "media": media,
                    })
            else:
                notes.append({"sheet": sheet_name, "product": model, "color": colour,
                              "issue": "aucune photo trouvee"})

            if generated_image.exists():
                image_url = f"{GENERATED_URL_BASE}/{filename}"
                image_kind = "generated"

            prices = [r["price"] for r in rows if isinstance(r["price"], (int, float))]
            price = prices[0] if prices else None
            if len(set(prices)) > 1:
                notes.append({"sheet": sheet_name, "product": model, "color": colour,
                              "issue": f"prix incoherents: {sorted(set(prices))}"})

            product = products.setdefault(
                product_id,
                {
                    "id": product_id,
                    "brand": BRAND,
                    "category": category,
                    "categoryName": category_name,
                    "name": {"fr": copy["fr"], "ar": copy["ar"], "en": copy["en"]},
                    "short": {"fr": copy["short_fr"], "ar": copy["short_ar"], "en": copy["short_en"]},
                    "description": {
                        "fr": copy["short_fr"], "ar": copy["short_ar"], "en": copy["short_en"],
                    },
                    "regularPrice": None,
                    "price": price,
                    "stock": 0,
                    "sizes": [],
                    "colors": [],
                    "purchasable": True,
                    "imageStatus": "source",
                    "sourcePage": None,
                    "variantCount": 0,
                    "missing": {"price": price is None, "category": False, "image": False},
                },
            )

            composition = next((r["composition"] for r in rows if r["composition"]), "")
            if composition:
                for language in ("fr", "ar", "en"):
                    text = product["description"][language]
                    if composition not in text:
                        product["description"][language] = f"{text} {composition}".strip()

            product["stock"] += sum(r["qty"] for r in rows)
            product["variantCount"] += len(rows)
            product["sizes"] = sorted(
                {*product["sizes"], *(r["size"] for r in rows if r["size"])}, key=size_key
            )
            product["colors"].append(
                {
                    **{k: v for k, v in COLORS[colour].items()},
                    "image": image_url,
                    "imageKind": image_kind,
                    "lifestyleImage": None,
                    "stock": sum(r["qty"] for r in rows),
                }
            )
            if image_url is None:
                product["missing"]["image"] = True
                product["imageStatus"] = "missing"
            elif image_kind == "generated":
                product["imageStatus"] = "generated"

    ordered = list(products.values())
    for product in ordered:
        product["colors"].sort(key=lambda c: c["id"])
        if product["price"] is None:
            product["purchasable"] = False
    return ordered, notes


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", type=Path, default=DEFAULT_INPUT)
    parser.add_argument("--dry-run", action="store_true", help="analyse without writing anything")
    args = parser.parse_args()

    write = not args.dry_run
    products, notes = build(args.input, write)
    generated_images = sum(
        1
        for product in products
        for color in product["colors"]
        if color.get("imageKind") == "generated"
    )

    catalog = json.loads(CATALOG.read_text(encoding="utf-8"))
    kept = [p for p in catalog if p.get("brand") != BRAND]
    merged = kept + products

    if write:
        CATALOG.write_text(
            json.dumps(merged, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
        )
        REPORT.write_text(
            json.dumps(
                {
                    "source": args.input.name,
                    "products": len(products),
                    "variants": sum(p["variantCount"] for p in products),
                    "units": sum(p["stock"] for p in products),
                    "generatedImages": generated_images,
                    "notes": notes,
                },
                ensure_ascii=False,
                indent=2,
            )
            + "\n",
            encoding="utf-8",
        )

    print(f"{'DRY RUN - ' if args.dry_run else ''}ELKO: {len(products)} produits, "
          f"{sum(p['variantCount'] for p in products)} variantes, "
          f"{sum(p['stock'] for p in products):,.0f} unites")
    print(f"catalogue: {len(kept)} conserves + {len(products)} ELKO = {len(merged)}")
    images = sum(1 for p in products for c in p["colors"] if c["image"])
    print(f"images: {images} ecrites dans {IMAGE_DIR.relative_to(ROOT)}")
    print(f"images generees utilisees: {generated_images} depuis {GENERATED_IMAGE_DIR.relative_to(ROOT)}")
    if notes:
        print(f"\n{len(notes)} remarques:")
        for note in notes:
            print("  -", json.dumps(note, ensure_ascii=False))


if __name__ == "__main__":
    main()
