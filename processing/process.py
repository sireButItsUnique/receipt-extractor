# Imports ---------------------------------------------------------------------
import json
import time
from dotenv import load_dotenv
import os
from io import BytesIO
from pathlib import Path
import argparse
import base64
from datetime import datetime
from tqdm import tqdm

from excel import *
from openpyxl import Workbook

from PIL import Image
from pillow_heif import register_heif_opener

from google import genai


# Config ----------------------------------------------------------------------
load_dotenv()
register_heif_opener()

API_KEY = os.getenv("KEY")
DEFAULT_MODEL = "gemini-3.1-flash-lite"
IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".heic"}
MAX_PX = 1600
BATCH_SIZE = 8

# Helpers ---------------------------------------------------------------------
def encode_image(path):
    with Image.open(path) as img:
        img = img.convert("RGB")
        w, h = img.size
        scale = min(MAX_PX / max(w, h), 1.0)
        if scale < 1.0:
            img = img.resize((int(w * scale), int(h * scale)), Image.LANCZOS)
        buf = BytesIO()
        img.save(buf, format="JPEG", quality=90)
        return base64.b64encode(buf.getvalue()).decode("utf-8")


def collect_images(folder: Path):
    return sorted(p for p in folder.rglob("*") if p.suffix.lower() in IMAGE_EXTS)

def parse_date(date_str):
    """Return (year, month_name, day) or (None, None, raw_string) if unparseable."""
    if not date_str:
        return None, None, None
    try:
        dt = datetime.strptime(str(date_str)[:10], "%Y-%m-%d")
        return dt.year, dt.strftime("%B"), dt.day
    except ValueError:
        return None, None, date_str # put raw string in Day column as fallback


# LLM extraction --------------------------------------------------------------
PROMPT = """Extract relevant information from these receipt images.
Return a valid JSON object for each receipt in the images
There might be multiple reciepts, as such ALWAYS return an array of objects.
No explanation, no markdown, no extra text. Raw JSON ONLY.

List of Valid Codes:
- Capital Asset
- Advertising and promotion
- Bank fee
- Fuel
- Insurance
- License and membership
- Machine fee
- Meals and entertainment
- Office expenses
- Professional fee
- Property tax
- Remittance
- Rental
- Salary
- Sub-contracts
- Supplies
- Telephone
- Travel expenses
- Training expense
- Utilities
- Vehicle expenses
- Purchase
- Repairs and maintenance

Required schema for each receipt object:
{
  "source": "string",
  "vendor_name": "string",
  "date": "YYYY-MM-DD, or null",
  "subtotal": number_or_null,
  "tax": number_or_null,
  "total": number_or_null,
  "code": "Valid Code from list above, or 'Other/Unknown'",
}

Rules:
- For "source", use the exact filename provided in the request.
- Return an array of all receipts found across all images.
- All prices as plain numbers (e.g. 12.99 not "$12.99")
- If there is a debit/credit slip attached to the itemized reciept, treat both as one reciept if they represent the same transaction.
- If there is a negative, it is okay to return negative numbers (e.g. for refunds)
- If a field is not visible, use null
- If possible, try to infer and verify fields using the formula: subtotal + tax = total
- Do NOT include any text outside the JSON object

/no_think
"""

client = genai.Client(api_key=API_KEY)

def queryLLM(batch, prompt, max_retries=5):
    for attempt in range(max_retries + 1):
        try:
            images = [Image.open(path) for path in batch]
            file_map = "\n".join([f"Image {i+1} is named '{p.name}'" for i, p in enumerate(batch)])
            prompt = f"The following images are provided:\n{file_map}\n\n{prompt}"
            contents = [prompt] + images

            response = client.models.generate_content(
                model=DEFAULT_MODEL,
                contents=contents,
                config={"response_mime_type": "application/json"}
            )

            time.sleep(4)  # Respect free tier rate limit

            return {"status": "ok", "data": json.loads(response.text)}

        except Exception as e:
            err = str(e)
            retryable = any(code in err for code in ("503", "502", "429")) \
                        or any(word in err.lower() for word in ("busy", "unavailable", "overloaded"))

            if retryable and attempt < max_retries:
                wait = 5 * (2 ** attempt)  # 5s -> 10s -> 20s -> 40s -> 80s
                tqdm.write(f"\n  Retry {err[:80]}")
                tqdm.write(f"    Retry {attempt+1}/{max_retries} in {wait}s...")
                time.sleep(wait)
            else:
                return {"status": "error", "error": err}


# Excel builder -----------------------------------------------------------------------
def buildSheet(results, output_path):
    wb = Workbook()
 
    # Header
    ws = wb.active
    ws.title = "Receipts"
    ws.row_dimensions[1].height = 20
 
    # Col:      1       2        3        4      5       6              7        8      9      10      11
    headers = ["Order", "Year", "Month", "Day", "Date", "Description",  "Total", "GST", "Net", "Code", "Source"]
    for col, h in enumerate(headers, 1):
        style_header(ws.cell(row=1, column=col, value=h), align="left")
 
    # Data rows
    DATA_START = 2
    current_row = DATA_START
    okCnt = 0
    for result in results:

        # Error row: span Description column with the error message
        if result["status"] != "ok":
            alt = (current_row % 2 == 0)
            c = ws.cell(row=current_row, column=1, value=result["file"])
            style_cell(c, alt=alt)
            e = ws.cell(row=current_row, column=4, value=f"ERROR: {result.get('error', 'unknown')}")
            e.fill = ERROR_FILL
            e.font = ERROR_FONT
            e.border = THIN_BORDER
            current_row += 1
            continue
 
        # Make sure its a list in case model does a funny
        receipts = result["data"]
        if isinstance(receipts, dict):
            receipts = [receipts]   # safety: wrap if model returns single object

        # Normal row
        for receipt in receipts:
            alt = (current_row % 2 == 0)
            year, month, day = parse_date(receipt.get("date"))
            month = datetime.strptime(month, "%B").month if month else None
 
            row_data = [
                (1, current_row - 1,           None,          "center"),
                (2, year,                      None,          "left"),
                (3, month,                     None,          "left"),
                (4, day,                       None,          "left"),
                (5, receipt.get("date"),       None,          "center"),
                (6, receipt.get("vendor_name"),None,          "left"),
                (7, receipt.get("total"),      "#,##0.00",   "right"),
                (8, receipt.get("tax"),        "#,##0.00",   "right"),
                (9, receipt.get("subtotal"),   "#,##0.00",   "right"),
                (10, receipt.get("code"),      None,          "left"),
                (11, receipt.get("source"),    None,          "left")
            ]
 
            for col, val, fmt, align in row_data:
                style_cell(ws.cell(row=current_row, column=col, value=val), alt=alt, number_format=fmt, align=align)

            # Mark with error if cell is empty
            for col in range(1, 12):
                if ws.cell(row=current_row, column=col).value in (None, ""):
                    c = ws.cell(row=current_row, column=col)
                    c.border = THIN_BORDER
                    c.fill = WARN_FILL

                    if col == 8 and receipt.get("total") is not None and receipt.get("subtotal") is not None:
                        c.value = receipt.get("total") - receipt.get("subtotal")
                    elif col == 9 and receipt.get("total") is not None and receipt.get("tax") is not None:
                        c.value = receipt.get("total") - receipt.get("tax")
                    else:
                        c.fill = ERROR_FILL
                        c.font = ERROR_FONT
                        c.value = "MISSED"

            # Next row
            current_row += 1
            okCnt += 1

    autofit(ws)
 
    wb.save(output_path)
    return okCnt

# Program Entry -------------------------------------------------------------------------------------
def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--input", "-i", required=True)
    parser.add_argument("--output", "-o", default=None)
    parser.add_argument("--model", default=DEFAULT_MODEL)
    parser.add_argument("--resume", "-r", action="store_true")
    args = parser.parse_args()

    input_dir = Path(args.input)
    output_path = Path(args.output) if args.output else Path(f"output.xlsx")
    prompt = PROMPT

    images = collect_images(input_dir)
    if not images:
        print(f"No images found in {input_dir}")
        return

    # Resume: load previously saved JSON
    cache_file = output_path.with_suffix(".cache.json")
    cache = {}
    if args.resume and cache_file.exists():
        with open(cache_file) as f:
            cache = {r["file"]: r for r in json.load(f)}
        print(f"Resuming — {len(cache)} already done")

    ## Init print
    print(f"\n{'='*55}")
    print(f" Model: {args.model}")
    print(f" Input folder: {input_dir}")
    print(f" Using key: {API_KEY[:2]} [...] {API_KEY[-4:]}")
    print(f" Found: {len(images)} images  |  Pending: {len(images) - len(cache)}")
    print(f"{'='*55}\n")

    # Process images not in cache
    results = list(cache.values())
    errors = 0
    pending = [p for p in images if p.name not in cache]

    # Batch
    batches = [pending[i:i + BATCH_SIZE] for i in range(0, len(pending), BATCH_SIZE)]

    with tqdm(total=len(batches), unit="batch", dynamic_ncols=True) as bar:
        for i, batch_paths in enumerate(batches, start=1):
            
            # Update progress
            bar.set_description(f"Batch {i}/{len(batches)}")
            t0 = time.time()
            
            # Send all 8 paths to the function
            batch_result = queryLLM(batch_paths, prompt)
            
            # Figure out time per image for the progress bar
            elapsed_per_img = round((time.time() - t0) / len(batch_paths), 1)

            if batch_result["status"] == "ok":
                returned_data = batch_result["data"]
                
                # Filter results for each specific image in batch and append to results
                for img_path in batch_paths:
                    data = [r for r in returned_data if r.get("source") == img_path.name]
                    
                    results.append({
                        "status": "ok",
                        "data": data,
                        "file": img_path.name,
                        "elapsed_s": elapsed_per_img
                    })
            else:
                errors += len(batch_paths)
                for img_path in batch_paths:
                    results.append({
                        "status": "error",
                        "error": batch_result["error"],
                        "file": img_path.name,
                        "elapsed_s": elapsed_per_img
                    })

            bar.set_postfix(errors=errors)
            bar.update(1)

            # Save cache after every batch finishes
            with open(cache_file, "w") as f:
                json.dump(results, f, indent=2, ensure_ascii=False)
            

    # Final cache save
    with open(cache_file, "w") as f:
        json.dump(results, f, indent=2, ensure_ascii=False)

    # Build Excel
    print(f"\nBuilding Excel workbook: {output_path}")
    ok = buildSheet(results, output_path)

    total = len(results)
    avg_time = sum(r.get("elapsed_s", 0) for r in results) / total if total else 0

    # Summary print
    print(f"\n{'='*55}")
    print(f" {ok}/{total} processed successfully  |  {errors} errors")
    print(f" Avg: {avg_time:.1f}s/image")
    print(f" Output: {output_path.resolve()}")
    print(f"{'='*55}\n")

if __name__ == "__main__":
    main()