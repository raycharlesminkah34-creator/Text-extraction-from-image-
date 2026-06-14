import os
import time
import json
import sys
import re
from dotenv import load_dotenv
from pathlib import Path
import google.generativeai as genai
from openpyxl import Workbook
from openpyxl.utils import get_column_letter

load_dotenv()

GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY", "SORRY")
MODEL_NAMES = ["gemini-2.5-flash-lite", "gemini-2.5-flash"]
IMAGES_DIR = Path(__file__).parent/"images"

SUPPORTED_EXTENSIONS = {".jpg", ".jpeg", ".png", ".webp"}

STANDARD_PARAMETERS = [
    "URO",
    "BLD",
    "BIL",
    "KET",
    "GLU",
    "PRO",
    "pH",
    "NIT",
    "LEU",
    "S.G",
    "COLOR",
    "CLOUD"
]


EXTRACTION_PROMPT = """You are looking at a printout from an automated urine analyzer (Sysmex).

The screen header area contains a line like:
RACK:0001-02  ID:09673
NO. 00000002  Strip 11A
09/06/26 08:35

Extract these two identifiers specifically:
- "sample_id": the value that appears immediately after "ID:" (e.g. "09673", "G4593"). Do NOT use the RACK number or the date.
- "sample_number": the value that appears immediately after "NO." (e.g. "00000002").

Also extract ONLY the following result parameters and their values:
URO, BLD, BIL, KET, GLU, PRO, pH, NIT, LEU, CRE, S.G, COLOR, CLOUD

Return ONLY a valid JSON object (no markdown, no explanation, no code fences) with this structure:

{
  "sample_id": "<value after ID:, or null if not visible>",
  "sample_number": "<value after NO., or null if not visible>",
  "results": {
    "URO": "<value>",
    "BLD": "<value>",
    "BIL": "<value>",
    "KET": "<value>",
    "GLU": "<value>",
    "PRO": "<value>",
    "pH": "<value>",
    "NIT": "<value>",
    "LEU": "<value>",
    "CRE": "<value>",
    "S.G": "<value>",
    "COLOR": "<value>",
    "CLOUD": "<value>"
  }
}

Rules:
- Extract ONLY the 13 result parameters listed above. Do not include any other parameters (e.g. ignore ALB, P/C, A/C, RACK number, Strip type, or anything else on the printout).
- Some parameter names on the printout may have a leading "*" or "+" (e.g. "*GLU", "+BLD"). Ignore these markers entirely - report the parameter under its plain name (e.g. "GLU", "BLD") with no flag, marker, or note about it.
- For result values that use +/- semiquantitative notation, convert them as follows, dropping any unit shown alongside (e.g. "- mg/dL" -> "Negative", not "Negative mg/dL"):
  - "+-" -> "Trace"
  - "-" -> "Negative"
  - "1+" -> "Positive(+)"
  - "2+" -> "Positive(2+)"
  - "3+" -> "Positive(3+)"
  - "4+" -> "Positive(4+)"
- For numeric or descriptive values that are NOT +/- notation (e.g. pH, S.G, COLOR, CLOUD, or numeric concentrations with units), report the value exactly as printed - do not convert these.
- If a value is unreadable, use "UNREADABLE" as the value.
- If one of the 13 parameters is not present on the printout, use null as its value.
"""

def configure_gemini():
    if not GEMINI_API_KEY:
        raise ValueError("No Gemini API key set. Either set the GEMINI_API_KEY environment.")
    genai.configure(api_key=GEMINI_API_KEY)
    return True


def load_image(path: Path):
    with open(path, "rb") as file:
        return file.read()
    

def get_mime_type(image_path: Path):
    ext = Path(image_path).suffix.lower()
    return {
        ".jpg": "image/jpg",
        ".jpeg": "image/jpeg",
        ".png": "image/png",
        ".webp": "image/webp"
    }.get(ext, "image/jpeg")


def extract_image(model, image_path: Path, max_tries: int = 3):
    """Uses the model to perform text extraction"""

    image_bytes = load_image(image_path)
    mime_type = get_mime_type(image_path)

    for attempt in range(1, max_tries + 1):
        try:
            response = model.generate_content(
                [
                    EXTRACTION_PROMPT,
                    {"mime_type": mime_type, "data": image_bytes}
                ]
            )

            text = response.text.strip()

            if text.startswith("```"):
                text = text.split("```")[1]
                if text.startswith("json"):
                    text = text[len("json"):]
                text = text.strip()

            data = json.loads(text)
            return data
        
        except json.JSONDecodeError as e:
            print(f"[!] JSON parse error on attempt {attempt} for {image_path}: {e}")
            if attempt == max_tries:
                return {"sample_id": None, "date_time": None, "results": {}, "error": "JSON parse failed"}
            time.sleep(2)

        except Exception as e:
            error_str = str(e)
            if "429" in error_str or "quota" in error_str.lower():
                print(f"  [!] Quota exceeded for {image_path} — skipping retries.")
                return {"sample_id": None, "date_time": None, "results": {}, "error": "Quota exceeded"}
            
    
    print(f"  [!] Error on attempt {attempt} for {image_path}: {e}")
    if attempt == max_tries:
        return {"sample_id": None, "date_time": None, "results": {}, "error": str(e)}
    time.sleep(3)



def build_excel(all_results: list, output_file):
    wb = Workbook()
    ws = wb.active
    ws.title = "urinalysis.xlsx"

    headers = ["Sample_id", "Sample_no."] + STANDARD_PARAMETERS
    ws.append(headers)

    #Data rows
    for entry in all_results:
        data = entry["data"]
        results = data.get("results", {}) 

        row = [data.get("sample_id"), data.get("sample_number")]
        for param in STANDARD_PARAMETERS:
            value = results.get(param)
            row.append(value if value is not None else "")   

        ws.append(row)

    for col_idx, header in enumerate(headers, start=1):
        max_len = len(str(header))
        for row in ws.iter_rows(min_row=2, min_col=col_idx, max_col=col_idx):
            for cell in row:
                if cell.value:
                    max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 2, 30)
    
    wb.save(output_file)
    print(f"Saved results to {output_file}")

def natural_sort_key(path):
    return [int(text) if text.isdigit() else text.lower() 
            for text in re.split(r'(\d+)', path.stem)]

def main():
    configure_gemini()
    models = [genai.GenerativeModel(name) for name in MODEL_NAMES]

    if len(sys.argv) > 1:
        image_dir = Path(sys.argv[1])
    else:
        image_dir = Path(input("Enter the path to the images folder: ").strip())

    if not image_dir.exists() or not image_dir.is_dir():
        print(f"Folder not found: {image_dir}")
        return
    image_files = sorted([p for p in image_dir.iterdir() if p.suffix.lower() in SUPPORTED_EXTENSIONS], key=natural_sort_key)

    if not image_files:
        print(f"No images found in {image_dir}")
        return
    print(f"Found {len(image_files)}: processing...\n")


    all_results = []
    for i, image_path in enumerate(image_files, start=1):
        model = models[(i - 1) % len(models)]
        print(f"[{i}/{len(image_files)}] {image_path.name}")
        data = extract_image(model, image_path)
        all_results.append({"data": data})
        time.sleep(1)
    
    output_file = image_dir/"urinalysis.xlsx"
    build_excel(all_results, output_file)


main()


