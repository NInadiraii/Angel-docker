"""
legal_extract.py
================
Medical Chronology Extractor — Personal Injury Law Firm Tool
Senior Full-Stack Engineer & Legal-Tech Consultant build.

Stack:
  - PDF Engine : PyMuPDF (fitz)
  - Intelligence: Anthropic Claude API (claude-sonnet-4-6)
  - Output      : Markdown table, CSV/Excel (.xlsx), JSON log

Usage:
  python legal_extract.py --pdf path/to/records.pdf --output ./output
  python legal_extract.py --demo           # generates a mock PDF and runs full pipeline
"""

import os
import re
import json
import argparse
import textwrap
from pathlib import Path
from datetime import datetime

# ── Third-party (install via requirements.txt) ──────────────────────────────
try:
    import fitz                          # PyMuPDF
except ImportError:
    raise SystemExit("Missing: pip install pymupdf")

try:
    import anthropic
except ImportError:
    raise SystemExit("Missing: pip install anthropic")

try:
    import pandas as pd
except ImportError:
    raise SystemExit("Missing: pip install pandas openpyxl")


# ════════════════════════════════════════════════════════════════════════════
#  CONFIGURATION
# ════════════════════════════════════════════════════════════════════════════

MODEL          = "claude-sonnet-4-6"
PAGES_PER_CHUNK = 10          # Pages sent per API call — tune for token limits
MAX_TOKENS     = 4096          # Max tokens per API response

SYSTEM_PROMPT = """You are a Medical-Legal Analyst specializing in Personal Injury chronologies
for US-based law firms. Your job is to extract every clinical encounter from medical records.

Return ONLY a JSON array. Each element must have these exact keys:
  date          - MM/DD/YYYY (use "Unknown" if not found)
  provider      - Provider or facility name
  encounter_type- e.g., ER Visit, MRI, Physical Therapy, Office Visit, Surgery, Chiropractic
  findings      - 1-2 bullet points of OBJECTIVE clinical data only (diagnoses, imaging results,
                  ROM limitations, fractures, herniations). Be concise. No narrative.
  page_ref      - Exact PDF page number(s) where this encounter appears (from the tags provided)
  tag           - ONE of: L (Liability), C (Causation), D (Damages)
                  L = establishes the accident/incident occurred
                  C = links injury to the accident
                  D = documents ongoing harm, treatment costs, impairment

Rules:
- If a note is handwritten and illegible, set findings to "[Illegible]"
- Do NOT invent data. If unsure, omit the entry.
- Do NOT wrap in markdown fences — return raw JSON only."""


# ════════════════════════════════════════════════════════════════════════════
#  MOCK PDF GENERATOR  (demo mode — no real records needed)
# ════════════════════════════════════════════════════════════════════════════

def generate_mock_pdf(output_path: str) -> str:
    """
    Creates a realistic 6-page mock medical record PDF for demo purposes.
    Returns the path to the generated file.
    """
    doc = fitz.open()
    pages = [
        # Page 1 — ER Report
        {
            "title": "EMERGENCY DEPARTMENT REPORT",
            "content": textwrap.dedent("""\
                Patient: Jane Doe          DOB: 03/15/1985
                MRN: 00123456              Date of Service: 01/08/2024

                CHIEF COMPLAINT: Motor vehicle accident. Patient presents via EMS following
                rear-end collision on Highway 101.

                PHYSICAL EXAM:
                - Cervical spine: Tenderness at C4-C6, reduced ROM, muscle spasm noted
                - Lumbar: Tenderness at L4-L5
                - No loss of consciousness reported

                ASSESSMENT & PLAN:
                Diagnosis: Cervical strain, Lumbar strain, Rule out fracture
                - Cervical collar applied
                - Ordered: Cervical X-Ray, Lumbar X-Ray
                - Prescribed: Ibuprofen 800mg TID, Flexeril 10mg QHS
                - Follow up with PCP in 1 week

                Attending: Dr. Michael Torres, MD
                Mercy General Hospital — Emergency Department
            """),
        },
        # Page 2 — Radiology
        {
            "title": "RADIOLOGY REPORT — X-RAY",
            "content": textwrap.dedent("""\
                Patient: Jane Doe          Date: 01/08/2024
                Referring Physician: Dr. Torres

                STUDY: Cervical Spine AP/Lateral; Lumbar Spine AP/Lateral

                FINDINGS:
                Cervical Spine:
                  - No acute fracture or dislocation identified
                  - Straightening of normal cervical lordosis consistent with muscle spasm
                  - Mild degenerative changes at C5-C6 (pre-existing)

                Lumbar Spine:
                  - No acute fracture identified
                  - Disc space narrowing at L4-L5

                IMPRESSION:
                  1. Cervical muscle spasm with loss of lordosis — acute finding
                  2. No acute osseous abnormality
                  3. Pre-existing degenerative changes C5-C6 and L4-L5

                Radiologist: Dr. Susan Park, MD
                Mercy Radiology Associates
            """),
        },
        # Page 3 — PCP Follow-up
        {
            "title": "PRIMARY CARE OFFICE VISIT",
            "content": textwrap.dedent("""\
                Patient: Jane Doe          Date of Service: 01/15/2024
                Provider: Dr. Angela Kim, MD — Pacific Family Medicine

                REASON FOR VISIT: Follow-up post-MVA (01/08/2024)

                SUBJECTIVE: Patient reports persistent neck pain 7/10, headaches daily,
                lower back pain 6/10. Unable to return to work as a dental hygienist
                due to inability to maintain prolonged cervical posture.

                OBJECTIVE:
                - Cervical ROM: Flexion 30° (normal 50°), Extension 20° (normal 60°)
                - Lumbar ROM: Forward flexion 50° (normal 90°)
                - Positive Spurling's test bilateral
                - Paraspinal muscle tenderness C4-C6, L4-L5

                ASSESSMENT:
                1. Cervical radiculopathy — new onset post-MVA
                2. Lumbar strain, acute

                PLAN:
                - Refer to Physical Therapy 3x/week x 6 weeks
                - Order MRI Cervical Spine without contrast
                - Order MRI Lumbar Spine without contrast
                - Continue Ibuprofen 800mg TID, add Gabapentin 300mg TID
            """),
        },
        # Page 4 — MRI Report
        {
            "title": "MRI REPORT — CERVICAL & LUMBAR SPINE",
            "content": textwrap.dedent("""\
                Patient: Jane Doe          Date: 01/22/2024
                Ordering Physician: Dr. Angela Kim, MD

                STUDY: MRI Cervical Spine without contrast
                       MRI Lumbar Spine without contrast

                CERVICAL FINDINGS:
                  C4-C5: Posterior disc herniation with mild cord contact. No myelopathy.
                  C5-C6: Broad-based disc herniation with left foraminal stenosis and
                         compression of the left C6 nerve root.
                  C6-C7: Disc bulge, no significant stenosis.

                LUMBAR FINDINGS:
                  L4-L5: Disc herniation with moderate left lateral recess stenosis
                  L5-S1: Disc bulge with mild bilateral foraminal stenosis

                IMPRESSION:
                  1. C5-C6 disc herniation with left C6 nerve root compression
                  2. C4-C5 disc herniation with cord contact
                  3. L4-L5 disc herniation with moderate stenosis
                  4. Findings are consistent with acute traumatic injury superimposed
                     on mild pre-existing degenerative changes.

                Radiologist: Dr. James Liu, MD — Advanced Imaging Center
            """),
        },
        # Page 5 — Physical Therapy Progress Note
        {
            "title": "PHYSICAL THERAPY — PROGRESS NOTE",
            "content": textwrap.dedent("""\
                Patient: Jane Doe          Date: 02/05/2024
                Therapist: Ryan Nguyen, DPT — ActiveCare Physical Therapy

                SESSION: 6 of 18 (started 01/25/2024)

                SUBJECTIVE: Patient reports improvement from 7/10 to 5/10 neck pain.
                Headaches reduced to 3x/week. Low back pain 5/10, unchanged.

                OBJECTIVE:
                - Cervical Flexion improved: 30° → 40°
                - Cervical Extension improved: 20° → 30°
                - Lumbar flexion: 50° → 60°
                - Manual therapy: Grade III cervical mobilization performed
                - Therapeutic exercise: Core stabilization, cervical strengthening

                ASSESSMENT: Patient making slow but measurable progress.
                Still unable to perform full job duties.

                PLAN: Continue 3x/week PT. Re-evaluate in 4 weeks.
                Home exercise program provided.
            """),
        },
        # Page 6 — Orthopedic Specialist
        {
            "title": "ORTHOPEDIC SURGERY CONSULTATION",
            "content": textwrap.dedent("""\
                Patient: Jane Doe          Date of Service: 03/10/2024
                Provider: Dr. Robert Chen, MD — Spine & Orthopedic Specialists

                REFERRAL: Dr. Kim — persistent cervical radiculopathy despite conservative care

                HISTORY: MVA 01/08/2024. Completed 6 weeks PT with incomplete resolution.
                Continued left arm numbness, tingling to fingers. Neck pain 6/10.

                PHYSICAL EXAM:
                - Spurling's test: Positive left (reproduces left arm radicular symptoms)
                - Left grip strength: 3/5 (right 5/5)
                - Sensation diminished C6 distribution left upper extremity
                - Reflexes: Left biceps reflex diminished

                MRI REVIEW: Confirms C5-C6 herniation with left C6 nerve root compression.

                ASSESSMENT:
                1. Left C6 radiculopathy secondary to C5-C6 disc herniation
                2. Failed conservative treatment

                PLAN:
                - Recommend C5-C6 cervical epidural steroid injection (CESI)
                - If no improvement in 6 weeks, surgical consultation for ACDF C5-C6
                - Work status: Restricted duty, max 2 hours cervical posture per day

                Dr. Robert Chen, MD — Board Certified Orthopedic Spine Surgeon
            """),
        },
    ]

    for page_data in pages:
        page = doc.new_page(width=612, height=792)  # Letter size
        y = 50
        # Title
        page.insert_text((50, y), page_data["title"], fontsize=14, fontname="helv")
        y += 30
        page.insert_text((50, y), "─" * 70, fontsize=8, fontname="helv")
        y += 20
        # Body — insert line by line
        for line in page_data["content"].splitlines():
            page.insert_text((50, y), line, fontsize=9, fontname="helv")
            y += 14

    doc.save(output_path)
    doc.close()
    print(f"[DEMO] Mock PDF generated: {output_path}")
    return output_path


# ════════════════════════════════════════════════════════════════════════════
#  PDF TEXT EXTRACTION  (page-aware)
# ════════════════════════════════════════════════════════════════════════════

def extract_pages(pdf_path: str) -> list[dict]:
    """
    Extract text from each page of the PDF.
    Returns a list of {"page_num": int, "text": str}.
    """
    doc = fitz.open(pdf_path)
    pages = []
    for i, page in enumerate(doc, start=1):
        text = page.get_text("text").strip()
        pages.append({"page_num": i, "text": text if text else "[No extractable text — possible image/scan]"})
    doc.close()
    print(f"[PDF] Extracted {len(pages)} pages from {pdf_path}")
    return pages


# ════════════════════════════════════════════════════════════════════════════
#  CHUNKING STRATEGY  (context window management)
# ════════════════════════════════════════════════════════════════════════════

def chunk_pages(pages: list[dict], chunk_size: int = PAGES_PER_CHUNK) -> list[list[dict]]:
    """Split page list into batches to stay within token limits."""
    return [pages[i:i + chunk_size] for i in range(0, len(pages), chunk_size)]


def format_chunk_for_api(chunk: list[dict]) -> str:
    """
    Format a batch of pages into a tagged string for the API.
    Each page is wrapped with <page_num=N>...</page_num=N> so the model
    can accurately report page references.
    """
    parts = []
    for p in chunk:
        parts.append(f"<page_num={p['page_num']}>\n{p['text']}\n</page_num={p['page_num']}>")
    return "\n\n".join(parts)


# ════════════════════════════════════════════════════════════════════════════
#  AI EXTRACTION ENGINE
# ════════════════════════════════════════════════════════════════════════════

def extract_encounters_from_chunk(client: anthropic.Anthropic, chunk_text: str) -> list[dict]:
    """
    Send a single page-chunk to Claude and parse the returned JSON array.
    Returns a list of encounter dicts (empty list on failure).
    """
    user_message = (
        "Extract every clinical encounter from the following medical record pages. "
        "Return a JSON array only.\n\n"
        f"{chunk_text}"
    )

    try:
        response = client.messages.create(
            model=MODEL,
            max_tokens=MAX_TOKENS,
            system=SYSTEM_PROMPT,
            messages=[{"role": "user", "content": user_message}],
        )
        raw = response.content[0].text.strip()

        # Strip any accidental markdown fences
        raw = re.sub(r"^```[a-z]*\n?", "", raw)
        raw = re.sub(r"\n?```$", "", raw)

        encounters = json.loads(raw)
        return encounters if isinstance(encounters, list) else []

    except json.JSONDecodeError as e:
        print(f"[WARN] JSON parse error in chunk: {e}")
        return []
    except anthropic.APIError as e:
        print(f"[ERROR] Anthropic API error: {e}")
        return []


def run_extraction(pdf_path: str, api_key: str) -> list[dict]:
    """
    Full extraction pipeline:
      1. Extract page text
      2. Chunk pages
      3. Send each chunk to Claude
      4. Collect and deduplicate encounters
    """
    client = anthropic.Anthropic(api_key=api_key)
    pages   = extract_pages(pdf_path)
    chunks  = chunk_pages(pages, PAGES_PER_CHUNK)
    all_encounters = []

    for idx, chunk in enumerate(chunks, start=1):
        page_range = f"{chunk[0]['page_num']}–{chunk[-1]['page_num']}"
        print(f"[AI]  Processing chunk {idx}/{len(chunks)} (pages {page_range})...")
        chunk_text  = format_chunk_for_api(chunk)
        encounters  = extract_encounters_from_chunk(client, chunk_text)
        all_encounters.extend(encounters)
        print(f"       → {len(encounters)} encounter(s) found")

    # Sort chronologically (Unknown dates go to end)
    def sort_key(e):
        try:
            return datetime.strptime(e.get("date", ""), "%m/%d/%Y")
        except ValueError:
            return datetime.max

    all_encounters.sort(key=sort_key)
    print(f"[AI]  Total encounters extracted: {len(all_encounters)}")
    return all_encounters


# ════════════════════════════════════════════════════════════════════════════
#  OUTPUT GENERATORS
# ════════════════════════════════════════════════════════════════════════════

def to_markdown(encounters: list[dict]) -> str:
    """Generate a professional Markdown table."""
    header = (
        "| Date | Provider/Facility | Encounter Type | Key Findings & Impressions "
        "| Page Ref | Tag |\n"
        "| :--- | :--- | :--- | :--- | :--- | :--- |"
    )
    rows = []
    for e in encounters:
        findings = e.get("findings", "").replace("\n", " ")
        row = (
            f"| {e.get('date','Unknown')} "
            f"| {e.get('provider','Unknown')} "
            f"| {e.get('encounter_type','Unknown')} "
            f"| {findings} "
            f"| p. {e.get('page_ref','?')} "
            f"| [{e.get('tag','D')}] |"
        )
        rows.append(row)
    return header + "\n" + "\n".join(rows)


def to_csv_excel(encounters: list[dict], output_dir: Path, base_name: str):
    """Generate CSV and Excel (.xlsx) files."""
    records = []
    for e in encounters:
        records.append({
            "Date":            e.get("date", "Unknown"),
            "Provider/Facility": e.get("provider", "Unknown"),
            "Encounter Type":  e.get("encounter_type", "Unknown"),
            "Key Findings":    e.get("findings", ""),
            "Page Ref":        f"p. {e.get('page_ref', '?')}",
            "Tag":             e.get("tag", "D"),
        })
    df = pd.DataFrame(records)

    csv_path  = output_dir / f"{base_name}_chronology.csv"
    xlsx_path = output_dir / f"{base_name}_chronology.xlsx"

    df.to_csv(csv_path, index=False)
    df.to_excel(xlsx_path, index=False, engine="openpyxl")

    print(f"[OUT] CSV  saved: {csv_path}")
    print(f"[OUT] XLSX saved: {xlsx_path}")
    return csv_path, xlsx_path


def to_json_log(encounters: list[dict], output_dir: Path, base_name: str) -> Path:
    """Generate a structured JSON log for database integration."""
    log = {
        "generated_at":  datetime.now().isoformat(),
        "source_model":  MODEL,
        "total_entries": len(encounters),
        "encounters":    encounters,
    }
    json_path = output_dir / f"{base_name}_chronology.json"
    with open(json_path, "w") as f:
        json.dump(log, f, indent=2)
    print(f"[OUT] JSON saved: {json_path}")
    return json_path


def to_markdown_file(md_text: str, output_dir: Path, base_name: str) -> Path:
    """Write the Markdown table to a .md file."""
    md_path = output_dir / f"{base_name}_chronology.md"
    md_path.write_text(md_text)
    print(f"[OUT] Markdown saved: {md_path}")
    return md_path


# ════════════════════════════════════════════════════════════════════════════
#  DATA SCRUBBING  (HIPAA — uncomment before production deployment)
# ════════════════════════════════════════════════════════════════════════════

# def scrub_phi(text: str) -> str:
#     """
#     HIPAA COMPLIANCE — PHI Scrubbing
#     Removes / masks Protected Health Information before any logging or storage.
#
#     Covered identifiers (45 CFR §164.514):
#       - Patient names, DOB, MRN, phone, address, SSN, email, IP, URLs,
#         device identifiers, biometric identifiers, account numbers, etc.
#
#     Implementation note:
#       - In production, replace with a dedicated NLP de-identification library
#         such as Microsoft Presidio or AWS Comprehend Medical PHI detection.
#       - Ensure NO raw PDF text is written to disk, logs, or external services.
#       - All temp files must be deleted after processing (use tempfile.TemporaryDirectory).
#     """
#     import re
#     # Mask MRNs
#     text = re.sub(r'\bMRN[:\s#]*\d+\b', 'MRN: [REDACTED]', text, flags=re.IGNORECASE)
#     # Mask DOB patterns
#     text = re.sub(r'\bDOB[:\s]*\d{2}/\d{2}/\d{4}\b', 'DOB: [REDACTED]', text, flags=re.IGNORECASE)
#     # Mask SSNs
#     text = re.sub(r'\b\d{3}-\d{2}-\d{4}\b', '[SSN REDACTED]', text)
#     # Mask phone numbers
#     text = re.sub(r'\b(\+1[-.\s]?)?\(?\d{3}\)?[-.\s]?\d{3}[-.\s]?\d{4}\b', '[PHONE REDACTED]', text)
#     # Mask patient name (requires NER in production)
#     # text = ner_redact_names(text)
#     return text
#
# def purge_local_data(paths: list):
#     """Securely delete all local temp files post-processing (HIPAA §164.310(d))."""
#     import os
#     for p in paths:
#         if os.path.exists(p):
#             os.remove(p)
#     print("[HIPAA] All local PHI data purged.")


# ════════════════════════════════════════════════════════════════════════════
#  MAIN ENTRY POINT
# ════════════════════════════════════════════════════════════════════════════

def main():
    parser = argparse.ArgumentParser(
        description="Medical Chronology Extractor — Personal Injury Law Firm Tool"
    )
    parser.add_argument("--pdf",    type=str, help="Path to the medical records PDF")
    parser.add_argument("--output", type=str, default="./output", help="Output directory")
    parser.add_argument("--demo",   action="store_true", help="Run with a generated mock PDF")
    parser.add_argument("--key",    type=str, default=os.getenv("ANTHROPIC_API_KEY"),
                        help="Anthropic API key (or set ANTHROPIC_API_KEY env var)")
    args = parser.parse_args()

    output_dir = Path(args.output)
    output_dir.mkdir(parents=True, exist_ok=True)

    # ── Resolve PDF path ────────────────────────────────────────────────────
    if args.demo:
        pdf_path = str(output_dir / "mock_medical_records.pdf")
        generate_mock_pdf(pdf_path)
    elif args.pdf:
        pdf_path = args.pdf
        if not Path(pdf_path).exists():
            raise SystemExit(f"[ERROR] PDF not found: {pdf_path}")
    else:
        raise SystemExit("[ERROR] Provide --pdf <path> or --demo")

    # ── Validate API key ────────────────────────────────────────────────────
    if not args.key:
        raise SystemExit(
            "[ERROR] No Anthropic API key found.\n"
            "  Set ANTHROPIC_API_KEY env var  or  pass --key sk-ant-..."
        )

    # ── Run extraction ──────────────────────────────────────────────────────
    base_name   = Path(pdf_path).stem
    print(f"\n{'='*60}")
    print(f"  Medical Chronology Extractor")
    print(f"  File  : {pdf_path}")
    print(f"  Model : {MODEL}")
    print(f"{'='*60}\n")

    encounters = run_extraction(pdf_path, args.key)

    if not encounters:
        print("[WARN] No encounters extracted. Check the PDF or API key.")
        return

    # ── Generate outputs ────────────────────────────────────────────────────
    print(f"\n[OUT] Writing outputs to {output_dir}/\n")

    md_text = to_markdown(encounters)
    to_markdown_file(md_text, output_dir, base_name)
    to_csv_excel(encounters, output_dir, base_name)
    to_json_log(encounters, output_dir, base_name)

    # ── Print Markdown preview to terminal ──────────────────────────────────
    print(f"\n{'='*60}")
    print("  CHRONOLOGY PREVIEW (Markdown)")
    print(f"{'='*60}\n")
    print(md_text)
    print(f"\n{'='*60}")
    print(f"  Done. {len(encounters)} encounter(s) extracted.")
    print(f"{'='*60}\n")


if __name__ == "__main__":
    main()
