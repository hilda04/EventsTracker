import sys
import re
import csv
import shutil
import subprocess
import tempfile
from pathlib import Path
from datetime import datetime
from email import policy
from email.parser import BytesParser
from docx import Document
import openpyxl

try:
    from pypdf import PdfReader
except ImportError:
    PdfReader = None


INPUT_FOLDER = r"C:\Users\om900081\OneDrive - Old Mutual Africa Regions\Documents\EventsTracker\Word"
EXCEL_REGISTER_PATH = r"C:\Users\om900081\OneDrive - Old Mutual Africa Regions\Documents\EventsTracker\CABS Risk Events Report.xlsx"
SHEET_NAME = "Escalated"


TAXONOMY_DOCX_PATH = r"C:\Users\om900081\OneDrive - Old Mutual Africa Regions\Documents\EventsTracker\Risk Classification Model  Descriptions 31 August 2022.docx"


ENABLE_CATEGORY_SUGGESTION = True
ENABLE_DESCRIPTION_SUMMARY = True
ENABLE_FINANCIAL_PARSE = False

# NEW: Conservative feature flags
WRITE_MODE = "append"  # "append" or "overwrite_from_row_2"
INCLUDE_DETAILS_UNDER_SUMMARY = True
ENABLE_EMAIL_ATTACHMENT_PROCESSING = True
ENABLE_MSG_PROCESSING = True
ENABLE_EML_PROCESSING = True
INCLUDE_CATEGORY_CONFIDENCE_LABEL = False

# Automation add-ons
MOVE_PROCESSED_FILES = True
MOVE_DUPLICATES_TOO = True
PROCESSED_FOLDER_NAME = "processed"
LOG_FILE_NAME = "risk_loader_log.csv"

# Supported source files
SUPPORTED_EXTENSIONS = {".docx", ".doc", ".pdf", ".msg", ".eml"}

TARGET_WRITE_COLUMNS = [1, 2, 3, 4, 5, 6, 7, 8, 11, 12, 16, 17, 18]

# -------------------------
# Generic text helpers
# -------------------------

def normalize(text: str) -> str:
    return re.sub(r"\s+", " ", (text or "")).strip()

def normalize_key(text: str) -> str:
    return re.sub(r"[^a-z0-9]+", " ", (text or "").lower()).strip()

def compact_label(text: str) -> str:
    text = normalize_key(text)
    stopwords = {
        "of", "the", "and", "to", "be", "or", "a", "an", "for", "on", "in", "at",
        "taken", "points", "event", "risk", "both", "financial", "non", "including"
    }
    tokens = [t for t in text.split() if t not in stopwords]
    return " ".join(tokens)

def parse_date(value: str) -> datetime | None:
    value = normalize(value)
    if not value:
        return None

    value = re.sub(r"(\D)(\d{4})$", r"\1 \2", value)
    value = value.replace(".", "")

    formats = [
        "%d %B %Y",
        "%d %b %Y",
        "%Y-%m-%d",
        "%d/%m/%Y",
        "%d-%m-%Y",
        "%d/%m/%y",
        "%d-%b-%Y",
        "%d %B, %Y",
        "%d %b, %Y",
    ]

    for fmt in formats:
        try:
            return datetime.strptime(value, fmt)
        except ValueError:
            pass

    patterns = [
        r"\b\d{1,2}\s+[A-Za-z]+\s+\d{4}\b",
        r"\b\d{4}-\d{2}-\d{2}\b",
        r"\b\d{1,2}/\d{1,2}/\d{2,4}\b",
        r"\b\d{1,2}-\d{1,2}-\d{2,4}\b",
    ]
    for pattern in patterns:
        m = re.search(pattern, value)
        if m:
            inner = m.group(0)
            for fmt in formats:
                try:
                    return datetime.strptime(inner, fmt)
                except ValueError:
                    pass

    return None

def get_app_dir() -> Path:
    """
    Returns the folder where the .exe lives when frozen,
    or the folder where the .py file lives when running as a script.
    """
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


# -------------------------
# Fuzzy header matching
# -------------------------

FIELD_LABEL_CANDIDATES = {
    "risk_name": [
        "name of risk event",
        "name of event",
        "risk event name",
        "event name",
        "name",
        "title of risk event",
        "title of event",
    ],
    "report_date": [
        "date of report",
        "report date",
        "date reported",
        "reporting date",
    ],
}

SECTION_LABEL_CANDIDATES = {
    "description": [
        "description of the risk event",
        "description of risk event",
        "risk event description",
        "description of event",
        "event description",
        "description",
        "background",
        "incident description",
    ],
    "causes": [
        "causes of the event and accountability",
        "causes of the event",
        "cause of the event",
        "root cause",
        "root causes",
        "cause and accountability",
        "causes",
        "accountability",
    ],
    "impact": [
        "impact both financial and non financial including potential impact",
        "impact both financial and non financial",
        "impact financial and non financial",
        "impact",
        "event impact",
        "financial and non financial impact",
        "potential impact",
        "actual and potential impact",
    ],
    "remedial": [
        "remedial actions taken or to be taken",
        "remedial action taken or to be taken",
        "remedial actions",
        "remedial action",
        "actions taken or to be taken",
        "action taken or to be taken",
        "action taken",
        "actions taken",
        "corrective actions",
        "mitigating actions",
    ],
    "lessons": [
        "key learning points",
        "lessons learnt",
        "lessons learned",
        "learning points",
        "key learnings",
        "lessons",
    ],
}

def match_label(text: str, candidates: list[str]) -> bool:
    source = compact_label(text)
    if not source:
        return False

    for candidate in candidates:
        cand = compact_label(candidate)
        if not cand:
            continue

        if source == cand:
            return True
        if source.startswith(cand):
            return True
        if cand.startswith(source) and len(source) >= 4:
            return True
        if cand in source:
            return True

        source_tokens = set(source.split())
        cand_tokens = set(cand.split())
        overlap = source_tokens & cand_tokens
        if cand_tokens and len(overlap) >= max(1, min(2, len(cand_tokens))):
            if len(overlap) / max(len(cand_tokens), 1) >= 0.6:
                return True

    return False

def split_inline_label_value(line: str) -> tuple[str, str] | None:
    line = normalize(line)
    if not line:
        return None

    m = re.match(r"^(.*?)(?:\s*[:\-]\s+)(.+)$", line)
    if m:
        return normalize(m.group(1)), normalize(m.group(2))

    return None

def is_any_known_heading(text: str) -> bool:
    for vals in SECTION_LABEL_CANDIDATES.values():
        if match_label(text, vals):
            return True
    return False

def find_scalar_field(text_lines: list[str], field_key: str) -> str:
    candidates = FIELD_LABEL_CANDIDATES[field_key]

    for i, line in enumerate(text_lines):
        pair = split_inline_label_value(line)
        if pair:
            label, value = pair
            if match_label(label, candidates):
                return value

        if match_label(line, candidates):
            for j in range(i + 1, min(i + 4, len(text_lines))):
                nxt = normalize(text_lines[j])
                if not nxt:
                    continue
                if is_any_known_heading(nxt):
                    break
                return nxt

    return ""

def find_section_indices(text_lines: list[str]) -> dict:
    idx = {}
    for i, line in enumerate(text_lines):
        clean = normalize(line)
        if not clean:
            continue

        for key, candidates in SECTION_LABEL_CANDIDATES.items():
            if key not in idx and match_label(clean, candidates):
                idx[key] = i

        pair = split_inline_label_value(clean)
        if pair:
            label, _ = pair
            for key, candidates in SECTION_LABEL_CANDIDATES.items():
                if key not in idx and match_label(label, candidates):
                    idx[key] = i

    return idx

def extract_inline_section_value(line: str, section_key: str) -> str:
    pair = split_inline_label_value(line)
    if not pair:
        return ""
    label, value = pair
    if match_label(label, SECTION_LABEL_CANDIDATES[section_key]):
        return value
    return ""

# -------------------------
# Main extraction logic
# -------------------------

def extract_sections(paragraphs: list[str]) -> dict:
    text = [normalize(p) for p in paragraphs if normalize(p)]

    risk_name = find_scalar_field(text, "risk_name")
    report_date_raw = find_scalar_field(text, "report_date")
    report_date = parse_date(report_date_raw) if report_date_raw else None

    idx = find_section_indices(text)

    def slice_section(section_key: str) -> str:
        if section_key not in idx:
            return ""

        start_idx = idx[section_key]
        current_line = text[start_idx]

        inline_value = extract_inline_section_value(current_line, section_key)
        if inline_value:
            collected = [inline_value]
            start = start_idx + 1
        else:
            collected = []
            start = start_idx + 1

        next_starts = [v for k, v in idx.items() if v > start_idx]
        end = min(next_starts) if next_starts else len(text)

        for i in range(start, end):
            line = text[i]
            if is_any_known_heading(line):
                break
            collected.append(line)

        return normalize(" ".join(collected))

    description = slice_section("description")
    causes = slice_section("causes")
    impact = slice_section("impact")
    remedial_actions = slice_section("remedial")
    lessons = slice_section("lessons")

    if not description:
        for i, line in enumerate(text[:20]):
            if is_any_known_heading(line):
                possible = []
                for j in range(i + 1, min(i + 6, len(text))):
                    if is_any_known_heading(text[j]):
                        break
                    possible.append(text[j])
                if possible:
                    description = normalize(" ".join(possible))
                    break

    return {
        "risk_name": risk_name,
        "report_date": report_date,
        "description": description,
        "causes": causes,
        "impact": impact,
        "remedial_actions": remedial_actions,
        "lessons": lessons,
    }

# -------------------------
# File readers
# -------------------------

def read_docx(docx_path: Path) -> dict:
    doc = Document(str(docx_path))
    paragraphs = [p.text for p in doc.paragraphs]

    for table in doc.tables:
        for row in table.rows:
            row_text = [normalize(cell.text) for cell in row.cells if normalize(cell.text)]
            if row_text:
                paragraphs.append(" : ".join(row_text))

    return extract_sections(paragraphs)

def convert_doc_to_docx_via_word(doc_path: Path, output_dir: Path) -> Path | None:
    """
    Best option on Windows if Word is installed.
    """
    try:
        import win32com.client  # type: ignore
    except Exception:
        return None

    output_dir.mkdir(parents=True, exist_ok=True)
    out_path = output_dir / f"{doc_path.stem}.docx"

    word = None
    document = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0

        document = word.Documents.Open(str(doc_path))
        # 16 = wdFormatXMLDocument (.docx)
        document.SaveAs(str(out_path), FileFormat=16)
        document.Close(False)
        word.Quit()

        return out_path if out_path.exists() else None
    except Exception:
        try:
            if document is not None:
                document.Close(False)
        except Exception:
            pass
        try:
            if word is not None:
                word.Quit()
        except Exception:
            pass
        return None

def convert_doc_to_docx_via_libreoffice(doc_path: Path, output_dir: Path) -> Path | None:
    """
    Fallback if LibreOffice is installed and soffice is on PATH.
    """
    output_dir.mkdir(parents=True, exist_ok=True)
    try:
        result = subprocess.run(
            [
                "soffice",
                "--headless",
                "--convert-to",
                "docx",
                "--outdir",
                str(output_dir),
                str(doc_path),
            ],
            capture_output=True,
            text=True,
            check=False,
        )
        out_path = output_dir / f"{doc_path.stem}.docx"
        if result.returncode == 0 and out_path.exists():
            return out_path
    except Exception:
        pass
    return None

def read_doc(doc_path: Path) -> dict:
    with tempfile.TemporaryDirectory() as tmpdir:
        tmpdir_path = Path(tmpdir)

        converted = convert_doc_to_docx_via_word(doc_path, tmpdir_path)
        if converted is None:
            converted = convert_doc_to_docx_via_libreoffice(doc_path, tmpdir_path)

        if converted is None or not converted.exists():
            raise RuntimeError(
                "Could not convert .doc file. Install Microsoft Word with pywin32, or LibreOffice with soffice on PATH."
            )

        return read_docx(converted)

def extract_pdf_text_lines(pdf_path: Path) -> list[str]:
    if PdfReader is None:
        raise RuntimeError("pypdf is not installed. Run: py -m pip install pypdf")

    reader = PdfReader(str(pdf_path))
    lines = []

    for page in reader.pages:
        text = page.extract_text() or ""
        for raw_line in text.splitlines():
            clean = normalize(raw_line)
            if clean:
                lines.append(clean)

    return lines

def read_pdf(pdf_path: Path) -> dict:
    lines = extract_pdf_text_lines(pdf_path)

    if not lines:
        raise RuntimeError(
            "No extractable text found in PDF. It may be a scanned PDF, which needs OCR."
        )

    return extract_sections(lines)

def read_source_file(file_path: Path) -> dict:
    ext = file_path.suffix.lower()

    if ext == ".docx":
        return read_docx(file_path)
    if ext == ".doc":
        return read_doc(file_path)
    if ext == ".pdf":
        return read_pdf(file_path)

    raise RuntimeError(f"Unsupported file type: {ext}")

def _read_record_from_attachment_name_data(name: str, data: bytes) -> dict | None:
    ext = Path(name).suffix.lower()
    if ext not in {".docx", ".doc", ".pdf"}:
        return None

    with tempfile.TemporaryDirectory() as td:
        tmp = Path(td) / name
        tmp.write_bytes(data)
        return read_source_file(tmp)

def extract_records_from_eml(file_path: Path) -> list[tuple[dict, str]]:
    out: list[tuple[dict, str]] = []
    try:
        msg = BytesParser(policy=policy.default).parsebytes(file_path.read_bytes())
    except Exception as e:
        raise RuntimeError(f"Could not parse .eml: {e}")

    for part in msg.iter_attachments():
        filename = part.get_filename() or ""
        if not filename:
            continue
        ext = Path(filename).suffix.lower()
        if ext not in {".docx", ".doc", ".pdf"}:
            continue
        payload = part.get_payload(decode=True)
        if not payload:
            continue
        rec = _read_record_from_attachment_name_data(filename, payload)
        if rec:
            out.append((rec, f"{file_path.name} :: {filename}"))
    return out

def extract_records_from_msg(file_path: Path) -> list[tuple[dict, str]]:
    out: list[tuple[dict, str]] = []
    try:
        import extract_msg  # type: ignore
    except Exception as e:
        raise RuntimeError(f".msg support unavailable (install extract-msg). {e}")

    try:
        msg = extract_msg.Message(str(file_path))
        for att in msg.attachments:
            long_name = getattr(att, "longFilename", "") or getattr(att, "filename", "") or ""
            filename = long_name or "attachment.bin"
            ext = Path(filename).suffix.lower()
            if ext not in {".docx", ".doc", ".pdf"}:
                continue

            data = None
            if hasattr(att, "data"):
                data = att.data
            elif hasattr(att, "_data"):
                data = att._data

            if not data:
                continue

            rec = _read_record_from_attachment_name_data(filename, data)
            if rec:
                out.append((rec, f"{file_path.name} :: {filename}"))
    except Exception as e:
        raise RuntimeError(f"Could not parse .msg attachments: {e}")

    return out

def extract_records_from_source(file_path: Path) -> list[tuple[dict, str]]:
    ext = file_path.suffix.lower()
    if ext in {".docx", ".doc", ".pdf"}:
        return [(read_source_file(file_path), file_path.name)]

    if not ENABLE_EMAIL_ATTACHMENT_PROCESSING:
        raise RuntimeError(f"Email attachment processing disabled for {file_path.name}")

    if ext == ".msg":
        if not ENABLE_MSG_PROCESSING:
            return []
        return extract_records_from_msg(file_path)

    if ext == ".eml":
        if not ENABLE_EML_PROCESSING:
            return []
        return extract_records_from_eml(file_path)

    raise RuntimeError(f"Unsupported file type: {ext}")

# -------------------------
# Taxonomy parsing + category suggestion
# -------------------------

def load_taxonomy_categories(taxonomy_docx_path: str) -> list[str]:
    try:
        doc = Document(taxonomy_docx_path)
    except Exception:
        return []

    categories: list[str] = []

    for table in doc.tables:
        if not table.rows:
            continue

        header_cells = [normalize(c.text).lower() for c in table.rows[0].cells]

        def find_col_idx(level_str: str) -> int | None:
            for i, h in enumerate(header_cells):
                if level_str in h:
                    return i
            return None

        c1 = find_col_idx("level 1")
        c2 = find_col_idx("level 2")
        c3 = find_col_idx("level 3")

        if c1 is None and c2 is None and c3 is None:
            continue

        for r in range(1, len(table.rows)):
            row = table.rows[r]
            for ci in (c1, c2, c3):
                if ci is None or ci >= len(row.cells):
                    continue
                v = normalize(row.cells[ci].text)
                if not v:
                    continue
                if len(v) > 60:
                    continue
                categories.append(v)

    seen = set()
    out = []
    for c in categories:
        cl = c.lower()
        if cl not in seen:
            seen.add(cl)
            out.append(c)
    return out

def suggest_categories(text_blob: str, categories: list[str], top_n: int = 3) -> list[str]:
    t = normalize(text_blob).lower()
    if not t or not categories:
        return []

    keyword_boosts = {
        "information security": ["unauthorised", "access", "breach", "malware", "phishing", "credentials"],
        "technology": ["system", "server", "application", "interface", "api", "downtime", "incident", "failure", "outage"],
        "data": ["data", "integrity", "accuracy", "completeness", "records", "privacy"],
        "regulatory": ["rbz", "regulator", "compliance", "policy", "audit", "sanction"],
        "financial crime": ["fraud", "theft", "bribery", "corruption", "laundering"],
        "process": ["process", "procedure", "workflow", "reconciliation", "settlement", "approval"],
        "customer service": ["customer", "complaint", "service", "merchant", "client", "reputation"],
        "business resilience": ["resilience", "continuity", "disruption", "unavailable"],
    }

    scores = []
    for cat in categories:
        cat_l = cat.lower().strip()
        score = 0

        words = [w for w in re.split(r"\W+", cat_l) if w]
        for w in words:
            if len(w) >= 4 and w in t:
                score += 2

        for bucket, kws in keyword_boosts.items():
            if bucket in cat_l:
                for kw in kws:
                    if kw in t:
                        score += 1

        if score > 0:
            scores.append((score, cat))

    scores.sort(reverse=True, key=lambda x: x[0])
    return [c for _, c in scores[:top_n]]

def _base_category_score(text_blob: str, categories: list[str], top_n: int = 3) -> list[tuple[int, str]]:
    t = normalize(text_blob).lower()
    if not t or not categories:
        return []

    keyword_boosts = {
        "information security": ["unauthorised", "access", "breach", "malware", "phishing", "credentials"],
        "technology": ["system", "server", "application", "interface", "api", "downtime", "incident", "failure", "outage"],
        "data": ["data", "integrity", "accuracy", "completeness", "records", "privacy"],
        "regulatory": ["rbz", "regulator", "compliance", "policy", "audit", "sanction"],
        "financial crime": ["fraud", "theft", "bribery", "corruption", "laundering"],
        "process": ["process", "procedure", "workflow", "reconciliation", "settlement", "approval"],
        "customer service": ["customer", "complaint", "service", "merchant", "client", "reputation"],
        "business resilience": ["resilience", "continuity", "disruption", "unavailable"],
    }

    scores = []
    for cat in categories:
        cat_l = cat.lower().strip()
        score = 0
        words = [w for w in re.split(r"\W+", cat_l) if w]
        for w in words:
            if len(w) >= 4 and w in t:
                score += 2

        for bucket, kws in keyword_boosts.items():
            if bucket in cat_l:
                for kw in kws:
                    if kw in t:
                        score += 1
        if score > 0:
            scores.append((score, cat))

    scores.sort(reverse=True, key=lambda x: x[0])
    return scores[:top_n]

def suggest_categories_enhanced(record: dict, categories: list[str], top_n: int = 3) -> list[dict]:
    fields = {
        "risk_name": (record.get("risk_name", ""), 5),
        "description": (record.get("description", ""), 3),
        "causes": (record.get("causes", ""), 2),
        "impact": (record.get("impact", ""), 3),
        "remedial_actions": (record.get("remedial_actions", ""), 1),
    }

    synonyms = {
        "cyber": ["malware", "phishing", "ransomware", "credential", "hacked", "breach"],
        "ict": ["system", "application", "infrastructure", "server", "network", "downtime", "outage"],
        "operations": ["process", "workflow", "manual", "reconciliation", "settlement", "processing"],
        "fraud": ["fraud", "forgery", "scam", "social engineering", "impersonation"],
        "privacy": ["privacy", "pii", "personal data", "confidential", "data leak"],
        "regulatory": ["regulatory", "compliance", "rbz", "sanction", "policy breach", "audit"],
        "access control": ["access", "unauthorised", "unauthorized", "privilege", "segregation of duties"],
        "data": ["data", "integrity", "quality", "accuracy", "completeness", "duplicate"],
    }
    phrase_weights = {
        "service outage": 4,
        "processing failure": 4,
        "access control": 4,
        "data breach": 5,
        "data quality": 3,
        "reconciliation break": 4,
        "regulatory breach": 4,
    }

    scores: dict[str, float] = {c: 0.0 for c in categories}
    lowered_fields = {k: normalize(v).lower() for k, (v, _) in fields.items()}

    for cat in categories:
        cat_l = cat.lower()
        for fname, (txt, weight) in fields.items():
            lt = lowered_fields[fname]
            if not lt:
                continue

            for w in [x for x in re.split(r"\W+", cat_l) if len(x) >= 4]:
                if w in lt:
                    scores[cat] += 1.5 * weight

            for phrase, pwt in phrase_weights.items():
                if phrase in lt and any(tok in cat_l for tok in phrase.split()):
                    scores[cat] += pwt * weight

            for syn_key, syn_terms in synonyms.items():
                if syn_key in cat_l:
                    for term in syn_terms:
                        if term in lt:
                            scores[cat] += 1.2 * weight

    combined_blob = " ".join([v for v, _ in fields.values()])
    fallback_scores = _base_category_score(combined_blob, categories, top_n=len(categories))
    for score, cat in fallback_scores:
        scores[cat] += score

    ranked = [(sc, cat) for cat, sc in scores.items() if sc > 0]
    ranked.sort(key=lambda x: x[0], reverse=True)
    top = ranked[:top_n]
    if not top:
        basic = suggest_categories(combined_blob, categories, top_n=top_n)
        return [{"category": c, "score": 0.0, "confidence": "Low"} for c in basic]

    best = top[0][0] if top else 1.0
    out = []
    for sc, cat in top:
        ratio = sc / best if best else 0
        if ratio >= 0.8:
            conf = "High"
        elif ratio >= 0.5:
            conf = "Medium"
        else:
            conf = "Low"
        out.append({"category": cat, "score": round(sc, 2), "confidence": conf})
    return out

# -------------------------
# Summary helper
# -------------------------

def sentence_split(text: str) -> list[str]:
    text = normalize(text)
    if not text:
        return []
    parts = re.split(r"(?<=[.!?])\s+", text)
    return [p.strip() for p in parts if p.strip()]

def to_third_person(text: str) -> str:
    t = text
    t = re.sub(r"\bWe\b", "The bank", t)
    t = re.sub(r"\bwe\b", "the bank", t)
    t = re.sub(r"\bour\b", "the bank’s", t, flags=re.I)
    t = re.sub(r"\bI\b", "The reporter", t)
    return t

def summarize_description_legacy(description: str, impact: str) -> str:
    sents = sentence_split(description)
    if not sents:
        return ""

    keep = [sents[0]]
    signals = ["failed", "unable", "error", "incident", "delay", "disruption", "outage", "impact", "loss", "customer", "merchant"]

    for s in sents[1:]:
        if len(keep) >= 3:
            break
        if any(sig in s.lower() for sig in signals):
            keep.append(s)

    summary = to_third_person(" ".join(keep))

    if impact:
        impact_sents = sentence_split(to_third_person(impact))
        if impact_sents:
            summary = f"{summary} Impact: {impact_sents[0]}"

    return summary.strip()

def _to_past_tense_hint(text: str) -> str:
    s = normalize(text)
    if not s:
        return ""
    replacements = {
        " is ": " was ",
        " are ": " were ",
        " has ": " had ",
        " have ": " had ",
        " fail ": " failed ",
        " fails ": " failed ",
        " identify ": " identified ",
        " identifies ": " identified ",
        " occur ": " occurred ",
        " occurs ": " occurred ",
    }
    padded = f" {s} "
    for k, v in replacements.items():
        padded = padded.replace(k, v)
    return normalize(padded)

def summarize_description(description: str, impact: str) -> str:
    """Improved readable risk-register summary with safe fallback to legacy behaviour."""
    try:
        desc = normalize(description)
        imp = normalize(impact)
        if not desc:
            return ""

        sents = sentence_split(desc)
        lead = sents[0] if sents else desc
        lead = to_third_person(lead)
        lead = _to_past_tense_hint(lead)

        if lead and not re.match(r"^(The bank|An incident|A processing failure)", lead, flags=re.I):
            if any(k in lead.lower() for k in ["system", "processing", "reconciliation", "access", "data"]):
                lead = f"A processing failure was identified: {lead}"
            else:
                lead = f"An incident occurred: {lead}"

        if imp:
            imp_sents = sentence_split(to_third_person(_to_past_tense_hint(imp)))
            if imp_sents:
                return f"{lead} Impact was noted as {imp_sents[0]}".strip()
        return lead.strip()
    except Exception:
        return summarize_description_legacy(description, impact)

# -------------------------
# Financial parsing
# -------------------------

MONEY_RX = re.compile(
    r"(?P<cur>USD|ZWL|US\$|\$|ZW\$)\s*(?P<amt>\d{1,3}(?:,\d{3})*(?:\.\d+)?|\d+(?:\.\d+)?)",
    flags=re.I
)

def parse_money(text: str) -> list[tuple[str, float]]:
    out = []
    for m in MONEY_RX.finditer(text or ""):
        cur = m.group("cur").upper().replace("US$", "USD").replace("ZW$", "ZWL")
        amt_raw = m.group("amt").replace(",", "")
        try:
            amt = float(amt_raw)
        except ValueError:
            continue
        out.append((cur, amt))
    return out

def choose_gross_amount(description: str, impact: str) -> tuple[str, float] | None:
    candidates = parse_money(impact) + parse_money(description)
    if not candidates:
        return None
    return max(candidates, key=lambda x: x[1])

# -------------------------
# Logging + duplicate prevention helpers
# -------------------------

def init_log_file(log_path: Path) -> None:
    if not log_path.exists():
        with log_path.open("w", newline="", encoding="utf-8") as f:
            writer = csv.writer(f)
            writer.writerow([
                "timestamp",
                "filename",
                "status",
                "message",
                "risk_name",
                "report_date",
                "excel_row"
            ])

def log_event(log_path: Path, filename: str, status: str, message: str, record: dict | None = None, excel_row: int | None = None) -> None:
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    risk_name = record.get("risk_name") if record else ""
    report_date = ""
    if record and record.get("report_date"):
        try:
            report_date = record["report_date"].strftime("%Y-%m-%d")
        except Exception:
            report_date = str(record["report_date"])

    with log_path.open("a", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow([ts, filename, status, message, risk_name, report_date, excel_row or ""])

def build_existing_keys(excel_path: str) -> set[tuple[str, str]]:
    keys = set()
    wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    ws = wb[SHEET_NAME]

    for r in range(3, ws.max_row + 1):
        name = ws.cell(r, 4).value
        dt = ws.cell(r, 2).value

        if not name or not dt:
            continue

        name_key = normalize_key(str(name))

        dt_key = ""
        if isinstance(dt, datetime):
            dt_key = dt.strftime("%Y-%m-%d")
        else:
            try:
                if hasattr(dt, "strftime"):
                    dt_key = dt.strftime("%Y-%m-%d")
                else:
                    parsed = parse_date(str(dt))
                    dt_key = parsed.strftime("%Y-%m-%d") if parsed else ""
            except Exception:
                dt_key = ""

        if name_key and dt_key:
            keys.add((name_key, dt_key))

    wb.close()
    return keys

def is_duplicate(record: dict, existing_keys: set[tuple[str, str]]) -> bool:
    if not record.get("risk_name") or not record.get("report_date"):
        return False

    name_key = normalize_key(record["risk_name"])
    dt = record["report_date"]
    dt_key = dt.strftime("%Y-%m-%d") if isinstance(dt, datetime) else ""

    if not name_key or not dt_key:
        return False

    return (name_key, dt_key) in existing_keys

# -------------------------
# Excel writing helpers
# -------------------------

def get_next_id(ws) -> int:
    last_id = 0
    for r in range(3, ws.max_row + 1):
        v = ws.cell(r, 1).value
        if isinstance(v, int) and v > last_id:
            last_id = v
    return last_id + 1

def clear_target_columns_from_row_2(ws) -> None:
    if ws.max_row < 2:
        return
    for r in range(2, ws.max_row + 1):
        for c in TARGET_WRITE_COLUMNS:
            ws.cell(r, c).value = None

def _write_record_to_row(ws, row_idx: int, new_id: int, record: dict, default_owner: str = "", taxonomy_categories: list[str] | None = None) -> None:
    taxonomy_categories = taxonomy_categories or []

    ws.cell(row_idx, 1).value = new_id
    ws.cell(row_idx, 2).value = record["report_date"] or datetime.today()
    ws.cell(row_idx, 3).value = default_owner
    ws.cell(row_idx, 4).value = record["risk_name"]

    narrative_parts = []
    if record["description"]:
        narrative_parts.append(record["description"])
    if record["causes"]:
        narrative_parts.append(f"Cause: {record['causes']}")
    if record["impact"]:
        narrative_parts.append(f"Impact: {record['impact']}")
    details = "\n\n".join(narrative_parts).strip()

    if ENABLE_DESCRIPTION_SUMMARY:
        summary = summarize_description(record["description"], record["impact"])
        if summary:
            if INCLUDE_DETAILS_UNDER_SUMMARY and details:
                ws.cell(row_idx, 5).value = f"{summary}\n\nDetails:\n{details}"
            else:
                ws.cell(row_idx, 5).value = summary
        else:
            ws.cell(row_idx, 5).value = details
    else:
        ws.cell(row_idx, 5).value = details

    if ENABLE_CATEGORY_SUGGESTION and taxonomy_categories:
        picks = suggest_categories_enhanced(record, taxonomy_categories, top_n=3)
        for i, pick in enumerate(picks[:3]):
            val = pick["category"]
            if INCLUDE_CATEGORY_CONFIDENCE_LABEL:
                val = f"{val} ({pick['confidence']})"
            ws.cell(row_idx, 6 + i).value = val

    if ENABLE_FINANCIAL_PARSE:
        gross = choose_gross_amount(record.get("description", ""), record.get("impact", ""))
        if gross:
            cur, amt = gross
            ws.cell(row_idx, 11).value = f"Gross loss (parsed) [{cur}]"
            ws.cell(row_idx, 12).value = amt

    ws.cell(row_idx, 16).value = record["remedial_actions"]
    ws.cell(row_idx, 17).value = "Open"
    ws.cell(row_idx, 18).value = record["lessons"]

def append_to_excel(excel_path: str, record: dict, default_owner: str = "", taxonomy_categories: list[str] | None = None) -> int:
    taxonomy_categories = taxonomy_categories or []

    wb = openpyxl.load_workbook(excel_path)
    ws = wb[SHEET_NAME]

    new_id = get_next_id(ws)
    next_row = ws.max_row + 1

    _write_record_to_row(ws, next_row, new_id, record, default_owner, taxonomy_categories)

    wb.save(excel_path)
    return next_row

def overwrite_from_row_2(excel_path: str, records: list[dict], default_owner: str = "", taxonomy_categories: list[str] | None = None) -> list[int]:
    taxonomy_categories = taxonomy_categories or []
    wb = openpyxl.load_workbook(excel_path)
    ws = wb[SHEET_NAME]

    clear_target_columns_from_row_2(ws)
    start_id = get_next_id(ws)
    row = 2
    rows_written = []
    for i, rec in enumerate(records):
        _write_record_to_row(ws, row, start_id + i, rec, default_owner, taxonomy_categories)
        rows_written.append(row)
        row += 1

    wb.save(excel_path)
    return rows_written

def safe_move(src: Path, dest_dir: Path) -> Path:
    dest_dir.mkdir(parents=True, exist_ok=True)
    dest = dest_dir / src.name
    if not dest.exists():
        shutil.move(str(src), str(dest))
        return dest

    stem = src.stem
    suffix = src.suffix
    for i in range(1, 1000):
        candidate = dest_dir / f"{stem} ({i}){suffix}"
        if not candidate.exists():
            shutil.move(str(src), str(candidate))
            return candidate

    candidate = dest_dir / f"{stem} ({datetime.now().strftime('%Y%m%d%H%M%S')}){suffix}"
    shutil.move(str(src), str(candidate))
    return candidate

# -------------------------
# Main
# -------------------------

def main():
    if WRITE_MODE not in {"append", "overwrite_from_row_2"}:
        raise ValueError("WRITE_MODE must be 'append' or 'overwrite_from_row_2'")

    folder = Path(INPUT_FOLDER)
    files = sorted([p for p in folder.iterdir() if p.is_file() and p.suffix.lower() in SUPPORTED_EXTENSIONS])

    if not files:
        print(f"No supported files found in {folder}")
        return

    app_dir = get_app_dir()
    log_path = app_dir / LOG_FILE_NAME
    init_log_file(log_path)

    processed_dir = folder / PROCESSED_FOLDER_NAME

    taxonomy_categories = []
    if ENABLE_CATEGORY_SUGGESTION:
        taxonomy_categories = load_taxonomy_categories(TAXONOMY_DOCX_PATH)
        if not taxonomy_categories:
            print("Category suggestion enabled, but taxonomy categories could not be loaded. Categories will be left blank.")

    existing_keys = build_existing_keys(EXCEL_REGISTER_PATH)
    pending_for_overwrite: list[tuple[dict, str, Path]] = []
    batch_keys = set()

    for f in files:
        try:
            extracted = extract_records_from_source(f)
            if not extracted:
                log_event(log_path, f.name, "SKIPPED", "No supported attachments found")
                continue

            any_loaded = False
            any_duplicate = False
            for rec, source_name in extracted:
                missing = []
                if not rec.get("risk_name"):
                    missing.append("risk_name")
                if not rec.get("description"):
                    missing.append("description")

                if missing:
                    msg = f"Missing: {', '.join(missing)}"
                    print(f"Skipping {source_name} because {msg}")
                    log_event(log_path, source_name, "SKIPPED", msg, rec)
                    continue

                if WRITE_MODE == "append":
                    duplicate_hit = is_duplicate(rec, existing_keys)
                else:
                    name_key = normalize_key(rec.get("risk_name", ""))
                    dt = rec.get("report_date")
                    dt_key = dt.strftime("%Y-%m-%d") if isinstance(dt, datetime) else ""
                    duplicate_hit = bool(name_key and dt_key and (name_key, dt_key) in batch_keys)

                if duplicate_hit:
                    msg = "Duplicate detected (risk name + report date). Not loaded."
                    print(f"Skipping duplicate: {source_name}")
                    log_event(log_path, source_name, "DUPLICATE", msg, rec)
                    any_duplicate = True
                    continue

                if WRITE_MODE == "append":
                    row_written = append_to_excel(
                        EXCEL_REGISTER_PATH,
                        rec,
                        default_owner="",
                        taxonomy_categories=taxonomy_categories
                    )

                    dt_key = rec["report_date"].strftime("%Y-%m-%d") if rec.get("report_date") else ""
                    name_key = normalize_key(rec.get("risk_name", ""))
                    if name_key and dt_key:
                        existing_keys.add((name_key, dt_key))

                    print(f"Loaded: {source_name} -> row {row_written}")
                    log_event(log_path, source_name, "LOADED", "Loaded successfully", rec, excel_row=row_written)
                else:
                    pending_for_overwrite.append((rec, source_name, f))
                    dt_key = rec["report_date"].strftime("%Y-%m-%d") if rec.get("report_date") else ""
                    name_key = normalize_key(rec.get("risk_name", ""))
                    if name_key and dt_key:
                        batch_keys.add((name_key, dt_key))
                any_loaded = True

            if MOVE_PROCESSED_FILES and any_loaded:
                moved_to = safe_move(f, processed_dir)
                log_event(log_path, moved_to.name, "MOVED", "Moved to processed folder")
            elif MOVE_PROCESSED_FILES and MOVE_DUPLICATES_TOO and any_duplicate:
                moved_to = safe_move(f, processed_dir)
                log_event(log_path, moved_to.name, "MOVED", "Duplicate moved to processed folder")

        except Exception as e:
            msg = f"{type(e).__name__}: {e}"
            print(f"ERROR processing {f.name}: {msg}")
            log_event(log_path, f.name, "ERROR", msg, None)

    if WRITE_MODE == "overwrite_from_row_2" and pending_for_overwrite:
        records = [r for r, _, _ in pending_for_overwrite]
        rows = overwrite_from_row_2(
            EXCEL_REGISTER_PATH,
            records,
            default_owner="",
            taxonomy_categories=taxonomy_categories,
        )
        for (_, source_name, _), row in zip(pending_for_overwrite, rows):
            print(f"Loaded: {source_name} -> row {row}")
            log_event(log_path, source_name, "LOADED", "Loaded successfully (overwrite mode)", excel_row=row)

if __name__ == "__main__":
    main()
