import zipfile, io, re
from pathlib import PurePosixPath
import pandas as pd

# PDF parsing
try:
    import fitz  # PyMuPDF
except Exception:
    fitz = None

ZIP_PATH = "OneDrive_1_24-10-2025.zip"
OUT_XLSX = "all_serials_all_items_fixed.xlsx"

# Serial format (as per your examples): 3 letters + 7-9 alphanumerics (10-12 total)
SERIAL_RE = re.compile(r"^[A-Z]{3}[0-9A-Z]{7,9}$")

# Part/sku token heuristics (broad Cisco-like)
PART_TOKEN_RE = re.compile(
    r"^[A-Z]{1,6}\d{2,6}[A-Z0-9]*$"          # e.g. C9KPW650WACR2 (no dashes)
    r"|^[A-Z0-9]+(?:-[A-Z0-9]+){1,8}$"       # e.g. C9500-48Y4C-A
)

# Excel-illegal chars
ILLEGAL_RE = re.compile(r"[\x00-\x08\x0B\x0C\x0E-\x1F]")


def clean_excel(s: str) -> str:
    return ILLEGAL_RE.sub("", (s or "")).strip()


def is_serial(tok: str) -> bool:
    return bool(SERIAL_RE.match(tok))


def is_part(tok: str) -> bool:
    if is_serial(tok):
        return False
    if tok.isdigit():
        return False
    return bool(PART_TOKEN_RE.match(tok))


def pdf_rows_from_words(page):
    """
    Build approximate 'rows' by clustering words by y coordinate,
    then sorting each row by x coordinate.
    Returns list[ list[(x, text)] ].
    """
    words = page.get_text("words")  # x0,y0,x1,y1,word,block,line,word_no
    if not words:
        return []

    words.sort(key=lambda w: (w[1], w[0]))  # y, then x

    rows = []
    current = []
    current_y = None
    tol = 3.0  # y tolerance (points)

    for x0, y0, x1, y1, w, *_ in words:
        if current_y is None:
            current_y = y0
            current = [(x0, w)]
            continue

        if abs(y0 - current_y) <= tol:
            current.append((x0, w))
        else:
            rows.append(current)
            current_y = y0
            current = [(x0, w)]

    if current:
        rows.append(current)

    # Sort each row by x coordinate
    for r in rows:
        r.sort(key=lambda t: t[0])

    return rows


def extract_from_pdf_bytes(data: bytes, source_path: str, site: str):
    out = []
    if fitz is None:
        return out

    try:
        doc = fitz.open(stream=data, filetype="pdf")
    except Exception:
        return out

    for page in doc:
        rows = pdf_rows_from_words(page)
        for r in rows:
            tokens = [t[1] for t in r]

            # Serial(s) in row
            serials = [tok for tok in tokens if is_serial(tok)]
            if not serials:
                continue

            # Part in row (first part-like token)
            parts = [tok for tok in tokens if is_part(tok)]
            part = parts[0] if parts else ""

            # Description: everything else in the row
            desc_tokens = [tok for tok in tokens if tok not in serials and tok != part]
            desc = clean_excel(" ".join(desc_tokens))

            for sn in serials:
                out.append({
                    "Site": site,
                    "Part No.": clean_excel(part),
                    "Description": desc,
                    "Serial Number": sn,
                    "Source File": source_path,
                })

    return out


def extract_from_text_lines(lines, site, source_path):
    out = []
    for line in lines:
        toks = re.findall(r"[A-Z0-9\-]{3,}", line.upper())
        serials = [t for t in toks if is_serial(t)]
        if not serials:
            continue

        part = ""
        for t in toks:
            if is_part(t):
                part = t
                break

        desc = clean_excel(line)

        for sn in serials:
            out.append({
                "Site": site,
                "Part No.": clean_excel(part),
                "Description": desc,
                "Serial Number": sn,
                "Source File": source_path,
            })
    return out


def run(zip_path: str, out_xlsx: str):
    records = []
    skipped = []

    with zipfile.ZipFile(zip_path, "r") as zf:
        for info in zf.infolist():
            if info.is_dir():
                continue

            path = PurePosixPath(info.filename)
            site = path.parts[0] if len(path.parts) > 1 else "ROOT"
            fname_lower = path.name.lower()

            # Ignore signed PDFs (duplicates/poor quality)
            if fname_lower.endswith(".pdf") and "signed" in fname_lower:
                continue

            try:
                data = zf.read(info)
            except Exception as e:
                skipped.append((info.filename, f"read_error:{e}"))
                continue

            # PDFs (text layer only, no OCR)
            if fname_lower.endswith(".pdf"):
                recs = extract_from_pdf_bytes(data, str(path), site)
                if recs:
                    records.extend(recs)
                else:
                    skipped.append((info.filename, "pdf_no_text_or_parse_failed"))
                continue

            # Excel (row-wise)
            if fname_lower.endswith((".xlsx", ".xlsm")):
                try:
                    from openpyxl import load_workbook
                    wb = load_workbook(io.BytesIO(data), data_only=True, read_only=True)
                    for ws in wb.worksheets:
                        for row in ws.iter_rows(values_only=True):
                            cells = [str(v) for v in row if v is not None]
                            if not cells:
                                continue

                            row_str = " | ".join(cells)
                            toks = re.findall(r"[A-Z0-9\-]{3,}", row_str.upper())

                            serials = [t for t in toks if is_serial(t)]
                            if not serials:
                                continue

                            part = ""
                            for t in toks:
                                if is_part(t):
                                    part = t
                                    break

                            # Description: first cell with letters that's not exactly part or serial
                            desc = ""
                            for c in cells:
                                c2 = str(c).strip()
                                if not c2:
                                    continue
                                uc = re.sub(r"\s+", " ", c2)
                                if uc.upper() == part or any(uc.upper() == s for s in serials):
                                    continue
                                if re.search(r"[A-Za-z]", uc):
                                    desc = uc
                                    break

                            if not desc:
                                desc = row_str

                            desc = clean_excel(desc)

                            for sn in serials:
                                records.append({
                                    "Site": site,
                                    "Part No.": clean_excel(part),
                                    "Description": desc,
                                    "Serial Number": sn,
                                    "Source File": f"{str(path)}::{ws.title}",
                                })
                except Exception as e:
                    skipped.append((info.filename, f"xlsx_parse_error:{e}"))
                continue

            # Text-like fallback
            try:
                text = data.decode("utf-8", errors="ignore")
            except Exception:
                skipped.append((info.filename, "decode_failed"))
                continue

            recs = extract_from_text_lines(text.splitlines(), site, str(path))
            if recs:
                records.extend(recs)

    df = pd.DataFrame(records)
    if not df.empty:
        df = df.drop_duplicates()

    with pd.ExcelWriter(out_xlsx, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="All Serials")
        if skipped:
            pd.DataFrame(skipped, columns=["File", "Reason"]).to_excel(
                writer, index=False, sheet_name="Skipped"
            )

    print(f"Wrote: {out_xlsx}  (rows: {len(df)})")


if __name__ == "__main__":
    run(ZIP_PATH, OUT_XLSX)
