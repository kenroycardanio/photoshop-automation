# Photoshop CS6 — Multi-ID print sheet automation

Fill **4 or 5 student IDs on one PSD** from a **CSV** (default). Excel (`.xlsx`) is optional.

**CSV encoding:** prefer **UTF-8** (Google Sheets → Download → CSV, or Excel → CSV UTF-8). NFT scripts try UTF-8 first, then fall back to **Windows-1252** (SYSTEM) if the file is an older ANSI export (both can contain **ñ**). The run summary logs which encoding was used.

**Missing files:** if a picture/QR path is not found, that field is **skipped** (the rest of the sheet still fills). The end-of-run summary lists every skipped item (row, column, value). A missing-file pre-check is a warning, not a stop.

**LRN tip:** in Google Sheets / Excel set the LRN column to **Plain text** before download/export, so digits don’t become `1.27E+11`.

If you pick `.xlsx` and Excel isn’t installed, Python + `excel_to_rows.py` is used as a fallback.

## PSD structure (recommended)

Use **one group per ID slot**. Same layer names inside each group:

```
📁 id1                    📁 id2                    📁 id3 …
   📝 lrn                     📝 lrn
   📝 gender                  📝 gender
   📝 dob                     📝 dob
   📝 validity                📝 validity
   📝 studentname             📝 studentname
   📝 guardian                📝 guardian
   📝 contact                 📝 contact
   📝 address                 📝 address
   🖼 smart (later)           🖼 smart
```

Groups: **`id1`**, **`id2`**, **`id3`**, **`id4`**, **`id5`** (lowercase).

## How rows map to groups

**Row numbers are 1-based data rows after the header.** Row **1** is the first person/card in the CSV (Excel/Sheets **row 2**, because the header is spreadsheet row 1). The `#` column is **ignored**.

| You run (start → end) | CSV data rows | Groups filled |
|----------------------|---------------|---------------|
| 1 → 5 | first 5 data rows | `id1` … `id5` |
| 6 → 10 | data rows 6–10 | `id1` … `id5` again (next sheet) |
| 1 → 4 | first 4 data rows | `id1` … `id4` only (4-up) |

## Layer names inside each group

| Field | Layer name | CSV column |
|-------|------------|------------|
| LRN | `lrn` | Learner's Reference Number (LRN) |
| Gender | `gender` | Gender |
| DOB | `dob` | Birthday |
| Validity | `validity` | ID VALIDITY |
| Student name | `studentname` | Full Name | ≤15=100% · ~21ch (Kreanna Maen G. Alesna)=**80%** |
| Guardian | `guardian` | IN CASE OF EMERGENCY PARENTS/ GUARDIAN | ≤15 chars 100% · longer names **80%** horizontal scale |
| Contact | `contact` | Contact Number |
| Address | `address` | Address | Point text — tracking first |
| Student photo | `smart` | **picture path** (column AB) | Fits inside PSD `smart` layer box |
| QR code | `qr` | **qr path** (column AC) | Fits inside PSD `qr` layer box |

## Image fit (smart / qr)

The **PSD layer is the frame**. Before placing, the script reads `smart` or `qr` **position and size** from your template, then:

1. Places the local image file  
2. Scales to **fit inside** that box (centered, no cropping)  
3. Keeps the same layer name and stack position  

Tip: size your `smart` layer in the PSD exactly how you want the photo slot (e.g. 2×2). If the layer was clipped to a shape, the clip is kept.

**Rule:** group or layer missing → skipped, no error.

**Fallback:** if no `id1` group, script tries old flat names like `lrn1`, `gender1`.

## How to run

1. Open your 4-up or 5-up template PSD.
2. **File → Scripts → Browse…** → `batch_fill.jsx`
3. Pick CSV, set start/end row (e.g. 1–5 or 1–4).
4. Check sheet → Save → next batch.

See `Photoshop_Layer_Codes.csv` for the full reference table.

---

## NFT client — `back_fill_NFT.jsx`

Same workflow (CSV + **Rows** list → `id1`…`id5`). Sheet: **NFT CARDS**. **Data10:** optional text fields **DataA–DataJ**.

Prefer UTF-8 so names like `Juan Peña` and paths like `Minna Señara.jpg` fill correctly. Older Windows-1252 CSVs with **ñ** are auto-detected (UTF-8 first; fallback if the decode has `U+FFFD` or typical mojibake). The summary line **CSV encoding:** shows `UTF-8` or `SYSTEM (Windows-1252)`. Missing **PictureA** / **PictureB** files (and other per-row/per-field errors) are **skipped and listed** in the final summary — they do not abort the run. The PictureA pre-check stays visible as a warning.

### Rows

One field labeled **Rows** (no Start/End). Hint: `e.g. 102-104 or 102,103,107`.

- **Convention:** row **1** = first data row after the header (Excel/Sheets row 2). The `#` column is ignored.
- Comma-separated items: a single number or a range `a-b`. Examples: `102-104` → 102,103,104; `102,103,107`; `102-104,107`. Spaces are allowed. Reversed `104-102` expands ascending to 102,103,104.
- Typed order is kept (so `107,102-104` fills `id1` with 107, then `id2`–`id4` with 102–104). Duplicates are dropped.
- Template with `id1`–`id5`: six or more listed rows is rejected with an alert (nothing is filled).
- A row past the end of the CSV, or a blank/junk row: skipped and listed; other cards still fill.

Headers are matched **by name** (case-insensitive; spaces and underscores ignored), not by column position. Missing columns and missing optional text layers are skipped quietly — they are not counted as errors.

A row is a **valid card** if it has any of: **NAME** (or **firstName** / **lastName**), **Card Number**, or **DataA**. The row check label prefers `firstName lastName`, then **NAME**, then **DataB**, then **DataA**.

### Old NFT layout — `sample_NFT.csv`

| Layer (in `id1`) | Layer (in `id2`) | CSV column |
|------------------|------------------|------------|
| *(ignored)* | | **`#`** (row number, column 1) |
| `cardnumber` | `cardnumber` | **Card Number** (column 2) |
| `qrcardnumber` | `qrcardnumber` | QR Card Number |
| `name` | `name` | NAME |
| `membersince` | `membersince` | MEMBER SINCE |
| `validuntil` | `validuntil` | Valid Until |
| `smartA1` | `smartA2` | **PictureA** (photo) |
| `smartB1` | `smartB2` | **PictureB** (QR PNG) |
| `smartC1`…`E1` | `smartC2`…`E2` | PictureC…E |
| `dataA1` | `dataA2` | **DataA** (text) |
| `dataB1`…`J1` | `dataB2`…`J2` | DataB…J (text) |

### Member CSV — `sample_NFT_members.csv`

Dummy sample only (fake names/codes/paths, including a UTF-8 row `Juan Peña` / `Minna Señara.jpg`). Real member files must **not** be committed.

| Layer (in `id1`) | CSV column | Notes |
|------------------|------------|--------|
| `dataA1` | **DataA** | Member code, e.g. `CEB-XX0001` |
| `dataB1` | **DataB** | Full name |
| `dataD1` | **DataD** | Often repeats DataA |
| `nickname1` | **nickname** | |
| `firstName1` | **firstName** | |
| `lastName1` | **lastName** | |
| `dataC1` | **DataC** | Blood type, or empty |
| `smartA1` | **PictureA** | Photo file path (`.jpg`) |
| `smartB1` | **PictureB** | QR PNG path. Warns (does not fail) if the file name does not match **DataA** |
| `verifyUrl1` | **verifyUrl** | URL |

Optional text layers (`dataA1`, `nickname1`, `firstName1`, …) are filled when they exist in the PSD and ignored when they do not.

See `Photoshop_Layer_Codes_NFT.csv` for the full NFT layer table.

---

## Data20 — `Data20.jsx`

Same script as `back_fill_NFT.jsx` (UTF-8 / Windows-1252 auto-detect, skip-and-report, **Rows** list, one History step) with the text-field cap raised to **Data20: DataA-DataT**.

| Extra layers (in `id1`) | CSV column |
|-------------------------|------------|
| `dataK1` … `dataT1` | **DataK** … **DataT** (also `Data K` … `Data T`) |

Use this when the PSD has `dataK`…`dataT` layers: **File → Scripts → Browse…** → `Data20.jsx`. Keep using `back_fill_NFT.jsx` for the 10-data template (DataA–DataJ only). Dummy sample: `sample_NFT_data20.csv`.

CSV encoding, Data20 field list, and Rows list/range parsing checks (dummy data, no Photoshop): `node test/run_tests.js`

NFT PDF extract (dummy PDF, fake names only; needs `pdfplumber`, `openpyxl`, `reportlab`): `python test/test_nft_pdf_to_excel.py`

---

## NFT PDF → Excel / CSV — `nft_pdf_to_excel.py`

The print PDF is **one card per page** (24 pages = 24 cards). This script turns it into `.xlsx` + `.csv` for `back_fill_NFT.jsx` / `Data20.jsx`.

Page text looks like:

```
NEW FAMILY TRADERS
8091 6263 8112 6118
MEMBER SINCE VALID UNTIL
11/11/2026 Nov 11, 2027 (Thu)
DELA CRUZ, JUAN M.
PRINTED: … Page 1
```

The **PRINTED** line is ignored (operator name is never written out). There is no `#` or QR on the page: `#` = page/card index starting at 1; **QR Card Number** = `00` + the 16 card digits, no spaces.

**Install:** `pip install -r requirements.txt`  (`pdfplumber`, `openpyxl`)

**Run:**

1. `python nft_pdf_to_excel.py "C:\path\to\cards.pdf"`
2. Or drag the PDF onto `nft_pdf_to_excel.py` on Windows (window stays open until Enter).
3. Optional basename: `python nft_pdf_to_excel.py cards.pdf -o nft_cards`

**Output:** `cards.xlsx` and `cards.csv` next to the PDF (or the `-o` name). CSV is **UTF-8 with BOM**. Card / QR / `#` stay **text** so Excel keeps leading zeros and `0092 7268 0101 4256` spacing.

The run prints how many rows it found. Pages that don’t match are listed by **page number**. Rows that look broken (wrong digit counts, missing name or dates, QR not matching the card) are listed by **`#`** — it does not crash.

| CSV / Excel column | Layer (`id1`) | Notes |
|--------------------|---------------|--------|
| `#` | *(ignored)* | page/card index 1, 2, 3… |
| **Card Number** | `cardnumber` | `0092 7268 0101 4256` (16 digits, spaces, leading zeros) |
| **QR Card Number** | `qrcardnumber` | `000092726801014256` (18 digits; last 16 = card) |
| **NAME** | `name` | as printed (`DELA CRUZ,JUAN E.` keeps the missing space) |
| **MEMBER SINCE** | `membersince` | `11/11/2026` (M/D/YYYY) |
| **Valid Until** | `validuntil` | `Nov 11, 2027 (Thu)` (may wrap in the PDF) |
| **BRANCH** | *(none)* | first line (store/branch). Extra column — scripts skip it |

**PictureA / PictureB / DataA…** are not in the PDF. Add those columns in Excel/Sheets if you need photos and QR PNGs, then run **File → Scripts → Browse…** → `back_fill_NFT.jsx` (DataA–DataJ) or `Data20.jsx` (DataA–DataT). Headers match by name, so leftover PDF columns are fine.

Dummy PDF builder (fake names, for tests; `pip install reportlab`): `python test/generate_dummy_nft_pdf.py`. Do not commit real member PDFs.
