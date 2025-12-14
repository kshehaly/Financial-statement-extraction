"""
Financial Statement Analyzer
Analyzes scanned financial statement documents using OpenAI and outputs filled CGC.xlsx per document.
"""

import os
import base64
import sys
import subprocess
import shutil
from pathlib import Path
from typing import List, Dict, Optional
from openai import OpenAI
from datetime import datetime
import re
from html.parser import HTMLParser

# Configuration
FOLDER_PATH = "Files"  # Relative to script directory. Override in config.txt via FOLDER_PATH=
OPENAI_MODEL = "gpt-5.2"  # Override in config.txt via OPENAI_MODEL=
MAX_PDF_PAGES = 6  # Override in config.txt via MAX_PDF_PAGES=
TEMPLATE_FILE = "CGC.xlsx"  # Override in config.txt via TEMPLATE_PATH=
TEMPLATE_SHEET = "Financial"  # Override in config.txt via TEMPLATE_SHEET=
TEMPLATE_MAX_YEARS = 3  # CGC.xlsx template ships with 3 year columns (C:D:E)

# Supported file extensions
SUPPORTED_EXTENSIONS = {'.pdf', '.png', '.jpg', '.jpeg', '.gif', '.bmp', '.tiff', '.webp'}


def _ensure_openpyxl_available() -> bool:
    """
    Ensure openpyxl is importable in the *current* Python interpreter.
    - Returns True if available.
    - If missing, tries a best-effort pip install using sys.executable.
    """
    try:
        import openpyxl  # type: ignore[import-not-found]  # noqa: F401
        return True
    except Exception:
        pass

    print("openpyxl not installed for this Python interpreter.")
    print(f"Current Python: {sys.executable}")
    print("Attempting to install openpyxl via pip...")
    try:
        subprocess.check_call(
            [sys.executable, "-m", "pip", "install", "--disable-pip-version-check", "openpyxl>=3.1.5"]
        )
        import openpyxl  # type: ignore[import-not-found]  # noqa: F401
        print("openpyxl installed successfully.")
        return True
    except Exception as e:
        print(f"Failed to install openpyxl automatically: {e}")
        print("Fix options:")
        print("  - Run using the provided batch file: run_analyzer.bat")
        print("  - Or run: .\\venv\\Scripts\\python.exe financial_statement_analyzer.py")
        print("  - Or install for your system python: python -m pip install openpyxl")
        return False


def encode_image(image_path: str) -> str:
    """Encode image to base64 string."""
    with open(image_path, "rb") as image_file:
        return base64.b64encode(image_file.read()).decode('utf-8')


def read_pdf_as_images(pdf_path: str) -> List[str]:
    """Convert PDF pages to base64 encoded images."""
    try:
        import fitz  # PyMuPDF
        doc = fitz.open(pdf_path)
        images = []
        for page_num in range(len(doc)):
            page = doc[page_num]
            pix = page.get_pixmap(matrix=fitz.Matrix(2, 2))  # 2x zoom for better quality
            img_data = pix.tobytes("png")
            img_base64 = base64.b64encode(img_data).decode('utf-8')
            images.append(img_base64)
        doc.close()
        return images
    except ImportError:
        print("PyMuPDF not installed. PDF support limited. Install with: pip install PyMuPDF")
        return []

def sanitize_filename(name: str) -> str:
    """Sanitize a filename (Windows-safe)."""
    invalid = '<>:"/\\|?*'
    cleaned = "".join("_" if c in invalid else c for c in name)
    cleaned = cleaned.strip().strip(".")
    return cleaned or "output"


class _HTMLTableExtractor(HTMLParser):
    """Very small HTML table extractor (no external dependencies)."""

    def __init__(self):
        super().__init__()
        self.tables: List[List[List[str]]] = []
        self._in_table = False
        self._in_row = False
        self._in_cell = False
        self._current_table: List[List[str]] = []
        self._current_row: List[str] = []
        self._cell_parts: List[str] = []

    def handle_starttag(self, tag, attrs):
        t = tag.lower()
        if t == "table":
            self._in_table = True
            self._current_table = []
        elif self._in_table and t == "tr":
            self._in_row = True
            self._current_row = []
        elif self._in_row and t in ("td", "th"):
            self._in_cell = True
            self._cell_parts = []
        elif self._in_cell and t == "br":
            self._cell_parts.append("\n")

    def handle_endtag(self, tag):
        t = tag.lower()
        if t == "table":
            if self._current_table:
                self.tables.append(self._current_table)
            self._in_table = False
            self._current_table = []
        elif self._in_table and t == "tr":
            if self._current_row and any(x.strip() for x in self._current_row):
                self._current_table.append(self._current_row)
            self._in_row = False
            self._current_row = []
        elif self._in_row and t in ("td", "th"):
            cell = "".join(self._cell_parts).strip()
            cell = re.sub(r"\s+", " ", cell)
            self._current_row.append(cell)
            self._in_cell = False
            self._cell_parts = []

    def handle_data(self, data):
        if self._in_cell and data:
            self._cell_parts.append(data)


def _extract_tables_from_html(html: str) -> List[List[List[str]]]:
    parser = _HTMLTableExtractor()
    parser.feed(html or "")
    return parser.tables


def _normalize_label(s: str) -> str:
    s = (s or "").strip().lower()
    s = s.replace("&", " and ")
    s = s.replace("/", " ")
    s = re.sub(r"[’'`]", "", s)
    s = re.sub(r"[^a-z0-9\s]", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    # common normalizations/typos from template/prompt
    s = s.replace("paybles", "payables")
    s = s.replace("intrest", "interest")
    s = s.replace("adminstration", "administration")
    s = s.replace("furnitre", "furniture")
    return s


def _parse_number(s: str) -> Optional[float]:
    if s is None:
        return None
    t = str(s).strip()
    if not t or t.lower() in {"n/a", "na", "none", "null", "-"}:
        return None
    # no thousands separators expected, but tolerate commas/spaces
    t = t.replace(",", "").replace(" ", "")
    neg = False
    if t.startswith("(") and t.endswith(")"):
        neg = True
        t = t[1:-1]
    try:
        v = float(t)
        return -v if neg else v
    except Exception:
        return None


def _table_to_item_year_map(table: List[List[str]]) -> Dict:
    """
    Convert HTML table (rows/cells) to:
      {
        "years": [2020, 2021, ...],
        "items": { normalized_item: {year:int/float/None} },
        "raw_items": { normalized_item: original_item_text },
        "period_by_year": {year: "..." }  (optional, if row 'Period' exists)
      }
    """
    if not table:
        return {"years": [], "items": {}, "raw_items": {}, "period_by_year": {}}

    header = table[0]

    years: List[int] = []
    for cell in header[1:]:
        m = re.search(r"\b(19\d{2}|20\d{2})\b", cell or "")
        if m:
            years.append(int(m.group(1)))

    items: Dict[str, Dict[int, Optional[float]]] = {}
    raw_items: Dict[str, str] = {}
    period_by_year: Dict[int, str] = {}

    def _row_to_values(row: List[str]) -> Dict[int, Optional[float]]:
        out: Dict[int, Optional[float]] = {}
        if not years:
            return out
        for yi, year in enumerate(years):
            col_idx = yi + 1
            out[year] = _parse_number(row[col_idx]) if col_idx < len(row) else None
        return out

    for row in table[1:]:
        if not row or not row[0]:
            continue
        label = (row[0] or "").strip()
        if not label:
            continue
        norm = _normalize_label(label)
        if not norm:
            continue

        # Special rows from prompt in Income Statement
        if norm == "period":
            for yi, year in enumerate(years):
                col_idx = yi + 1
                if col_idx < len(row):
                    v = (row[col_idx] or "").strip()
                    if v:
                        period_by_year[year] = v
            continue
        if norm == "year":
            continue

        values = _row_to_values(row)
        items[norm] = values
        raw_items[norm] = label

    return {"years": years, "items": items, "raw_items": raw_items, "period_by_year": period_by_year}


def _classify_tables(tables: List[List[List[str]]]) -> Dict[str, Optional[Dict]]:
    """Best-effort: identify balance sheet vs income statement from table content."""
    bs = None
    inc = None
    for t in tables:
        joined = " ".join(" ".join(r) for r in t[:15]).lower()
        if bs is None and ("total assets" in joined or "total current assets" in joined or "liabilities" in joined):
            bs = _table_to_item_year_map(t)
            continue
        if inc is None and ("total sales" in joined or "gross profit" in joined or "net profit" in joined):
            inc = _table_to_item_year_map(t)
            continue
    if bs is None and len(tables) >= 1:
        bs = _table_to_item_year_map(tables[0])
    if inc is None and len(tables) >= 2:
        inc = _table_to_item_year_map(tables[1])
    return {"balance": bs, "income": inc}


def save_excel_template_for_document(openai_html: str, document_path: str, output_dir: str, template_path: str, template_sheet: str) -> Optional[str]:
    """Create a filled copy of CGC.xlsx per document and return the saved path."""
    if not _ensure_openpyxl_available():
        return None

    from openpyxl import load_workbook  # type: ignore[import-not-found]

    tables = _extract_tables_from_html(openai_html or "")
    if len(tables) < 2:
        print("Warning: Could not find 2 HTML tables in OpenAI output; skipping Excel export.")
        return None

    classified = _classify_tables(tables)
    bs = classified.get("balance") or {}
    inc = classified.get("income") or {}

    years = (bs.get("years") or inc.get("years") or [])
    if not years:
        print("Warning: Could not detect years in OpenAI tables; skipping Excel export.")
        return None

    years = sorted(set(int(y) for y in years))
    if len(years) > TEMPLATE_MAX_YEARS:
        print(f"Warning: Detected {len(years)} years but template supports {TEMPLATE_MAX_YEARS}. Using the most recent {TEMPLATE_MAX_YEARS}.")
        years = years[-TEMPLATE_MAX_YEARS:]

    out_dir = Path(output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    stem = sanitize_filename(Path(document_path).stem)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_path = out_dir / f"{stem}_CGC_{ts}.xlsx"

    # Copy template first (one copy per document). This avoids modifying the original template and
    # also works better when the template is open in Excel (sometimes it is locked for reading).
    try:
        shutil.copy2(template_path, out_path)
    except PermissionError:
        print(f"Error: Cannot read/copy template '{template_path}'. It may be open in Excel. Please close it and try again.")
        return None
    except Exception as e:
        print(f"Error: Failed to copy template '{template_path}' to '{out_path}': {e}")
        return None

    wb = load_workbook(out_path)
    if template_sheet not in wb.sheetnames:
        print(f"Warning: Template sheet '{template_sheet}' not found; available: {wb.sheetnames}. Skipping Excel export.")
        return None

    ws = wb[template_sheet]

    def _apply_number_format(cell, val) -> None:
        """Display numbers with comma separators in Excel without changing the underlying numeric value."""
        try:
            if isinstance(val, (int, float)):
                # If it's effectively an int, don't show decimals.
                if isinstance(val, float) and val.is_integer():
                    cell.number_format = "#,##0"
                elif isinstance(val, int):
                    cell.number_format = "#,##0"
                else:
                    cell.number_format = "#,##0.00"
        except Exception:
            # If anything goes wrong, skip formatting (value still written).
            pass

    # Year cells in template: row 5, columns C/D/E
    year_cells = [(5, 3), (5, 4), (5, 5)]
    for i, y in enumerate(years):
        r, c = year_cells[i]
        ws.cell(r, c).value = int(y)

    # Period cells in template: row 3, columns C/D/E (optional)
    period_cells = [(3, 3), (3, 4), (3, 5)]
    period_by_year = (inc.get("period_by_year") or {})
    for i, y in enumerate(years):
        p = period_by_year.get(y)
        if p:
            r, c = period_cells[i]
            ws.cell(r, c).value = p

    # Fixed mapping to template rows (avoids ambiguity for repeated labels like "Others")
    itemkey_to_row: Dict[str, int] = {
        # Current assets
        "cash": 11,
        "inventories": 12,
        "accountsreceivableanddebtors": 13,
        "cashcollateral": 14,
        "prepaidexpenses": 15,
        "otherscurrentassets": 16,
        # Fixed assets
        "buildings": 18,
        "intangibleassets": 19,
        "accumulateddepreciation": 20,
        "lands": 21,
        "machineryandequipment": 22,
        "vehicles": 23,
        "officefurniture": 24,
        "propertiesunderdevelopment": 25,
        "othersfixedassets": 26,
        # Current liabilities
        "bankoverdraft": 30,
        "accountspayable": 31,
        "currentportionoftermloan": 32,
        "accruedexpenses": 33,
        "advancepayments": 34,
        "otherscurrentliabilities": 35,
        # Long-term liabilities
        "noncurrentportionoftermloan": 37,
        "notespayables": 38,
        "partnersloans": 39,
        "otherslongtermliabilities": 40,
        # Equity inputs (do not overwrite calculated net profit cells)
        "shareholderscurrentaccount": 43,
        "retainedearnings": 45,
        "reserves": 46,
        "legalreserve": 47,
        "otherequity": 48,
        "paidupcapital": 49,
        # Income statement inputs (Excel calculates totals and net profit)
        "totalsalesrevenues": 60,
        "cogs": 61,
        "salesadminandgeneralexpenses": 63,
        "depreciationindustrial": 64,
        "depreciationadministration": 65,
        "interestrevenue": 66,
        "interestexpenses": 67,
        "otherexpenses": 68,
        "taxes": 69,
        "otherrevenues": 70,
        "provisions": 71,
    }

    def _is_formula_cell(cell) -> bool:
        v = cell.value
        return isinstance(v, str) and v.startswith("=")

    def _write_items(items_map: Dict[str, Dict[int, Optional[float]]]):
        for norm_label, year_vals in (items_map or {}).items():
            row_idx = itemkey_to_row.get(norm_label)
            if not row_idx:
                continue
            for i, y in enumerate(years):
                val = year_vals.get(y)
                if val is None:
                    continue
                cell = ws.cell(row_idx, 3 + i)
                if _is_formula_cell(cell):
                    continue  # keep template equations
                cell.value = val
                _apply_number_format(cell, val)

    _write_items(bs.get("items") or {})
    _write_items(inc.get("items") or {})

    # Apply comma-separated format broadly across numeric result area (C:E, rows 11..last)
    # This improves readability for template formulas as well.
    for r in range(11, ws.max_row + 1):
        for c in (3, 4, 5):
            cell = ws.cell(r, c)
            v = cell.value
            if isinstance(v, (int, float)) or (isinstance(v, str) and v.startswith("=")):
                cell.number_format = "#,##0"

    wb.save(out_path)
    return str(out_path)


def analyze_document_with_openai(client: OpenAI, file_path: str, model: str) -> Dict:
    """Analyze a financial statement document using OpenAI Vision API and return HTML tables."""
    file_ext = Path(file_path).suffix.lower()
    
    # Prepare the prompt for financial statement extraction
    prompt = """You are a financial data extraction engine.

Return EXACTLY two HTML tables and nothing else.

FORMAT:
- Use <table> with <tr><th>/<td>.
- First column header: ItemKey
- Remaining columns: YEARS only (e.g., 2022, 2023) oldest->newest
- Numbers: plain digits only (no commas). Missing = 0

IMPORTANT:
- Do NOT output totals or calculated lines (Gross profit, Total Expenses, Net Profit, Total Assets, etc.).
- We only want input line-items; Excel will calculate the rest.

NBE RULE:
- If the document is NBE (National Bank of Egypt) credit review style, multiply ALL extracted numeric values by 1000.
- Only make sure to disregards any Proected data and work with current data or audited data only.
TABLE 1: BalanceSheet (only these ItemKey rows)
Cash
Inventories
AccountsReceivableAndDebtors
CashCollateral
PrepaidExpenses
OthersCurrentAssets
Buildings
IntangibleAssets
AccumulatedDepreciation
Lands
MachineryAndEquipment
Vehicles
OfficeFurniture
PropertiesUnderDevelopment
OthersFixedAssets
BankOverdraft
AccountsPayable
CurrentPortionOfTermLoan
AccruedExpenses
AdvancePayments
OthersCurrentLiabilities
NonCurrentPortionOfTermLoan
NotesPayables
PartnersLoans
OthersLongTermLiabilities
ShareholdersCurrentAccount
RetainedEarnings
Reserves
LegalReserve
OtherEquity
PaidUpCapital

TABLE 2: IncomeStatement (only these ItemKey rows)
TotalSalesRevenues
COGS
SalesAdminAndGeneralExpenses
DepreciationIndustrial
DepreciationAdministration
InterestRevenue
InterestExpenses
OtherExpenses
Taxes
OtherRevenues
Provisions
"""

    try:
        if file_ext == '.pdf':
            # Handle PDF files
            images = read_pdf_as_images(file_path)
            if not images:
                return {"error": "Could not process PDF file"}
            
            # Send multiple pages to the model (best effort)
            pages = images[:MAX_PDF_PAGES] if images else []
            if not pages:
                return {"error": "No images extracted from PDF"}

            content = [{"type": "text", "text": prompt}]
            for img_b64 in pages:
                content.append(
                    {
                        "type": "image_url",
                        "image_url": {"url": f"data:image/png;base64,{img_b64}"},
                    }
                )

            response = client.chat.completions.create(
                model=model,
                messages=[
                    {
                        "role": "user",
                        "content": content
                    }
                ],
                max_completion_tokens=8000
            )
        else:
            # Handle image files
            image_base64 = encode_image(file_path)
            
            response = client.chat.completions.create(
                model=model,
                messages=[
                    {
                        "role": "user",
                        "content": [
                            {"type": "text", "text": prompt},
                            {
                                "type": "image_url",
                                "image_url": {
                                    "url": f"data:image/{file_ext[1:]};base64,{image_base64}"
                                }
                            }
                        ]
                    }
                ],
                max_completion_tokens=8000
            )
        
        response_content = (response.choices[0].message.content or "").strip()
        print(f"  OpenAI HTML received (length: {len(response_content)} chars)")

        if not response_content:
            return {"error": "Empty response from OpenAI", "file_name": Path(file_path).name}

        lower = response_content.lower()
        if lower.count("<table") < 2:
            return {
                "error": "OpenAI did not return two HTML tables. Please check prompt/model output.",
                "file_name": Path(file_path).name,
                "raw_response": response_content[:3000],
            }

        return {
            "file_name": Path(file_path).name,
            "analysis_date": datetime.now().isoformat(),
            "html": response_content,
        }
        
    except Exception as e:
        return {"error": str(e), "file_name": Path(file_path).name}


def get_documents_from_folder(folder_path: str) -> List[str]:
    """Get all supported documents from the folder."""
    documents = []
    folder = Path(folder_path)
    
    if not folder.exists():
        print(f"Error: Folder does not exist: {folder_path}")
        return documents
    
    for file_path in folder.iterdir():
        if file_path.is_file() and file_path.suffix.lower() in SUPPORTED_EXTENSIONS:
            documents.append(str(file_path))
    
    return sorted(documents)


def load_config():
    """Load configuration from config.txt file or environment variables."""
    config = {}
    config_file = Path("config.txt")
    
    # Try to load from config.txt file first
    if config_file.exists():
        try:
            with open(config_file, 'r', encoding='utf-8') as f:
                for line in f:
                    line = line.strip()
                    if line and not line.startswith('#') and '=' in line:
                        key, value = line.split('=', 1)
                        config[key.strip()] = value.strip()
        except Exception as e:
            print(f"Warning: Could not read config.txt: {e}")
    
    # Override with environment variables if they exist
    config['OPENAI_API_KEY'] = config.get('OPENAI_API_KEY') or os.getenv("OPENAI_API_KEY")
    config['OPENAI_MODEL'] = config.get('OPENAI_MODEL') or os.getenv("OPENAI_MODEL", OPENAI_MODEL)
    config['MAX_PDF_PAGES'] = int(config.get('MAX_PDF_PAGES') or os.getenv("MAX_PDF_PAGES", str(MAX_PDF_PAGES)))
    config['OUTPUT_DIR'] = config.get('OUTPUT_DIR') or os.getenv("OUTPUT_DIR", "outputs")
    config['TEMPLATE_PATH'] = config.get('TEMPLATE_PATH') or os.getenv("TEMPLATE_PATH", TEMPLATE_FILE)
    config['TEMPLATE_SHEET'] = config.get('TEMPLATE_SHEET') or os.getenv("TEMPLATE_SHEET", TEMPLATE_SHEET)
    config['FOLDER_PATH'] = config.get('FOLDER_PATH') or os.getenv("FOLDER_PATH", FOLDER_PATH)
    
    return config


def main():
    """Main function to process all documents."""
    # Load configuration
    config = load_config()
    api_key = config.get('OPENAI_API_KEY')
    
    if not api_key:
        print("Error: OpenAI API key not found.")
        print("\nPlease set your API key using one of these methods:")
        print("\n1. Create a config.txt file in the same folder with:")
        print("   OPENAI_API_KEY=your-api-key-here")
        print("\n2. Or set environment variable:")
        print("   PowerShell: $env:OPENAI_API_KEY='your-api-key-here'")
        print("   CMD: set OPENAI_API_KEY=your-api-key-here")
        return
    
    client = OpenAI(api_key=api_key)
    model = config.get("OPENAI_MODEL", OPENAI_MODEL)
    output_dir = config.get("OUTPUT_DIR", "outputs")
    template_path = config.get("TEMPLATE_PATH", TEMPLATE_FILE)
    template_sheet = config.get("TEMPLATE_SHEET", TEMPLATE_SHEET)

    base_dir = Path(__file__).resolve().parent
    template_path_resolved = Path(template_path)
    if not template_path_resolved.is_absolute():
        template_path_resolved = base_dir / template_path_resolved

    excel_enabled = False
    if template_path_resolved.exists():
        excel_enabled = _ensure_openpyxl_available()
        if not excel_enabled:
            print("Warning: Excel export disabled because openpyxl is not available.")
    else:
        print(f"Warning: Template file not found at: {template_path_resolved}. Excel export will be skipped.")

    global MAX_PDF_PAGES
    try:
        MAX_PDF_PAGES = int(config.get("MAX_PDF_PAGES", MAX_PDF_PAGES))
    except Exception:
        pass
    
    # Resolve folder path relative to script directory
    folder_path = config.get("FOLDER_PATH", FOLDER_PATH)
    folder_path_resolved = Path(folder_path)
    if not folder_path_resolved.is_absolute():
        folder_path_resolved = base_dir / folder_path_resolved
    
    # Get all documents from folder
    print(f"Scanning folder: {folder_path_resolved}")
    documents = get_documents_from_folder(str(folder_path_resolved))
    
    if not documents:
        print(f"No supported documents found in {folder_path_resolved}")
        print(f"Supported formats: {', '.join(SUPPORTED_EXTENSIONS)}")
        return
    
    print(f"Found {len(documents)} document(s) to process")
    
    for idx, doc_path in enumerate(documents, 1):
        doc_name = Path(doc_path).name
        print(f"\nProcessing document {idx}/{len(documents)}: {doc_name}")

        result = analyze_document_with_openai(client, doc_path, model=model)

        if "error" in result:
            print(f"  Error: {result['error']}")
            continue

        # Save one filled CGC.xlsx copy per document (if template exists)
        if not excel_enabled:
            print("  Excel export disabled (missing template or openpyxl).")
            continue

        excel_path = save_excel_template_for_document(
            result.get("html", ""),
            doc_path,
            output_dir=output_dir,
            template_path=str(template_path_resolved),
            template_sheet=template_sheet,
        )
        if excel_path:
            print(f"  Excel saved: {excel_path}")
        else:
            print("  Excel not generated (parsing/format issue).")

    print("\nProcessing complete!")


if __name__ == "__main__":
    main()

