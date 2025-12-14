# Financial Statement Analyzer

A Python script that analyzes scanned financial statement documents using OpenAI's vision model and automatically fills Excel templates with extracted financial data.

## Features

- Processes multiple document formats (PDF, PNG, JPG, JPEG, GIF, BMP, TIFF, WEBP)
- Uses OpenAI GPT models for document analysis
- Extracts structured financial data from Balance Sheet and Income Statement
- Automatically fills CGC.xlsx template with extracted data
- Respects Excel formulas and calculations
- Handles NBE (National Bank of Egypt) documents with automatic multiplier
- Generates one Excel file per document with comma-separated number formatting

## Prerequisites

- Python 3.8 or higher
- OpenAI API key ([Get one here](https://platform.openai.com/api-keys))

## Quick Start

### 1. Clone the Repository

```bash
git clone <your-repo-url>
cd "CGC PoC"
```

### 2. Set Up Virtual Environment

**Windows (Easiest):**
```cmd
install_packages.bat
```

**Windows (Manual):**
```powershell
python -m venv venv
.\venv\Scripts\python.exe -m pip install --upgrade pip
.\venv\Scripts\python.exe -m pip install -r requirements.txt
```

**Linux/Mac:**
```bash
python3 -m venv venv
source venv/bin/activate
pip install --upgrade pip
pip install -r requirements.txt
```

### 3. Configure OpenAI API Key

Create a `config.txt` file in the project root:

```txt
OPENAI_API_KEY=your-openai-api-key-here
OPENAI_MODEL=gpt-4o
```

Or set it as an environment variable:

**Windows PowerShell:**
```powershell
$env:OPENAI_API_KEY="your-api-key-here"
```

**Windows CMD:**
```cmd
set OPENAI_API_KEY=your-api-key-here
```

**Linux/Mac:**
```bash
export OPENAI_API_KEY="your-api-key-here"
```

### 4. Prepare Documents

Place your financial statement documents (PDF or images) in the `Files/` folder.

### 5. Run the Script

**Windows:**
```cmd
run_analyzer.bat
```

**Or manually:**
```powershell
.\venv\Scripts\python.exe financial_statement_analyzer.py
```

**Linux/Mac:**
```bash
source venv/bin/activate
python financial_statement_analyzer.py
```

## Configuration

You can customize the script by editing `config.txt`:

```txt
# Required
OPENAI_API_KEY=your-api-key-here

# Optional
OPENAI_MODEL=gpt-4o                    # OpenAI model to use
MAX_PDF_PAGES=6                        # Maximum PDF pages to process
OUTPUT_DIR=outputs                     # Output directory for Excel files
TEMPLATE_PATH=CGC.xlsx                 # Excel template file
TEMPLATE_SHEET=Financial               # Sheet name in template
FOLDER_PATH=Files                      # Folder containing documents to process
```

## Output

The script generates one Excel file per processed document in the `outputs/` folder:
- Format: `{document_name}_CGC_{timestamp}.xlsx`
- Numbers are formatted with comma separators (e.g., 12,345,678)
- Excel formulas are preserved and automatically calculated

## Extracted Data Fields

### Balance Sheet
- Cash, Inventories, Accounts Receivable & Debtors
- Cash Collateral, Prepaid Expenses, Others (Current Assets)
- Buildings, Intangible Assets, Accumulated Depreciation
- Lands, Machinery & Equipment, Vehicles, Office Furniture
- Properties Under Development, Others (Fixed Assets)
- Bank Overdraft, Accounts Payable, Current Portion of Term Loan
- Accrued Expenses, Advance Payments, Others (Current Liabilities)
- Non-Current Portion of Term Loan, Notes Payables, Partners Loans
- Others (Long Term Liabilities)
- Shareholders Current Account, Retained Earnings, Reserves
- Legal Reserve, Other Equity, Paid-up Capital

### Income Statement
- Total Sales Revenues, COGS
- Sales Administrative & General Expenses
- Depreciation Industrial, Depreciation Administration
- Interest Revenue, Interest Expenses
- Other Expenses, Taxes, Other Revenues, Provisions

## NBE Documents

The script automatically detects National Bank of Egypt (NBE) credit review documents and:
- Multiplies all extracted values by 1,000
- Disregards projected data, working only with current/audited data

## Project Structure

```
CGC PoC/
├── Files/                    # Place your documents here
├── outputs/                  # Generated Excel files (auto-created)
├── CGC.xlsx                  # Excel template
├── financial_statement_analyzer.py
├── requirements.txt
├── config.txt                # Your API key (not in repo)
├── config_example.txt        # Template for config.txt
├── install_packages.bat      # Windows setup script
├── run_analyzer.bat          # Windows run script
└── README.md
```

## Troubleshooting

### "openpyxl not installed"
Run `install_packages.bat` or manually install:
```powershell
.\venv\Scripts\python.exe -m pip install openpyxl
```

### "OpenAI API key not found"
Make sure you've created `config.txt` with your API key, or set the `OPENAI_API_KEY` environment variable.

### "Template file not found"
Ensure `CGC.xlsx` is in the project root directory.

### "No supported documents found"
Check that your documents are in the `Files/` folder and have supported extensions (PDF, PNG, JPG, etc.).

## License

[Add your license here]

## Contributing

[Add contribution guidelines if needed]
