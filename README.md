# PDF Invoice Row Grouper

Processes invoice PDFs to consolidate product lines by design number while preserving styling, logos, and layout.

## Quick Start

```bash
git clone https://github.com/kapnx/pdf_convert.git
cd pdf_convert
pip install -r requirements.txt
python pdf_row_grouper.py input.pdf output.pdf
```

## What It Does

- Groups products sharing the same design number
- Sums quantities and totals, calculates weighted average price
- Preserves original PDF styling: logo, colors, fonts, table layout, QR code, signature
- Outputs a consolidated invoice PDF

## Usage

```bash
# Fully automatic (auto-detects columns and grouping)
python pdf_row_grouper.py invoice.pdf output.pdf

# With options
python pdf_row_grouper.py invoice.pdf output.pdf --group-col 0 --amount-col 5 --verbose
```

### Options

| Flag | Description |
|------|-------------|
| `--group-col N` | 0-based column index to group by (auto-detected) |
| `--qty-col N` | Quantity column index (auto-detected) |
| `--price-col N` | Unit price column index (auto-detected) |
| `--amount-col N` | Amount column index (auto-detected) |
| `--pattern REGEX` | Custom regex to extract grouping key |
| `--no-logo` | Skip logo extraction |
| `--verbose` | Enable debug logging |

## Requirements

- Python 3.7+
- pdfplumber
- reportlab
- pypdf
- Pillow
- fontTools (for Rupee symbol support)

Install all with:

```bash
pip install -r requirements.txt
```

## Example

```bash
python pdf_row_grouper.py INV_BIH_004417.pdf INV_BIH_004417_grouped.pdf
```

This consolidates variant rows (e.g. same kurta in different sizes/colors) into single grouped rows.
