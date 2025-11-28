# CSV/TSV to PowerPoint Converter

A command-line tool to convert CSV and TSV files into formatted PowerPoint presentations with customizable table styling.

## Features

- **Automatic Format Detection**: Automatically detects CSV or TSV files by extension or content analysis
- **Customizable Styling**: Control fonts, colors, and table dimensions
- **Header Formatting**: Separate styling for header rows (bold, different colors)
- **Data Filtering**: Limit rows/columns or select specific columns
- **Multi-Slide Support**: Automatically split large tables across multiple slides
- **Numeric Formatting**: Format numeric values with significant digits
- **YAML Configuration**: Use configuration files for reusable settings
- **Flexible Color Formats**: Support RGB (`R,G,B`) and hex (`A3C477`) color formats

## Installation

### Requirements

- Python 3.12 or higher
- pip or uv (for package management)

### Install Dependencies

Using `uv` (recommended):
```bash
uv sync
```

Using `pip`:
```bash
pip install -r requirements.txt
```

Or install directly:
```bash
pip install python-pptx click pyyaml
```

## Quick Start

Convert a CSV file to PowerPoint:
```bash
python csv_to_pptx.py data.csv
```

Convert a TSV file:
```bash
python csv_to_pptx.py data.tsv
```

Specify output file:
```bash
python csv_to_pptx.py data.csv -o presentation.pptx
```

## Usage

### Basic Usage

```bash
python csv_to_pptx.py <input_file> [OPTIONS]
```

### Command-Line Options

#### Output Options
- `--output`, `-o`: Output PowerPoint file name (default: `output_presentation.pptx`)
- `--config`, `-c`: Path to YAML configuration file

#### Table Positioning & Dimensions
- `--left-margin`: Left margin in inches (default: 0.5)
- `--top-margin`: Top margin in inches (default: 0.5)
- `--table-width`: Table width in inches (default: 9.0)
- `--table-height`: Table height in inches (default: 5.0)

#### Font Formatting
- `--font-size`: Table font size in points (applies to all cells, default: 11)
- `--font-color`: Table font color as `'R,G,B'` or hex `'A3C477'` (default: `'0,0,0'` black)
- `--header-font-size`: Header font size in points (default: 12)
- `--header-font-color`: Header font color (default: `'255,255,255'` white)
- `--header-bold` / `--no-header-bold`: Make header text bold (default: True)

#### Background Colors
- `--background-color`: Table background color (default: `'255,255,255'` white)
- `--header-background-color`: Header background color (default: `'31,78,121'` dark blue)

#### Data Filtering
- `--max-rows`: Maximum number of rows to include (default: all rows)
- `--max-cols`: Maximum number of columns to include (default: all columns)
- `--columns`: Comma-separated list of 1-based column indices to keep and reorder (e.g., `'1,3,5'`). Overrides `--max-cols` if specified.
- `--max-rows-per-slide`: Maximum number of data rows per slide. Creates multiple slides if exceeded, with header repeated on each.

#### Numeric Formatting
- `--significant-digits`: Number of significant digits to display for numeric columns (default: no formatting)

## Configuration File

You can use a YAML configuration file to set default options. Command-line arguments override configuration file values.

### Example Configuration File

Create a file (e.g., `config.yaml`):

```yaml
# Table positioning (in inches)
left_margin: 0.5
top_margin: 0.5

# Table dimensions (in inches)
table_width: 9.0
table_height: 5.0

# Table font formatting (applies to all cells)
font_size: 11
font_color: "0,0,0"  # Black

# Header font formatting (overrides table settings)
header_font_size: 12
header_font_color: "255,255,255"  # White
header_bold: true

# Table background color
background_color: "255,255,255"  # White

# Header background color
header_background_color: "1F4E79"  # Dark blue (hex format)

# Data filtering options
max_rows: 100
max_cols: 5
columns: "1,3,5"  # Keep only columns 1, 3, and 5
max_rows_per_slide: 30

# Numeric formatting
significant_digits: 3
```

### Using Configuration File

```bash
python csv_to_pptx.py data.csv --config config.yaml
```

## File Format Support

The tool automatically detects whether your file is CSV or TSV:

1. **Extension-based detection**: Files with `.csv` extension are treated as CSV, `.tsv` as TSV
2. **Content-based detection**: If extension is unclear, the first line is analyzed to determine the delimiter

### Supported Formats

- **CSV**: Comma-separated values (`.csv`)
- **TSV**: Tab-separated values (`.tsv`)

## Color Formats

Colors can be specified in two formats:

1. **RGB format**: `"R,G,B"` where each value is 0-255
   - Example: `"255,255,255"` (white)
   - Example: `"0,0,0"` (black)
   - Example: `"31,78,121"` (dark blue)

2. **Hex format**: `"A3C477"` (6 characters, no `#` prefix)
   - Example: `"1F4E79"` (dark blue)
   - Example: `"FFFFFF"` (white)

## Examples

### Example 1: Basic Conversion

```bash
python csv_to_pptx.py sales_data.csv -o sales_report.pptx
```

### Example 2: Limit Rows and Columns

```bash
python csv_to_pptx.py large_dataset.csv --max-rows 50 --max-cols 5
```

### Example 3: Select Specific Columns

```bash
python csv_to_pptx.py data.csv --columns 1,3,5,7 -o filtered_data.pptx
```

### Example 4: Custom Styling

```bash
python csv_to_pptx.py data.csv \
  --font-size 10 \
  --font-color "50,50,50" \
  --header-background-color "2E5090" \
  --header-font-color "FFFFFF" \
  --background-color "F5F5F5"
```

### Example 5: Multiple Slides

```bash
python csv_to_pptx.py large_data.csv --max-rows-per-slide 20
```

This creates multiple slides if your data has more than 20 rows, with the header repeated on each slide.

### Example 6: Numeric Formatting

```bash
python csv_to_pptx.py results.csv --significant-digits 3
```

This formats all numeric values to 3 significant digits.

### Example 7: Using Configuration File

```bash
python csv_to_pptx.py data.csv --config my_config.yaml -o output.pptx
```

### Example 8: TSV File

```bash
python csv_to_pptx.py data.tsv -o output.pptx
```

The tool automatically detects TSV format and uses tab delimiter.

## Default Values

| Option | Default Value |
|--------|---------------|
| Output file | `output_presentation.pptx` |
| Left margin | 0.5 inches |
| Top margin | 0.5 inches |
| Table width | 9.0 inches |
| Table height | 5.0 inches |
| Font size | 11 points |
| Font color | Black (`0,0,0`) |
| Header font size | 12 points |
| Header font color | White (`255,255,255`) |
| Header bold | True |
| Background color | White (`255,255,255`) |
| Header background color | Dark blue (`31,78,121`) |
| Significant digits | None (no formatting) |

## Priority Order

Configuration values are resolved in the following priority order (highest to lowest):

1. **Command-line arguments** (highest priority)
2. **YAML configuration file**
3. **Default values** (lowest priority)

## Notes

- Column indices in the `--columns` option are **1-based** (first column is 1, not 0)
- When using `--columns`, columns appear in the order specified
- The `--columns` option overrides `--max-cols` if both are specified
- Header row is always included and repeated on each slide when using `--max-rows-per-slide`
- Numeric formatting applies to all cells that can be converted to float

## License

This project is licensed under the MIT License - see the [LICENSE](LICENSE) file for details.



