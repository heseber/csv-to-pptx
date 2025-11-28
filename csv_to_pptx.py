import csv
import os

import click
import yaml
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt


def parse_color(color_str):
    """Parse color string in format 'R,G,B' or hex 'A3C477'."""
    if not color_str:
        return None

    # Convert to string if not already (handles YAML values that might be other types)
    color_str = str(color_str).strip()

    # Check if it's comma-separated RGB
    if "," in color_str:
        parts = color_str.split(",")
        if len(parts) == 3:
            try:
                r = int(parts[0].strip())
                g = int(parts[1].strip())
                b = int(parts[2].strip())
                if 0 <= r <= 255 and 0 <= g <= 255 and 0 <= b <= 255:
                    return RGBColor(r, g, b)
            except ValueError:
                pass

    # Check if it's hexadecimal
    if len(color_str) == 6:
        try:
            r = int(color_str[0:2], 16)
            g = int(color_str[2:4], 16)
            b = int(color_str[4:6], 16)
            return RGBColor(r, g, b)
        except ValueError:
            pass

    raise click.BadParameter(
        f"Invalid color format: {color_str}. Use 'R,G,B' or hex 'A3C477'"
    )


def load_config(config_file):
    """Load configuration from YAML file."""
    if not config_file or not os.path.exists(config_file):
        return {}

    try:
        with open(config_file, "r", encoding="utf-8") as f:
            config = yaml.safe_load(f)
            return config if config else {}
    except yaml.YAMLError as e:
        click.echo(f"Warning: Error parsing YAML config file: {e}", err=True)
        return {}
    except Exception as e:
        click.echo(f"Warning: Error reading config file: {e}", err=True)
        return {}


def get_config_value(cli_value, yaml_config, key, default):
    """Get config value with priority: CLI > YAML > default."""
    if cli_value is not None:
        return cli_value
    if yaml_config and key in yaml_config:
        value = yaml_config[key]
        # For color values, convert to string and handle None/empty values
        if key.endswith("_color"):
            if value is None or (isinstance(value, str) and not value.strip()):
                return default
            return str(value)
        # For other values, return as-is (None values are valid for some options)
        return value
    return default


def parse_column_indices(columns_str):
    """Parse comma-separated 1-based column indices and return 0-based list preserving order."""
    if not columns_str:
        return None

    try:
        # Split by comma and convert to integers (1-based to 0-based)
        indices = [int(x.strip()) - 1 for x in columns_str.split(",")]
        # Validate all indices are non-negative
        if any(idx < 0 for idx in indices):
            raise ValueError("Column indices must be >= 1")
        # Remove duplicates while preserving order
        seen = set()
        result = []
        for idx in indices:
            if idx not in seen:
                seen.add(idx)
                result.append(idx)
        return result
    except ValueError as e:
        raise click.BadParameter(f"Invalid column indices: {e}")


def filter_rows(rows_data, max_rows):
    """Filter rows to maximum number if specified."""
    if max_rows is not None and max_rows > 0:
        return rows_data[:max_rows]
    return rows_data


def detect_delimiter(file_path):
    """Detect whether file is CSV or TSV by checking extension and content."""
    # Check file extension first
    file_ext = os.path.splitext(file_path)[1].lower()
    if file_ext == ".tsv":
        return "\t"
    elif file_ext == ".csv":
        return ","

    # If extension doesn't help, read first line and detect delimiter
    try:
        with open(file_path, "r", encoding="utf-8") as f:
            first_line = f.readline()
            tab_count = first_line.count("\t")
            comma_count = first_line.count(",")

            # If tabs are present and more than commas, it's TSV
            if tab_count > 0 and tab_count >= comma_count:
                return "\t"
            # Otherwise default to CSV
            return ","
    except Exception:
        # Default to CSV if detection fails
        return ","


def filter_columns(rows_data, max_cols, column_indices):
    """Filter and reorder columns by max_cols or column_indices (column_indices takes precedence)."""
    if not rows_data:
        return rows_data

    if column_indices is not None:
        # Use specified column indices (1-based, converted to 0-based)
        num_cols = len(rows_data[0])
        # Validate indices are within range
        if any(idx >= num_cols for idx in column_indices):
            raise click.BadParameter(
                f"Column index out of range. File has {num_cols} columns (1-based indices 1-{num_cols})"
            )
        # Filter each row to keep only specified columns
        return [[row[idx] for idx in column_indices] for row in rows_data]
    elif max_cols is not None and max_cols > 0:
        # Use max_cols to limit number of columns
        return [row[:max_cols] for row in rows_data]

    return rows_data


def is_numeric(value):
    """Check if a value can be converted to a float."""
    if value is None or value == "":
        return False
    try:
        float(str(value).strip())
        return True
    except (ValueError, TypeError):
        return False


def format_with_significant_digits(value, sig_digits):
    """Format a numeric value with specified number of significant digits."""
    if sig_digits is None or sig_digits <= 0:
        return str(value)

    if not is_numeric(value):
        return str(value)

    try:
        num = float(str(value).strip())
        # Handle zero specially
        if num == 0:
            return "0"

        # Use g format which automatically chooses between fixed and scientific
        # and respects significant digits
        formatted = f"{num:.{sig_digits}g}"
        return formatted
    except (ValueError, TypeError, OverflowError):
        return str(value)


def create_table_slide(
    prs,
    rows_data,
    num_cols,
    left_margin,
    top_margin,
    table_width,
    table_height,
    font_size,
    font_color_rgb,
    header_font_size,
    header_font_color_rgb,
    background_color_rgb,
    header_background_color_rgb,
    header_bold,
    significant_digits,
):
    """Create a slide with a table and apply formatting."""
    # Create blank slide
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Add table
    num_rows = len(rows_data)
    table_shape = slide.shapes.add_table(
        num_rows,
        num_cols,
        Inches(left_margin),
        Inches(top_margin),
        Inches(table_width),
        Inches(table_height),
    )
    table = table_shape.table

    # Fill table and format
    for row_idx, row_data in enumerate(rows_data):
        for col_idx, cell_value in enumerate(row_data):
            cell = table.cell(row_idx, col_idx)
            # Format numeric values with significant digits if specified
            if significant_digits is not None and significant_digits > 0:
                cell.text = format_with_significant_digits(
                    cell_value, significant_digits
                )
            else:
                cell.text = str(cell_value)

            # Apply table font formatting to all cells
            for paragraph in cell.text_frame.paragraphs:
                for run in paragraph.runs:
                    run.font.size = Pt(font_size)
                    run.font.color.rgb = font_color_rgb

            # Apply table background color to all cells
            fill = cell.fill
            fill.solid()
            fill.fore_color.rgb = background_color_rgb

            # Override formatting for header row (first row)
            if row_idx == 0:
                for paragraph in cell.text_frame.paragraphs:
                    for run in paragraph.runs:
                        run.font.bold = header_bold
                        run.font.size = Pt(header_font_size)
                        run.font.color.rgb = header_font_color_rgb
                # Override background for header
                fill = cell.fill
                fill.solid()
                fill.fore_color.rgb = header_background_color_rgb


# Default values
DEFAULTS = {
    "left_margin": 0.5,
    "top_margin": 0.5,
    "table_width": 9.0,
    "table_height": 5.0,
    "font_size": 11,  # Table font size
    "font_color": "0,0,0",  # Table font color (black)
    "header_font_size": 12,  # Header font size (overrides table font size)
    "header_font_color": "255,255,255",  # Header font color (overrides table font color)
    "background_color": "255,255,255",  # Table background color (white)
    "header_background_color": "31,78,121",  # Header background color (overrides table background, dark blue)
    "significant_digits": None,  # Number of significant digits for numeric columns (None = no formatting)
}


@click.command()
@click.argument("input_file", type=click.Path(exists=True))
@click.option(
    "--output",
    "-o",
    default="output_presentation.pptx",
    help="Output PowerPoint file name (default: output_presentation.pptx)",
)
@click.option(
    "--config",
    "-c",
    type=click.Path(exists=True),
    help="YAML configuration file path",
)
@click.option(
    "--left-margin",
    type=float,
    help="Left margin in inches (default: 0.5)",
)
@click.option(
    "--top-margin",
    type=float,
    help="Top margin in inches (default: 0.5)",
)
@click.option(
    "--table-width",
    type=float,
    help="Table width in inches (default: 9.0)",
)
@click.option(
    "--table-height",
    type=float,
    help="Table height in inches (default: 5.0)",
)
@click.option(
    "--font-size",
    type=int,
    help="Table font size in points (applies to all cells, default: 11)",
)
@click.option(
    "--font-color",
    help="Table font color as 'R,G,B' or hex 'A3C477' (applies to all cells, default: '0,0,0')",
)
@click.option(
    "--header-font-size",
    type=int,
    help="Header font size in points (overrides table font size, default: 12)",
)
@click.option(
    "--header-font-color",
    help="Header font color as 'R,G,B' or hex 'A3C477' (overrides table font color, default: '255,255,255')",
)
@click.option(
    "--background-color",
    help="Table background color as 'R,G,B' or hex 'A3C477' (applies to all cells, default: '255,255,255')",
)
@click.option(
    "--header-background-color",
    help="Header background color as 'R,G,B' or hex 'A3C477' (overrides table background, default: '31,78,121')",
)
@click.option(
    "--header-bold/--no-header-bold",
    default=True,
    help="Make header text bold (default: True)",
)
@click.option(
    "--max-rows",
    type=int,
    help="Maximum number of rows to include (default: all rows)",
)
@click.option(
    "--max-cols",
    type=int,
    help="Maximum number of columns to include (default: all columns)",
)
@click.option(
    "--columns",
    help="Comma-separated list of 1-based column indices to keep and reorder (e.g., '1,3,5'). Overrides --max-cols if specified. Columns will appear in the specified order.",
)
@click.option(
    "--max-rows-per-slide",
    type=int,
    help="Maximum number of data rows per slide. If exceeded, creates multiple slides with header repeated on each.",
)
@click.option(
    "--significant-digits",
    type=int,
    help="Number of significant digits to display for numeric columns (default: no formatting)",
)
def main(
    input_file,
    output,
    config,
    left_margin,
    top_margin,
    table_width,
    table_height,
    font_size,
    font_color,
    header_font_size,
    header_font_color,
    background_color,
    header_background_color,
    header_bold,
    max_rows,
    max_cols,
    columns,
    max_rows_per_slide,
    significant_digits,
):
    """Convert CSV or TSV file to PowerPoint presentation with formatted table."""
    # Load YAML config
    yaml_config = load_config(config)

    # Get values with priority: CLI > YAML > defaults
    left_margin_val = get_config_value(
        left_margin, yaml_config, "left_margin", DEFAULTS["left_margin"]
    )
    top_margin_val = get_config_value(
        top_margin, yaml_config, "top_margin", DEFAULTS["top_margin"]
    )
    table_width_val = get_config_value(
        table_width, yaml_config, "table_width", DEFAULTS["table_width"]
    )
    table_height_val = get_config_value(
        table_height, yaml_config, "table_height", DEFAULTS["table_height"]
    )
    # Get table font settings
    font_size_val = get_config_value(
        font_size, yaml_config, "font_size", DEFAULTS["font_size"]
    )
    font_color_str = get_config_value(
        font_color, yaml_config, "font_color", DEFAULTS["font_color"]
    )
    font_color_rgb = parse_color(font_color_str)

    # Get header font settings (override table settings if specified)
    header_font_size_val = get_config_value(
        header_font_size, yaml_config, "header_font_size", DEFAULTS["header_font_size"]
    )
    header_font_color_str = get_config_value(
        header_font_color,
        yaml_config,
        "header_font_color",
        DEFAULTS["header_font_color"],
    )
    header_font_color_rgb = parse_color(header_font_color_str)

    # Get table background color
    background_color_str = get_config_value(
        background_color, yaml_config, "background_color", DEFAULTS["background_color"]
    )
    background_color_rgb = parse_color(background_color_str)

    # Get header background color (overrides table background)
    header_background_color_str = get_config_value(
        header_background_color,
        yaml_config,
        "header_background_color",
        DEFAULTS["header_background_color"],
    )
    header_background_color_rgb = parse_color(header_background_color_str)
    header_bold_val = get_config_value(header_bold, yaml_config, "header_bold", True)

    # Get filtering options with priority: CLI > YAML > defaults
    max_rows_val = get_config_value(max_rows, yaml_config, "max_rows", None)
    max_cols_val = get_config_value(max_cols, yaml_config, "max_cols", None)
    columns_str = get_config_value(columns, yaml_config, "columns", None)
    max_rows_per_slide_val = get_config_value(
        max_rows_per_slide, yaml_config, "max_rows_per_slide", None
    )

    # Get significant digits option
    significant_digits_val = get_config_value(
        significant_digits,
        yaml_config,
        "significant_digits",
        DEFAULTS["significant_digits"],
    )

    # Parse column indices if specified
    column_indices = None
    if columns_str:
        column_indices = parse_column_indices(columns_str)

    # Detect delimiter (CSV or TSV)
    delimiter = detect_delimiter(input_file)

    # Read file (CSV or TSV)
    rows_data = []
    with open(input_file, "r", encoding="utf-8") as file:
        reader = csv.reader(file, delimiter=delimiter)
        for row in reader:
            rows_data.append(row)

    # Filter data before creating table
    rows_data = filter_rows(rows_data, max_rows_val)
    rows_data = filter_columns(rows_data, max_cols_val, column_indices)

    # Separate header from data rows
    if not rows_data:
        click.echo("Error: Input file is empty or has no data.", err=True)
        return

    header_row = rows_data[0]
    data_rows = rows_data[1:]
    num_cols = len(header_row)

    # Create presentation
    prs = Presentation()

    # Determine if we need multiple slides
    if max_rows_per_slide_val is not None and max_rows_per_slide_val > 0:
        # Split data rows into chunks
        num_slides = (
            (len(data_rows) + max_rows_per_slide_val - 1) // max_rows_per_slide_val
            if data_rows
            else 1
        )

        for slide_idx in range(num_slides):
            start_idx = slide_idx * max_rows_per_slide_val
            end_idx = start_idx + max_rows_per_slide_val
            chunk_data_rows = data_rows[start_idx:end_idx]

            # Create slide with header + chunk
            slide_rows = [header_row] + chunk_data_rows
            create_table_slide(
                prs,
                slide_rows,
                num_cols,
                left_margin_val,
                top_margin_val,
                table_width_val,
                table_height_val,
                font_size_val,
                font_color_rgb,
                header_font_size_val,
                header_font_color_rgb,
                background_color_rgb,
                header_background_color_rgb,
                header_bold_val,
                significant_digits_val,
            )

        click.echo(
            f"✓ PowerPoint created with {num_slides} slide(s) containing formatted table: {output}"
        )
    else:
        # Single slide with all data
        all_rows = [header_row] + data_rows
        create_table_slide(
            prs,
            all_rows,
            num_cols,
            left_margin_val,
            top_margin_val,
            table_width_val,
            table_height_val,
            font_size_val,
            font_color_rgb,
            header_font_size_val,
            header_font_color_rgb,
            background_color_rgb,
            header_background_color_rgb,
            header_bold_val,
            significant_digits_val,
        )
        click.echo(f"✓ PowerPoint created with formatted table: {output}")

    # Save
    prs.save(output)


if __name__ == "__main__":
    main()
