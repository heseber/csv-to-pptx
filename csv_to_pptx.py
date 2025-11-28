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

    color_str = color_str.strip()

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
        return yaml_config[key]
    return default


# Default values
DEFAULTS = {
    "left_margin": 0.5,
    "top_margin": 0.5,
    "table_width": 9.0,
    "table_height": 5.0,
    "font_size": 12,
    "font_color": "255,255,255",  # White
    "background_color": "31,78,121",  # Dark blue
}


@click.command()
@click.argument("input_csv", type=click.Path(exists=True))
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
    help="Header font size in points (default: 12)",
)
@click.option(
    "--font-color",
    help="Header font color as 'R,G,B' or hex 'A3C477' (default: '255,255,255')",
)
@click.option(
    "--background-color",
    help="Header background color as 'R,G,B' or hex 'A3C477' (default: '31,78,121')",
)
def main(
    input_csv,
    output,
    config,
    left_margin,
    top_margin,
    table_width,
    table_height,
    font_size,
    font_color,
    background_color,
):
    """Convert CSV file to PowerPoint presentation with formatted table."""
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
    font_size_val = get_config_value(
        font_size, yaml_config, "font_size", DEFAULTS["font_size"]
    )

    # Parse colors
    font_color_str = get_config_value(
        font_color, yaml_config, "font_color", DEFAULTS["font_color"]
    )
    background_color_str = get_config_value(
        background_color, yaml_config, "background_color", DEFAULTS["background_color"]
    )

    font_color_rgb = parse_color(font_color_str)
    background_color_rgb = parse_color(background_color_str)

    # Read CSV
    rows_data = []
    with open(input_csv, "r", encoding="utf-8") as file:
        csv_reader = csv.reader(file)
        for row in csv_reader:
            rows_data.append(row)

    # Create presentation
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Add table
    num_rows = len(rows_data)
    num_cols = len(rows_data[0]) if rows_data else 0

    table_shape = slide.shapes.add_table(
        num_rows,
        num_cols,
        Inches(left_margin_val),
        Inches(top_margin_val),
        Inches(table_width_val),
        Inches(table_height_val),
    )
    table = table_shape.table

    # Fill table and format
    for row_idx, row_data in enumerate(rows_data):
        for col_idx, cell_value in enumerate(row_data):
            cell = table.cell(row_idx, col_idx)
            cell.text = str(cell_value)

            # Format header row (first row)
            if row_idx == 0:
                for paragraph in cell.text_frame.paragraphs:
                    for run in paragraph.runs:
                        run.font.bold = True
                        run.font.size = Pt(font_size_val)
                        run.font.color.rgb = font_color_rgb
                # Background for header
                fill = cell.fill
                fill.solid()
                fill.fore_color.rgb = background_color_rgb

    # Save
    prs.save(output)
    click.echo(f"✓ PowerPoint created with formatted table: {output}")


if __name__ == "__main__":
    main()
