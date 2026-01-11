"""
SBB Tables to Excel Extractor

Extracts tables from SBB quarterly report PDFs and exports them to formatted Excel files.
"""

import argparse
import os
import sys
from pathlib import Path
from typing import Optional

import camelot
import pandas as pd
import xlsxwriter
import yaml


def load_config(config_path: Path) -> dict:
    """Load configuration from YAML file."""
    if not config_path.exists():
        print(f"Warning: Config file not found at {config_path}, using defaults.")
        return get_default_config()
    
    with open(config_path, 'r', encoding='utf-8') as f:
        return yaml.safe_load(f)


def get_default_config() -> dict:
    """Return default configuration values."""
    return {
        'extraction': {
            'pages': '15,18,20,22,23,24,28',
            'camelot': {
                'flavor': 'stream',
                'edge_tol': 900,
                'row_tol': 10,
                'column_tol': 15,
                'flag_size': True
            }
        },
        'excel': {
            'max_column_width': 50,
            'header': {
                'bold': True,
                'text_wrap': True,
                'valign': 'top',
                'fg_color': '#D7E4BD',
                'border': 1
            },
            'cell': {
                'border': 1,
                'align': 'left',
                'valign': 'vcenter'
            },
            'number': {
                'border': 1,
                'num_format': '#,##0.00'
            }
        },
        'sheet_names': {}
    }


def validate_input_file(input_path: Path) -> None:
    """Validate that the input PDF file exists and is readable."""
    if not input_path.exists():
        raise FileNotFoundError(f"Input file not found: {input_path}")
    if not input_path.suffix.lower() == '.pdf':
        raise ValueError(f"Input file must be a PDF: {input_path}")
    if not os.access(input_path, os.R_OK):
        raise PermissionError(f"Cannot read input file: {input_path}")


def extract_tables(input_path: Path, config: dict) -> list:
    """
    Extract tables from PDF using Camelot.
    
    Args:
        input_path: Path to the input PDF file
        config: Configuration dictionary
        
    Returns:
        List of extracted tables
    """
    extraction_config = config.get('extraction', {})
    pages = extraction_config.get('pages', '15,18,20,22,23,24,28')
    camelot_config = extraction_config.get('camelot', {})
    
    print(f"Extracting tables from pages: {pages}")
    
    tables = camelot.read_pdf(
        str(input_path),
        pages=pages,
        layout_kwargs={'detect_vertical': True, 'all_texts': True},
        flavor=camelot_config.get('flavor', 'stream'),
        flag_size=camelot_config.get('flag_size', True),
        edge_tol=camelot_config.get('edge_tol', 900),
        row_tol=camelot_config.get('row_tol', 10),
        column_tol=camelot_config.get('column_tol', 15)
    )
    
    print(f"Found {len(tables)} tables")
    return tables


def create_excel_formats(workbook: xlsxwriter.Workbook, config: dict) -> dict:
    """
    Create Excel formats from configuration.
    
    Args:
        workbook: xlsxwriter Workbook instance
        config: Configuration dictionary
        
    Returns:
        Dictionary of format objects
    """
    excel_config = config.get('excel', {})
    
    formats = {
        'header': workbook.add_format(excel_config.get('header', {
            'bold': True,
            'text_wrap': True,
            'valign': 'top',
            'fg_color': '#D7E4BD',
            'border': 1
        })),
        'cell': workbook.add_format(excel_config.get('cell', {
            'border': 1,
            'align': 'left',
            'valign': 'vcenter'
        })),
        'number': workbook.add_format(excel_config.get('number', {
            'border': 1,
            'num_format': '#,##0.00'
        }))
    }
    
    return formats


def get_sheet_name(index: int, config: dict) -> str:
    """Get sheet name for a table index."""
    sheet_names = config.get('sheet_names', {})
    return sheet_names.get(index, f'Table {index + 1}')


def is_numeric_value(value: str) -> bool:
    """Check if a string value represents a number."""
    try:
        # Remove common formatting characters
        cleaned = value.replace(',', '').replace(' ', '').replace('%', '')
        float(cleaned)
        return True
    except (ValueError, AttributeError):
        return False


def export_to_excel(tables: list, output_path: Path, config: dict) -> None:
    """
    Export extracted tables to a formatted Excel file.
    
    Args:
        tables: List of extracted tables from Camelot
        output_path: Path for the output Excel file
        config: Configuration dictionary
    """
    excel_config = config.get('excel', {})
    max_col_width = excel_config.get('max_column_width', 50)
    
    # Ensure output directory exists
    output_path.parent.mkdir(parents=True, exist_ok=True)
    
    writer = pd.ExcelWriter(str(output_path), engine='xlsxwriter')
    workbook = writer.book
    formats = create_excel_formats(workbook, config)
    
    for i, table in enumerate(tables):
        df = table.df
        sheet_name = get_sheet_name(i, config)
        
        # Truncate sheet name if too long (Excel limit is 31 chars)
        if len(sheet_name) > 31:
            sheet_name = sheet_name[:28] + '...'
        
        print(f"  Writing sheet: {sheet_name} ({len(df)} rows)")
        
        # Write data starting from row 1 (leave row 0 for headers)
        df.to_excel(writer, sheet_name=sheet_name, index=False, header=False, startrow=1)
        
        worksheet = writer.sheets[sheet_name]
        
        # Write header row with formatting
        for col_num, value in enumerate(df.columns.values):
            worksheet.write(0, col_num, value, formats['header'])
        
        # Apply cell formatting to data rows
        for row_num in range(len(df)):
            for col_num in range(len(df.columns)):
                cell_value = df.iloc[row_num, col_num]
                # Use number format for numeric values
                if is_numeric_value(str(cell_value)):
                    worksheet.write(row_num + 1, col_num, cell_value, formats['number'])
                else:
                    worksheet.write(row_num + 1, col_num, cell_value, formats['cell'])
        
        # Auto-adjust column widths
        for col_num, col in enumerate(df.columns):
            max_length = max(
                df[col].astype(str).map(len).max(),
                len(str(col))
            )
            worksheet.set_column(col_num, col_num, min(max_length + 2, max_col_width))
    
    writer.close()
    print(f"Excel file saved to: {output_path}")


def process_file(filename: str, base_dir: Path, config: dict) -> bool:
    """
    Process a single PDF file.
    
    Args:
        filename: Name of the PDF file (without extension)
        base_dir: Base directory of the project
        config: Configuration dictionary
        
    Returns:
        True if successful, False otherwise
    """
    input_path = base_dir / 'inputs' / f'{filename}.pdf'
    output_path = base_dir / 'outputs' / f'{filename}.xlsx'
    
    print(f"\nProcessing: {input_path.name}")
    print("-" * 40)
    
    validate_input_file(input_path)
    tables = extract_tables(input_path, config)
    
    if len(tables) == 0:
        print("Warning: No tables found in the PDF")
        return False
    
    export_to_excel(tables, output_path, config)
    return True


def process_batch(base_dir: Path, config: dict) -> tuple[int, int]:
    """
    Process all PDF files in the inputs folder.
    
    Args:
        base_dir: Base directory of the project
        config: Configuration dictionary
        
    Returns:
        Tuple of (successful_count, failed_count)
    """
    inputs_dir = base_dir / 'inputs'
    pdf_files = list(inputs_dir.glob('*.pdf'))
    
    if not pdf_files:
        print("No PDF files found in inputs folder")
        return 0, 0
    
    print(f"Found {len(pdf_files)} PDF file(s) to process")
    
    success_count = 0
    fail_count = 0
    
    for pdf_path in pdf_files:
        filename = pdf_path.stem
        try:
            if process_file(filename, base_dir, config):
                success_count += 1
            else:
                fail_count += 1
        except Exception as e:
            print(f"Error processing {filename}: {e}")
            fail_count += 1
    
    return success_count, fail_count


def main() -> int:
    """Main entry point."""
    parser = argparse.ArgumentParser(
        description='Extract tables from SBB quarterly report PDFs to Excel',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  python main.py 2025_q1              Extract tables from 2025_q1.pdf
  python main.py --batch              Process all PDFs in inputs folder
  python main.py 2025_q1 --pages 1-5  Extract from specific pages
        """
    )
    
    parser.add_argument(
        'filename',
        nargs='?',
        help='PDF filename without extension (e.g., 2025_q1)'
    )
    parser.add_argument(
        '--batch', '-b',
        action='store_true',
        help='Process all PDF files in the inputs folder'
    )
    parser.add_argument(
        '--pages', '-p',
        type=str,
        help='Override page numbers to extract (e.g., "1,2,5" or "1-10")'
    )
    parser.add_argument(
        '--config', '-c',
        type=str,
        help='Path to custom config file'
    )
    
    args = parser.parse_args()
    
    # Determine base directory (parent of src folder)
    base_dir = Path(__file__).parent.parent.resolve()
    
    # Load configuration
    config_path = Path(args.config) if args.config else base_dir / 'config.yaml'
    config = load_config(config_path)
    
    # Override pages if specified
    if args.pages:
        config.setdefault('extraction', {})['pages'] = args.pages
    
    try:
        if args.batch:
            success, fail = process_batch(base_dir, config)
            print(f"\nBatch complete: {success} succeeded, {fail} failed")
            return 0 if fail == 0 else 1
        
        elif args.filename:
            process_file(args.filename, base_dir, config)
            return 0
        
        else:
            # Interactive mode (backward compatible)
            print("Enter the filename (e.g., 2025_q1):")
            filename = input().strip()
            if not filename:
                print("Error: No filename provided")
                return 1
            process_file(filename, base_dir, config)
            return 0
            
    except FileNotFoundError as e:
        print(f"Error: {e}")
        return 1
    except PermissionError as e:
        print(f"Permission error: {e}")
        return 1
    except ValueError as e:
        print(f"Invalid input: {e}")
        return 1
    except Exception as e:
        print(f"Unexpected error: {e}")
        if os.environ.get('DEBUG'):
            raise
        return 1


if __name__ == '__main__':
    sys.exit(main())