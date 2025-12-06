"""
XLSX Compressor - Compress Excel files to the smallest possible size
"""
import os
import sys
import zipfile
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, Border, Fill, PatternFill
from openpyxl.utils import get_column_letter
import tempfile
import shutil


def remove_unused_styles(workbook):
    """Remove or consolidate duplicate styles"""
    # This helps reduce file size by minimizing style definitions
    for sheet in workbook.worksheets:
        for row in sheet.iter_rows():
            for cell in row:
                # Reset to default styles if possible
                if cell.value is None:
                    cell.font = Font()
                    cell.alignment = Alignment()
                    cell.border = Border()
                    cell.fill = PatternFill()


def optimize_formulas(workbook):
    """Convert formulas to values where beneficial"""
    for sheet in workbook.worksheets:
        for row in sheet.iter_rows():
            for cell in row:
                # You can optionally convert formulas to values
                # Uncomment if you want to convert all formulas to static values
                # if cell.data_type == 'f':
                #     cell.value = cell.value
                pass


def remove_empty_rows_columns(sheet):
    """Remove completely empty rows and columns"""
    # Remove empty rows from the end
    max_row = sheet.max_row
    while max_row > 0:
        if all(cell.value is None for cell in sheet[max_row]):
            sheet.delete_rows(max_row)
            max_row -= 1
        else:
            break
    
    # Remove empty columns from the end
    max_col = sheet.max_column
    while max_col > 0:
        col_letter = get_column_letter(max_col)
        if all(cell.value is None for cell in sheet[col_letter]):
            sheet.delete_cols(max_col)
            max_col -= 1
        else:
            break


def compress_xlsx(input_file, output_file=None, max_compression=True):
    """
    Compress an XLSX file to minimize its size
    
    Args:
        input_file: Path to input XLSX file
        output_file: Path to output XLSX file (optional, will create _compressed version)
        max_compression: Use maximum compression (slower but smaller file)
    
    Returns:
        tuple: (output_path, original_size, compressed_size, compression_ratio)
    """
    input_path = Path(input_file)
    
    if not input_path.exists():
        raise FileNotFoundError(f"Input file not found: {input_file}")
    
    if not input_path.suffix.lower() in ['.xlsx', '.xlsm']:
        raise ValueError("Input file must be an XLSX or XLSM file")
    
    # Determine output file path
    if output_file is None:
        output_path = input_path.parent / f"{input_path.stem}_compressed{input_path.suffix}"
    else:
        output_path = Path(output_file)
    
    # Get original file size
    original_size = input_path.stat().st_size
    
    print(f"Loading workbook: {input_path.name}")
    print(f"Original size: {format_size(original_size)}")
    
    # Load workbook with data_only=False to preserve formulas
    wb = load_workbook(input_path)
    
    print("Optimizing workbook...")
    
    # Optimize each worksheet
    for sheet_name in wb.sheetnames:
        sheet = wb[sheet_name]
        print(f"  Processing sheet: {sheet_name}")
        
        # Remove empty rows and columns
        remove_empty_rows_columns(sheet)
        
        # Remove unused styles
        # remove_unused_styles(wb)  # Can be slow for large files
    
    # Create temporary file for initial save
    with tempfile.NamedTemporaryFile(suffix='.xlsx', delete=False) as tmp:
        temp_path = tmp.name
    
    try:
        # Save with openpyxl
        print("Saving optimized workbook...")
        wb.save(temp_path)
        wb.close()
        
        # Re-compress with maximum compression
        if max_compression:
            print("Applying maximum compression...")
            recompress_zip(temp_path, output_path)
        else:
            shutil.move(temp_path, output_path)
        
        # Get compressed file size
        compressed_size = output_path.stat().st_size
        compression_ratio = (1 - compressed_size / original_size) * 100
        
        print(f"\n✓ Compression complete!")
        print(f"  Output file: {output_path.name}")
        print(f"  Compressed size: {format_size(compressed_size)}")
        print(f"  Reduction: {format_size(original_size - compressed_size)} ({compression_ratio:.1f}%)")
        
        return str(output_path), original_size, compressed_size, compression_ratio
        
    finally:
        # Clean up temp file if it still exists
        if os.path.exists(temp_path):
            os.remove(temp_path)


def recompress_zip(input_zip, output_zip):
    """
    Recompress a ZIP file (XLSX) with maximum compression settings
    """
    with tempfile.TemporaryDirectory() as temp_dir:
        temp_path = Path(temp_dir)
        
        # Extract all files
        with zipfile.ZipFile(input_zip, 'r') as zip_in:
            zip_in.extractall(temp_path)
        
        # Recompress with maximum settings
        with zipfile.ZipFile(output_zip, 'w', zipfile.ZIP_DEFLATED, compresslevel=9) as zip_out:
            for file_path in temp_path.rglob('*'):
                if file_path.is_file():
                    arcname = file_path.relative_to(temp_path)
                    zip_out.write(file_path, arcname)


def format_size(bytes_size):
    """Format bytes to human-readable size"""
    for unit in ['B', 'KB', 'MB', 'GB']:
        if bytes_size < 1024.0:
            return f"{bytes_size:.2f} {unit}"
        bytes_size /= 1024.0
    return f"{bytes_size:.2f} TB"


def batch_compress(directory, pattern="*.xlsx"):
    """
    Compress all XLSX files in a directory
    
    Args:
        directory: Directory containing XLSX files
        pattern: File pattern to match (default: *.xlsx)
    """
    dir_path = Path(directory)
    files = list(dir_path.glob(pattern))
    
    if not files:
        print(f"No files matching '{pattern}' found in {directory}")
        return
    
    print(f"Found {len(files)} file(s) to compress\n")
    
    total_original = 0
    total_compressed = 0
    
    for i, file_path in enumerate(files, 1):
        print(f"[{i}/{len(files)}] Processing: {file_path.name}")
        print("-" * 60)
        
        try:
            _, orig_size, comp_size, _ = compress_xlsx(file_path)
            total_original += orig_size
            total_compressed += comp_size
            print()
        except Exception as e:
            print(f"Error processing {file_path.name}: {e}\n")
    
    if total_original > 0:
        total_reduction = (1 - total_compressed / total_original) * 100
        print("=" * 60)
        print("BATCH COMPRESSION SUMMARY")
        print("=" * 60)
        print(f"Total original size: {format_size(total_original)}")
        print(f"Total compressed size: {format_size(total_compressed)}")
        print(f"Total space saved: {format_size(total_original - total_compressed)} ({total_reduction:.1f}%)")


def main():
    """Main entry point for command-line usage"""
    if len(sys.argv) < 2:
        print("XLSX Compressor - Compress Excel files to minimize size")
        print("\nUsage:")
        print("  Single file:  python main.py <input.xlsx> [output.xlsx]")
        print("  Batch mode:   python main.py --batch <directory> [pattern]")
        print("\nExamples:")
        print("  python main.py data.xlsx")
        print("  python main.py data.xlsx compressed_data.xlsx")
        print("  python main.py --batch ./excel_files")
        print("  python main.py --batch ./excel_files *.xlsm")
        sys.exit(1)
    
    if sys.argv[1] == "--batch":
        directory = sys.argv[2] if len(sys.argv) > 2 else "."
        pattern = sys.argv[3] if len(sys.argv) > 3 else "*.xlsx"
        batch_compress(directory, pattern)
    else:
        input_file = sys.argv[1]
        output_file = sys.argv[2] if len(sys.argv) > 2 else None
        
        try:
            compress_xlsx(input_file, output_file)
        except Exception as e:
            print(f"Error: {e}")
            sys.exit(1)


if __name__ == "__main__":
    main()
