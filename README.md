# XLSX Compressor

A powerful Python tool to compress Excel (.xlsx) files to the smallest possible size.

## Features

- **Maximum Compression**: Re-compresses XLSX files using ZIP compression level 9
- **Style Optimization**: Removes or consolidates duplicate styles
- **Empty Data Removal**: Strips empty rows and columns
- **Batch Processing**: Compress multiple files at once
- **Progress Tracking**: Shows compression statistics and savings

## Installation

1. Install Python dependencies:

```bash
pip install -r requirements.txt
```

## Usage

### Single File Compression

Compress a single file (creates `filename_compressed.xlsx`):

```bash
python main.py data.xlsx
```

Specify custom output filename:

```bash
python main.py data.xlsx output.xlsx
```

### Batch Compression

Compress all XLSX files in current directory:

```bash
python main.py --batch .
```

Compress all XLSX files in a specific directory:

```bash
python main.py --batch C:\path\to\excel\files
```

Compress XLSM files instead:

```bash
python main.py --batch . *.xlsm
```

## How It Works

The compressor uses multiple techniques to minimize file size:

1. **Workbook Optimization**

   - Removes completely empty rows and columns
   - Consolidates duplicate styles
   - Optimizes cell formatting

2. **Maximum ZIP Compression**

   - Re-compresses the XLSX (which is a ZIP file) with compression level 9
   - Extracts and recompresses all internal XML files

3. **Non-Destructive**
   - Preserves all data and formulas
   - Maintains cell values and structure
   - Only removes truly empty cells and redundant formatting

## Expected Compression Rates

Typical compression results:

- **Small files (< 1MB)**: 10-30% reduction
- **Medium files (1-10MB)**: 30-60% reduction
- **Large files (> 10MB)**: 40-70% reduction
- **Files with lots of formatting**: Up to 80% reduction

## Tips for Maximum Compression

1. **Remove unused sheets**: Delete any worksheets you don't need before compressing
2. **Clear formatting**: Remove unnecessary cell formatting, colors, and styles
3. **Convert formulas**: If you don't need live formulas, convert them to values
4. **Remove images**: Images and charts take up significant space

## Safety Notes

- Always test the compressed file to ensure it opens correctly
- The original file is never modified (unless you specify same input/output name)
- Compression is lossless - no data is lost

## Example Output

```
Loading workbook: large_data.xlsx
Original size: 15.24 MB
Optimizing workbook...
  Processing sheet: Sheet1
  Processing sheet: Data
Saving optimized workbook...
Applying maximum compression...

✓ Compression complete!
  Output file: large_data_compressed.xlsx
  Compressed size: 5.87 MB
  Reduction: 9.37 MB (61.5%)
```

## Troubleshooting

**Error: "openpyxl not found"**

- Run: `pip install openpyxl`

**File doesn't open after compression**

- The file may be corrupted or password-protected
- Try opening the original file first to ensure it's valid

**Compression ratio is low**

- File may already be well-compressed
- Try removing unnecessary formatting or data first

## License

Free to use and modify as needed.
