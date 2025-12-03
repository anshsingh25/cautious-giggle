# Bulk Image Downloader

A Python script to automatically download and rename product images from Excel files.

## Features

- 🚀 Bulk downloads images from URLs in Excel columns
- 📝 Auto-renames files using SKU codes (e.g., `AW-MSage-07-1.jpg`, `AW-MSage-07-2.jpg`)
- ✅ Skips already downloaded images (resumable downloads)
- 🖼️ Supports JPG, PNG, GIF, and WebP formats
- ⚡ Automatic file extension detection from Content-Type headers
- 🛡️ Error handling for broken URLs/timeouts

## Requirements

- Python 3.6+
- `requests` library
- `openpyxl` library

## Installation

1. Clone this repository:
```bash
git clone https://github.com/anshsingh25/bulk_image_downloader.git
cd bulk_image_downloader
```

2. Install required packages:
```bash
pip install -r requirements.txt
```

## Usage

1. Prepare your Excel file with the following structure:
   - **Column 1 (A)**: SKU/Product Code (e.g., `AW-MSage-07`)
   - **Column 2 onwards (B, C, D...)**: Image URLs

2. Update the script to point to your Excel file:
   ```python
   wb = load_workbook('your-file.xlsx')
   ```

3. Run the script:
   ```bash
   python image_name_saving_advanced.py
   ```

4. Images will be saved in the `product_images/` folder with the naming format:
   - `{SKU}-{image_number}.{ext}`
   - Example: `AW-MSage-07-1.jpg`, `AW-MSage-07-2.jpg`

## How It Works

- The script reads the Excel file row by row
- For each row, it extracts the SKU from column 1
- It downloads all image URLs from columns 2 onwards
- Images are saved with the format: `{SKU}-{image_number}.{extension}`
- If an image already exists, it will be skipped (resumable downloads)

## Notes

- The script automatically detects image format from HTTP Content-Type headers
- Invalid filename characters are automatically sanitized
- The script processes all rows in the Excel file
- Progress is displayed in the console as images are downloaded

## License

MIT License
