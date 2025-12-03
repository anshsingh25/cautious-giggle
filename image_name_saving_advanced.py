import os
import re
import requests
from openpyxl import load_workbook

# Load the Excel file
wb = load_workbook('Ansh-File.xlsx')
# Use the first sheet (or specify sheet name if needed)
sheet = wb.active

# Create a directory to save the images if it doesn't exist
if not os.path.exists('product_images'):
    os.makedirs('product_images')

def sanitize_filename(filename):
    """Remove invalid characters from filename"""
    # Remove or replace invalid characters for filenames
    filename = re.sub(r'[<>:"/\\|?*]', '_', str(filename))
    # Remove any leading/trailing spaces and dots
    filename = filename.strip('. ')
    # Limit filename length
    if len(filename) > 200:
        filename = filename[:200]
    return filename

# Counter to track downloaded images
downloaded_count = 0

# Iterate through each row in the sheet (skip header row)
for row in sheet.iter_rows(min_row=2, values_only=True):
    # Get SKU from column 1 (row[0])
    sku = row[0] if row[0] else "unknown"
    
    # Sanitize SKU (remove invalid characters but keep hyphens)
    sku = str(sku).strip()
    sku = re.sub(r'[<>:"/\\|?*]', '_', sku)
    
    # Process each image column starting from column 2 (row[1] onwards)
    image_number = 1
    for url in row[1:]:  # Columns 2 onwards (0-based index 1 onwards)
        if url and isinstance(url, str):  # If there's a URL in this cell
            try:
                # Store current image number before incrementing
                current_image_num = image_number
                image_number += 1
                
                # Download and save the image
                response = requests.get(url, timeout=30)
                if response.status_code == 200:
                    # Determine file extension from Content-Type header only
                    content_type = response.headers.get('Content-Type', '').lower()
                    ext = '.jpg'  # default
                    if 'png' in content_type:
                        ext = '.png'
                    elif 'gif' in content_type:
                        ext = '.gif'
                    elif 'webp' in content_type:
                        ext = '.webp'
                    elif 'jpeg' in content_type or 'jpg' in content_type:
                        ext = '.jpg'
                    
                    # Create the new filename using only SKU and image number: SKU-image_number.ext
                    new_filename = f"{sku}-{current_image_num}{ext}"
                    filepath = os.path.join('product_images', new_filename)
                    
                    with open(filepath, 'wb') as f:
                        f.write(response.content)
                    downloaded_count += 1
                    print(f"Saved ({downloaded_count}): {new_filename}")
                else:
                    print(f"Failed to download (status {response.status_code}): {url[:50]}...")
                    
            except Exception as e:
                print(f"Error processing {url[:50] if url else 'None'}...: {str(e)}")

print(f"Image download completed. Downloaded {downloaded_count} images.")