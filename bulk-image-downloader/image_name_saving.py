import os
import requests
from urllib.parse import unquote
from openpyxl import load_workbook

# Load the Excel file
wb = load_workbook('product.xlsx')
sheet = wb['product']

# Create a directory to save the images if it doesn't exist
if not os.path.exists('product_images'):
    os.makedirs('product_images')

# Iterate through each row in the sheet (skip header row)
for row in sheet.iter_rows(min_row=2, values_only=True):
    status = row[0]
    product_code = row[1]
    
    # Process each image column (columns C to V)
    image_number = 1
    for url in row[2:22]:  # Columns C to V (0-based index 2 to 21)
        if url:  # If there's a URL in this cell
            try:
                # Get the filename from the URL
                filename = unquote(url.split('/')[-1])
                
                # Determine file extension
                if '.jpg' in filename.lower():
                    ext = '.jpg'
                elif '.jpeg' in filename.lower():
                    ext = '.jpg'
                elif '.png' in filename.lower():
                    ext = '.png'
                elif '.gif' in filename.lower():
                    ext = '.gif'
                else:
                    ext = '.jpg'  # default to jpg if extension not clear
                
                # Create the new filename
                new_filename = f"{product_code}_image{image_number}{ext}"
                image_number += 1
                
                # Download and save the image
                response = requests.get(url)
                if response.status_code == 200:
                    with open(f'product_images/{new_filename}', 'wb') as f:
                        f.write(response.content)
                    print(f"Saved: {new_filename}")
                else:
                    print(f"Failed to download: {url}")
                    
            except Exception as e:
                print(f"Error processing {url}: {str(e)}")

print("Image download completed.")