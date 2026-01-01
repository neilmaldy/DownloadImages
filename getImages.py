import sys
import os
import re
import requests
from pathlib import Path
from openpyxl import load_workbook
from urllib.parse import urlparse
import logging
from datetime import datetime

# Configure logging
log_filename = "errors.log"
logging.basicConfig(
    filename=log_filename,
    level=logging.ERROR,
    format='%(asctime)s - %(levelname)s - %(message)s'
)

def get_image_format(url, response_headers):
    """Determine image format from URL or response headers."""
    # Try to get format from Content-Type header
    content_type = response_headers.get('content-type', '').lower()
    if 'jpeg' in content_type or 'jpg' in content_type:
        return 'jpg'
    elif 'png' in content_type:
        return 'png'
    elif 'gif' in content_type:
        return 'gif'
    elif 'webp' in content_type:
        return 'webp'
    
    # Try to get format from URL
    parsed_url = urlparse(url)
    path = parsed_url.path.lower()
    
    for fmt in ['jpg', 'jpeg', 'png', 'gif', 'webp']:
        if f'.{fmt}' in path:
            return 'jpg' if fmt == 'jpeg' else fmt
    
    # Default to jpg if format cannot be determined
    return 'jpg'

def sanitize_filename(filename):
    """Replace any non-alphanumeric character with an underscore."""
    return re.sub(r'[^a-zA-Z0-9]', '_', filename)

def download_image(url, filepath):
    """Download image from URL and save to filepath."""
    try:
        response = requests.get(url, timeout=10)
        response.raise_for_status()
        
        with open(filepath, 'wb') as f:
            f.write(response.content)
        return True
    except requests.exceptions.RequestException as e:
        raise Exception(f"Failed to download from {url}: {str(e)}")

def process_excel_file(input_file):
    """Process Excel file and download images."""
    
    # Check if input file exists
    if not os.path.exists(input_file):
        print(f"Error: Input file '{input_file}' not found.")
        sys.exit(1)
    
    # Create Photos directory if it doesn't exist
    photos_dir = Path("Photos")
    photos_dir.mkdir(exist_ok=True)
    print(f"Using Photos directory: {photos_dir.absolute()}\n")
    
    # Load workbook
    try:
        workbook = load_workbook(input_file)
        sheet = workbook.active
    except Exception as e:
        print(f"Error: Failed to load Excel file: {str(e)}")
        sys.exit(1)
    
    # Get all rows with data
    rows = list(sheet.iter_rows(min_row=2, values_only=True))  # Skip header row
    
    if not rows:
        print("Error: No data rows found in Excel file.")
        sys.exit(1)
    
    total_rows = len(rows)
    downloaded_count = 0
    skipped_count = 0
    failed_count = 0
    
    print(f"Processing {total_rows} rows from Excel file...\n")
    
    for idx, row in enumerate(rows, 1):
        try:
            # Extract columns (0-indexed)
            id_val = row[0]              # Column A: ID
            name = row[1]                # Column B: Name
            dob = row[2]                 # Column C: Date of Birth
            gender = row[3]              # Column D: Gender
            email = row[4]               # Column E: Contact Email
            delegation = row[5]          # Column F: Delegation
            badge_photo_url = row[6]     # Column G: Badge Photo
            
            # Skip if URL is empty
            if not badge_photo_url or (isinstance(badge_photo_url, str) and badge_photo_url.strip() == ''):
                print(f"[{idx}/{total_rows}] Skipping row {idx}: No Badge Photo URL provided")
                skipped_count += 1
                continue
            
            # Sanitize strings (replace spaces with underscores)
            safe_name = sanitize_filename(str(name)) if name else "Unknown"
            safe_delegation = sanitize_filename(str(delegation)) if delegation else "Unknown"
            
            # Create filename
            base_filename = f"{safe_delegation}-{safe_name}-{id_val}"
            
            # Download image
            try:
                response = requests.head(badge_photo_url, timeout=10, allow_redirects=True)
                image_format = get_image_format(badge_photo_url, response.headers)
            except:
                # If HEAD request fails, try GET and assume format from URL or default to jpg
                image_format = 'jpg'
            
            filename = f"{base_filename}.{image_format}"
            filepath = photos_dir / filename
            
            download_image(badge_photo_url, str(filepath))
            
            print(f"[{idx}/{total_rows}] Downloaded: {filename}")
            downloaded_count += 1
            
        except Exception as e:
            failed_count += 1
            error_msg = f"Row {idx} (ID: {row[0]}): {str(e)}"
            print(f"[{idx}/{total_rows}] Error: {error_msg}")
            logging.error(error_msg)
    
    # Print summary report
    print("\n" + "="*60)
    print("DOWNLOAD SUMMARY REPORT")
    print("="*60)
    print(f"Total rows processed:     {total_rows}")
    print(f"Images downloaded:        {downloaded_count}")
    print(f"Rows skipped (no URL):    {skipped_count}")
    print(f"Failed downloads:         {failed_count}")
    print(f"Photos directory:         {photos_dir.absolute()}")
    
    if failed_count > 0:
        print(f"\nErrors logged to:         {os.path.abspath(log_filename)}")
    
    print("="*60 + "\n")
    input("Press any key to exit...")

def main():
    """Main entry point for the CLI tool."""
    if len(sys.argv) != 2:
        print("Usage: python getImages.py <input_excel_file>")
        print("Example: python getImages.py input.xlsx")
        sys.exit(1)
    
    input_file = sys.argv[1]
    process_excel_file(input_file)

if __name__ == "__main__":
    main()

