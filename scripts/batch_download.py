#!/usr/bin/env python3
"""
[Auxiliary Script]
Batch download files from a list of URLs.

This script is a generic utility for batch downloading.

Usage:
    # Default behavior (uses file_urls.txt -> output/):
    python3 scripts/batch_download.py

    # Generic usage:
    python3 scripts/batch_download.py --file my_urls.txt --output my_downloads/
"""

import os
import sys
import urllib.request
from pathlib import Path
from concurrent.futures import ThreadPoolExecutor, as_completed

# Download directory defaults
# Since this script is in the 'scripts' folder, the project root is one level up
PROJECT_ROOT = Path(__file__).parent.parent
DEFAULT_DOWNLOAD_DIR = PROJECT_ROOT / "output"
DEFAULT_URLS_FILE = PROJECT_ROOT / "file_urls.txt"


def get_urls_from_file(filepath: Path) -> list[str]:
    """Read URLs from a text file, one per line"""
    if not filepath.exists():
        return []
    
    with open(filepath, 'r', encoding='utf-8') as f:
        # Filter out empty lines and comments
        return [line.strip() for line in f if line.strip() and not line.strip().startswith('#')]


def download_file(url: str, download_dir: Path) -> tuple[str, bool, str]:
    """
    Download a single file from URL
    
    Returns:
        tuple: (filename, success, message)
    """
    try:
        # Extract filename from URL
        filename = url.split('/')[-1]
        # Basic cleanup for filename if needed
        if '?' in filename:
            filename = filename.split('?')[0]
            
        filepath = download_dir / filename
        
        # Download the file
        # Add a User-Agent to avoid some basic blocking
        opener = urllib.request.build_opener()
        opener.addheaders = [('User-Agent', 'Mozilla/5.0')]
        urllib.request.install_opener(opener)
        
        urllib.request.urlretrieve(url, filepath)
        
        # Verify file was downloaded
        if filepath.exists() and filepath.stat().st_size > 0:
            return filename, True, f"✓ Downloaded successfully ({filepath.stat().st_size} bytes)"
        else:
            return filename, False, "✗ File is empty or not created"
            
    except Exception as e:
        filename = url.split('/')[-1] if '/' in url else "unknown"
        return filename, False, f"✗ Error: {str(e)}"


def main():
    """Main function to batch download all files"""
    import argparse
    
    parser = argparse.ArgumentParser(description="Batch download files from a list of URLs.")
    parser.add_argument("-f", "--file", type=Path, default=DEFAULT_URLS_FILE,
                        help=f"Path to the text file containing URLs (default: {DEFAULT_URLS_FILE.name})")
    parser.add_argument("-o", "--output", type=Path, default=DEFAULT_DOWNLOAD_DIR,
                        help=f"Directory to save downloaded files (default: {DEFAULT_DOWNLOAD_DIR.name}/)")
    
    args = parser.parse_args()
    
    urls_file = args.file
    download_dir = args.output
    
    # Load URLs
    urls = get_urls_from_file(urls_file)
    
    print(f"{'='*60}")
    print(" Batch File Downloader")
    print(f"{'='*60}")
    
    if not urls:
        print(f"No URLs found in '{urls_file}'")
        if urls_file == DEFAULT_URLS_FILE:
            print(f"Please create a file named '{urls_file.name}' with one URL per line.")
            print("Example content:")
            print("https://example.com/file1.pdf")
            print("https://example.com/file2.zip")
        return

    # Create download directory
    download_dir.mkdir(parents=True, exist_ok=True)
    
    print(f"Found {len(urls)} URLs in {urls_file.name}.")
    print(f"Download directory: {download_dir.absolute()}\n")
    
    # Download files concurrently using ThreadPoolExecutor
    successful = 0
    failed = 0
    
    with ThreadPoolExecutor(max_workers=10) as executor:
        # Submit all download tasks
        future_to_url = {executor.submit(download_file, url, download_dir): url for url in urls}
        
        # Process completed downloads
        for future in as_completed(future_to_url):
            filename, success, message = future.result()
            print(f"{filename}: {message}")
            
            if success:
                successful += 1
            else:
                failed += 1
    
    # Print summary
    print(f"\n{'='*60}")
    print(f"Download Summary:")
    print(f"  Total files: {len(urls)}")
    print(f"  Successful: {successful}")
    print(f"  Failed: {failed}")
    print(f"  Download directory: {download_dir.absolute()}")
    print(f"{'='*60}")


if __name__ == "__main__":
    main()
