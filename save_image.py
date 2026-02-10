#!/usr/bin/env python3
"""
Script to save uploaded dashboard screenshot to images directory
"""

import shutil
from pathlib import Path

def save_dashboard_image():
    """Save the uploaded dashboard screenshot"""
    # Define source and destination paths
    # You'll need to update this path to where your uploaded image is saved
    source_path = "path/to/uploaded/dashboard_overview.png"  # UPDATE THIS PATH
    dest_path = Path("images/dashboard_overview.png")
    
    # Ensure images directory exists
    dest_path.parent.mkdir(exist_ok=True)
    
    try:
        if Path(source_path).exists():
            shutil.copy2(source_path, dest_path)
            print(f"✅ Successfully copied dashboard screenshot to {dest_path}")
        else:
            print(f"❌ Source file not found: {source_path}")
            print("Please update the source_path variable to point to your uploaded image")
    except Exception as e:
        print(f"❌ Error copying file: {e}")

if __name__ == "__main__":
    save_dashboard_image()
