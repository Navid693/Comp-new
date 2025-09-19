import pandas as pd
import os
from openpyxl import load_workbook
from openpyxl.drawing.image import Image
from openpyxl.styles import Alignment
import jdatetime

def import_screenshots_to_excel(excel_file_path):
    """
    Reads Excel file and imports screenshots based on Screenshot Path column.
    Creates a new Excel file with embedded images.
    """
    print("🖼️  Starting Screenshot Import Process...")
    
    # Get current date for output file
    today = jdatetime.date.today()
    today_str = today.strftime("%Y-%m-%d")
    
    # Load the Excel file
    try:
        df = pd.read_excel(excel_file_path, sheet_name=None)  # Read all sheets
        print(f"✅ Loaded Excel file: {excel_file_path}")
        print(f"📊 Found {len(df)} sheets")
    except Exception as e:
        print(f"❌ Error loading Excel file: {e}")
        return
    
    # Create output file name
    output_file = f"Softmenu_Database_With_Images_{today_str}.xlsx"
    
    # Load workbook for editing
    try:
        workbook = load_workbook(excel_file_path)
        print(f"📝 Workbook loaded for editing")
    except Exception as e:
        print(f"❌ Error loading workbook: {e}")
        return
    
    total_images_imported = 0
    total_images_failed = 0
    
    # Process each sheet
    for sheet_name, sheet_df in df.items():
        print(f"\n📋 Processing sheet: {sheet_name}")
        
        # Get the worksheet
        worksheet = workbook[sheet_name]
        
        # Find Screenshot Path column
        screenshot_col = None
        for col_idx, col_name in enumerate(sheet_df.columns, 1):
            if 'Screenshot' in col_name and 'Path' in col_name:
                screenshot_col = col_idx
                break
        
        if screenshot_col is None:
            print(f"   ⚠️  No Screenshot Path column found in {sheet_name}")
            continue
        
        print(f"   📸 Found Screenshot Path column at position {screenshot_col}")
        
        # Process each row
        for row_idx, row_data in sheet_df.iterrows():
            screenshot_path = row_data.get('Screenshot Path', '')
            
            if pd.isna(screenshot_path) or screenshot_path == 'N/A' or screenshot_path == 'Screenshot Failed':
                continue
            
            # Check if file exists
            if os.path.exists(screenshot_path):
                try:
                    # Load and resize image
                    img = Image(screenshot_path)
                    
                    # Resize image to fit in cell (max width: 200px, max height: 150px)
                    img.width = min(img.width, 200)
                    img.height = min(img.height, 150)
                    
                    # Calculate cell position (Excel is 1-indexed)
                    excel_row = row_idx + 2  # +2 because Excel starts at 1 and we have header
                    excel_col = screenshot_col
                    
                    # Add image to worksheet
                    cell_ref = f"{worksheet.cell(row=1, column=excel_col).column_letter}{excel_row}"
                    worksheet.add_image(img, cell_ref)
                    
                    # Set row height to accommodate image
                    worksheet.row_dimensions[excel_row].height = 120
                    
                    # Set column width to accommodate image
                    col_letter = worksheet.cell(row=1, column=excel_col).column_letter
                    worksheet.column_dimensions[col_letter].width = 25
                    
                    total_images_imported += 1
                    print(f"   ✅ Imported: {os.path.basename(screenshot_path)}")
                    
                except Exception as e:
                    print(f"   ❌ Failed to import {screenshot_path}: {e}")
                    total_images_failed += 1
            else:
                print(f"   ⚠️  File not found: {screenshot_path}")
                total_images_failed += 1
    
    # Save the new workbook
    try:
        workbook.save(output_file)
        print(f"\n🎉 SUCCESS! New Excel file saved: {output_file}")
        print(f"📊 Summary:")
        print(f"   ✅ Images imported: {total_images_imported}")
        print(f"   ❌ Images failed: {total_images_failed}")
        print(f"   📁 Output file: {output_file}")
    except Exception as e:
        print(f"❌ Error saving workbook: {e}")

def main():
    """Main function to run the screenshot importer."""
    print("="*70)
    print("🖼️  SOFTMENU SCREENSHOT IMPORTER")
    print("="*70)
    
    # Look for the most recent Excel file
    excel_files = [f for f in os.listdir('.') if f.startswith('Softmenu_Database_') and f.endswith('.xlsx')]
    
    if not excel_files:
        print("❌ No Softmenu Excel files found in current directory!")
        print("   Please make sure you have run the main scraper first.")
        return
    
    # Get the most recent file
    latest_file = max(excel_files, key=os.path.getctime)
    print(f"📁 Found Excel file: {latest_file}")
    
    # Ask user for confirmation
    response = input(f"\n🤔 Do you want to import screenshots from '{latest_file}'? (y/n): ")
    
    if response.lower() in ['y', 'yes', 'بله']:
        import_screenshots_to_excel(latest_file)
    else:
        print("❌ Operation cancelled by user.")

if __name__ == "__main__":
    main()
