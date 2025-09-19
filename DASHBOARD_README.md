# 🛒 Price Comparison Dashboard

## Overview
A beautiful GUI dashboard for real-time price comparison between Softmenu and Rinokala websites.

## Features
- 🚀 **One-Click Full Process**: Automatically runs Softmenu scraper + Rinokala comparison
- 📊 **Real-time Progress**: Live status updates and progress tracking
- 📋 **Data Table**: Beautiful table showing all comparison results
- 📈 **Statistics Panel**: Real-time statistics and metrics
- 💾 **Export Functionality**: Export results to Excel
- 🎨 **Modern UI**: Clean, professional interface

## Installation
1. Install required packages:
```bash
pip install -r dashboard_requirements.txt
```

2. Make sure you have these files in the same directory:
   - `Softmenu.py`
   - `Rinokala_Price_Comparator.py`
   - `Price_Comparison_Dashboard.py`

## Usage
1. Run the dashboard:
```bash
python Price_Comparison_Dashboard.py
```

2. Click "🚀 Start Full Process" to begin the complete workflow:
   - Step 1: Scrapes all products from Softmenu
   - Step 2: Searches each product on Rinokala
   - Step 3: Compares prices and generates results

3. View results in the real-time table with columns:
   - Product ID
   - Product Name
   - Softmenu Price (Toman)
   - Rinokala Price (Toman)
   - Price Difference (Toman)
   - Difference (%)
   - Status (Found/Not Found)
   - Last Check Date

## Dashboard Components

### Control Panel
- **Start Full Process**: Runs the complete scraping and comparison workflow
- **Stop**: Stops the current process
- **Refresh Data**: Reloads the latest results
- **Export Excel**: Saves current data to Excel file

### Statistics Panel
- Total Products: Number of products from Softmenu
- Found on Rinokala: Number of products found on Rinokala
- Average Difference: Average price difference percentage
- Last Update: Timestamp of last data refresh

### Data Table
- Real-time display of all comparison results
- Color-coded status indicators
- Sortable columns
- Scrollable interface

## Output Files
The dashboard automatically generates:
- `Softmenu_Database_YYYY-MM-DD.xlsx`: Softmenu product data
- `Rinokala_Price_Comparison_YYYY-MM-DD.xlsx`: Final comparison results
- Screenshots in `RINOKALA_SCREENSHOTS/` folder

## Tips
- The process may take 10-30 minutes depending on the number of products
- You can stop and restart the process at any time
- Results are automatically saved and can be exported
- The dashboard updates in real-time as the process runs

## Troubleshooting
- If the process fails, check that both scraper files exist
- Make sure you have a stable internet connection
- Chrome browser must be installed for Selenium
- Check the status messages for specific error details
