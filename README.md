# Siemens Scraper

A desktop tool for extracting Siemens product information, downloading datasheets, detecting successor items, and generating a structured Word report. Supports both the legacy **mall.industry.siemens.com** and the newer **sieportal.siemens.com** pages.

## Features

- Works with old and new Siemens product pages  
- Parallel workers for faster processing  
- Downloads main and successor datasheets (PDF)  
- Falls back to printing the product page when no PDF exists  
- Generates a formatted `.docx` report  
- Extracts description, country of origin, successor details, and quantity  
- Portable Chrome + Chromedriver support (`/bin` directory)  
- Simple GUI built with Tkinter

## Input Format

The input Excel file must contain:

- **Product Code**  
- **QTY**

Column names are matched case-insensitively.

## Output

The tool generates:

### Word Report
Includes:
- Product code  
- Main description  
- Successor text, successor code, and successor description  
- Quantity  
- Country of origin  
- Brand: SIEMENS  

### Datasheets
Saved in the selected datasheet directory as:
- `1_main.pdf`  
- `1_successor.pdf`  
- (indexed by row number)

## How It Works

1. Loads the Excel file  
2. Splits rows across worker threads  
3. Visits Siemens product pages  
4. Extracts all metadata  
5. Downloads or prints datasheets  
6. Builds the final Word document  

## Requirements

- Python 3.9+  
- Chrome & Chromedriver placed under:

```
bin/
├─ chrome.exe
└─ chromedriver.exe
```

- Python packages:
```
pandas
python-docx
selenium
tkinter (built-in)
```

## Run the App

```
python fix14.py
```

This opens the GUI where you choose:

- Input Excel  
- Output `.docx`  
- Datasheet folder  
- Number of workers  
- Whether datasheets should be downloaded  

Then click **Start**.
