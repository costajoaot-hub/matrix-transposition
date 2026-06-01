# Excel Matrix Flattener

A Python utility designed to reshape complex Excel data structures. This tool converts a multi-column/multi-row matrix into a single, continuous vertical column, ideal for preparing data for CRM imports, mail merges, or automated scraping scripts.

## Features

* **Data Flattening:** Converts 2D data grids into 1D arrays using optimized Pandas operations.
* **Non-Destructive Processing:** Generates a new Excel file with two sheets: one containing the original matrix and another with the flattened results.
* **Dynamic Pathing:** Uses relative paths to ensure the script works across different environments without manual configuration.
* **Data Cleaning:** Automatically handles and filters out empty cells during the transformation process.

## Requirements

* **Python 3.x**
* **Pandas:** For high-performance data manipulation.
* **Openpyxl:** For Excel file reading and multi-sheet writing.

## How to Use

1. **Setup:** Place your source Excel file in the project folder and name it `matriz_origem.xlsx`.
2. **Install Dependencies:**
   ```bash
   pip install pandas openpyxl
