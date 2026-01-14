# Student Data Extraction and Excel Generation

This project automates the extraction of student data from handwritten images and populates an Excel sheet using the **Kruti Dev 010** font for Hindi text.

## Features

- **Data Extraction**: Contains manually transcribed data from student records.
- **Unicode to Kruti Dev Conversion**: Includes a custom Python function to convert standard Hindi Unicode text to Kruti Dev 010 encoding, ensuring correct rendering in Excel.
- **Excel Generation**: Generates a structured Excel file (`extracted_data.xlsx`) with headers and formatted data.

## Prerequisites

- Python 3.x
- `pandas`
- `openpyxl`

Install dependencies via pip:
```bash
pip install pandas openpyxl
```

## Usage

1.  **Generate Excel File**:
    Run the main script to generate the Excel file with the extracted data.
    ```bash
    python generate_student_data.py
    ```

2.  **Output**:
    The script will create a file named `extracted_data.xlsx` in the same directory.
    - **Font**: The Hindi columns (Student Name, Father Name, etc.) use `Kruti Dev 010`. You must have this font installed on your system to view the text correctly in Excel.

## File Structure

- `generate_student_data.py`: Main script containing the data and generation logic.
- `extracted_data.xlsx`: The generated output file.
- `naminal_...`: Original source files (for reference).

## How it Works

The script `generate_student_data.py` contains a list of dictionaries with the student data. It iterates through this list, converts the Hindi fields using the `Unicode_to_KrutiDev` function, and writes the rows to an Excel workbook using `openpyxl`. It specifically applies the font style to the relevant columns.
