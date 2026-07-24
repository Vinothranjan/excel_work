# Excel Student Mark Converter Application

A production-ready Python desktop application built with **Tkinter**, **pandas**, and **openpyxl** to convert student mark details from row-wise format in a source Excel file into a standard horizontal format defined by a destination template Excel file.

---

## Features

- **Row-to-Column Paper Pivoting**: Converts multi-row paper/subject records for each student and semester into horizontal `_1` through `_9` suffix columns.
- **Dynamic Grouping**: Groups student records uniquely by `REG_NO` + `SEM` while preserving original paper appearance order.
- **String & Format Preservation**: Preserves leading zeros in register numbers (e.g., `00101`) and paper codes (e.g., `00CS1`), preventing unintended conversion to floats like `101.0`.
- **Calculated Columns**:
  - `GRAND_TOTAL`: Sum of total marks across all papers in the semester (`total_1` + `total_2` + ... + `total_9`).
  - `GRAND_TOTAL_MAX`: Sum of maximum external and internal marks (`(ext_max_1 + int_max_1)` + ... + `(ext_max_9 + int_max_9)`).
  - `TOTAL_CREDITS`: Sum of all paper credits.
  - `PERCENTAGE`: Calculated as `(GRAND_TOTAL / GRAND_TOTAL_MAX) * 100`, rounded to 2 decimal places.
- **Overflow Paper Handling**: If a student has more than 9 papers in a single semester, papers 1 to 9 are placed in the main sheet, while extra papers (10+) are exported to a secondary sheet named `Overflow_Papers`.
- **Validation & Duplicate Warnings**: Validates required source and template columns before execution, logging warnings for duplicate `(REG_NO, SEM, P_CODE)` entries.
- **Modern Desktop GUI**: Built using Python Tkinter with background threading, progress bar, real-time status logging, and error/success popups.

---

## Directory Structure

```
excel_converter/
│
├── main.py               # Tkinter GUI application
├── converter.py          # Excel processing & data engine
├── generate_samples.py   # Utility script to generate sample test files
├── requirements.txt      # External dependencies
├── README.md             # Complete documentation
└── output/
    └── converted_student_marks.xlsx  # Generated output Excel
```

---

## Requirements & Prerequisites

### 1. Install Python
- Python 3.8 or higher is required. Download Python from [python.org](https://www.python.org/downloads/).
- Ensure **"Add Python to PATH"** is checked during installation on Windows.

### 2. Install Dependencies
Open a command prompt or PowerShell in the `excel_converter/` directory and run:

```bash
pip install -r requirements.txt
```

*Dependencies installed:*
- `pandas` (for fast data manipulation & grouping)
- `openpyxl` (for reading and writing `.xlsx` Excel workbooks)

---

## How to Run the Application

### Option A: Launch GUI Application
To open the graphical interface:

```bash
python main.py
```

1. Click **"Browse..."** next to **Source Excel File** and select your source marks Excel file (`student_mark_details.xlsx`).
2. Click **"Browse..."** next to **Template Excel File** and select the target template format file (`student_format.xlsx`).
3. (Optional) Adjust the **Save Output As** path.
4. Click **⚡ Convert Excel**.
5. View real-time progress, summary statistics, and warning messages in the output log box.

### Option B: Generate Sample Test Files & Run Automated Test
You can generate sample files with realistic student mark records (including leading zeros, multi-semester data, duplicates, and 10-paper overflow edge cases) by running:

```bash
python generate_samples.py
```

This creates sample files under `excel_converter/sample_data/`:
- `sample_data/student_mark_details.xlsx`
- `sample_data/student_format.xlsx`

---

## How the Conversion Logic Works

### 1. Validation Phase
Before processing, the engine validates that the source Excel contains all essential columns:
- `SEM`, `COLCODE`, `DEGREE`, `REG_NO`, `P_CODE`, `NAME`, `DOB`, `CREDIT`, `DEG_NAME`, `paper_name`, `INT_MARK`, `INT_MAX`, `EXT_MARK`, `EXT_MAX`, `TOTAL`, `RESULT`.

It also verifies that the template contains:
- `reg_no`, `name`, `DOB`, `colcode`, `sem`, and paper fields `paper_name_1`, `p_code_1`, `ext_max_1`, `int_max_1`, `ext_mark_1`, `int_mark_1`, `total_1`, `result_1`, `g_point_1`, `credit_1` up to `_9`.

### 2. Grouping & Pivoting
Records are grouped by **`REG_NO` + `SEM`**.
- For each unique student and semester, papers are ordered deterministically based on their original appearance in the source file.
- The 1st paper populates suffix `_1` fields (`p_code_1`, `paper_name_1`, `ext_mark_1`, `int_mark_1`, `total_1`, `result_1`, `credit_1`, etc.).
- The 2nd paper populates suffix `_2` fields.
- Up to the 9th paper populating `_9` fields.
- If fewer than 9 papers exist, remaining `_N` fields are left blank.

### 3. Field Mappings

| Source Field | Output Template Field |
| :--- | :--- |
| `REG_NO` | `reg_no` |
| `NAME` | `name` |
| `DOB` | `DOB` |
| `COLCODE` | `colcode` |
| `SEM` | `sem` |
| `DEGREE` | `degree` |
| `DEG_NAME` | `DEGREE_NAME` |
| `paper_name` | `paper_name_N` |
| `P_CODE` | `p_code_N` |
| `EXT_MAX` | `ext_max_N` |
| `INT_MAX` | `int_max_N` |
| `EXT_MARK` | `ext_mark_N` |
| `INT_MARK` | `int_mark_N` |
| `TOTAL` | `total_N` |
| `RESULT` | `result_N` |
| `CREDIT` | `credit_N` |

*Note: Unmapped template fields (`Photo`, `GENDER`, `father_name`, `mother_name`, `ABC_ID`, `CNAME_IN_DIGILOCKER`, `g_point_N`, `DEGREE_BRANCH`, `COURSE_CODE`, `Column1`, `CNAME`) remain blank unless values are present in the source file.*

### 4. Mathematical Calculations
- **`GRAND_TOTAL`**: Sum of numerical totals for papers 1 through 9.
  $$\text{GRAND\_TOTAL} = \sum_{N=1}^{9} \text{total\_N}$$
- **`GRAND_TOTAL_MAX`**: Sum of maximum marks for papers 1 through 9.
  $$\text{GRAND\_TOTAL\_MAX} = \sum_{N=1}^{9} (\text{ext\_max\_N} + \text{int\_max\_N})$$
- **`TOTAL_CREDITS`**: Sum of credits for papers 1 through 9.
  $$\text{TOTAL\_CREDITS} = \sum_{N=1}^{9} \text{credit\_N}$$
- **`PERCENTAGE`**: Percentage calculation rounded to 2 decimal places.
  $$\text{PERCENTAGE} = \left( \frac{\text{GRAND\_TOTAL}}{\text{GRAND\_TOTAL\_MAX}} \right) \times 100$$
  *(If `GRAND_TOTAL_MAX` is missing or 0, `PERCENTAGE` is left blank).*

### 5. Overflow & Duplicate Handling
- **Overflow Sheet**: If a student has > 9 papers in a single semester, papers 10 and beyond are extracted into a separate sheet in the output workbook titled **`Overflow_Papers`**.
- **Duplicate Warnings**: If duplicate `(REG_NO, SEM, P_CODE)` records are found, a warning message is displayed in the GUI and recorded in the summary log.
