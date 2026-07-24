"""
converter.py
Core data validation, pivoting, calculation, and Excel generation engine.
"""

import logging
from pathlib import Path
from typing import Dict, List, Tuple, Optional, Callable
import pandas as pd
import openpyxl

# Set up logger
logger = logging.getLogger("excel_converter")
if not logger.handlers:
    handler = logging.StreamHandler()
    formatter = logging.Formatter("[%(levelname)s] %(asctime)s - %(message)s")
    handler.setFormatter(formatter)
    logger.addHandler(handler)
    logger.setLevel(logging.INFO)

# Required columns in Source Excel
REQUIRED_SOURCE_COLUMNS = [
    "SEM", "COLCODE", "DEGREE", "REG_NO", "P_CODE", "NAME",
    "DOB", "CREDIT", "DEG_NAME", "paper_name", "INT_MARK",
    "INT_MAX", "EXT_MARK", "EXT_MAX", "TOTAL", "RESULT"
]

# Required base columns in Template Excel
REQUIRED_TEMPLATE_BASE_COLUMNS = ["reg_no", "name", "DOB", "colcode", "sem"]


def clean_str_value(val) -> str:
    """Safely convert any value to string, handling float integers like '101.0'."""
    if pd.isna(val) or val is None:
        return ""
    val_str = str(val).strip()
    if val_str.endswith(".0"):
        val_str = val_str[:-2]
    return val_str


def safe_float(val) -> Optional[float]:
    """Convert value to float safely, returning None if missing or invalid."""
    if pd.isna(val) or val is None or str(val).strip() == "":
        return None
    try:
        return float(val)
    except (ValueError, TypeError):
        return None


def validate_source_columns(df_source: pd.DataFrame) -> Tuple[bool, List[str], Dict[str, str]]:
    """
    Validate that source DataFrame contains all required columns (case-insensitive).
    Returns (is_valid, missing_columns, col_mapping).
    col_mapping maps canonical required column name -> actual DataFrame column name.
    """
    actual_cols = {str(col).strip().upper(): col for col in df_source.columns}
    missing = []
    col_mapping = {}

    for req_col in REQUIRED_SOURCE_COLUMNS:
        req_upper = req_col.upper()
        if req_upper in actual_cols:
            col_mapping[req_col] = actual_cols[req_upper]
        else:
            missing.append(req_col)

    return len(missing) == 0, missing, col_mapping


def validate_template_columns(df_template: pd.DataFrame) -> Tuple[bool, List[str]]:
    """
    Validate that template DataFrame contains basic required columns and paper columns _1 to _9.
    Returns (is_valid, missing_columns).
    """
    template_cols_lower = [str(col).strip().lower() for col in df_template.columns]
    missing = []

    # Check base columns
    for base_col in REQUIRED_TEMPLATE_BASE_COLUMNS:
        if base_col.lower() not in template_cols_lower:
            missing.append(base_col)

    # Check paper columns (_1 to _9)
    paper_fields = [
        "paper_name", "p_code", "ext_max", "int_max",
        "ext_mark", "int_mark", "total", "result", "credit"
    ]
    for i in range(1, 10):
        for field in paper_fields:
            col_name = f"{field}_{i}".lower()
            if col_name not in template_cols_lower:
                missing.append(f"{field}_{i}")

    return len(missing) == 0, missing


def convert_excel_data(
    source_path: str,
    template_path: str,
    output_path: str,
    progress_callback: Optional[Callable[[int, int, str], None]] = None
) -> Dict[str, any]:
    """
    Converts student mark details from source Excel to destination template format.
    
    Returns dictionary with conversion statistics and warnings:
    {
        'success': bool,
        'students_processed': int,
        'output_rows': int,
        'papers_processed': int,
        'warnings': List[str],
        'overflow_count': int,
        'output_path': str
    }
    """
    warnings_list = []

    if progress_callback:
        progress_callback(5, 100, "Reading source Excel file...")

    logger.info(f"Reading source Excel file: {source_path}")
    try:
        # Read as string to preserve leading zeros and formatting
        df_source = pd.read_excel(source_path, dtype=str)
    except Exception as e:
        raise ValueError(f"Failed to read source Excel file: {str(e)}")

    if progress_callback:
        progress_callback(15, 100, "Reading template Excel file...")

    logger.info(f"Reading template Excel file: {template_path}")
    try:
        # Read full template dataframe to capture headers and any pre-existing student lookup data
        df_template_full = pd.read_excel(template_path, dtype=str)
        template_columns = list(df_template_full.columns)
    except Exception as e:
        raise ValueError(f"Failed to read template Excel file: {str(e)}")

    # Validate columns
    is_source_valid, missing_source, src_map = validate_source_columns(df_source)
    if not is_source_valid:
        raise ValueError(f"Source Excel is missing required columns: {', '.join(missing_source)}")

    is_template_valid, missing_template = validate_template_columns(df_template_full)
    if not is_template_valid:
        raise ValueError(f"Template Excel is missing required columns: {', '.join(missing_template)}")

    # Create lower-to-original map for template columns
    template_col_map = {str(col).strip().lower(): col for col in template_columns}

    # Build template student lookup map by (reg_no, sem) or reg_no if template contains pre-existing rows
    template_student_lookup = {}
    if not df_template_full.empty:
        reg_col_tmpl = template_col_map.get("reg_no")
        sem_col_tmpl = template_col_map.get("sem")

        if reg_col_tmpl:
            for _, t_row in df_template_full.iterrows():
                t_reg = clean_str_value(t_row.get(reg_col_tmpl))
                t_sem = clean_str_value(t_row.get(sem_col_tmpl)) if sem_col_tmpl else ""
                
                if t_reg:
                    # Key by (reg_no, sem) if sem exists, or just reg_no
                    t_key_tuple = (t_reg, t_sem)
                    t_data = {col: clean_str_value(val) for col, val in t_row.items() if pd.notna(val) and clean_str_value(val) != ""}
                    
                    template_student_lookup[t_key_tuple] = t_data
                    if t_reg not in template_student_lookup:
                        template_student_lookup[t_reg] = t_data

    if progress_callback:
        progress_callback(25, 100, "Grouping and processing student paper records...")

    # Canonical source columns
    c_reg = src_map["REG_NO"]
    c_sem = src_map["SEM"]
    c_name = src_map["NAME"]
    c_dob = src_map["DOB"]
    c_colcode = src_map["COLCODE"]
    c_degree = src_map["DEGREE"]
    c_degname = src_map["DEG_NAME"]
    c_pcode = src_map["P_CODE"]
    c_pname = src_map["paper_name"]
    c_int_mark = src_map["INT_MARK"]
    c_int_max = src_map["INT_MAX"]
    c_ext_mark = src_map["EXT_MARK"]
    c_ext_max = src_map["EXT_MAX"]
    c_total = src_map["TOTAL"]
    c_result = src_map["RESULT"]
    c_credit = src_map["CREDIT"]

    # Pre-clean string fields for grouping
    df_source["_REG_NO_CLEAN"] = df_source[c_reg].apply(clean_str_value)
    df_source["_SEM_CLEAN"] = df_source[c_sem].apply(clean_str_value)
    df_source["_P_CODE_CLEAN"] = df_source[c_pcode].apply(clean_str_value)

    # Group while preserving original order
    grouped_keys = []
    seen_keys = set()
    for _, row in df_source.iterrows():
        key = (row["_REG_NO_CLEAN"], row["_SEM_CLEAN"])
        if key not in seen_keys and key[0] != "":
            seen_keys.add(key)
            grouped_keys.append(key)

    total_groups = len(grouped_keys)
    output_rows = []
    overflow_records = []
    total_papers_processed = 0

    logger.info(f"Found {total_groups} unique student-semester combinations.")

    for idx, (reg_no, sem) in enumerate(grouped_keys):
        # Update progress
        if progress_callback and total_groups > 0:
            pct = 25 + int((idx + 1) / total_groups * 60)
            progress_callback(pct, 100, f"Processing student {idx + 1} of {total_groups} (REG_NO: {reg_no}, SEM: {sem})...")

        # Get rows for this student & semester in original appearance order
        sub_df = df_source[(df_source["_REG_NO_CLEAN"] == reg_no) & (df_source["_SEM_CLEAN"] == sem)]
        
        # Check for duplicates in P_CODE
        p_codes_seen = set()
        for _, paper_row in sub_df.iterrows():
            p_code = paper_row["_P_CODE_CLEAN"]
            if p_code in p_codes_seen:
                msg = f"Duplicate record found: REG_NO={reg_no}, SEM={sem}, P_CODE={p_code}"
                warnings_list.append(msg)
                logger.warning(msg)
            else:
                p_codes_seen.add(p_code)

        first_row = sub_df.iloc[0]

        # Base student dict
        row_dict = {}

        # Pre-fill from template lookup if old student data exists in template
        tmpl_data = template_student_lookup.get((reg_no, sem)) or template_student_lookup.get(reg_no, {})
        for col_name, val in tmpl_data.items():
            row_dict[col_name] = val

        # Map common student fields using exact template column names
        def set_val(template_col_name: str, val):
            key_lower = template_col_name.lower()
            if key_lower in template_col_map:
                row_dict[template_col_map[key_lower]] = val

        set_val("reg_no", reg_no)
        set_val("name", clean_str_value(first_row[c_name]))
        set_val("DOB", clean_str_value(first_row[c_dob]))
        set_val("colcode", clean_str_value(first_row[c_colcode]))
        set_val("sem", sem)
        set_val("degree", clean_str_value(first_row[c_degree]))
        set_val("DEGREE_NAME", clean_str_value(first_row[c_degname]))

        grand_total_sum = 0.0
        has_grand_total = False
        grand_total_max_sum = 0.0
        has_grand_max = False
        total_credits_sum = 0.0
        has_credits = False

        paper_count = len(sub_df)
        total_papers_processed += paper_count

        # Process papers (up to 9 for horizontal layout, 10+ go to overflow)
        for i, (_, paper_row) in enumerate(sub_df.iterrows()):
            paper_num = i + 1
            p_code_val = clean_str_value(paper_row[c_pcode])
            paper_name_val = clean_str_value(paper_row[c_pname])
            int_mark_val = clean_str_value(paper_row[c_int_mark])
            int_max_val = clean_str_value(paper_row[c_int_max])
            ext_mark_val = clean_str_value(paper_row[c_ext_mark])
            ext_max_val = clean_str_value(paper_row[c_ext_max])
            total_val = clean_str_value(paper_row[c_total])
            result_val = clean_str_value(paper_row[c_result])
            credit_val = clean_str_value(paper_row[c_credit])

            # Accumulate calculations
            total_num = safe_float(total_val)
            if total_num is not None:
                grand_total_sum += total_num
                has_grand_total = True

            ext_max_num = safe_float(ext_max_val) or 0.0
            int_max_num = safe_float(int_max_val) or 0.0
            if safe_float(ext_max_val) is not None or safe_float(int_max_val) is not None:
                grand_total_max_sum += (ext_max_num + int_max_num)
                has_grand_max = True

            credit_num = safe_float(credit_val)
            if credit_num is not None:
                total_credits_sum += credit_num
                has_credits = True

            if paper_num <= 9:
                suf = f"_{paper_num}"
                set_val(f"paper_name{suf}", paper_name_val)
                set_val(f"p_code{suf}", p_code_val)
                set_val(f"ext_max{suf}", ext_max_val)
                set_val(f"int_max{suf}", int_max_val)
                set_val(f"ext_mark{suf}", ext_mark_val)
                set_val(f"int_mark{suf}", int_mark_val)
                set_val(f"total{suf}", total_val)
                set_val(f"result{suf}", result_val)
                set_val(f"credit{suf}", credit_val)
            else:
                # Extra papers overflow
                overflow_records.append({
                    "REG_NO": reg_no,
                    "NAME": clean_str_value(first_row[c_name]),
                    "SEM": sem,
                    "PAPER_INDEX": paper_num,
                    "P_CODE": p_code_val,
                    "paper_name": paper_name_val,
                    "INT_MARK": int_mark_val,
                    "INT_MAX": int_max_val,
                    "EXT_MARK": ext_mark_val,
                    "EXT_MAX": ext_max_val,
                    "TOTAL": total_val,
                    "RESULT": result_val,
                    "CREDIT": credit_val
                })
                msg = f"Overflow paper ({paper_num}): REG_NO={reg_no}, SEM={sem}, P_CODE={p_code_val}"
                if msg not in warnings_list:
                    warnings_list.append(msg)
                    logger.warning(msg)

        # Set calculated columns
        if has_grand_total:
            # Format as clean integer if integer float
            set_val("GRAND_TOTAL", int(grand_total_sum) if grand_total_sum.is_integer() else grand_total_sum)
        else:
            set_val("GRAND_TOTAL", "")

        if has_grand_max:
            set_val("GRAND_TOTAL_MAX", int(grand_total_max_sum) if grand_total_max_sum.is_integer() else grand_total_max_sum)
        else:
            set_val("GRAND_TOTAL_MAX", "")

        if has_credits:
            set_val("TOTAL_CREDITS", int(total_credits_sum) if total_credits_sum.is_integer() else total_credits_sum)
        else:
            set_val("TOTAL_CREDITS", "")

        # Calculate percentage
        if has_grand_total and has_grand_max and grand_total_max_sum > 0:
            percentage = round((grand_total_sum / grand_total_max_sum) * 100, 2)
            set_val("PERCENTAGE", percentage)
        else:
            set_val("PERCENTAGE", "")

        output_rows.append(row_dict)

    if progress_callback:
        progress_callback(85, 100, "Formatting output Excel and writing columns...")

    # Create final DataFrame conforming exactly to template column order
    df_out = pd.DataFrame(output_rows)
    for col in template_columns:
        if col not in df_out.columns:
            df_out[col] = ""

    df_out = df_out[template_columns]

    # Ensure output directory exists
    out_file_path = Path(output_path)
    out_file_path.parent.mkdir(parents=True, exist_ok=True)

    if progress_callback:
        progress_callback(92, 100, f"Saving Excel file to {output_path}...")

    # Write output to Excel using openpyxl engine
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df_out.to_excel(writer, sheet_name="Student_Marks", index=False)
        
        if overflow_records:
            df_overflow = pd.DataFrame(overflow_records)
            df_overflow.to_excel(writer, sheet_name="Overflow_Papers", index=False)
            logger.info(f"Saved {len(overflow_records)} overflow paper records to 'Overflow_Papers' sheet.")

    if progress_callback:
        progress_callback(100, 100, "Conversion completed successfully!")

    unique_students_count = len(set(key[0] for key in grouped_keys))

    return {
        "success": True,
        "students_processed": unique_students_count,
        "output_rows": len(output_rows),
        "papers_processed": total_papers_processed,
        "warnings": warnings_list,
        "overflow_count": len(overflow_records),
        "output_path": str(out_file_path.resolve())
    }
