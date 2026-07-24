"""
generate_samples.py
Utility script to generate sample source and template Excel files for testing.
"""

from pathlib import Path
import pandas as pd


def generate_sample_files(base_dir: Path):
    sample_dir = base_dir / "sample_data"
    sample_dir.mkdir(parents=True, exist_ok=True)

    source_file = sample_dir / "student_mark_details.xlsx"
    template_file = sample_dir / "student_format.xlsx"

    # 1. Generate Source Excel Data
    source_rows = [
        # Student 00101 (Arun) - Sem 1 (3 papers)
        {
            "SEM": "1", "COLCODE": "1001", "DEGREE": "BSC", "REG_NO": "00101",
            "P_CODE": "CS101", "NAME": "Arun Kumar", "DOB": "2002-05-15", "CREDIT": "4",
            "DEG_NAME": "B.Sc Computer Science", "paper_name": "Python Programming",
            "PAPER_NAMEqp": "Python QP", "INT_MARK": "20", "INT_MAX": "25",
            "EXT_MARK": "65", "EXT_MAX": "75", "TOTAL": "85", "RESULT": "PASS",
            "TOTAL_MAX": "100", "YEAR_MS": "2023"
        },
        {
            "SEM": "1", "COLCODE": "1001", "DEGREE": "BSC", "REG_NO": "00101",
            "P_CODE": "CS102", "NAME": "Arun Kumar", "DOB": "2002-05-15", "CREDIT": "4",
            "DEG_NAME": "B.Sc Computer Science", "paper_name": "Java Programming",
            "PAPER_NAMEqp": "Java QP", "INT_MARK": "18", "INT_MAX": "25",
            "EXT_MARK": "60", "EXT_MAX": "75", "TOTAL": "78", "RESULT": "PASS",
            "TOTAL_MAX": "100", "YEAR_MS": "2023"
        },
        {
            "SEM": "1", "COLCODE": "1001", "DEGREE": "BSC", "REG_NO": "00101",
            "P_CODE": "CS103", "NAME": "Arun Kumar", "DOB": "2002-05-15", "CREDIT": "3",
            "DEG_NAME": "B.Sc Computer Science", "paper_name": "Database Management System",
            "PAPER_NAMEqp": "DBMS QP", "INT_MARK": "19", "INT_MAX": "25",
            "EXT_MARK": "55", "EXT_MAX": "75", "TOTAL": "74", "RESULT": "PASS",
            "TOTAL_MAX": "100", "YEAR_MS": "2023"
        },

        # Student 00101 (Arun) - Sem 2 (2 papers)
        {
            "SEM": "2", "COLCODE": "1001", "DEGREE": "BSC", "REG_NO": "00101",
            "P_CODE": "CS201", "NAME": "Arun Kumar", "DOB": "2002-05-15", "CREDIT": "4",
            "DEG_NAME": "B.Sc Computer Science", "paper_name": "Data Structures",
            "PAPER_NAMEqp": "DS QP", "INT_MARK": "22", "INT_MAX": "25",
            "EXT_MARK": "68", "EXT_MAX": "75", "TOTAL": "90", "RESULT": "PASS",
            "TOTAL_MAX": "100", "YEAR_MS": "2023"
        },
        {
            "SEM": "2", "COLCODE": "1001", "DEGREE": "BSC", "REG_NO": "00101",
            "P_CODE": "CS202", "NAME": "Arun Kumar", "DOB": "2002-05-15", "CREDIT": "4",
            "DEG_NAME": "B.Sc Computer Science", "paper_name": "Web Technology",
            "PAPER_NAMEqp": "Web QP", "INT_MARK": "21", "INT_MAX": "25",
            "EXT_MARK": "64", "EXT_MAX": "75", "TOTAL": "85", "RESULT": "PASS",
            "TOTAL_MAX": "100", "YEAR_MS": "2023"
        },

        # Student 00102 (Bala) - Sem 1 (10 papers - Testing Overflow!)
        *[{
            "SEM": "1", "COLCODE": "1001", "DEGREE": "BCA", "REG_NO": "00102",
            "P_CODE": f"BCA10{i+1}", "NAME": "Bala Subramanian", "DOB": "2002-08-20", "CREDIT": "3",
            "DEG_NAME": "Bachelor of Computer Applications", "paper_name": f"Subject Paper {i+1}",
            "PAPER_NAMEqp": f"Paper QP {i+1}", "INT_MARK": str(15 + i), "INT_MAX": "25",
            "EXT_MARK": str(50 + i), "EXT_MAX": "75", "TOTAL": str(65 + 2*i), "RESULT": "PASS",
            "TOTAL_MAX": "100", "YEAR_MS": "2023"
        } for i in range(10)],

        # Duplicate Record Test for Student 00103 (Chitra)
        {
            "SEM": "1", "COLCODE": "1002", "DEGREE": "BSC", "REG_NO": "00103",
            "P_CODE": "MAT101", "NAME": "Chitra Devi", "DOB": "2002-11-05", "CREDIT": "4",
            "DEG_NAME": "B.Sc Mathematics", "paper_name": "Calculus",
            "PAPER_NAMEqp": "Calculus QP", "INT_MARK": "23", "INT_MAX": "25",
            "EXT_MARK": "70", "EXT_MAX": "75", "TOTAL": "93", "RESULT": "PASS",
            "TOTAL_MAX": "100", "YEAR_MS": "2023"
        },
        # Duplicate row intentionally included to test duplicate warning
        {
            "SEM": "1", "COLCODE": "1002", "DEGREE": "BSC", "REG_NO": "00103",
            "P_CODE": "MAT101", "NAME": "Chitra Devi", "DOB": "2002-11-05", "CREDIT": "4",
            "DEG_NAME": "B.Sc Mathematics", "paper_name": "Calculus",
            "PAPER_NAMEqp": "Calculus QP", "INT_MARK": "23", "INT_MAX": "25",
            "EXT_MARK": "70", "EXT_MAX": "75", "TOTAL": "93", "RESULT": "PASS",
            "TOTAL_MAX": "100", "YEAR_MS": "2023"
        }
    ]

    df_source = pd.DataFrame(source_rows)
    df_source.to_excel(source_file, index=False)
    print(f"Created sample source Excel file at: {source_file.resolve()}")

    # 2. Generate Template Excel Format Columns
    template_cols = [
        "reg_no", "name", "Photo", "DOB", "GENDER", "colcode",
        "father_name", "mother_name", "ABC_ID", "CNAME_IN_DIGILOCKER", "sem"
    ]

    for i in range(1, 10):
        template_cols.extend([
            f"paper_name_{i}", f"p_code_{i}", f"ext_max_{i}", f"int_max_{i}",
            f"ext_mark_{i}", f"int_mark_{i}", f"total_{i}", f"result_{i}",
            f"g_point_{i}", f"credit_{i}"
        ])

    template_cols.extend([
        "DEGREE_NAME", "DEGREE_BRANCH", "GRAND_TOTAL", "GRAND_TOTAL_MAX",
        "TOTAL_CREDITS", "COURSE_CODE", "Column1", "CNAME", "degree", "PERCENTAGE"
    ])

    df_template = pd.DataFrame(columns=template_cols)
    df_template.to_excel(template_file, index=False)
    print(f"Created sample template Excel file at: {template_file.resolve()}")


if __name__ == "__main__":
    generate_sample_files(Path(__file__).parent)
