missing = []

try:
    import pandas as pd
except ImportError:
    missing.append('pandas')

try:
    import openpyxl
    from openpyxl.utils import get_column_letter
except ImportError:
    missing.append('openpyxl')

try:
    import gradio as gr
except ImportError:
    missing.append('gradio')


import tempfile
import shutil
import os
import re
import contextlib

if missing:
    import sys
    sys.exit(1)

from fastapi import FastAPI
from pydantic import BaseModel

missing = []

try:
    import pandas as pd
except ImportError:
    missing.append('pandas')

try:
    import openpyxl
    from openpyxl.utils import get_column_letter
except ImportError:
    missing.append('openpyxl')

try:
    import gradio as gr
except ImportError:
    missing.append('gradio')


import tempfile
import shutil
import os
import re
import contextlib

if missing:
    import sys
    sys.exit(1)


STANDARD_COLUMNS = [
    'Transaction type', 'Title', 'Amount', 'Billing Date', 'Payment Date',
    'Original Due Date', 'Bank account', 'Unique ID', 'No Longer Expected',
    'Category', 'Vat rate', 'Ignored', 'Note', 'Project'
]

EXTRA_FIELDS = ['Accounting account', 'Third party code', 'Third party name']

def sanitize_name(x):
    return re.sub(r'[^A-Za-z0-9_\-]', '_', x)


def format_extra_fields(title, extra_field_info):
    if extra_field_info:
        lines = []
        for x in extra_field_info:
            if x["match_case"]:
                lines.append(f"  - {x['uploaded']}")
            else:
                lines.append(f"  - {x['uploaded']} (WARNING: should be exactly '{x['expected']}')")
        return f"{title} ({len(extra_field_info)}):\n" + "\n".join(lines)
    return f"{title} (0):\n  (none)"


def generate_both_excels(input_file, matrix_name):
    try:
        matrix_name = sanitize_name(matrix_name.strip())
        suffix = f"_{matrix_name}" if matrix_name else ""

        user_df = pd.read_excel(input_file.name)
        original_cols = list(user_df.columns)

        ##

        # Build extra fields list, allowing case-insensitive matches, warn on spelling/case errors
        extra_fields_results = []
        for ef in EXTRA_FIELDS:
            ef_lower = ef.lower()
            match = None
            for col in original_cols:
                if col.lower() == ef_lower:
                    match = col
                    break
            if match:
                is_exact = (match == ef)
                extra_fields_results.append({
                    "uploaded": match,
                    "expected": ef,
                    "match_case": is_exact
                })

        extra_fields_present = [result['uploaded'] for result in extra_fields_results]
        standard_cols_present = [col for col in STANDARD_COLUMNS if col in original_cols]
        uploaded_cols = set(original_cols)
        standard_cols_set = set(STANDARD_COLUMNS)
        extra_fields_set = set(extra_fields_present)
        custom_cols = [col for col in original_cols if col not in standard_cols_set and col not in extra_fields_set]

        # Check if any warning needed (that is, any extra field matched but not exactly)
        any_warnings = any(not x["match_case"] for x in extra_fields_results)


        ##



        '''
        extra_fields_present = [col for col in EXTRA_FIELDS if col in original_cols]
        standard_cols_present = [col for col in STANDARD_COLUMNS if col in original_cols]

        uploaded_cols = set(original_cols)
        standard_cols_set = set(STANDARD_COLUMNS)
        extra_fields_set = set(extra_fields_present)
        # Get custom columns by original order
        custom_cols = [col for col in original_cols if col not in standard_cols_set and col not in extra_fields_set]
        '''

        # Pretty info string divided by type
        def format_columns(title, columns):
            if columns:
                return f"{title} ({len(columns)}):\n" + "\n".join([f"  - {c}" for c in columns])
            return f"{title} (0):\n  (none)"

        info_string = (
            format_columns("Standard columns found", standard_cols_present) + "\n\n" +
            format_extra_fields("Extra fields found", extra_fields_results) + "\n\n" +
            format_columns("Custom columns found", custom_cols)
        )

        if any_warnings:
          return info_string, None, None


        '''

        info_string = (
            format_columns("Standard columns found", standard_cols_present) + "\n\n" +
            format_columns("Extra fields found", extra_fields_present) + "\n\n" +
            format_columns("Custom columns found", custom_cols)
        )
        '''

        def make_excel(custom_prefix, filename):
            if custom_prefix:
                # For IM2: replace only custom columns, preserve order
                output_cols = [
                    f'CUSTOM:{c}' if c in custom_cols else c
                    for c in original_cols
                ]
            else:
                output_cols = original_cols.copy()

            # Create EMPTY DataFrames with correct columns (1 row only, for formulas)
            calculation = pd.DataFrame(columns=output_cols)
            import_tab = pd.DataFrame(columns=output_cols)
            users = pd.DataFrame()

            with tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx') as tmp:
                tmp.close()
                with pd.ExcelWriter(tmp.name, engine='openpyxl') as writer:
                    import_tab.to_excel(writer, sheet_name='Import Tab', index=False)
                    calculation.to_excel(writer, sheet_name='Calculation', index=False)
                    users.to_excel(writer, sheet_name='User Tab', index=False)
                wb = openpyxl.load_workbook(tmp.name)
                calc_ws = wb['Calculation']
                for idx, hdr in enumerate(output_cols, start=1):
                    col_letter = get_column_letter(idx)
                    calc_ws[f"{col_letter}2"] = f"=IF('User Tab'!{col_letter}2=\"\", \"\", 'User Tab'!{col_letter}2)"
                import_ws = wb['Import Tab']
                for idx, hdr in enumerate(output_cols, start=1):
                    col_letter = get_column_letter(idx)
                    import_ws[f"{col_letter}2"] = f"=Calculation!{col_letter}2"
                wb.save(tmp.name)
                final_path = f"/tmp/{filename}"
                shutil.move(tmp.name, final_path)
                return final_path

        im1_final = make_excel(custom_prefix=False, filename=f"IM1{suffix}.xlsx")
        im2_final = make_excel(custom_prefix=True, filename=f"IM2{suffix}.xlsx")

        return info_string, im1_final, im2_final

    except Exception as ex:
        return f"Error: {ex}", None, None

io = gr.Interface(
    fn=generate_both_excels,
    inputs=[
        gr.File(label="Upload Excel file (.xlsx)"),
        gr.Textbox(label="Matrix name (optional, used as suffix, e.g. Cegid ➔ IM1_Cegid.xlsx)", placeholder="e.g. Cegid", value="")
    ],
    outputs=[
        gr.Textbox(label="Detected columns (info)", lines=10),
        gr.File(label="IM1.xlsx (no CUSTOM: prefix; column order as original, named by matrix)"),
        gr.File(label="IM2.xlsx (with CUSTOM: prefix; column order as original, named by matrix)")

    ],
    description=(
        "Upload your Excel. Optionally give a Matrix name (e.g. Cegid), and you'll get IM1_Cegid.xlsx and IM2_Cegid.xlsx. "
        "Output files keep your columns in the same order as your upload! Column types detected below."
    ),
    title="IM1 & IM2 Excel Template Tool (original column order, dynamic naming, detailed summary)"
)


with contextlib.redirect_stdout(open(os.devnull, "w")), contextlib.redirect_stderr(open(os.devnull, "w")):
    io.launch()
