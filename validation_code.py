import pandas as pd
import os
import glob
import datetime
import re
# =========================================================
# 1. CONFIG + CONSTANTS
# =========================================================
folder_path = r"C:\Users\RIJALSudip(リジャルスディップ\Downloads\OneDrive_2026-05-20\Validation Done"

japanese_korean_pattern = re.compile(r'[\u3040-\u30FF\u4E00-\u9FFF\uAC00-\uD7AF]')
#------------
SPEC_COMMON_REQUIRED = [
    "1-22",
    999,
    888,
    1234
]
MUST_BE_EMPTY_COLUMNS = {
    "part_number_rules",
    "cad_url",
    "image_alt",
    "image_pass"
}
PARTIAL_COLUMNS = {
    "params"
}
PARTIAL_PREFIXES = [
    "spec_unit_"
]
#------------------
ALLOWED_VALUES = {
    "economy_flag": {"0", "1"},
    "subsidary_cd": {"KOR", "MJP", "USA"}
}
ALLOWED_PREFIX_VALUES = {
    "spec_type_": {"range", "irregular", "fixed", "formula"}
}
#-------------------
CONSTANT_COLUMNS = {
    "category_name_original_en",
    "category_name_original",
    "category_name_common",
    "brand_name_original_en",
    "brand_name_original",
    "brand_name_common",
    "subsidary_cd",
    "series_name",
    "economy_flag"
}
CONSTANT_PREFIXES = [
    "spec_name_common_"
]
#--------------------
ALLOWED_UPPERCASE_TERMS = ["RoHS10","M4","M5","M6","M8","M10","M12","SUS304","T shape",
                           "equivalent to S45C","A5056","M16","M3","L shape","AC7A","A6063"]
EXEMPT_WORDS = {"on", "in"}
#---------------
excel_error_values = [
    "#DIV/0!", "#N/A", "#NAME?", "#NULL?", "#NUM!",
    "#REF!", "#VALUE!", "#SPILL!", "#CALC!", "#GETTING_DATA"
]
forbidden_character = ["×"]
# =========================================================
# 2. HELPERS
# =========================================================
def excel_cell(row_idx, col_idx):
    col_idx += 1
    name = ""
    while col_idx:
        col_idx, r = divmod(col_idx - 1, 26)
        name = chr(65 + r) + name
    return f"{name}{row_idx + 2}"

def find_target_sheets(xls):
    required_headers = {
        "part_number",
        "part_number_type",
        "category_name_original_en",
        "category_name_original",
        "category_name_common",
        "brand_name_original_en",
        "brand_name_original",
        "brand_name_common",
        "subsidary_cd",
        "part_number_rules",
        "params",
        "series_name",
        "cad_url",
        "image_alt",
        "image_pass",
        "economy_flag"
    }
    valid_sheets = []
    for sheet in xls.sheet_names:
        try:
            df = pd.read_excel(xls, sheet_name=sheet, nrows=0)
            headers = set(str(c).strip() for c in df.columns)

            if required_headers.issubset(headers):
                valid_sheets.append(sheet)
        except:
            continue
    return valid_sheets

def check_capitalization(value: str):
    if japanese_korean_pattern.search(value):
        return []
    parts = re.split(r"(\s+|/)", value)
    errors = []
    for part in parts:
        word = part.strip()
        if not word or part in ["/", " "]:
            continue
        if word.lower() in EXEMPT_WORDS:
            continue
        if word[0].isalpha() and not word[0].isupper():
            errors.append(word)
    return errors

# =========================================================
# 3. FILE LOADING
# =========================================================
def load_files():
    files = glob.glob(os.path.join(folder_path, "*.*"))
    valid_files = []
    for f in files:
        name = os.path.basename(f)
        # skip Excel temp lock files
        if name.startswith("~$"):
            continue
        if f.lower().endswith((".xls", ".xlsx", ".xlsm", ".csv")):
            valid_files.append(f)
    return valid_files

# =========================================================
# 4. VALIDATION GROUPS
# =========================================================

# -------------------------
# FILE LEVEL (ONE RULE)
# -------------------------

def check_spec_group_completeness(df, file_name, sheet, report, sn):
    spec_pattern = re.compile(r"spec_type_(\d+)")
    spec_numbers = sorted(
        int(m.group(1))
        for col in df.columns
        if (m := spec_pattern.match(col))
    )
    if len(df.columns) == 0:
        return sn
    required_blocks = [
        "spec_type_",
        "spec_name_original_en_",
        "spec_name_original_",
        "spec_name_common_",
        "spec_value_en_",
        "spec_value_",
        "spec_unit_"
    ]
    for n in spec_numbers:
        missing = []
        for prefix in required_blocks:
            col_name = f"{prefix}{n}"
            if col_name not in df.columns:
                missing.append(col_name)
        if missing:
            report.append([
                sn,
                file_name,
                sheet,
                "",
                ", ".join(missing),
                f"Incomplete spec group for n={n}"
            ])
            sn += 1
    return sn

def run_file_schema_check(df, file_name, sheet, report, sn):
    fixed_headers = [
        "part_number",
        "part_number_type",
        "category_name_original_en",
        "category_name_original",
        "category_name_common",
        "brand_name_original_en",
        "brand_name_original",
        "brand_name_common",
        "subsidary_cd",
        "part_number_rules",
        "params",
        "series_name",
        "cad_url",
        "image_alt",
        "image_pass",
        "economy_flag"
    ]
    spec_order = [
        "spec_type_",
        "spec_name_original_en_",
        "spec_name_original_",
        "spec_name_common_",
        "spec_value_en_",
        "spec_value_",
        "spec_unit_"
    ]
    cols = list(df.columns)
    i = 0
    sn_local = sn
    # -------------------------------------------------
    # 1. FIXED HEADER BLOCK (STRICT ORDER)
    # -------------------------------------------------
    for expected in fixed_headers:
        if i >= len(cols):
            report.append([sn_local, file_name, sheet, f"Column {i+1}", "<MISSING>", f"Missing expected column: {expected}"])
            sn_local += 1
            continue
        actual = cols[i]
        if actual != expected:
            report.append([
                sn_local,
                file_name,
                sheet,
                f"Column {i+1}",
                actual,
                f"Expected: {expected}"
            ])
            sn_local += 1
        i += 1
    # -------------------------------------------------
    # 2. SPEC BLOCKS (STRICT ORDER + SEQUENTIAL n)
    # -------------------------------------------------
    expected_n = 1
    while i < len(cols):
        for prefix in spec_order:
            expected_col = f"{prefix}{expected_n}"
            if i >= len(cols):
                report.append([sn_local, file_name, sheet, f"Column {i+1}", "<MISSING>", f"Missing: {expected_col}"])
                sn_local += 1
                continue
            actual = cols[i]
            if actual != expected_col:
                report.append([
                    sn_local,
                    file_name,
                    sheet,
                    f"Column {i+1}",
                    actual,
                    f"Expected: {expected_col}"
                ])
                sn_local += 1
            i += 1
        expected_n += 1
    return sn_local

def check_trailing_data_beyond_schema(df, file_name, sheet, report, sn, last_part_row):
    df_str = df.astype(str)
    spec_pattern = re.compile(r".*_(\d+)$")
    max_n = 0
    for col in df.columns:
        m = spec_pattern.match(col)
        if m and any(prefix in col for prefix in [
            "spec_type_",
            "spec_value_",
            "spec_value_en_",
            "spec_unit_",
            "spec_name_"
        ]):
            max_n = max(max_n, int(m.group(1)))
    valid_end_row = last_part_row
    mask = ~df_str.iloc[valid_end_row + 1:].isin(["", "nan", "None"]).all(axis=1)
    bad_rows = df.index[valid_end_row + 1:][mask]
    for idx in bad_rows:
        for col_idx, col in enumerate(df.columns):
            val = df.at[idx, col]
            if str(val).strip() == "":
                continue
            report.append([
                sn,
                file_name,
                sheet,
                excel_cell(idx, col_idx),
                val,
                "Data exists beyond last valid data boundary"
            ])
            sn += 1
    return sn

def check_data_beyond_last_spec_column(df, file_name, sheet, report, sn, last_part_row):
    spec_unit_cols = []
    pattern = re.compile(r"spec_unit_(\d+)$")
    for col in df.columns:
        m = pattern.match(col)
        if m:
            spec_unit_cols.append((int(m.group(1)), col))
    if not spec_unit_cols:
        return sn
    max_n, last_spec_col = max(spec_unit_cols, key=lambda x: x[0])
    last_valid_col_idx = df.columns.get_loc(last_spec_col) 
    for row_idx in range(last_part_row + 1):
        for col_idx in range(last_valid_col_idx + 1, len(df.columns)):
            value = str(df.iat[row_idx, col_idx]).strip()
            if value == "":
                continue
            report.append([
                sn,
                file_name,
                sheet,
                excel_cell(row_idx, col_idx),
                value,
                f"Data exists beyond last valid column [{last_spec_col}]"
            ])
            sn += 1
    return sn


def file_level_validation(df, file_name, sheet, report, sn,last_part_row):
    sn = run_file_schema_check(df, file_name, sheet, report, sn)
    sn = check_spec_group_completeness(df, file_name, sheet, report, sn)
    sn = check_trailing_data_beyond_schema(df, file_name, sheet, report, sn, last_part_row)
    sn = check_data_beyond_last_spec_column(df, file_name, sheet, report, sn, last_part_row)
    return sn
# -------------------------
# COLUMN LEVEL (ONE RULE)
# -------------------------
def check_part_number_uniqueness(df, file_name, sheet, report, sn):
    if "part_number" not in df.columns:
        return sn
    col_idx = df.columns.get_loc("part_number")
    series = df["part_number"].astype(str).str.strip()
    dup_mask = series.ne("") & series.duplicated(keep=False)
    for idx in df.index[dup_mask]:
        val = df.iat[idx, col_idx]
        report.append([
            sn,
            file_name,
            sheet,
            excel_cell(idx, col_idx),
            val,
            "can't have repeated part numbers"
        ])
        sn += 1
    return sn

def check_column_fill_rules(df, file_name, sheet, report, sn, last_part_row):
    df = df.iloc[:last_part_row + 1].astype(str)
    for col in MUST_BE_EMPTY_COLUMNS:
        if col not in df.columns:
            continue
        mask = df[col].str.strip().ne("")
        bad_idx = df.index[mask]
        col_idx = df.columns.get_loc(col)
        for idx in bad_idx:
            report.append([
                sn,
                file_name,
                sheet,
                excel_cell(idx, col_idx),
                df.at[idx, col],
                f"[{col}] is supposed to be completely empty"
            ])
            sn += 1
    skip_cols = set(MUST_BE_EMPTY_COLUMNS) | set(PARTIAL_COLUMNS) | {
        c for c in df.columns for p in PARTIAL_PREFIXES if c.startswith(p)
    }
    for col in df.columns:
        if col in skip_cols:
            continue
        mask = df[col].str.strip().eq("")
        bad_idx = df.index[mask]
        col_idx = df.columns.get_loc(col)
        for idx in bad_idx:
            report.append([
                sn,
                file_name,
                sheet,
                excel_cell(idx, col_idx),
                "",
                f"[{col}] cannot be blank"
            ])
            sn += 1
    return sn

def check_allowed_values(df, file_name, sheet, report, sn):
    df = df.astype(str)
    for col, allowed in ALLOWED_VALUES.items():
        if col not in df.columns:
            continue
        series = df[col].str.strip()
        mask = (series != "") & (~series.isin(allowed))
        bad_rows = df.index[mask]
        for idx in bad_rows:
            val = df.at[idx, col]
            cell = excel_cell(idx, df.columns.get_loc(col))
            report.append([
                sn,
                file_name,
                sheet,
                cell,
                val,
                f"{col} must be one of {sorted(list(allowed))}"
            ])
            sn += 1
    for prefix, allowed in ALLOWED_PREFIX_VALUES.items():
        matched_cols = [c for c in df.columns if c.startswith(prefix)]
        for col in matched_cols:
            series = df[col].str.strip()
            mask = (series != "") & (~series.isin(allowed))
            bad_rows = df.index[mask]
            for idx in bad_rows:
                val = df.at[idx, col]
                cell = excel_cell(idx, df.columns.get_loc(col))
                report.append([
                    sn,
                    file_name,
                    sheet,
                    cell,
                    val,
                    f"{col} must be one of {sorted(list(allowed))}"
                ])
                sn += 1
    return sn

def check_constant_columns(df, file_name, sheet, report, sn, last_part_row):
    df = df.astype(str)
    df = df.iloc[:last_part_row + 1]
    for col in df.columns:
        series = df[col].str.strip()
        if series.empty:
            continue
        first_val = series.iloc[0]
        if first_val == "":
            continue
        if col in CONSTANT_COLUMNS or any(col.startswith(p) for p in CONSTANT_PREFIXES):
            mask = series != first_val
            bad_rows = df.index[mask]
            for idx in bad_rows:
                val = df.at[idx, col]
                cell = excel_cell(idx, df.columns.get_loc(col))
                report.append([
                    sn,
                    file_name,
                    sheet,
                    cell,
                    val,
                    f"[{col}] must have a single constant value: '{first_val}'"
                ])
                sn += 1
    return sn

def check_spec_name_value_case(df, file_name, sheet, report, sn):
    df_str = df.astype(str)
    spec_name_cols = [c for c in df.columns if c.startswith("spec_name_")]
    for col in spec_name_cols:
        series = df_str[col].str.strip()
        if series.empty:
            continue
        words = series.str.split(r"(\s+|/)", regex=True)
        for idx in df.index:
            val = series.at[idx]
            if not val:
                continue
            parts = re.split(r"(\s+|/)", val)
            invalid = False
            for part in parts:
                word = part.strip()
                if not word or part in ["/", " "]:
                    continue
                if japanese_korean_pattern.search(word):
                    continue
                if word.lower() in EXEMPT_WORDS:
                    continue
                if word[0].isalpha() and not word[0].isupper():
                    invalid = True
                    break
            if invalid:
                cell = excel_cell(idx, df.columns.get_loc(col))
                report.append([
                    sn,
                    file_name,
                    sheet,
                    cell,
                    val,
                    "spec_name must be capitalized per word"
                ])
                sn += 1
    spec_value_cols = [c for c in df.columns if c.startswith("spec_value_")]
    for col in spec_value_cols:
        series = df_str[col].str.strip()
        if series.empty:
            continue
        temp = series.copy()
        for allowed in ALLOWED_UPPERCASE_TERMS:
            temp = temp.str.replace(allowed, "", regex=False)
        mask = temp.str.contains(r"\b[A-Z]{2,}\b", na=False)
        bad_idx = df.index[mask]
        for idx in bad_idx:
            val = df.at[idx, col]
            cell = excel_cell(idx, df.columns.get_loc(col))
            report.append([
                sn,
                file_name,
                sheet,
                cell,
                val,
                "spec_value must be lowercase (except allowed terms)"
            ])
            sn += 1
    return sn

def is_english_only(text: str):
    text = str(text).strip()
    if text == "":
        return False
    return not japanese_korean_pattern.search(text)

def check_en_fields_must_be_english(df, file_name, sheet, report, sn):
    en_patterns = [
        "spec_value_en_",
        "spec_name_original_en_"
    ]
    df_str = df.astype(str)
    for col in df.columns:
        # check only EN columns
        if not any(col.startswith(prefix) for prefix in en_patterns):
            continue
        series = df_str[col].str.strip()
        # ignore empty values
        mask = (series != "") & series.str.contains(japanese_korean_pattern)
        bad_rows = df.index[mask]
        for idx in bad_rows:
            value = df.at[idx, col]
            cell = excel_cell(idx, df.columns.get_loc(col))
            report.append([
                sn,
                file_name,
                sheet,
                cell,
                value,
                f"Invalid value detected: {col} must contain ONLY English characters"
            ])
            sn += 1
    return sn

def check_redundant_unit_in_values(df, file_name, sheet, report, sn):
    df_str = df.astype(str)
    pattern = re.compile(r"spec_value_(\d+)$")
    for col in df.columns:
        m = pattern.match(col)
        if not m:
            continue
        n = m.group(1)
        spec_value_col = f"spec_value_{n}"
        spec_value_en_col = f"spec_value_en_{n}"
        spec_unit_col = f"spec_unit_{n}"
        if spec_unit_col not in df.columns:
            continue
        values = (
            df_str[spec_value_col]
            .str.lower()
            .str.replace(" ", "", regex=False)
        )
        units = (
            df_str[spec_unit_col]
            .str.lower()
            .str.replace(" ", "", regex=False)
        )
        if spec_value_en_col in df.columns:
            values_en = (
                df_str[spec_value_en_col]
                .str.lower()
                .str.replace(" ", "", regex=False)
            )
        else:
            values_en = pd.Series("", index=df.index)
        valid_unit_mask = (
            units.ne("")
            & (units.str.len() > 1)
        )
        redundant_mask = pd.Series(False, index=df.index)
        candidate_rows = df.index[valid_unit_mask]
        for idx in candidate_rows:
            unit = re.escape(units.at[idx])
            regex = rf"(?<![a-zA-Z]){unit}(?![a-zA-Z])"
            if (
                re.search(regex, values.at[idx])
                or re.search(regex, values_en.at[idx])
            ):
                redundant_mask.at[idx] = True
        bad_rows = df.index[redundant_mask]
        for idx in bad_rows:
            report.append([
                sn,
                file_name,
                sheet,
                excel_cell(idx, df.columns.get_loc(spec_unit_col)),
                df.at[idx, spec_unit_col],
                (
                    "Redundant unit detected: "
                    "spec_unit already exists inside "
                    "spec_value/spec_value_en"
                )
            ])
            sn += 1
    return sn

def expand_number_config(config):
    result = set()
    for item in config:
        if isinstance(item, int):
            result.add(item)
        elif isinstance(item, str):
            item = item.strip()
            if "-" in item:
                start, end = item.split("-")
                start = int(start)
                end = int(end)
                result.update(range(start, end + 1))
            else:
                result.add(int(item))
    return sorted(result)
def check_required_spec_name_common(
    df,
    file_name,
    sheet,
    report,
    sn,
    last_part_row
    ):
    df = df.iloc[:last_part_row + 1].astype(str)
    SPEC_COMMON_REQUIRED_NUMBERS = expand_number_config(SPEC_COMMON_REQUIRED)
    for n in SPEC_COMMON_REQUIRED_NUMBERS:
        col = f"spec_name_common_{n}"
        # column missing
        if col not in df.columns:
            report.append([
                sn,
                file_name,
                sheet,
                "",
                "",
                f"Required column missing: {col}"
            ])
            sn += 1
            continue
        mask = df[col].str.strip().eq("")
        bad_rows = df.index[mask]
        col_idx = df.columns.get_loc(col)
        for idx in bad_rows:
            report.append([
                sn,
                file_name,
                sheet,
                excel_cell(idx, col_idx),
                "",
                f"[{col}] must not be empty"
            ])
            sn += 1
    return sn

def column_level_validation(df, file_name, sheet, report, sn,last_part_row):
    # part number uniqueness
    sn = check_part_number_uniqueness(df, file_name, sheet, report, sn)
    # last row determination
    # kun column fully/partially fill garne
    sn = check_column_fill_rules(df, file_name, sheet, report, sn, last_part_row)
    # allowed terms matra cha ki nai check
    sn = check_allowed_values(df, file_name, sheet, report, sn)
    # eutai value hune columns haru
    sn = check_constant_columns(df, file_name, sheet, report, sn, last_part_row)
    # checks uppercase/lowercase mistakes
    sn = check_spec_name_value_case(df, file_name, sheet, report, sn)
    # _en vako ma english nai huna parne.
    sn = check_en_fields_must_be_english(df, file_name, sheet, report, sn)
    # unit haru spec_value ma pani aako cha vane
    sn = check_redundant_unit_in_values(df, file_name, sheet, report, sn)
    return sn



# -------------------------
# ROW LEVEL (ONE RULE)
# -------------------------
def check_forbidden_values(df, file_name, sheet, report, sn):
    df_str = df.astype(str)
    for bad_char in forbidden_character:
        mask = df_str.apply(
            lambda col: col.str.contains(
                re.escape(bad_char),
                regex=True,
                na=False
            )
        )
        bad_locs = list(zip(*mask.to_numpy().nonzero()))
        for row_idx, col_idx in bad_locs:
            value = df.iat[row_idx, col_idx]
            report.append([
                sn,
                file_name,
                sheet,
                excel_cell(row_idx, col_idx),
                value,
                f"Forbidden character detected: '{bad_char}'"
            ])
            sn += 1
    error_mask = df_str.isin(excel_error_values)
    error_locs = list(zip(*error_mask.to_numpy().nonzero()))
    for row_idx, col_idx in error_locs:
        value = df.iat[row_idx, col_idx]
        report.append([
            sn,
            file_name,
            sheet,
            excel_cell(row_idx, col_idx),
            value,
            f"Excel error detected: {value}"
        ])
        sn += 1
    return sn


def check_circled_numeral_params(df, file_name, sheet, report, sn):
    circled_numeral_pattern = re.compile(r"[①-⑳]")
    if "part_number" not in df.columns or "params" not in df.columns:
        return sn
    df_str = df.astype(str)
    part_col = df_str["part_number"].str.strip()
    params_col = df_str["params"].str.strip()
    has_circled = part_col.str.contains(circled_numeral_pattern, na=False)
    mask1 = has_circled & (params_col == "")
    mask2 = (~has_circled) & (params_col != "")
    bad_rows = df.index[mask1 | mask2]
    for idx in bad_rows:
        value = df.at[idx, "params"]
        cell = excel_cell(idx, df.columns.get_loc("params"))
        if mask1.iloc[idx]:
            msg = "Params must NOT be empty when part_number contains circled numerals (①-⑳)"
        else:
            msg = "Params must be empty when part_number has no circled numerals"
        report.append([
            sn,
            file_name,
            sheet,
            cell,
            value,
            msg
        ])
        sn += 1
    return sn

def check_spec_type_circled_rules(df, file_name, sheet, report, sn):
    circled_numeral_pattern = re.compile(r"[①-⑳]")
    df_str = df.astype(str)
    spec_type_cols = {
        col: col.split("spec_type_")[1]
        for col in df.columns
        if col.startswith("spec_type_")
    }
    for col, n in spec_type_cols.items():
        spec_type_series = df_str[col].str.strip().str.lower()
        value_cols = [
            f"spec_value_{n}",
            f"spec_value_en_{n}"
        ]
        for vcol in value_cols:
            if vcol not in df.columns:
                continue
            values = df_str[vcol].str.strip()
            has_circled = values.str.contains(circled_numeral_pattern, na=False)
            circled_count = values.str.count(r"[①-⑳]")
            mask_fixed = (spec_type_series == "fixed") & has_circled
            mask_range_irregular = (
                spec_type_series.isin(["range", "irregular"])
                & (
                    (circled_count != 1)
                    | (values.str.replace(r"[①-⑳]", "", regex=True).str.strip() != "")
                )
            )
            mask_formula_missing = (
                (spec_type_series == "formula")
                & (circled_count < 1)
            )
            mask_formula_no_expr = (
                (spec_type_series == "formula")
                & (circled_count >= 1)
                & (values.str.replace(r"[①-⑳]", "", regex=True).str.strip() == "")
            )
            bad_mask = mask_fixed | mask_range_irregular | mask_formula_missing | mask_formula_no_expr
            bad_rows = df.index[bad_mask]
            for idx in bad_rows:
                value = df.at[idx, vcol]
                cell = excel_cell(idx, df.columns.get_loc(vcol))
                spec_type = df.at[idx, col]
                if spec_type == "fixed":
                    msg = f"Invalid [{value}] — expected NO circled numeral for [fixed]"
                elif spec_type in {"range", "irregular"}:
                    msg = f"Invalid [{value}] — expected SINGLE circled numeral only for [{spec_type}]"
                elif spec_type == "formula":
                    msg = f"Invalid [{value}] — formula must include circled numeral + expression"
                else:
                    msg = f"Invalid [{value}] — spec_type rule violation"
                report.append([
                    sn,
                    file_name,
                    sheet,
                    cell,
                    value,
                    msg
                ])
                sn += 1
    return sn

def check_circled_number_subset_part_params(df, file_name, sheet, report, sn):
    CIRCLED_NUMS = "①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳"
    circled_pattern = re.compile(f"[{re.escape(CIRCLED_NUMS)}]")
    if "part_number" not in df.columns or "params" not in df.columns:
        return sn
    df_str = df.astype(str)
    for idx in df.index:
        part_val = df_str.at[idx, "part_number"]
        params_val = df_str.at[idx, "params"]
        part_nums = circled_pattern.findall(part_val)
        params_nums = circled_pattern.findall(params_val)
        part_set = set(part_nums)
        params_set = set(params_nums)
        missing_in_params = part_set - params_set
        extra_in_params = params_set - part_set
        duplicate_part = len(part_nums) != len(part_set)
        duplicate_params = len(params_nums) != len(params_set)
        messages = []
        if missing_in_params:
            messages.append(
                f"Missing in params: {sorted(missing_in_params)}"
            )
        if extra_in_params:
            messages.append(
                f"Extra in params: {sorted(extra_in_params)}"
            )
        if duplicate_part:
            messages.append(
                "Duplicate circled numerals in part_number"
            )
        if duplicate_params:
            messages.append(
                "Duplicate circled numerals in params"
            )
        if messages:
            report.append([
                sn,
                file_name,
                sheet,
                excel_cell(idx, df.columns.get_loc("params")),
                params_val,
                " | ".join(messages)
            ])
            sn += 1
    return sn


def check_spec_value_unit_rule(df, file_name, sheet, report, sn):
    pattern = re.compile(r"spec_value(?:_en)?_(\d+)")
    numeric_pattern = re.compile(r"^-?\d+(\.\d+)?$")
    df_str = df.astype(str)
    for col in df.columns:
        m = pattern.match(col)
        if not m:
            continue
        n = m.group(1)
        unit_col = f"spec_unit_{n}"
        if unit_col not in df.columns:
            continue
        value_series = df_str[col].str.strip()
        unit_series = df_str[unit_col].str.strip()
        for idx in df.index:
            value = value_series.at[idx]
            unit = unit_series.at[idx]
            if value == "":
                continue
            is_numeric = bool(numeric_pattern.match(value))
            if is_numeric:
                continue
            if unit != "":
                cell = excel_cell(idx, df.columns.get_loc(unit_col))
                report.append([
                    sn,
                    file_name,
                    sheet,
                    cell,
                    unit,
                    f"[{value}] detected as non-numeric. It can't have unit."
                ])
                sn += 1
    return sn

def check_english_pair_consistency(df, file_name, sheet, report, sn):
    patterns = [
        ("spec_value_", "spec_value_en_"),
        ("spec_name_original_", "spec_name_original_en_")
    ]
    df_str = df.astype(str)
    for base, en_base in patterns:
        base_cols = [c for c in df.columns if re.match(rf"{base}\d+", c)]
        for col in base_cols:
            n = re.search(r"(\d+)$", col)
            if not n:
                continue
            n = n.group(1)
            col_en = f"{en_base}{n}"
            if col_en not in df.columns:
                continue
            val = df_str[col].str.strip()
            val_en = df_str[col_en].str.strip()
            english_mask = (
                val.str.contains(r"^[A-Za-z0-9\s\-/.,()]*$", regex=True, na=False)
                & val_en.str.contains(r"^[A-Za-z0-9\s\-/.,()]*$", regex=True, na=False)
            )
            mismatch_mask = english_mask & (val != val_en)
            bad_rows = df.index[mismatch_mask]
            for idx in bad_rows:
                cell = excel_cell(idx, df.columns.get_loc(col_en))
                report.append([
                    sn,
                    file_name,
                    sheet,
                    cell,
                    df.at[idx, col_en],
                    f"English fields must match: expected '{df.at[idx, col]}' but found '{df.at[idx, col_en]}'"
                ])
                sn += 1
    return sn

def build_spec_signature(df):
    df_str = df.astype(str)
    spec_name_cols = sorted([c for c in df.columns if c.startswith("spec_name_original_")])
    spec_value_cols = sorted([c for c in df.columns if c.startswith("spec_value_")])
    signature = (
        df_str[spec_name_cols].fillna("").agg("||".join, axis=1)
        + "###"
        + df_str[spec_value_cols].fillna("").agg("||".join, axis=1)
    )
    return signature

def check_duplicate_spec_rows(df, file_name, sheet, report, sn):
    sig = build_spec_signature(df)
    dup_df = pd.DataFrame({
        "sig": sig,
        "row": df.index
    })
    dup_groups = dup_df.groupby("sig")["row"].apply(list)
    for _, rows in dup_groups.items():
        if len(rows) <= 1:
            continue
        row_list = [r + 2 for r in rows]
        report.append([
            sn,
            file_name,
            sheet,
            "",
            "",
            f"Duplicate spec data found in rows: {row_list}"
        ])
        sn += 1
    return sn

def inter_column_validation(df, file_name, sheet, report, sn):
    # forbidden character
    sn = check_forbidden_values(df, file_name, sheet, report, sn)
    # params value check
    sn = check_circled_numeral_params(df, file_name, sheet, report, sn)
    # relationship between params and spec type
    sn = check_spec_type_circled_rules(df, file_name, sheet, report, sn)
    # "-" vayo vane unit empty hunu parne rule
    sn = check_spec_value_unit_rule(df, file_name, sheet, report, sn)
    # spec_names and values need to be same if both eng
    sn = check_english_pair_consistency(df, file_name, sheet, report, sn)
    # spec_combine garera check gareko
    sn = check_duplicate_spec_rows(df, file_name, sheet, report, sn)
    # params in part num==params in params column
    sn = check_circled_number_subset_part_params(df, file_name, sheet, report, sn)
    return sn

# =========================================================
# 5. ENGINE
# =========================================================

def validate_file(path, report, sn):
    file_name = os.path.basename(path)
    try:
        # -------------------------
        # CSV HANDLING
        # -------------------------
        if path.lower().endswith(".csv"):
            df = pd.read_csv(path, dtype=str)
            df.fillna("", inplace=True)
            valid_rows = df[df["part_number"].astype(str).str.strip() != ""].index
            last_part_row = valid_rows.max() if len(valid_rows) > 0 else len(df) - 1
            sheet = "Sheet1"
            sn = file_level_validation(df, file_name, sheet, report, sn,last_part_row)
            sn = column_level_validation(df, file_name, sheet, report, sn,last_part_row)
            sn = inter_column_validation(df, file_name, sheet, report, sn)
            return sn
        # -------------------------
        # EXCEL HANDLING ONLY
        # -------------------------
        xls = pd.ExcelFile(path, engine="openpyxl")
        sheets = find_target_sheets(xls)
        if not sheets:
            report.append([sn, file_name, "", "", "", "No valid sheet found"])
            return sn + 1
        for sheet in sheets:
            print(f"Working on: {file_name} | sheet: {sheet}")
            df = pd.read_excel(xls, sheet_name=sheet, dtype=str)
            df.fillna("", inplace=True)
            valid_rows = df[df["part_number"].astype(str).str.strip() != ""].index
            last_part_row = valid_rows.max() if len(valid_rows) > 0 else len(df) - 1
            sn = file_level_validation(df, file_name, sheet, report, sn,last_part_row)
            sn = column_level_validation(df, file_name, sheet, report, sn,last_part_row)
            sn = inter_column_validation(df, file_name, sheet, report, sn)
        return sn
    except Exception as e:
        report.append([sn, file_name, "", "", "", f"File error: {e}"])
        return sn + 1

# =========================================================
# 6. REPORT EXPORT
# =========================================================

def export_report(report):
    out = pd.DataFrame(report, columns=[
        "SN", "file name", "sheet name",
        "cell", "value", "remark"
    ])
    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    outfile = f"validation_report_{ts}.xlsx"
    out.to_excel(outfile, index=False)

    print(f"\nReport saved: {outfile}")
# =========================================================
# 7. MAIN
# =========================================================
def main():
    files = load_files()
    total_files = len(files)
    print(f"Found {total_files} file(s)\n")
    report = []
    sn = 1
    for idx, path in enumerate(files, start=1):
        current_file = os.path.basename(path)
        print(f"[{idx}/{total_files}] Scanning: {current_file}")
        sn = validate_file(path, report, sn)
    export_report(report)

if __name__ == "__main__":
    main()