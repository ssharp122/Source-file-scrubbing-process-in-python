# Source-file-scrubbing-process-in-python
Automated process to prepare the source data sheet for ingestion into the visualization tool. 

from openpyxl.compat import numbers
import pandas as pd
import numpy as np
import itertools
from openpyxl import load_workbook
import win32com.client as win32
import numbers
import re
import shutil



print("Running")



##### Scrubbing Process for GE90 Actuals File



### Set-up
# Define Original Excel file
input_file = r"C:\Users\570016806\Box\Shilpa_TEAM\MCRB-GE90, CF6 & GP7200\GE90 Scrubbing Automation\2026 Jul GE90-G Actuals (Cost LI).xlsx"
# Define Completed Excel file
output_file = r"C:\Users\570016806\Box\Shilpa_TEAM\MCRB-GE90, CF6 & GP7200\GE90 Scrubbing Automation\2026 Jul GE90-G Actuals scrubbed.xlsx"
# Define Original sheet tab name 
sheet_name = "Part Level Included Data_1"
# Define The header row to be referenced
header_row = 4  # Excel row 5, because pandas starts counting at 0
# Define the Excel data frame
df = pd.read_excel(input_file, sheet_name=sheet_name, header=header_row).dropna(how="all")
# Remove rows where date < 2022-01-01
df = df[pd.to_datetime(df["Primary WO Min Invoice Date"], errors="coerce") >= pd.Timestamp("2022-01-01")]



### Validate Column information
errors = []
# Verify Event Contract Type = CSA
if not (df["Event Contract Type"].astype(str).str.strip() == "CSA").all():
    errors.append("Event Contract Type contains values other than CSA")
# Verify Event Type = Full
if not (df["Event Type"].astype(str).str.strip() == "Full").all():
    errors.append("Event Type contains values other than Full")
# Check that Project Type column exists
if "Project Type" not in df.columns:
    errors.append("Project Type column not found in Excel row 5")
else:
    # your Project Type checks go here
    pass
# Check if any Contract Names are blank
if "Contract Name" not in df.columns:
    errors.append("Contract Name column not found in Excel row 5")
# Verify FM Module Code contains HMU and LRU
if "FM Modeled Module Code" not in df.columns:
    errors.append("FM Modeled Module Code column not found")
else:
    module_codes = df["FM Modeled Module Code"].astype(str).str.strip()
    if "HMU" not in module_codes.values:
        errors.append("HMU not found in FM Modeled Module Code column")
    if not module_codes.str.contains("LRU", case=False, na=False).any():
        errors.append("No value containing 'LRU' found in FM Modeled Module Code column")
# Stop only after all checks have run
if errors:
    raise Exception("Validation failed:\n- " + "\n- ".join(errors))
# If no errors, code continues here
print("Validation passed. Continuing...")
print("Running")



### Remove unwanted project Type categories
delete_values = ["CYP", "PYP", "Used to New", "Used 2 New"]
df_clean = df[~df["Project Type"].astype(str).str.strip().isin(delete_values)]



### Create the Updated Modules column
# Create the new column "Updated FM Module Code" after the "FM Modeled Module Code" column 
insert_position = df_clean.columns.get_loc("FM Modeled Module Code") + 1
df_clean.insert(insert_position, "Updated FM Module Code", pd.NA)
# reference the translation table
translation_file = r"C:\Users\570016806\Box\MCRB Shared Files\Cost LI\2026\2026 1_January\GE90 Growth\adminTranslationTable.xlsx"
# Read translation table
translation_df = pd.read_excel(translation_file)
# Clean key columns
df_clean["Part Number"] = df_clean["Part Number"].astype(str).str.strip()
translation_df["PART_NUMBER"] = translation_df["PART_NUMBER"].astype(str).str.strip()
df_clean["Part Keyword"] = df_clean["Part Keyword"].astype(str).str.strip()
translation_df["PART_KEYWORD"] = translation_df["PART_KEYWORD"].astype(str).str.strip()
# First lookup: Part Number -> Major Module. Creates a 2 column matrix matching Major Module from the translation table to Part Number as the key.
# (Continuing) Then map the Major Module column to the actuals file with the part number key and populate the FM Modeled Module Code column with the result.
part_number_lookup = translation_df.drop_duplicates("PART_NUMBER").set_index("PART_NUMBER")["MAJOR_MODULE"]
df_clean["Updated FM Module Code"] = df_clean["Part Number"].map(part_number_lookup)
# Second lookup only where Updated Module Code is blank/NA:
# Part Keyword -> FM Modeled Module Code: Same lookup idea but using Part Keyword as the key and only where the Updated FM Module Code column is currently blank/NA.
part_keyword_lookup = translation_df.drop_duplicates("PART_KEYWORD").set_index("PART_KEYWORD")["MAJOR_MODULE"]
blank_mask = df_clean["Updated FM Module Code"].isna() | (df_clean["Updated FM Module Code"].astype(str).str.strip() == "")
df_clean.loc[blank_mask, "Updated FM Module Code"] = df_clean.loc[blank_mask, "Part Keyword"].map(part_keyword_lookup)
# Anything still blank or NA becomes UNK
df_clean["Updated FM Module Code"] = df_clean["Updated FM Module Code"].fillna("UNK")
df_clean.loc[df_clean["Updated FM Module Code"].astype(str).str.strip() == "", "Updated FM Module Code"] = "UNK"



### Clean Engine Level Workscope column
workscope_col = "Engine Level Workscope"
# Clean spaces, but preserve real blanks
df_clean[workscope_col] = df_clean[workscope_col].replace(r"^\s*$", pd.NA, regex=True)
# Convert blanks to NA
df_clean[workscope_col] = (df_clean[workscope_col].fillna("NA").astype(str).str.strip())



### EWT Module Workscope level population set-up
# Define EWT spreadsheet 
EWT_file = r"C:\Users\570016806\Box\Shilpa_TEAM\MCRB-GE90, CF6 & GP7200\GE90 Scrubbing Automation\EWT_Workscopes.xlsx"
# Define EWT Scrubbed Output Sheet
EWT_Scrubbed = r"C:\Users\570016806\Box\Shilpa_TEAM\MCRB-GE90, CF6 & GP7200\GE90 Scrubbing Automation\EWT_Workscopes_Scrubbed.xlsx"
# EWT Data Frame reference (Main EWT manipulation file)
ewt_df = pd.read_excel(EWT_file, sheet_name="GE90-100", header=0)
# Set needed columns to number type
ewt_df["Event ID"] = pd.to_numeric(ewt_df["Event ID"], errors="coerce")
df_clean["Event ID"] = pd.to_numeric(df_clean["Event ID"], errors="coerce")
df_clean["ESN"] = pd.to_numeric(df_clean["ESN"], errors="coerce")
# Delete revision status column where row value = no
revision_is_no = ewt_df["Latest Revision"].astype("string").str.strip().str.lower().eq("no").fillna(False)
ewt_df = ewt_df[~revision_is_no].copy()
# 2 column Lookup reference Matrix pairing Actuals file ESN to EWT Event IDs as the key
esn_lookup = (df_clean.drop_duplicates(subset=["Event ID"]).set_index("Event ID")["ESN"])
# Insert new column after Event ID called Cost LI ESN
event_id_position = ewt_df.columns.get_loc("Event ID") + 1
ewt_df.insert(event_id_position, "Cost LI ESN", ewt_df["Event ID"].map(esn_lookup))
# Clean Cost LI ESN column to remove blanks, spaces, and other non-numeric values
ewt_df["Cost LI ESN"] = (ewt_df["Cost LI ESN"].replace(["", " ", "nan", "NaN", "None", "NONE", None], pd.NA))
ewt_df["Cost LI ESN"] = ewt_df["Cost LI ESN"].astype("string").str.strip()
# Delete entire rows where Cost LI ESN is blank/null
ewt_df = ewt_df[ewt_df["Cost LI ESN"].notna() & (ewt_df["Cost LI ESN"] != "")].copy()



### TSN + CSN filtering
# Define column names
event_col = "Event ID"
tsn_col = "Time Since New(TSN)"
csn_col = "Cycles Since New(CSN)"
# Ensure lookup columns are numeric
df_clean[event_col] = pd.to_numeric(df_clean[event_col], errors="coerce")
df_clean["ETSN"] = pd.to_numeric(df_clean["ETSN"], errors="coerce")
df_clean["ECSN"] = pd.to_numeric(df_clean["ECSN"], errors="coerce")
ewt_df[event_col] = pd.to_numeric(ewt_df[event_col], errors="coerce")
ewt_df[tsn_col] = pd.to_numeric(ewt_df[tsn_col], errors="coerce")
ewt_df[csn_col] = pd.to_numeric(ewt_df[csn_col], errors="coerce")
# Create lookup table from the actuals file with Event ID as the key and Actual TSN and Actual CSN as the values as pulled from ETSN and ECSN columns respectively
actual_lookup = (df_clean[[event_col, "ETSN", "ECSN"]].drop_duplicates(subset=[event_col], keep="first").rename(columns={"ETSN": "Actual TSN","ECSN": "Actual CSN"}))
# Remove existing Actual columns if script is rerun
ewt_df = ewt_df.drop(columns=["Actual TSN", "Actual CSN"],errors="ignore")
# Merge the Actual TSN and Actual CSN values into ewt_df
ewt_df = ewt_df.merge(actual_lookup,on=event_col,how="left")
# Reposition Actual TSN column immediately after Time Since New(TSN)
actual_tsn = ewt_df.pop("Actual TSN")
tsn_position = ewt_df.columns.get_loc(tsn_col) + 1
ewt_df.insert(tsn_position, "Actual TSN", actual_tsn)
# Reposition Actual CSN column immediately after Cycles Since New(CSN)
actual_csn = ewt_df.pop("Actual CSN")
csn_position = ewt_df.columns.get_loc(csn_col) + 1
ewt_df.insert(csn_position, "Actual CSN", actual_csn)
# Compare each duplicate Event ID row against Actual TSN and Actual CSN columns to orginal EWT TSN and CSN columns and keep only the rows that match either Actual TSN or Actual CSN, if any. 
# (Continuing) If none match, keep all rows for that Event ID group.
tsn_match = (ewt_df["Actual TSN"].notna()& ewt_df[tsn_col].notna()& ewt_df[tsn_col].sub(ewt_df["Actual TSN"]).abs().le(100))
csn_match = (ewt_df["Actual CSN"].notna()& ewt_df[csn_col].notna()& ewt_df[csn_col].sub(ewt_df["Actual CSN"]).abs().le(100))
# Temporary helper column that defines "A value of True when either TSN or CSN matches and False otherwise"
ewt_df["_tsn_csn_match"] = tsn_match | csn_match
# Define a function to keep only the rows in the matching event id group matching Actual TSN or Actual CSN (_tsn_csn_match = True), if any. If none match, keep all rows for that Event ID group.
def keep_tsn_csn_matches(group):
    # If any true value is found in a group, only keep the true values in the group
    if group["_tsn_csn_match"].any():
        return group[group["_tsn_csn_match"]]
    # Exectues when all values in the group are false, this returns the unaltered group
    return group
# Apply the function to each group of duplicate Event IDs and drop the temporary helper column afterwards then reset the index to maintain a clean DataFrame.
ewt_df = (ewt_df.groupby(event_col, group_keys=True, sort=False, dropna=False).apply(keep_tsn_csn_matches, include_groups=False).reset_index(level=0).drop(columns="_tsn_csn_match"))
print("CSN + TSN duplicate comparison complete.")
print("Running")



### Final duplicate cleanup for Cost LI ESN in EWT spreadsheet
## Compare groups with same Event ID, choose the row with the most filled numeric values in columns AI:BO, and keep the highest value per column within the group.
## Define and separate out the duplicate event ID rows from the unique ones and primarily reference the duplicate rows for the next steps. 
## (Continuing)The unique rows will be preserved and combined with the cleaned duplicate rows at the end of the process.
# Defines and keeps the duplicate rows for further processing to be recombined with the unique rows at the end of the process.
duplicate_mask = ewt_df["Event ID"].duplicated(keep=False)
duplicate_rows = ewt_df[duplicate_mask].copy()
# Defines the unique rows that will be preserved and combined with the cleaned duplicate rows at the end of the process.
unique_rows = ewt_df[~duplicate_mask].copy()
rows_to_keep = []
# Identify module workscope level column types AI:BO by position
compare_cols = ewt_df.columns[34:67]
# Loop through each group of duplicate Event IDs, compare the numeric values in columns AI:BO, and keep the row with the most filled numeric values as "chosen row". 
# (Continuing) Then, for each group. Reference AI:BO columns and select the highest value within the group for each column and paste it into the chosen row for that column.
for event_id, group in duplicate_rows.groupby("Event ID", sort=False):
    group = group.copy()
    # Convert AI:BO to numeric for comparison
    compare_numeric = group[compare_cols].apply(pd.to_numeric, errors="coerce")
    ## Pick row with most filled numeric values
    # Count the number of non-NA and non-blank values in each row across the compare_cols columns
    value_counts = compare_numeric.notna().sum(axis=1)
    # selects the row with the highest count of non-NA and non-blank values across the compare_cols columns
    chosen_index = value_counts.idxmax()
    ## Choose highest value per AI:BO column for each group and paste it into the chosen row for that column
    ## 4 > 3 > 2 > 1 > blank > NA
    for col in compare_cols:
        # For each event id group create groups for each column in AI:BO 
        raw_values = group[col]
        text_values = raw_values.astype("string").str.strip()
        numeric_values = pd.to_numeric(raw_values, errors="coerce")
        ## Select the highest value in each column group, prioritizing numeric values, then blank values, and finally NA values.
        # if at least one value in the column group is not NA and/or blank, select the highest number.
        if numeric_values.notna().any():
            selected_value = numeric_values.max()
        # if there are no numbers but at least 1 blank value select blank
        elif text_values.eq("").any():
            selected_value = ""
        # If all NA keep NA
        else:
            selected_value = pd.NA
        group[col] = group[col].astype(object)
        # Paste the highest column value into the chosen row for that event id group, replacing the original value in that row and column.
        group.loc[chosen_index, col] = selected_value
    # Keep only chosen row
    rows_to_keep.append(group.loc[[chosen_index]])
# Combine unique rows with cleaned duplicate rows
ewt_df = pd.concat([unique_rows] + rows_to_keep, ignore_index=False)
# Force AI:BO output to 0 decimals
# Preserve original row order
ewt_df = ewt_df.sort_index().reset_index(drop=True)
print("Cost LI ESN duplicate cleanup complete.")
print("Running")



### Change EWT column headers to module code names according to the translation table
import re
module_rename_map = {
    "M10 ": "M10 Engine",
    "M10": "M10",
    "M15 ": "M15-17 Fan Case",
    "M21 ": "M21 BSTR",
    "M20 ": "",
    "M23 ": "M23 No1 Bearing Assy",
    "M24 ": "M24 No2 Bearing Assy",
    "M30 ": "",
    "M31 ": "M31 FHF",
    "M32 ": "M32 IGB-3B BRG",
    "M33 ": "M33 TGB",
    "M40 ": "",
    "M40/": "",
    "M45 ": "",
    "M50 ": "",
    "M51 ": "",
    "M52 ": "",
    "M53 ": "M53 HPC",
    "M54 ": "M54 CD",
    "M55 ": "M55 HPT S1N",
    "M56 ": "M56 HPT S2N",
    "M57 ": "M57 HPTR",
    "M58 ": "M58 TCF",
    "M59 ": "",
    "M60 ": "",
    "M61 ": "M61 LPTR+S",
    "M63 ": "M63 TRF",
    "M64 ": "M64 FMS",
    "M71 ": "M71 AGB",
    "M80 ": "",
    "FWDM": "",
    "Exha": "",
    "AFTM": ""}
def rename_module_columns(df):
    new_columns = {}
    for col in df.columns:
        col_str = str(col)
        # captures first 4 letters exactly, including a space.
        module_code = col_str[:4]
        # renames the columns based on the result of this matching
        if module_code in module_rename_map:
            new_columns[col] = module_rename_map[module_code]
    return df.rename(columns=new_columns)
# Rename EWT module columns to match FM Modeled Module Code column values
ewt_df = rename_module_columns(ewt_df)



### Updated Module Workscope Level Population
## Creates a new column called "EWT" in the actuals file after the "Module Workscope Level" column
## Populates the entire EWT column with the correct module workscope level based on the EWT spreadsheet results and the Cost LI ESN column
## Populates the Updated Module Workscope Level column values based on comparing the EWT and Module Workscope Level columns
# Create the EWT column
ewt_insert_position = df_clean.columns.get_loc("Module Workscope Level") + 1
df_clean.insert(ewt_insert_position, "EWT", pd.NA)
# Clean needed columns
df_clean["Event ID"] = pd.to_numeric(df_clean["Event ID"], errors="coerce")
df_clean["ESN"] = pd.to_numeric(df_clean["ESN"], errors="coerce")
df_clean["Module Workscope Level"] = df_clean["Module Workscope Level"].astype(str).str.strip()
ewt_df["Event ID"] = pd.to_numeric(ewt_df["Event ID"], errors="coerce")
ewt_df["Cost LI ESN"] = pd.to_numeric(ewt_df["Cost LI ESN"], errors="coerce")
df_clean["EWT"] = (df_clean["EWT"].astype(str).str.strip())
# References the EWT module columns for the lookup
ewt_module_cols = ewt_df.columns[34:67]
## Convert EWT data to long format:
## Creates a multi-variable EWT to Actuals module workscope lookup value matrix with 4 columns:
## (Continuing) Event ID | Cost LI ESN | Updated FM Module Code | EWT (module columns)
ewt_lookup_long = ewt_df.melt(id_vars=["Event ID", "Cost LI ESN"],value_vars=ewt_module_cols,var_name="Updated FM Module Code",value_name="EWT_lookup")
ewt_lookup_long["Updated FM Module Code"] = (ewt_lookup_long["Updated FM Module Code"].astype(str).str.strip())
# Merge EWT result into actuals
df_clean = df_clean.merge(ewt_lookup_long,how="left",left_on=["Event ID", "ESN", "Updated FM Module Code"],right_on=["Event ID", "Cost LI ESN", "Updated FM Module Code"])
# Fill the created EWT column from the lookup result
df_clean["EWT"] = df_clean["EWT_lookup"]
# Remove helper column
df_clean = df_clean.drop(columns=["Cost LI ESN", "EWT_lookup"])
print("EWT column created and populated.")
## Create a new column called "Updated Module Workscope Level" after the "Module Workscope Level" column
# New column names for the needed actuals file columns
cost_li_column = "Module Workscope Level"
ewt_column = "EWT"
# Insert the new Updated Module Workscope column immediately after Module Workscope Level
insert_position = df_clean.columns.get_loc(cost_li_column) + 1
df_clean.insert(insert_position, "Updated Module Workscope Level", pd.NA)
# Roman naming convention 
ROMAN = {"IV": "4","III": "3","II": "2","I": "1"}
# Changes any workscope values starting with roman numerals in Cost Li into regular numbers
def convert_starting_roman(value):
    if pd.isna(value):
        return value
    # Saves the original value type. Such as string, number, etc. 
    original_type = type(value)
    text = str(value)
    # conversion function
    for roman, number in ROMAN.items():
        if text.startswith(roman):
            text = number + text[len(roman):]
            break
    # reverts back to original numeric type if it started numeric
    if original_type in (int, float):
        try:
            return original_type(text)
        except ValueError:
            pass
    return text
# Convert Module Workscope level column roman numerals with numbers
df_clean[cost_li_column] = df_clean[cost_li_column].apply(convert_starting_roman)
# helper function that determines if a column row value is numeric
def is_numeric(value):
    # True for actual numeric values, excluding NA.
    return pd.notna(value) and isinstance(value, numbers.Number)
# Helper function that Converts numeric strings to numbers while preserving missing values and NA values
def to_number(value):
    if pd.isna(value):
        return None
    value = str(value).strip()
    if value == "":
        return None
    # Compare leading number to values to keep A, B, C number classifiers such as 2A etc. 
    match = re.match(r"^(\d+)", value)
    if match:
        return int(match.group(1))
    return None
# Function to populate the updated module workscope level column by doing an EWT vs Cost Li Comparison
def populate_updated_module_workscope(row):
    # define row calling names
    cost_li = row[cost_li_column]
    ewt = row[ewt_column]
    # number-converted names
    ewt_num = to_number(ewt)
    cost_num = to_number(cost_li)
    # If EWT is a number, select EWT for the chosen value
    if ewt_num is not None:
        return ewt
    # Otherwise use numeric Cost LI / Module Workscope Level
    elif cost_num is not None:
        return cost_li
    # A dash in ewt has priority over NA and blanks 
    elif str(ewt).strip() == "-":
        return "-"
    # If EWT and Cost Li are both either blank and/or NA use NA
    return "NA"
# Populates the Updated Module Workscope Level column
df_clean["Updated Module Workscope Level"] = df_clean.apply(populate_updated_module_workscope,axis=1)
print("Updated Module Workscope Level column populated")
print("Running")



### Save the EWT scrubbed file
with pd.ExcelWriter(EWT_Scrubbed, engine="xlsxwriter") as writer2:
    ewt_df.to_excel(writer2, index=False, sheet_name="GE90-100", na_rep="NA")
print("EWT scrubbed file saved as: 'EWT_Workscopes_Scrubbed.xlsx'")
print("Running")



### Create the checklist table
## For each value 1, 2, 3, 4, 2A, 2B, 2C and "-" in Updated Module Workscope Level, if Updated Module Workscope Level not equal to Cost Li
## (Continuing) sum all unique counts and Calculated all-in cost values for that updated MWS with differing cost Li levels
# First normalize the workscope values
def normalize_workscope(value):
    if pd.isna(value):
        return pd.NA
    value = str(value).strip().upper()
    if value in {"", "NAN", "NONE", "<NA>"}:
        return pd.NA
    # Convert 1.0, 2.0, 3.0, 4.0, into 1, 2, 3, 4
    if re.fullmatch(r"\d+\.0+", value):
        value = value.split(".")[0]
    return value
# column named references after applied normalization
updated_mws = df_clean["Updated Module Workscope Level"].apply(normalize_workscope)
cost_mws = df_clean[cost_li_column].apply(normalize_workscope)
# list of workscope values to check
check_values = ["1", "2", "3", "4", "2A", "2B", "2C", "-"]
# compares both columns as stated and returns the counts and costing sums
def column_compare():
    results = []
    for value in check_values:
        values_not_matching = (updated_mws.eq(value).fillna(False) & cost_mws.ne(value).fillna(True))
        count = int(values_not_matching.sum())
        cost_sum = pd.to_numeric(df_clean.loc[values_not_matching, "Calculated All-In Cost"], errors="coerce").sum()
        results.append({"Workscope Level": value, "Count": count, "Cost Sum": cost_sum})
    return pd.DataFrame(results)
# run the function
comparison_results = column_compare()
# Remove EWT column
df_clean = df_clean.drop(columns=["EWT"], errors="ignore")
print("Checklist table created.")
print("Running")



### Convert all present numbers in the text sequence to 1 = I, 2 = II, 3 = III, 4 = IV for all text sequences
# Dictionary to map the workscope number to its roman numeral equivalent
roman_map = {"1": "I","2": "II","3": "III","4": "IV"}
def convert_to_roman(text):
    if pd.isna(text):
        return text
    text = str(text).strip()
    # if value shows as (roman number).0 convert to roman number. For example, III.0 becomes III
    if text.endswith(".0"):
        text = text[:-2]
    # returns the proper name after converting numbers to roman numerals
    return re.sub(r'\b([1-4])(?=[A-Za-z]?\b)',lambda m: roman_map[m.group(1)],text)
# Apply to updated module workscope level column
df_clean["Updated Module Workscope Level"] = (df_clean["Updated Module Workscope Level"].apply(convert_to_roman))



### Save changes into Excel files
# Save into the actuals file
with pd.ExcelWriter(output_file, engine="xlsxwriter") as writer:
    df_clean.to_excel(writer, sheet_name="Part Level Data", index=False, na_rep='NA')
    # Adds the checklist values as a separate tab
    comparison_results.to_excel(writer, sheet_name="comparison_results", index=False)



##### Scrubbing process complete. Output file saved as: "2026 Jun GE90-G Actuals scrubbed.xlsx"
print("Scrubbing process complete. Output file saved as: '2026 Jun GE90-G Actuals scrubbed.xlsx'")
