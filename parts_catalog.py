"""
Consolidation of technical lists, internal code adjustment,
and generation of Class A parts catalog – all in one execution.
"""
import logging
import re
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from collections import defaultdict
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl import Workbook 
from openpyxl.styles import Alignment, Border, Side
from openpyxl.utils import get_column_letter
 
# ------------------------------------------------------------
# Logging configuration
# ------------------------------------------------------------
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s",
    datefmt="%H:%M:%S"
)
logger = logging.getLogger(__name__)

# ------------------------------------------------------------
# Global constants - ADJUST THESE PATHS TO YOUR ENVIRONMENT
# ------------------------------------------------------------
# Base directory containing sector folders with Excel files
CAMINHO_BASE = Path(r"C:/YOUR_BASE_PATH/PLANS_FOLDER")

# Names of the sectors (folders) to process
SETORES_USINAGEM = (
    "SETOR1", "SETOR2", "SETOR3", "SETOR4",
    "SETOR5", "SETOR6", "SETOR7", "SETOR8"
)

# Criticality file path (external Excel)
CAMINHO_CRITICIDADE = (
    Path(r"C:/YOUR_BASE_PATH") / "Criticality_ClassABC_Final.xlsx"
)
# Sheet and columns for criticality
ABA_CRITICIDADE = "Criticality Assessment"
COL_NUM_MAQUINA_CRIT = 2   # column C (0‑based)
COL_CLASSE_CRIT = 24        # column Y

# Output file path (will be created)
ARQUIVO_GERAL = CAMINHO_BASE / "CONSOLIDATED_TECHNICAL_LIST_GENERAL.xlsx"

# ------------------------------------------------------------
# Column mapping and order
# ------------------------------------------------------------
COLUMN_MAPPING = {
    "Plan": ["plano"],
    "Equipment": ["equipamento"],
    "Assembly": ["conjunto", "builtinassembly"],
    "Description": ["descricao", "componente", "descriçao", "texto", "tipo", "description"],
    "Manufacturer": ["fabricante", "fornecedor", "fabricante/norma"],
    "Manufacturer Code": [
        "pn", "partenumber", "referenciafabricante", "modelofabricante",
        "referenciainductotherm", "descriptionadditionalspecification"
    ],
    "Internal Code": ["codigointerno", "codigocinpal"],
    "Quantity": ["quantidade", "qtd", "qty", "unit"],
    "Stock": ["estoque"],
    "Value": ["valor"],
    "Material": ["material"],
    "Observation": ["observacao", "aplicacao", "deveraserealizadoemparalelocommm", "uso"]
}

ORDERED_COLUMNS = [
    "Plan",
    "Equipment",
    "Assembly",
    "Description",
    "Manufacturer",
    "Manufacturer Code",
    "Internal Code",
    "Quantity",
    "Stock",
    "Value",
    "Material",
    "Observation",
    "Source File",
    "Source Sheet",
    "Machine Name",
    "Sector"
]

# ------------------------------------------------------------
# Basic utility functions
# ------------------------------------------------------------
def _col_letter_to_index(col: str) -> int:
    """Convert Excel column letter(s) to zero‑based index."""
    n = 0
    for ch in col.upper():
        n = n * 26 + (ord(ch) - ord('A') + 1)
    return n - 1

def _index_to_col_letter(idx: int) -> str:
    """Convert zero‑based index back to Excel column letter(s)."""
    letters = []
    while idx >= 0:
        letters.append(chr((idx % 26) + ord('A')))
        idx = idx // 26 - 1
    return ''.join(reversed(letters))

def normalize(text: str) -> str:
    if not text:
        return ""
    text = unicodedata.normalize("NFKD", str(text))
    text = "".join(c for c in text if not unicodedata.combining(c))
    # Remove anything that is not a letter or number
    text = re.sub(r'[^a-zA-Z0-9]', '', text)
    return text.lower()

# ------------------------------------------------------------
# Raw .xlsx reader (ignores styles, images, etc.)
# ------------------------------------------------------------
def read_raw_xlsx(file_path: Path, sheet_name: str) -> pd.DataFrame:
    """
    Read an .xlsx worksheet ignoring styles, defined names, and images.
    Extracts only cell values. The first row is treated as header.
    Returns a DataFrame.
    """
    ns = {'s': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}

    with zipfile.ZipFile(file_path, 'r') as z:
        # Map sheet name → sheet{N}.xml file
        with z.open('xl/workbook.xml') as f:
            wb_tree = ET.parse(f)
            wb_root = wb_tree.getroot()
            sheets = {}
            for sheet in wb_root.findall('.//s:sheet', ns):
                name = sheet.get('name')
                sheet_id = sheet.get('sheetId')
                sheets[name] = f'xl/worksheets/sheet{sheet_id}.xml'

        if sheet_name not in sheets:
            raise ValueError(f"Sheet '{sheet_name}' not found in file.")

        sheet_file = sheets[sheet_name]

        # Load shared strings
        shared_strings = []
        try:
            with z.open('xl/sharedStrings.xml') as f:
                ss_tree = ET.parse(f)
                ss_root = ss_tree.getroot()
                for si in ss_root.findall('.//s:si', ns):
                    text = ''.join(t.text or '' for t in si.iter(f'{{{ns["s"]}}}t'))
                    shared_strings.append(text)
        except KeyError:
            pass

        # Parse the worksheet
        with z.open(sheet_file) as f:
            sheet_tree = ET.parse(f)
            sheet_root = sheet_tree.getroot()

        raw_data = defaultdict(dict)
        all_cols = set()

        for row in sheet_root.findall('.//s:row', ns):
            row_num = int(row.get('r'))
            for c in row.findall('.//s:c', ns):
                ref = c.get('r')
                col_letter = ''.join(filter(str.isalpha, ref))
                all_cols.add(col_letter)
                cell_type = c.get('t', '')
                v_elem = c.find('s:v', ns)
                if v_elem is not None and v_elem.text is not None:
                    val = v_elem.text
                    if cell_type == 's':
                        idx = int(val)
                        val = shared_strings[idx] if idx < len(shared_strings) else ''
                    elif cell_type == 'b':
                        val = bool(int(val))
                    else:
                        try:
                            val_num = float(val)
                            val = int(val_num) if val_num.is_integer() else val_num
                        except ValueError:
                            pass
                else:
                    val = None
                raw_data[row_num][col_letter] = val

        ordered_cols = sorted(all_cols, key=_col_letter_to_index)
        rows = []
        for row_num in sorted(raw_data.keys()):
            row = [raw_data[row_num].get(col, None) for col in ordered_cols]
            rows.append(row)

        df = pd.DataFrame(rows, columns=ordered_cols)
        if df.empty:
            return df

        # Promote first row to header
        df.columns = df.iloc[0].fillna('Unnamed_Col')
        df = df.drop(0).reset_index(drop=True)
        return df

# ------------------------------------------------------------
# Helper functions for consolidation
# ------------------------------------------------------------
def find_technical_list_sheet(file_path: Path) -> str | None:
    try:
        xls = pd.ExcelFile(file_path)
        sheets = xls.sheet_names
    except Exception as e:
        logger.warning(f"Error reading sheets from {file_path.name}: {e}")
        return None

    for sheet in sheets:
        norm = normalize(sheet)
        if "consolidatedtechnicallist" in norm or "consolidatedlist" in norm:
            logger.info(f"Found sheet: {repr(sheet)}")
            return sheet
    for sheet in sheets:
        if "technicallist" in normalize(sheet):
            return sheet
    return None

def extract_b4_value(file_path: Path) -> str | None:
    """Extract machine name from cell B4."""
    try:
        df = pd.read_excel(file_path, header=None, nrows=5, usecols="B")
        value = df.iat[3, 0]
        if pd.notna(value):
            return str(value).strip()
    except Exception as e:
        logger.warning(f"Failed to read B4 from {file_path.name}: {e}")
    return None

def extract_plan_code_from_filename(filename: str) -> str | None:
    """Extract a code like DI-MA... from the filename (example pattern)."""
    # This pattern is just an example; adjust as needed.
    match = re.search(r"(DI-MA[^.]+)", Path(filename).name)
    return match.group(1).strip() if match else None

def standardize_dataframe(df: pd.DataFrame, filename: str,
                          sheet_origin: str, machine_name: str) -> pd.DataFrame:
    """Rename columns according to mapping, keep only wanted columns, add metadata."""
    rename_dict = {}
    original_norm = {normalize(col): col for col in df.columns}

    for target, synonyms in COLUMN_MAPPING.items():
        for syn in synonyms:
            if syn in original_norm:
                rename_dict[original_norm[syn]] = target
                break

    df = df.rename(columns=rename_dict)
    df = df.loc[:, ~df.columns.duplicated()]

    # Keep only mapped columns that actually exist
    present_cols = [col for col in COLUMN_MAPPING if col in df.columns]
    df = df[present_cols]

    df["Source File"] = filename
    df["Source Sheet"] = sheet_origin
    df["Machine Name"] = machine_name

    # Fill Plan and Equipment with fallback values
    plan_code = extract_plan_code_from_filename(filename)
    if "Plan" in df.columns:
        if plan_code:
            df["Plan"] = df["Plan"].fillna(plan_code)
    else:
        df["Plan"] = plan_code

    if "Equipment" in df.columns:
        if machine_name:
            df["Equipment"] = df["Equipment"].fillna(machine_name)
    else:
        df["Equipment"] = machine_name

    return df

# ------------------------------------------------------------
# Consolidation for one sector
# ------------------------------------------------------------
def consolidate_sector(sector_path: Path, output_file: Path,
                       sector_name: str) -> pd.DataFrame | None:
    """
    Process all Excel files in a sector folder, return consolidated DataFrame.
    Saves sector-specific Excel file at output_file.
    Adds a 'Sector' column.
    """
    if not sector_path.exists():
        logger.warning(f"Directory not found: {sector_path}")
        return None

    excel_files = [
        f for f in sector_path.glob("*.xls*")
        if f.name != output_file.name
    ]
    logger.info(f"Found {len(excel_files)} files in sector '{sector_path.name}'.")

    all_dfs = []
    for file in excel_files:
        logger.info(f"Processing: {file.name}")

        sheet = find_technical_list_sheet(file)
        if not sheet:
            logger.warning(f"Technical list sheet not found in {file.name}. Skipping.")
            continue

        machine_name = extract_b4_value(file)

        try:
            if file.suffix.lower() == '.xlsx':
                try:
                    df = read_raw_xlsx(file, sheet)
                except Exception as e_raw:
                    logger.warning(f"Raw read failed for {file.name} ({e_raw}). Trying pd.read_excel...")
                    df = pd.read_excel(file, sheet_name=sheet, header=0)
            else:
                df = pd.read_excel(file, sheet_name=sheet, header=0)

            if df.empty:
                logger.warning(f"Sheet {sheet} in {file.name} is empty. Skipping.")
                continue

            df_std = standardize_dataframe(df, file.name, sheet, machine_name)
            all_dfs.append(df_std)
            logger.info(f"  -> {len(df_std)} rows extracted.")

        except Exception as e:
            logger.error(f"Error processing {file.name}: {e}")

    if not all_dfs:
        logger.error(f"No data consolidated for sector '{sector_path.name}'.")
        return None

    df_final = pd.concat(all_dfs, ignore_index=True)
    df_final["Sector"] = sector_name

    # Reorder and fill missing columns
    for col in ORDERED_COLUMNS:
        if col not in df_final.columns:
            df_final[col] = pd.NA
    df_final = df_final[ORDERED_COLUMNS]

    df_final.to_excel(output_file, index=False)
    logger.info(f"✅ Sector '{sector_name}' done! {len(df_final)} rows saved to:\n{output_file}")

    return df_final

# ------------------------------------------------------------
# Add criticality to the general DataFrame
# ------------------------------------------------------------
def add_criticality_to_df(df_general: pd.DataFrame, criticality_path: Path) -> pd.DataFrame:
    """
    Add 'Criticality' column based on machine number extracted from 'Machine Name' column.
    """
    logger.info("Adding criticality to consolidated data...")

    df_crit = pd.read_excel(
        criticality_path,
        sheet_name=ABA_CRITICIDADE,
        usecols=[COL_NUM_MAQUINA_CRIT, COL_CLASSE_CRIT]
    )
    df_crit.columns = ['machine_number', 'class']
    df_crit['machine_number'] = df_crit['machine_number'].astype(str).str.strip()
    logger.info(f"Criticality loaded: {len(df_crit)} machines.")

    # Assuming 'Machine Name' column is at index 14 and 'Equipment' at index 1 (adjust if needed)
    # Safer to use column names:
    col_machine = "Machine Name"
    col_equipment = "Equipment"
    if col_machine not in df_general.columns:
        col_machine = df_general.columns[14]  # fallback
    if col_equipment not in df_general.columns:
        col_equipment = df_general.columns[1]

    num_main = df_general[col_machine].astype(str).str.strip().str.extract(r'^#?\s*(\d+)')[0]
    num_alt = df_general[col_equipment].astype(str).str.strip().str.extract(r'^#?\s*(\d+)')[0]
    df_general['machine_number'] = num_main.fillna(num_alt)

    df_general['machine_number'] = df_general['machine_number'].str.lstrip('0')
    df_general['machine_number'] = df_general['machine_number'].replace('', '0')

    df_general = df_general.merge(
        df_crit[['machine_number', 'class']],
        on='machine_number',
        how='left'
    )
    df_general.rename(columns={'class': 'Criticality'}, inplace=True)
    df_general.drop(columns=['machine_number'], inplace=True)

    logger.info("✅ Criticality added.")
    return df_general

# ------------------------------------------------------------
# Adjust internal codes (extract pattern from Manufacturer column)
# ------------------------------------------------------------
def adjust_internal_codes(df: pd.DataFrame) -> tuple[pd.DataFrame, int, int, list]:
    """
    Extract internal code pattern (e.g., M123.456.789) from Manufacturer column
    and move it to Internal Code column, cleaning Manufacturer when appropriate.
    Returns modified DataFrame, counts of moves, duplicates removed, and conflicts.
    """
    col_manufacturer = df.columns[4]   # column E (0-based)
    col_internal = df.columns[6]       # column G

    pattern = r'M\d{3}\.\d{3}\.\d{3}'  # example pattern; change as needed
    conflicts = []
    moves = 0
    duplicates_removed = 0

    for idx in df.index:
        man_val = str(df.at[idx, col_manufacturer]) if pd.notna(df.at[idx, col_manufacturer]) else ''
        internal_val = str(df.at[idx, col_internal]) if pd.notna(df.at[idx, col_internal]) else ''

        match = re.search(pattern, man_val)
        if not match:
            continue

        extracted = match.group(0)

        if internal_val == '' or pd.isna(df.at[idx, col_internal]):
            # Destination empty → move
            df.at[idx, col_internal] = extracted
            df.at[idx, col_manufacturer] = ''
            moves += 1
        else:
            # Something already in Internal Code
            if re.fullmatch(pattern, internal_val):
                if internal_val == extracted:
                    # Same code → just clean Manufacturer
                    df.at[idx, col_manufacturer] = ''
                    duplicates_removed += 1
                else:
                    conflicts.append({
                        'row': idx + 2,  # +2 because header is row 1
                        'code_in_internal': internal_val,
                        'code_in_manufacturer': extracted,
                        'manufacturer_text': man_val
                    })
            else:
                conflicts.append({
                    'row': idx + 2,
                    'code_in_internal': internal_val,
                    'code_in_manufacturer': extracted,
                    'manufacturer_text': man_val,
                    'type': 'invalid_internal'
                })

    logger.info(f"✅ Moves performed: {moves}")
    logger.info(f"🧹 Duplicates removed (Manufacturer cleaned, Internal kept): {duplicates_removed}")
    if conflicts:
        logger.warning(f"⚠️ CONFLICTS FOUND ({len(conflicts)}):")
        for c in conflicts[:5]:
            if c.get('type') == 'invalid_internal':
                logger.warning(f"  Row {c['row']}: Internal='{c['code_in_internal']}' (invalid) | Extracted from Manufacturer: {c['code_in_manufacturer']} | Manufacturer text: {c['manufacturer_text'][:50]}")
            else:
                logger.warning(f"  Row {c['row']}: Internal='{c['code_in_internal']}' ≠ Manufacturer='{c['code_in_manufacturer']}' | Text: {c['manufacturer_text'][:50]}")
        if len(conflicts) > 5:
            logger.warning(f"  ... and {len(conflicts)-5} more conflicts.")
    return df, moves, duplicates_removed, conflicts

# ------------------------------------------------------------
# Generate Class A parts catalog
# ------------------------------------------------------------
def generate_class_a_catalog(df_general: pd.DataFrame) -> pd.DataFrame:
    """
    Filter only 'CLASS A' criticality, consolidate unique parts with
    machine list and first found value.
    """
    logger.info("Generating CLASS A parts catalog...")

    # Use column names (safer)
    col_description = "Description"
    col_manufacturer = "Manufacturer"
    col_manufacturer_code = "Manufacturer Code"
    col_internal_code = "Internal Code"
    col_machine = "Machine Name"
    col_criticality = "Criticality"
    col_value = "Value"

    # Fallback to index if column names not present (should not happen)
    if col_criticality not in df_general.columns:
        col_criticality = df_general.columns[16]
    if col_value not in df_general.columns:
        col_value = df_general.columns[9]

    mask = df_general[col_criticality].astype(str).str.strip() == "CLASS A"
    df_a = df_general[mask].copy()
    logger.info(f"Rows with CLASS A: {len(df_a)}")

    # Clean codes
    df_a['internal_clean'] = df_a[col_internal_code].astype(str).str.strip()
    df_a['mfgr_clean'] = df_a[col_manufacturer_code].astype(str).str.strip()
    df_a['internal_clean'] = df_a['internal_clean'].replace(['nan', 'None', ''], pd.NA)
    df_a['mfgr_clean'] = df_a['mfgr_clean'].replace(['nan', 'None', ''], pd.NA)

    def parse_value(val):
        """Convert value to float, handling R$, thousand separators, and decimal comma."""
        if pd.isna(val):
            return None
        if isinstance(val, (int, float)):
            return float(val)
        s = str(val).strip().upper()
        if s in ('', 'NAN', 'NONE'):
            return None
        s = s.replace('R$', '').replace(' ', '')
        # Brazilian format: 1.234,56 or 1234.56
        if ',' in s and '.' in s:
            s = s.replace('.', '').replace(',', '.')
        elif ',' in s:
            s = s.replace(',', '.')
        try:
            return float(s)
        except ValueError:
            return None

    # Split into groups: with internal code vs without
    df_with_internal = df_a[df_a['internal_clean'].notna()].copy()
    df_without_internal = df_a[df_a['internal_clean'].isna() & df_a['mfgr_clean'].notna()].copy()

    consolidated = {}  # key: ('internal', code) or ('mfgr', code)

    # Process with internal code
    for _, row in df_with_internal.iterrows():
        code = row['internal_clean']
        machine = str(row[col_machine]).strip()
        key = ('internal', code)
        if key not in consolidated:
            consolidated[key] = {
                'internal_code': code,
                'manufacturer_code': '',
                'description': row[col_description],
                'manufacturer': row[col_manufacturer],
                'machines': [machine] if machine and machine != 'nan' else [],
                'value': None
            }
        else:
            if machine and machine != 'nan' and machine not in consolidated[key]['machines']:
                consolidated[key]['machines'].append(machine)
        if consolidated[key]['value'] is None:
            v = parse_value(row[col_value])
            if v is not None:
                consolidated[key]['value'] = v

    # Process without internal code (only manufacturer code)
    for _, row in df_without_internal.iterrows():
        code = row['mfgr_clean']
        machine = str(row[col_machine]).strip()
        key = ('mfgr', code)
        if key not in consolidated:
            consolidated[key] = {
                'internal_code': '',
                'manufacturer_code': code,
                'description': row[col_description],
                'manufacturer': row[col_manufacturer],
                'machines': [machine] if machine and machine != 'nan' else [],
                'value': None
            }
        else:
            if machine and machine != 'nan' and machine not in consolidated[key]['machines']:
                consolidated[key]['machines'].append(machine)
        if consolidated[key]['value'] is None:
            v = parse_value(row[col_value])
            if v is not None:
                consolidated[key]['value'] = v

    # Build catalog DataFrame
    rows = []
    for data in consolidated.values():
        rows.append({
            'Internal Code': data['internal_code'],
            'Manufacturer Code': data['manufacturer_code'],
            'Description': data['description'],
            'Manufacturer': data['manufacturer'],
            'Machine List': '; '.join(data['machines']),
            'Value': data['value'] if data['value'] is not None else ''
        })

    df_catalog = pd.DataFrame(rows)

    logger.info(f"Total unique CLASS A parts: {len(df_catalog)}")
    logger.info(f"  - With Internal Code: {df_catalog['Internal Code'].replace('', pd.NA).notna().sum()}")
    logger.info(f"  - Without Internal Code (only Manufacturer Code): {(df_catalog['Internal Code'] == '').sum()}")
    logger.info(f"  - With Value filled: {df_catalog['Value'].astype(str).str.strip().ne('').sum()}")

    return df_catalog

# ------------------------------------------------------------
# Save final file with formatting
# ------------------------------------------------------------
def save_final_file(df_general: pd.DataFrame, df_catalog: pd.DataFrame,
                    output_path: Path) -> None:
    """
    Save general DataFrame to sheet 'full_parts_list (A,B,C)' preserving formatting,
    and add catalog sheet.
    """
    logger.info(f"Saving final result to {output_path} ...")

    if output_path.exists():
        wb = load_workbook(output_path)
        main_sheet_name = 'full_parts_list (A,B,C)'
        if main_sheet_name in wb.sheetnames:
            del wb[main_sheet_name]
        ws = wb.create_sheet(title=main_sheet_name, index=0)
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = 'full_parts_list (A,B,C)'

    # Write header
    for c_idx, col_name in enumerate(df_general.columns, start=1):
        ws.cell(row=1, column=c_idx, value=col_name)

    # Write data starting at row 2
    for r_idx, row in enumerate(dataframe_to_rows(df_general, index=False, header=False), start=2):
        for c_idx, value in enumerate(row, start=1):
            ws.cell(row=r_idx, column=c_idx, value=value)

    # Catalog sheet
    catalog_sheet_name = 'class_A_parts_catalog'
    if catalog_sheet_name in wb.sheetnames:
        del wb[catalog_sheet_name]
    ws_cat = wb.create_sheet(title=catalog_sheet_name)

    for r_idx, row in enumerate(dataframe_to_rows(df_catalog, index=False, header=True), start=1):
        for c_idx, value in enumerate(row, start=1):
            ws_cat.cell(row=r_idx, column=c_idx, value=value)

    format_main_sheet(ws)
    format_catalog_sheet(ws_cat)

    wb.save(output_path)
    logger.info("✅ File saved with updated sheets.")

# ------------------------------------------------------------
# Formatting functions
# ------------------------------------------------------------
def format_main_sheet(ws):
    """Apply column widths, alignment, wrap text, and borders."""
    widths = {
        'A': 23, 'B': 39, 'C': 45, 'D': 40, 'E': 20,
        'F': 25, 'G': 15, 'H': 12, 'I': 12, 'J': 12,
        'K': 20, 'L': 30, 'M': 39, 'N': 30, 'O': 25,
        'P': 20, 'Q': 15
    }
    for col_letter, width in widths.items():
        ws.column_dimensions[col_letter].width = width

    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    default_alignment = Alignment(vertical='center', horizontal='left', wrap_text=True)

    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ws.max_column):
        for cell in row:
            cell.alignment = default_alignment
            cell.border = thin_border

    ws.sheet_view.showGridLines = True

def format_catalog_sheet(ws):
    widths = {'A': 15, 'B': 25, 'C': 45, 'D': 25, 'E': 50, 'F': 12}
    for col_letter, width in widths.items():
        ws.column_dimensions[col_letter].width = width

    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'),
                         top=Side(style='thin'), bottom=Side(style='thin'))
    left_align = Alignment(vertical='center', horizontal='left', wrap_text=True)
    center_align = Alignment(vertical='center', horizontal='center', wrap_text=True)
    bold_font = Font(bold=True)

    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ws.max_column):
        for cell in row:
            cell.border = thin_border
            if cell.column_letter == 'A':
                cell.alignment = center_align
            else:
                cell.alignment = left_align

    if ws.max_row >= 1:
        for cell in ws[1]:
            cell.font = bold_font
        ws.auto_filter.ref = ws.dimensions

    # Format Value column (F) as currency (Brazilian Real)
    if ws.max_row >= 2:
        for row in range(2, ws.max_row + 1):
            cell_f = ws[f'F{row}']
            if isinstance(cell_f.value, (int, float)):
                cell_f.number_format = 'R$ #,##0.00'

    ws.sheet_view.showGridLines = True

# ------------------------------------------------------------
# Main execution
# ------------------------------------------------------------
def main():
    logger.info("Starting unified processing...")

    # --- STEP 1: Consolidate all sectors ---
    sector_dfs = []
    for sector in SETORES_USINAGEM:
        sector_path = CAMINHO_BASE / sector
        sector_output = sector_path / f"TECHNICAL_LIST_{sector.replace(' ', '_')}.xlsx"
        logger.info(f"\n--- Sector: {sector} ---")
        df_sector = consolidate_sector(sector_path, sector_output, sector_name=sector)
        if df_sector is not None:
            sector_dfs.append(df_sector)

    if not sector_dfs:
        logger.error("No sector generated data. Aborting.")
        return

    df_general = pd.concat(sector_dfs, ignore_index=True)
    for col in ORDERED_COLUMNS:
        if col not in df_general.columns:
            df_general[col] = pd.NA
    df_general = df_general[ORDERED_COLUMNS]
    logger.info(f"Total records consolidated (all sectors): {len(df_general)}")

    # --- STEP 2: Add criticality ---
    df_general = add_criticality_to_df(df_general, CAMINHO_CRITICIDADE)

    # --- STEP 3: Adjust internal codes ---
    df_general, moves, dup, conflicts = adjust_internal_codes(df_general)

    # --- STEP 4: Generate Class A catalog ---
    df_catalog = generate_class_a_catalog(df_general)

    # --- STEP 5: Save final file ---
    save_final_file(df_general, df_catalog, ARQUIVO_GERAL)

    logger.info("🎉 Unified processing completed successfully!")

if __name__ == "__main__":
    main()
