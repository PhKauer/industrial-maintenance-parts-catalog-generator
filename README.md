# Industrial Maintenance – Technical Lists Consolidator & Class A Parts Catalog

[![MIT License](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)

> From 400 machines to a consolidated list in one click.  
> Automates the unification of maintenance spare parts spreadsheets, extracts internal codes, adds criticality classification, and generates a Class A parts catalog.

## Overview

This script solves a real industrial problem: consolidating dozens of Excel files (each with different formats, sheet names, and column headers) into a single standardized database. It adds traceability metadata, classifies parts by criticality, and produces a focused catalog of Class A (critical) spare parts.

## How It Works

1. **Scan sectors** – The script walks through predefined folders (`SETORES_USINAGEM`) and finds all `.xls` / `.xlsx` files.
2. **Auto‑locate the correct sheet** – Searches for sheet names like “Lista Técnica” or “ListaTecnicaConsolidada” using text normalization.
3. **Extract machine name** – Reads cell **B4** (standard in original files).
4. **Standardize columns** – Maps synonyms (e.g., “Descrição”, “Componente”, “Texto” → `Description`) and keeps only relevant columns.
5. **Add metadata** – Each row gets: `Source File`, `Source Sheet`, `Machine Name`, `Sector`.
6. **Adjust internal codes** – Uses regex to find patterns like `M123.456.789` inside the `Manufacturer` column, moves that code to the `Internal Code` column, and cleans the manufacturer. If a conflict occurs (a different code already exists), a warning is logged.
7. **Criticality classification** – Merges with an external criticality spreadsheet (columns `Machine Number` and `Class`), adding a `Criticality` column (A, B, or C).
8. **Generate Class A catalog** – Filters rows with `Criticality = CLASS A`, removes duplicates (based on internal code or manufacturer code), and consolidates the list of machines where each part is used. Keeps the first available price.
9. **Save with formatting** – Creates an Excel file with two sheets:
   - `lista_completa_pecas (A,B,C)` – all consolidated data.
   - `catalogo_pecas (máquinas A)` – unique Class A parts, with machine lists and currency formatting.

## Known Limitations (Full Transparency)

- **Not all sheets are correctly identified** – Due to wide variation in sheet names and special characters, some files may still require manual adjustment in the original data.
- **Some columns are not mapped** – The current mapping covers the most common fields, but atypical columns (e.g., “Tech Notes”) may be missed.
- **Dependence on cell B4** – The machine name extraction assumes it is always in B4. Older files may break this assumption.
- **Raw `.xlsx` parsing** – While more robust against corrupted formatting, it may fail on non‑standard XML structures. In that case, the script falls back to `pd.read_excel`.

> ⚠️ **Important**: This code reflects a real‑world process with imperfect data. Small manual tweaks to source files may still be needed occasionally. The purpose of this repository is to demonstrate the automation logic, not to provide an infallible black‑box solution.

## Sensitive Data – What Has Been Removed

The public version of the code has had all sensitive information removed or anonymized:

- **Employee names** – Replaced with placeholders.
- **Absolute file paths** – You must now configure `CAMINHO_BASE` to match your own folder structure.
- **Internal company codes** – The original nomenclature (e.g., “Cinpal”) was replaced with “internal code” everywhere (comments, variables, descriptions).
- **Original Excel files** – Not included. You should use your own data (consider creating a `sample_data/` folder with dummy examples).

## Usage

1. **Clone the repository**
   ```bash
   git clone https://github.com/your-username/industrial-maintenance-parts-catalog-generator.git
   cd industrial-maintenance-parts-catalog-generator
