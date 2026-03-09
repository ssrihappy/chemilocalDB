# chemilocalDB

**Local Reagent Substructure Search System**

A desktop application for managing and searching laboratory reagent databases using chemical substructure matching. Draw molecular structures in the built-in Ketcher editor and instantly find matching reagents from your local Excel-based inventory.

---

## Features

### Substructure Search
Draw any molecular fragment using the Ketcher structure editor and find all reagents containing that substructure.

![Substructure Search](substructuresearch.png)

### Text Search
Search reagents by name or CAS number with instant results.

![Text Search](textsearch.png)

### SMILES Generator
Automatically populate SMILES data for your reagent database using the PubChem API.
- Queries by CAS number first, then by reagent name as fallback
- Only processes empty SMILES cells (skips existing entries)
- Marks failed lookups as `N/A` to prevent repeated queries

### Server Controller (PyQt6 GUI)
- **Select DB** - Load any `.xlsx` reagent database
- **Server Start/Stop** - Toggle the web server with one click
- **Open Browser** - Quick access to the web interface
- **SMILES Generator** - Batch-fill missing SMILES from PubChem

---

## Installation

### Requirements
- Python 3.10+

### Setup

```bash
git clone https://github.com/ssrihappy/chemilocalDB.git
cd chemilocalDB
pip install openpyxl flask rdkit pillow PyQt6
```

### Run

```bash
python app.py
```

1. Click **Select DB (.xlsx)** and choose your reagent database
2. Click **Server Start** — the browser opens automatically at `http://localhost:5000`
3. Draw a substructure in the Ketcher editor and click **Search (Editor)**

---

## Database Format

The reagent database is an Excel file (`.xlsx`) with the following structure starting from row 4:

| Column | Field    | Description              |
|--------|----------|--------------------------|
| A      | CODE     | Location code (e.g. V-D-1) |
| B      | CAS      | CAS registry number      |
| C      | IUPAC    | Reagent name             |
| D      | Volume   | Amount / volume          |
| E      | COMPANY  | Manufacturer             |
| F      | Date     | Date added               |
| G      | SMILES   | Canonical SMILES string  |

> Rows 1–3 are reserved for headers and nomenclature rules.

---

## Tech Stack

| Component        | Technology                          |
|------------------|-------------------------------------|
| Desktop GUI      | PyQt6                               |
| Web Server       | Flask                               |
| Structure Editor | Ketcher (EPAM, standalone)          |
| Substructure Match | RDKit                             |
| SMILES Lookup    | PubChem PUG REST API                |
| Molecule Images  | RDKit `MolToImage` (server-side)    |
| Database         | Excel (.xlsx) via openpyxl          |

## Exe download
https://drive.google.com/file/d/1ueaHpYfxIfSze18C6S-bWFm6OPZIL4-p/view?usp=drive_link

---

## License

MIT

---

<p align="center">
  <a href="https://github.com/ssrihappy/chemilocalDB">github.com/ssrihappy/chemilocalDB</a>
</p>
